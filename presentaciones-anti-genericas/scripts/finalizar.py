"""Cierra un PPTX (fuentes completas incrustadas, idioma restaurado) y exporta los PDF.

Flujo con PowerPoint COM (Windows, recomendado):
  1. Copia `generado.pptx` marcando `embedTrueTypeFonts="1"` y `saveSubsetFonts="0"` en
     `ppt/presentation.xml` para que PowerPoint incruste fuentes completas y no subconjuntos
     (bandera EOT 0x4 completa frente a 0x5 subconjunto).
  2. Abre la copia por COM sin ventana y guarda `final.pptx` con `SaveAs(..., 24, msoTrue)`.
  3. Restaura en el ZIP el idioma del proyecto (`--idioma` o `idioma` de `--ficha`), porque
     PowerPoint reescribe `c:lang` y `lang`/`altLang` en los gráficos al guardar.
  4. Exporta `final.pdf` (mostrando respaldos ocultos sólo en memoria) y, si se indica
     `--sin-respaldo`, un segundo PDF sin ocultas. Usa **una apertura en sólo lectura por PDF**
     con `SaveCopyAs(..., 32)` (evita fallos de `ExportAsFixedFormat` y del segundo `SaveCopyAs`).
  5. Comprueba banderas EOT en los `.fntdata` (sin bit de subconjunto `0x1`) y el número de
     páginas de cada PDF frente a las láminas totales y visibles.

Respaldo con LibreOffice (`--motor libreoffice` o `auto` sin PowerPoint):
  - Sirve **sólo para generar los PDF**. Copia el PPTX marcado e higienizado a `final.pptx` y
    emite una advertencia explícita porque LibreOffice no incrusta fuentes completas en el PPTX.

Uso:
  python finalizar.py generado.pptx final.pptx final.pdf --ficha ficha.json
  python finalizar.py generado.pptx final.pptx final.pdf --sin-respaldo sin_respaldo.pdf --idioma es-ES
  python finalizar.py --solo-verificar final.pptx final.pdf [--sin-respaldo sin_respaldo.pdf]

Nota de concurrencia: en Windows con COM sólo debe correr un proceso a la vez.
"""
from __future__ import annotations

import argparse
import importlib.util
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from lxml import etree

PP_PPTX, PP_PDF, MSO_TRUE, MSO_FALSE = 24, 32, -1, 0
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


def hay_powerpoint_com() -> tuple[bool, str]:
    """Comprueba disponibilidad de PowerPoint COM sin abrir una instancia."""
    if sys.platform != "win32":
        return False, "PowerPoint COM sólo está disponible en Windows."
    if importlib.util.find_spec("win32com.client") is None or importlib.util.find_spec("pythoncom") is None:
        return False, "Falta `pywin32` (`win32com`/`pythoncom`)."
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application"):
            return True, "PowerPoint COM disponible."
    except OSError:
        return False, "Microsoft PowerPoint no está registrado como servidor COM."


def buscar_soffice() -> str | None:
    """Localiza `soffice` o `libreoffice` en PATH o rutas habituales."""
    for nombre in ("soffice", "libreoffice"):
        ruta = shutil.which(nombre)
        if ruta:
            return ruta
    candidatos = []
    if sys.platform == "darwin":
        candidatos.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    elif sys.platform == "win32":
        for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
            if base:
                candidatos.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
    for c in candidatos:
        if os.path.isfile(c):
            return c
    return None


def detectar_motor(solicitado: str) -> tuple[str, str]:
    """Devuelve ('powerpoint'|'libreoffice', detalle) o lanza RuntimeError."""
    ok_com, msg_com = hay_powerpoint_com()
    soffice = buscar_soffice()

    if solicitado == "powerpoint":
        if not ok_com:
            raise RuntimeError(f"Motor 'powerpoint' no disponible: {msg_com}")
        return "powerpoint", msg_com

    if solicitado == "libreoffice":
        if not soffice:
            raise RuntimeError("Motor 'libreoffice' no disponible: no se encontró `soffice` ni `libreoffice`.")
        return "libreoffice", soffice

    if ok_com:
        return "powerpoint", msg_com
    if soffice:
        return "libreoffice", soffice

    raise RuntimeError(
        "No hay ningún motor disponible para finalizar.\n"
        f"  - PowerPoint COM: {msg_com}\n"
        "  - LibreOffice: no se encontró `soffice` ni `libreoffice`."
    )


def validar_rutas_distintas(pares: list[tuple[str, Path]]) -> None:
    """Rechaza rutas de salida iguales al origen o entre sí (resueltas y por `samefile`)."""
    resueltas = [(etiqueta, ruta.resolve()) for etiqueta, ruta in pares]
    for i in range(len(resueltas)):
        et_a, ra = resueltas[i]
        norm_a = os.path.normcase(str(ra))
        for j in range(i + 1, len(resueltas)):
            et_b, rb = resueltas[j]
            misma = norm_a == os.path.normcase(str(rb))
            if not misma and ra.exists() and rb.exists():
                try:
                    misma = ra.samefile(rb)
                except OSError:
                    misma = False
            if misma:
                raise ValueError(
                    f"Las rutas de `{et_a}` y `{et_b}` apuntan al mismo archivo ({ra}). "
                    "Usa rutas distintas para el origen y cada salida."
                )


def resolver_idioma(idioma_cli: str | None, ficha_path: Path | None) -> str | None:
    """Prioriza `--idioma`; si no se indica, lee `idioma` desde `--ficha`."""
    if idioma_cli:
        return idioma_cli.strip()
    if ficha_path:
        datos = json.loads(ficha_path.read_text(encoding="utf-8"))
        valor = datos.get("idioma")
        if isinstance(valor, str) and valor.strip():
            return valor.strip()
    return None


def marcar_incrustacion(origen: Path, destino: Path) -> None:
    """Copia el PPTX marcando `embedTrueTypeFonts="1"` y `saveSubsetFonts="0"` en `ppt/presentation.xml`."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(origen) as zi, zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            datos = zi.read(item.filename)
            if item.filename == "ppt/presentation.xml":
                xml = datos.decode("utf-8")
                m = re.search(r"<p:presentation\b[^>]*>", xml)
                if not m:
                    raise RuntimeError("No se encontró `<p:presentation>` en `ppt/presentation.xml`.")
                cab = m.group(0)
                nueva = re.sub(r'\s(?:saveSubsetFonts|embedTrueTypeFonts)="[^"]*"', "", cab)
                nueva = nueva[:-1] + ' embedTrueTypeFonts="1" saveSubsetFonts="0">'
                datos = xml.replace(cab, nueva, 1).encode("utf-8")
            zo.writestr(item, datos)


def corregir_idioma(pptx_path: Path, idioma: str) -> int:
    """Restaura `<c:lang val="..."/>` y `lang`/`altLang` dentro de `ppt/*.xml` al idioma indicado."""
    tmp = pptx_path.with_suffix(pptx_path.suffix + ".idioma.tmp")
    cambios = 0
    with zipfile.ZipFile(pptx_path) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            datos = zi.read(item.filename)
            if item.filename.startswith("ppt/") and item.filename.endswith(".xml"):
                x = datos.decode("utf-8")
                y = re.sub(r'<c:lang val="[^"]*"/>', f'<c:lang val="{idioma}"/>', x)
                y = re.sub(r'(\s(?:lang|altLang))="[^"]*"', rf'\1="{idioma}"', y)
                if y != x:
                    cambios += 1
                    datos = y.encode("utf-8")
            zo.writestr(item, datos)
    os.replace(tmp, pptx_path)
    return cambios


def contar_laminas_ooxml(pptx_path: Path) -> tuple[int, int]:
    """Cuenta (laminas_totales, laminas_ocultas) leyendo el PPTX sin abrir PowerPoint."""
    with zipfile.ZipFile(pptx_path) as z:
        pres = etree.fromstring(z.read("ppt/presentation.xml"))
        rels = etree.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        mapa_rels = {el.get("Id"): el.get("Target") for el in rels}
        rid_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        sld_ids = pres.findall(f".//{{{NS_P}}}sldIdLst/{{{NS_P}}}sldId")
        ocultas = 0
        for sld_id in sld_ids:
            target = mapa_rels.get(sld_id.get(rid_attr), "")
            ruta = f"ppt/{target.lstrip('/')}" if not target.startswith("ppt/") else target
            if ruta in z.namelist():
                raiz = etree.fromstring(z.read(ruta))
                if raiz.get("show") == "0":
                    ocultas += 1
        return len(sld_ids), ocultas


def revisar_fuentes_eot(pptx_path: Path) -> list[tuple[str, int, int]]:
    """Devuelve lista de `(nombre, bytes, flags_eot)` para todos los `.fntdata` del PPTX."""
    out: list[tuple[str, int, int]] = []
    with zipfile.ZipFile(pptx_path) as z:
        for nombre in sorted(n for n in z.namelist() if n.endswith(".fntdata")):
            b = z.read(nombre)
            if len(b) < 16:
                out.append((nombre, len(b), -1))
                continue
            _eot, _datos, _version, banderas = struct.unpack("<IIII", b[:16])
            out.append((nombre, len(b), banderas))
    return out


def contar_paginas_pdf(pdf_path: Path) -> int:
    """Cuenta las páginas de un PDF usando `pypdf` o, como respaldo, PyMuPDF (`fitz`)."""
    if importlib.util.find_spec("pypdf") is not None:
        from pypdf import PdfReader

        return len(PdfReader(str(pdf_path)).pages)
    if importlib.util.find_spec("pymupdf") is not None or importlib.util.find_spec("fitz") is not None:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz

        with fitz.open(str(pdf_path)) as doc:
            return len(doc)
    raise RuntimeError("Falta `pypdf` o `pymupdf` para verificar las páginas del PDF.")


def _sesion_com(trabajo):
    """Ejecuta una operación COM respetando una sesión previa de PowerPoint."""
    import pythoncom
    import win32com.client as win32

    pythoncom.CoInitialize()
    try:
        win32.GetActiveObject("PowerPoint.Application")
        ya_abierto = True
    except pythoncom.com_error:
        ya_abierto = False

    pp = win32.Dispatch("PowerPoint.Application")
    try:
        return trabajo(pp)
    finally:
        if not ya_abierto and pp.Presentations.Count == 0:
            pp.Quit()
        pythoncom.CoUninitialize()


def _guardar_con_fuentes_com(tmp_pptx: Path, final_pptx: Path) -> tuple[int, int]:
    def trabajo(pp):
        pres = pp.Presentations.Open(str(tmp_pptx.resolve()), MSO_FALSE, MSO_FALSE, MSO_FALSE)
        try:
            pres.SaveAs(str(final_pptx.resolve()), PP_PPTX, MSO_TRUE)
            total = pres.Slides.Count
            ocultas = sum(1 for sl in pres.Slides if sl.SlideShowTransition.Hidden)
            return total, ocultas
        finally:
            pres.Close()

    return _sesion_com(trabajo)


def _exportar_un_pdf_com(pp, pptx_path: Path, pdf_path: Path, con_respaldo: bool) -> None:
    """Una exportación por apertura en sólo lectura: un segundo SaveCopyAs en la misma apertura falla."""
    pres = pp.Presentations.Open(str(pptx_path.resolve()), MSO_TRUE, MSO_FALSE, MSO_FALSE)
    try:
        if con_respaldo:
            for sl in pres.Slides:
                if sl.SlideShowTransition.Hidden:
                    sl.SlideShowTransition.Hidden = MSO_FALSE
        pres.SaveCopyAs(str(pdf_path.resolve()), PP_PDF)
    finally:
        pres.Saved = MSO_TRUE
        pres.Close()


def _exportar_pdfs_com(final_pptx: Path, pdf_path: Path, pdf_sin_path: Path | None) -> None:
    def trabajo(pp):
        _exportar_un_pdf_com(pp, final_pptx, pdf_path, con_respaldo=True)
        if pdf_sin_path:
            _exportar_un_pdf_com(pp, final_pptx, pdf_sin_path, con_respaldo=False)

    _sesion_com(trabajo)


def _mostrar_ocultas_en_copia(origen: Path, destino: Path) -> None:
    """Crea una copia temporal del PPTX retirando `show="0"` de las láminas para LibreOffice."""
    with zipfile.ZipFile(origen) as zi, zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            datos = zi.read(item.filename)
            if item.filename.startswith("ppt/slides/slide") and item.filename.endswith(".xml"):
                raiz = etree.fromstring(datos)
                if raiz.get("show") == "0":
                    del raiz.attrib["show"]
                    datos = etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)
            zo.writestr(item, datos)


def _convertir_pdf_libreoffice(soffice: str, pptx_origen: Path, pdf_destino: Path) -> None:
    """Convierte un PPTX a PDF con LibreOffice headless en un perfil temporal aislado."""
    pdf_destino.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="lo_final_") as tmp:
        tmp_path = Path(tmp)
        perfil = tmp_path / "perfil"
        perfil.mkdir()
        out_dir = tmp_path / "out"
        out_dir.mkdir()
        cmd = [
            soffice,
            "--headless",
            "--nologo",
            "--nodefault",
            "--nofirststartwizard",
            f"-env:UserInstallation={perfil.as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_dir),
            str(pptx_origen.resolve()),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True)
        if proc.returncode != 0:
            raise RuntimeError(
                f"LibreOffice falló al exportar PDF: {proc.stderr.strip() or proc.stdout.strip()}"
            )
        candidatos = list(out_dir.glob("*.pdf"))
        if not candidatos:
            raise RuntimeError("LibreOffice no generó ningún archivo PDF.")
        shutil.move(str(candidatos[0]), str(pdf_destino))


def verificar_salidas(
    final_pptx: Path,
    pdf_path: Path | None,
    pdf_sin_path: Path | None,
    exigir_fuentes: bool = True,
) -> tuple[list[str], list[str]]:
    """Audita banderas EOT en `final.pptx` y conteo de páginas de los PDF. Devuelve (errores, avisos)."""
    errores: list[str] = []
    avisos: list[str] = []

    total, ocultas = contar_laminas_ooxml(final_pptx)
    fuentes = revisar_fuentes_eot(final_pptx)
    print(f"PPTX: {final_pptx} ({total} láminas, {ocultas} ocultas)")

    if not fuentes:
        msg = "el PPTX no trae fuentes incrustadas (.fntdata)"
        if exigir_fuentes:
            errores.append(msg)
        else:
            avisos.append(msg)
    else:
        for nombre, tam, banderas in fuentes:
            if banderas < 0:
                errores.append(f"{nombre}: cabecera EOT inválida ({tam} bytes)")
                continue
            es_subconjunto = bool(banderas & 0x1)
            estado = "subconjunto" if es_subconjunto else "completa"
            print(f"  {nombre}: {tam / 1024:.0f} KB, bandera EOT 0x{banderas:X} ({estado})")
            if es_subconjunto:
                errores.append(f"{nombre} está incrustada como subconjunto (bandera 0x{banderas:X})")

    if pdf_path:
        p = contar_paginas_pdf(pdf_path)
        print(f"PDF: {pdf_path} ({p} páginas)")
        if p != total:
            errores.append(f"el PDF tiene {p} páginas y la presentación tiene {total} láminas")

    if pdf_sin_path:
        ps = contar_paginas_pdf(pdf_sin_path)
        esperadas = total - ocultas
        print(f"PDF sin respaldo: {pdf_sin_path} ({ps} páginas)")
        if ps != esperadas:
            errores.append(f"el PDF sin respaldo tiene {ps} páginas y debían ser {esperadas}")

    return errores, avisos


def construir_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Guarda un PPTX final con fuentes completas incrustadas (PowerPoint COM) y exporta PDF "
            "con y sin respaldo, verificando banderas EOT y páginas. Admite LibreOffice sólo para PDF."
        )
    )
    parser.add_argument(
        "archivos",
        nargs="+",
        type=Path,
        help=(
            "Modo normal: `generado.pptx final.pptx final.pdf`. "
            "Con `--solo-verificar`: `final.pptx [final.pdf]`."
        ),
    )
    parser.add_argument(
        "--sin-respaldo",
        type=Path,
        default=None,
        help="Ruta opcional para exportar (o verificar) un segundo PDF sin láminas ocultas.",
    )
    parser.add_argument(
        "--idioma",
        type=str,
        default=None,
        help="Código de idioma BCP-47 a restaurar tras guardar (p. ej. es-CL, es-ES, en-US). Prioridad sobre --ficha.",
    )
    parser.add_argument(
        "--ficha",
        type=Path,
        default=None,
        help="Ficha de estilo JSON de la cual leer `idioma` si no se indica `--idioma`.",
    )
    parser.add_argument(
        "--motor",
        choices=("auto", "powerpoint", "libreoffice"),
        default="auto",
        help="Motor de cierre (por omisión: auto = PowerPoint COM en Windows, si no LibreOffice sólo para PDF).",
    )
    parser.add_argument(
        "--solo-verificar",
        action="store_true",
        help="Audita banderas EOT y páginas sobre un PPTX (y PDF opcional) ya existentes, sin ejecutar COM ni LibreOffice.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = construir_parser()
    args = parser.parse_args(argv)

    if args.solo_verificar:
        if len(args.archivos) not in (1, 2):
            parser.error("Con `--solo-verificar` pasa 1 o 2 rutas: `final.pptx [final.pdf]`.")
        final_pptx = args.archivos[0]
        pdf_path = args.archivos[1] if len(args.archivos) == 2 else None
        for r in (final_pptx, pdf_path, args.sin_respaldo):
            if r and not r.is_file():
                print(f"ERROR: no existe el archivo {r}", file=sys.stderr)
                return 2
        errores, avisos = verificar_salidas(final_pptx, pdf_path, args.sin_respaldo, exigir_fuentes=True)
        for a in avisos:
            print("AVISO:", a)
        for e in errores:
            print("ERROR:", e)
        print(f"Total: {len(errores)} errores, {len(avisos)} avisos.")
        return 1 if errores else 0

    if len(args.archivos) != 3:
        parser.error("Modo normal requiere exactamente 3 rutas: `generado.pptx final.pptx final.pdf`.")

    generado, final_pptx, pdf_path = (p.resolve() for p in args.archivos)
    pdf_sin = args.sin_respaldo.resolve() if args.sin_respaldo else None

    if not generado.is_file():
        print(f"ERROR: no existe el archivo de entrada {generado}", file=sys.stderr)
        return 2
    if args.ficha and not args.ficha.is_file():
        print(f"ERROR: no existe la ficha {args.ficha}", file=sys.stderr)
        return 2

    rutas_check = [("origen", generado), ("final.pptx", final_pptx), ("final.pdf", pdf_path)]
    if pdf_sin is not None:
        rutas_check.append(("--sin-respaldo", pdf_sin))
    try:
        validar_rutas_distintas(rutas_check)
    except ValueError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    idioma = resolver_idioma(args.idioma, args.ficha)

    try:
        motor, detalle = detectar_motor(args.motor)
    except RuntimeError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    print(f"Motor: {motor} ({detalle})")
    for f in (final_pptx, pdf_path, pdf_sin):
        if f and f.exists():
            f.unlink()

    carpeta = Path(tempfile.mkdtemp(prefix="finalizar_", dir=str(generado.parent)))
    try:
        tmp_marcado = carpeta / "con_incrustacion.pptx"
        marcar_incrustacion(generado, tmp_marcado)

        if motor == "powerpoint":
            _guardar_con_fuentes_com(tmp_marcado, final_pptx)
            if idioma:
                n_cambios = corregir_idioma(final_pptx, idioma)
                print(f"Idioma devuelto a {idioma} en {n_cambios} partes XML.")
            else:
                print("AVISO: sin `--idioma` ni `--ficha`; se omite la restauración de idioma tras guardar.")
            _exportar_pdfs_com(final_pptx, pdf_path, pdf_sin)
            exigir_fuentes = True
        else:
            print(
                "ADVERTENCIA: el motor LibreOffice exporta sólo el PDF y NO incrusta fuentes "
                "completas en el PPTX. Para incrustar fuentes completas, ejecuta este script en "
                "Windows con PowerPoint (`--motor powerpoint`)."
            )
            shutil.copy2(tmp_marcado, final_pptx)
            if idioma:
                n_cambios = corregir_idioma(final_pptx, idioma)
                print(f"Idioma normalizado a {idioma} en {n_cambios} partes XML.")
            tmp_visible = carpeta / "todas_visibles.pptx"
            _mostrar_ocultas_en_copia(final_pptx, tmp_visible)
            _convertir_pdf_libreoffice(detalle, tmp_visible, pdf_path)
            if pdf_sin:
                _convertir_pdf_libreoffice(detalle, final_pptx, pdf_sin)
            exigir_fuentes = False
    finally:
        shutil.rmtree(carpeta, ignore_errors=True)

    errores, avisos = verificar_salidas(final_pptx, pdf_path, pdf_sin, exigir_fuentes=exigir_fuentes)
    for a in avisos:
        print("AVISO:", a)
    for e in errores:
        print("ERROR:", e)
    print(f"Total: {len(errores)} errores, {len(avisos)} avisos.")
    return 1 if errores else 0


if __name__ == "__main__":
    sys.exit(main())
