"""Exporta láminas de uno o más PPTX a PNG y arma hojas de contactos numeradas.

Motor automático (`--motor auto`):
  1. PowerPoint por COM en Windows, si `pywin32` y PowerPoint están disponibles.
     Abre cada mazo en sólo lectura y sin ventana; no guarda nada y exporta también
     las láminas ocultas (útil para revisar respaldos).
  2. LibreOffice en modo headless (`soffice --headless --convert-to pdf` con perfil
     temporal aislado) + rasterización con PyMuPDF (`fitz`) o `pdftoppm`.

Uso:
  python renderizar.py carpeta_salida mazo1.pptx [mazo2.pptx ...]
  python renderizar.py renders/ demo.pptx --motor auto --ancho 1920
  python renderizar.py renders/ dirA.pptx dirB.pptx --cols 3

Salidas en `carpeta_salida`:
  - `<mazo>_l1.png`, `<mazo>_l2.png`, ...
  - `<mazo>_hoja.png` (hoja de contactos numerada)
  - `comparacion.png` (si se pasan dos o más mazos, una fila por mazo)

Nota de concurrencia: en Windows con COM sólo debe correr un proceso a la vez.
"""
from __future__ import annotations

import argparse
import importlib.util
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


def hay_powerpoint_com() -> tuple[bool, str]:
    """Comprueba si Windows + pywin32 + PowerPoint COM están disponibles sin abrir PowerPoint."""
    if sys.platform != "win32":
        return False, "PowerPoint COM sólo está disponible en Windows."
    if importlib.util.find_spec("win32com.client") is None or importlib.util.find_spec("pythoncom") is None:
        return False, "Falta `pywin32` (`win32com`/`pythoncom`)."
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application"):
            return True, "PowerPoint COM disponible."
    except OSError:
        return False, "Microsoft PowerPoint no está registrado como servidor COM en este equipo."


def buscar_soffice() -> str | None:
    """Localiza el binario `soffice` / `libreoffice` en PATH o rutas habituales."""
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


def detectar_rasterizador_pdf() -> tuple[str | None, str]:
    """Devuelve ('pymupdf', ...) o ('pdftoppm', ruta) para convertir PDF a PNG."""
    if importlib.util.find_spec("pymupdf") is not None or importlib.util.find_spec("fitz") is not None:
        return "pymupdf", "PyMuPDF"
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        return "pdftoppm", pdftoppm
    return None, "Falta PyMuPDF (`pymupdf`) o `pdftoppm` (Poppler) para rasterizar el PDF."


def detectar_motor(solicitado: str) -> tuple[str, str]:
    """Resuelve el motor efectivo ('powerpoint' o 'libreoffice') o lanza RuntimeError con diagnóstico."""
    ok_com, msg_com = hay_powerpoint_com()
    soffice = buscar_soffice()
    rast, msg_rast = detectar_rasterizador_pdf()

    if solicitado == "powerpoint":
        if not ok_com:
            raise RuntimeError(f"Motor 'powerpoint' no disponible: {msg_com}")
        return "powerpoint", msg_com

    if solicitado == "libreoffice":
        if not soffice:
            raise RuntimeError(
                "Motor 'libreoffice' no disponible: no se encontró `soffice` ni `libreoffice` en el sistema."
            )
        if not rast:
            raise RuntimeError(f"Motor 'libreoffice' incompleto: {msg_rast}")
        return "libreoffice", f"{soffice} + {msg_rast}"

    # Modo auto
    if ok_com:
        return "powerpoint", msg_com
    if soffice and rast:
        return "libreoffice", f"{soffice} + {msg_rast}"

    detalles = [f"PowerPoint COM: {msg_com}"]
    if not soffice:
        detalles.append("LibreOffice: no se encontró `soffice` ni `libreoffice`.")
    elif not rast:
        detalles.append(f"LibreOffice encontrado ({soffice}), pero falta rasterizador: {msg_rast}")
    raise RuntimeError(
        "No hay ningún motor de renderizado disponible.\n  - " + "\n  - ".join(detalles)
    )


def resolver_dimensiones(pptx_path: Path, ancho: int) -> tuple[int, int]:
    """Calcula (ancho, alto) en píxeles respetando la relación de aspecto del PPTX."""
    try:
        from pptx import Presentation

        prs = Presentation(str(pptx_path))
        if prs.slide_width and prs.slide_height:
            alto = max(1, round(ancho * (prs.slide_height / prs.slide_width)))
            return ancho, alto
    except Exception:
        pass
    return ancho, max(1, round(ancho * 9 / 16))


def contar_laminas_pptx(pptx_path: Path) -> tuple[int, int]:
    """Devuelve (total_laminas, ocultas) inspeccionando el PPTX sin COM."""
    from pptx import Presentation

    prs = Presentation(str(pptx_path))
    total = len(prs.slides)
    ocultas = sum(1 for sl in prs.slides if sl._element.get("show") == "0")
    return total, ocultas


def _cargar_fuente(tamano: int = 20) -> ImageFont.ImageFont | ImageFont.FreeTypeFont:
    candidatas = [
        "arial.ttf",
        "DejaVuSans.ttf",
        "LiberationSans-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/System/Library/Fonts/Helvetica.ttc",
    ]
    for nombre in candidatas:
        try:
            return ImageFont.truetype(nombre, tamano)
        except OSError:
            continue
    return ImageFont.load_default()


def armar_hoja_contactos(
    archivos: list[Path | None],
    ruta_salida: Path,
    cols: int = 3,
    ancho_celda: int = 640,
    rotulos: list[str] | None = None,
) -> Path:
    """Construye una hoja de contactos numerada con Pillow preservando la relación de aspecto."""
    validos = [a for a in archivos if a is not None]
    if not validos:
        raise ValueError("No hay imágenes para armar la hoja de contactos.")
    with Image.open(validos[0]) as primera:
        alto_celda = max(1, round(ancho_celda * (primera.height / primera.width)))

    cols = max(1, min(cols, len(archivos)))
    filas = (len(archivos) + cols - 1) // cols
    margen = 12
    barra = 34
    etiquetas = rotulos if rotulos is not None else [f"Lámina {i}" for i in range(1, len(archivos) + 1)]

    w_total = cols * ancho_celda + (cols + 1) * margen
    h_total = filas * (alto_celda + barra) + (filas + 1) * margen
    lienzo = Image.new("RGB", (w_total, h_total), "#6E737A")
    draw = ImageDraw.Draw(lienzo)
    fnt = _cargar_fuente(20)

    for i, archivo in enumerate(archivos):
        if archivo is None:
            continue
        x = margen + (i % cols) * (ancho_celda + margen)
        y = margen + (i // cols) * (alto_celda + barra + margen)
        texto = etiquetas[i] if i < len(etiquetas) else f"Lámina {i + 1}"
        draw.text((x + 4, y + 5), texto, fill="#FFFFFF", font=fnt)
        with Image.open(archivo) as im:
            mini = im.convert("RGB").resize((ancho_celda, alto_celda), Image.Resampling.LANCZOS)
            lienzo.paste(mini, (x, y + barra))

    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    lienzo.save(ruta_salida)
    return ruta_salida


def renderizar_pdf_a_png(
    pdf_path: Path,
    salida_dir: Path,
    prefijo: str,
    ancho: int,
    dpi: int = 150,
) -> list[Path]:
    """Rasteriza cada página de un PDF a `<prefijo>_lN.png` usando PyMuPDF o `pdftoppm`."""
    rast, detalle = detectar_rasterizador_pdf()
    if not rast:
        raise RuntimeError(detalle)

    salida_dir.mkdir(parents=True, exist_ok=True)
    archivos: list[Path] = []

    if rast == "pymupdf":
        try:
            import pymupdf as fitz  # importación perezosa (API moderna)
        except ImportError:
            import fitz  # respaldo para versiones antiguas de PyMuPDF

        with fitz.open(str(pdf_path)) as doc:
            for idx, page in enumerate(doc, start=1):
                rect = page.rect
                escala = ancho / rect.width if rect.width else dpi / 72.0
                pix = page.get_pixmap(matrix=fitz.Matrix(escala, escala), alpha=False)
                destino = salida_dir / f"{prefijo}_l{idx}.png"
                pix.save(str(destino))
                archivos.append(destino)
        return archivos

    # Respaldo con pdftoppm (Poppler)
    with tempfile.TemporaryDirectory(prefix="pdftoppm_") as tmp:
        base = Path(tmp) / "pag"
        cmd = [detalle, "-png", "-r", str(dpi), str(pdf_path), str(base)]
        proc = subprocess.run(cmd, capture_output=True, text=True)
        if proc.returncode != 0:
            raise RuntimeError(f"Error al ejecutar pdftoppm: {proc.stderr.strip() or proc.stdout.strip()}")

        generados = sorted(
            Path(tmp).glob("pag-*.png"),
            key=lambda p: int(re.search(r"(\d+)$", p.stem).group(1)),
        )
        for idx, origen in enumerate(generados, start=1):
            destino = salida_dir / f"{prefijo}_l{idx}.png"
            with Image.open(origen) as im:
                if im.width != ancho:
                    alto = max(1, round(ancho * (im.height / im.width)))
                    im = im.convert("RGB").resize((ancho, alto), Image.Resampling.LANCZOS)
                im.save(destino)
            archivos.append(destino)
    return archivos


def _renderizar_powerpoint(mazos: list[Path], salida_dir: Path, ancho: int) -> dict[str, list[Path]]:
    """Exporta las láminas con PowerPoint COM (importación perezosa; sólo Windows)."""
    import pythoncom
    import win32com.client as win32

    pythoncom.CoInitialize()
    try:
        win32.GetActiveObject("PowerPoint.Application")
        ya_abierto = True
    except pythoncom.com_error:
        ya_abierto = False

    pp = win32.Dispatch("PowerPoint.Application")
    por_mazo: dict[str, list[Path]] = {}
    try:
        for mazo in mazos:
            nombre = mazo.stem
            w_px, h_px = resolver_dimensiones(mazo, ancho)
            pres = pp.Presentations.Open(str(mazo.resolve()), -1, 0, 0)  # sólo lectura, sin ventana
            try:
                archivos: list[Path] = []
                for sl in pres.Slides:
                    destino = salida_dir / f"{nombre}_l{sl.SlideIndex}.png"
                    sl.Export(str(destino), "PNG", w_px, h_px)
                    archivos.append(destino)
                por_mazo[nombre] = archivos
            finally:
                pres.Close()
    finally:
        if not ya_abierto and pp.Presentations.Count == 0:
            pp.Quit()
        pythoncom.CoUninitialize()
    return por_mazo


def advertir_paginas_libreoffice(nombre_mazo: str, exportadas: int, total: int, ocultas: int) -> str | None:
    """Devuelve un aviso explícito si LibreOffice exportó menos páginas que láminas del PPTX."""
    if exportadas >= total:
        return None
    if ocultas:
        detalle_oc = "1 oculta omitida" if ocultas == 1 else f"{ocultas} ocultas omitidas"
        return (
            f"AVISO ({nombre_mazo}): LibreOffice exportó {exportadas} de {total} láminas "
            f"({detalle_oc}); revisa esos respaldos en el PDF completo de finalizar.py."
        )
    return f"AVISO ({nombre_mazo}): LibreOffice exportó {exportadas} páginas para {total} láminas."


def _renderizar_libreoffice(
    mazos: list[Path], salida_dir: Path, ancho: int, dpi: int
) -> dict[str, list[Path]]:
    """Exporta PPTX → PDF con LibreOffice headless (perfil aislado) y rasteriza a PNG."""
    soffice = buscar_soffice()
    if not soffice:
        raise RuntimeError("No se encontró `soffice` ni `libreoffice`.")

    por_mazo: dict[str, list[Path]] = {}
    for mazo in mazos:
        nombre = mazo.stem
        total, ocultas = contar_laminas_pptx(mazo)
        with tempfile.TemporaryDirectory(prefix="lo_render_") as tmp:
            tmp_path = Path(tmp)
            perfil = tmp_path / "perfil"
            perfil.mkdir()
            pdf_dir = tmp_path / "pdf"
            pdf_dir.mkdir()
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
                str(pdf_dir),
                str(mazo.resolve()),
            ]
            proc = subprocess.run(cmd, capture_output=True, text=True)
            if proc.returncode != 0:
                raise RuntimeError(
                    f"LibreOffice falló al convertir {mazo.name}: {proc.stderr.strip() or proc.stdout.strip()}"
                )
            pdf_generado = pdf_dir / f"{nombre}.pdf"
            if not pdf_generado.exists():
                pdfs = list(pdf_dir.glob("*.pdf"))
                if not pdfs:
                    raise RuntimeError(f"LibreOffice no produjo ningún PDF para {mazo.name}.")
                pdf_generado = pdfs[0]

            archivos = renderizar_pdf_a_png(pdf_generado, salida_dir, nombre, ancho=ancho, dpi=dpi)
            aviso = advertir_paginas_libreoffice(mazo.name, len(archivos), total, ocultas)
            if aviso:
                print(aviso)
            por_mazo[nombre] = archivos
    return por_mazo


def construir_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Exporta láminas de uno o más archivos PPTX a PNG y genera hojas de contactos numeradas."
    )
    parser.add_argument(
        "salida",
        nargs="?",
        type=Path,
        help="Carpeta donde se guardarán los PNG y hojas de contactos.",
    )
    parser.add_argument(
        "mazos",
        nargs="*",
        type=Path,
        help="Uno o más archivos .pptx a renderizar.",
    )
    parser.add_argument(
        "--motor",
        choices=("auto", "powerpoint", "libreoffice"),
        default="auto",
        help="Motor de exportación (por omisión: auto = PowerPoint COM en Windows, si no LibreOffice).",
    )
    parser.add_argument(
        "--ancho",
        type=int,
        default=1920,
        help="Ancho en píxeles de cada PNG exportado (alto proporcional al mazo; por omisión: 1920).",
    )
    parser.add_argument(
        "--cols",
        type=int,
        default=3,
        help="Columnas de la hoja de contactos individual (por omisión: 3).",
    )
    parser.add_argument(
        "--dpi",
        type=int,
        default=150,
        help="Resolución en DPI al rasterizar PDF con pdftoppm en el motor LibreOffice (por omisión: 150).",
    )
    parser.add_argument(
        "--sin-comparacion",
        action="store_true",
        help="No generar comparacion.png cuando se pasan dos o más mazos.",
    )
    parser.add_argument(
        "--diagnosticar",
        action="store_true",
        help="Informa los motores detectados y sale sin renderizar ni abrir PowerPoint.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = construir_parser()
    args = parser.parse_args(argv)

    if args.ancho < 64:
        print("ERROR: --ancho debe ser al menos 64 píxeles.", file=sys.stderr)
        return 2

    if args.diagnosticar:
        ok_com, msg_com = hay_powerpoint_com()
        soffice = buscar_soffice()
        rast, msg_rast = detectar_rasterizador_pdf()
        print(f"PowerPoint COM: {'sí' if ok_com else 'no'} ({msg_com})")
        print(f"LibreOffice: {'sí (' + soffice + ')' if soffice else 'no encontrado'}")
        print(f"Rasterizador PDF: {'sí (' + msg_rast + ')' if rast else 'no (' + msg_rast + ')'}")
        try:
            motor, detalle = detectar_motor(args.motor)
            print(f"Motor seleccionado (--motor {args.motor}): {motor} ({detalle})")
            return 0
        except RuntimeError as exc:
            print(f"ERROR: {exc}", file=sys.stderr)
            return 2

    if not args.salida or not args.mazos:
        parser.error("Debes indicar `salida` y al menos un archivo `.pptx` (o usar `--diagnosticar`).")

    faltantes = [m for m in args.mazos if not m.is_file()]
    if faltantes:
        for m in faltantes:
            print(f"ERROR: no existe el archivo {m}", file=sys.stderr)
        return 2

    if len({m.stem.casefold() for m in args.mazos}) != len(args.mazos):
        parser.error("Los mazos deben tener nombres base distintos (se usan como prefijo de salida).")

    try:
        motor, detalle = detectar_motor(args.motor)
    except RuntimeError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    salida_dir: Path = args.salida.resolve()
    salida_dir.mkdir(parents=True, exist_ok=True)
    print(f"Motor: {motor} ({detalle})")

    try:
        if motor == "powerpoint":
            por_mazo = _renderizar_powerpoint(args.mazos, salida_dir, ancho=args.ancho)
        else:
            por_mazo = _renderizar_libreoffice(args.mazos, salida_dir, ancho=args.ancho, dpi=args.dpi)
    except RuntimeError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    for nombre, archivos in por_mazo.items():
        hoja_path = salida_dir / f"{nombre}_hoja.png"
        armar_hoja_contactos(archivos, hoja_path, cols=args.cols)
        print(f"  {nombre}: {len(archivos)} láminas → {hoja_path.name}")

    if len(por_mazo) > 1 and not args.sin_comparacion:
        cols_comp = max(len(v) for v in por_mazo.values())
        archivos_comp: list[Path | None] = []
        rotulos_comp: list[str] = []
        for nombre, lista in por_mazo.items():
            for idx in range(cols_comp):
                if idx < len(lista):
                    archivos_comp.append(lista[idx])
                    rotulos_comp.append(f"{nombre}, lámina {idx + 1}")
                else:
                    archivos_comp.append(None)
                    rotulos_comp.append("")
        comp_path = salida_dir / "comparacion.png"
        armar_hoja_contactos(archivos_comp, comp_path, cols=cols_comp, rotulos=rotulos_comp)
        print(f"  comparación: {comp_path.name}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
