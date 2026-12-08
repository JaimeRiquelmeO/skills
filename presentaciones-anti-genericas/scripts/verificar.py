"""Audita un PPTX editable contra la ficha de estilo, en modo de sólo lectura.

Uso: python verificar.py mazo.pptx --ficha ficha.json [--causales]
     python verificar.py mazo.pptx --ficha ficha.json --json [informe.json]

Salida 0 si sólo hay avisos, 1 si hay errores de auditoría, 2 ante error de entrada.
El informe es estático. Los avisos de geometría y redacción se revisan en contexto.
"""

import argparse
import colorsys
from collections import Counter
from dataclasses import dataclass
from itertools import combinations
import json
import math
from pathlib import Path
import re
import sys
import unicodedata
from zipfile import BadZipFile, ZipFile

from lxml import etree
from pptx import Presentation
from pptx.exc import PackageNotFoundError
from pptx.opc.constants import RELATIONSHIP_TYPE as RT


NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
RAIZ = Path(__file__).resolve().parent.parent
EMU_PT = 12700
TOLERANCIA_PT = 0.5
INCIERTO = ""  # None significa que no hay relleno superpuesto.
PALABRA = re.compile(r"\b[^\W_]+(?:[’'–-][^\W_]+)*\b", re.UNICODE)
URL = re.compile(r"https?://\S+|www\.\S+", re.IGNORECASE)
ACOTACION = re.compile(r"\[[^\[\]\r\n]*\]")
HEX = re.compile(r"[0-9a-fA-F]{6}")
SECCIONES = {
    "diseño": "references/reglas.md#1-composición",
    "color y tipografía": "references/reglas.md#3-color-y-tipografía",
    "gráficos y diagramas": "references/reglas.md#4-gráficos-y-diagramas",
    "redacción": "references/redaccion.md#tics-que-suenan-a-ia",
    "notas": "references/redaccion.md#notas-del-orador",
    "técnica": "references/reglas.md#cómo-aplicarlas",
}
REFERENCIAS = {
    "COMPOSICION_REPETIDA": "diseño", "ENCABEZADO_INVADIDO": "diseño",
    "FUERA_DE_LAMINA": "diseño", "SOLAPE": "diseño", "PALABRAS_CUERPO": "diseño",
    "ADORNOS": "diseño", "SOMBRA_DEGRADADO": "diseño",
    "COLOR_FIJO": "color y tipografía", "CONTRASTE": "color y tipografía",
    "CONTRASTE_REVISION": "color y tipografía", "FUENTE_FUERA_TEMA": "color y tipografía",
    "TEXTO_PEQUENO": "color y tipografía", "NEGRITAS": "color y tipografía",
    "FLECHA_SIN_ANCLAR": "gráficos y diagramas", "GRAFICO_INVERT": "gráficos y diagramas",
    "GRAFICO_TITULO_AUTO": "gráficos y diagramas",
    "TITULO_PREGUNTA": "redacción", "TITULO_PALABRAS": "redacción",
    "TITULO_LINEAS": "redacción", "TITULO_PUNTUACION": "redacción",
    "TIPOGRAFIA": "redacción", "COMODIN": "redacción", "FORMULA": "redacción",
    "CONECTOR": "redacción", "CAUSAL": "redacción", "MAYUSCULAS": "redacción",
    "NOTAS_PALABRAS": "notas", "NOTAS_REPITEN": "notas", "DURACION_GUION": "notas",
    "MARGEN_GUION": "notas",
    "SIN_TEMA": "técnica", "TAMANO_LAMINA": "técnica", "TITULO_MARCADOR": "técnica",
    "AUTOAJUSTE": "técnica", "IDIOMA": "técnica", "PERFIL_IDIOMA": "técnica",
}


REFERENCIAS_ESPECIFICAS = {
    "ADORNOS": "references/reglas.md#2-adornos",
    "SOMBRA_DEGRADADO": "references/reglas.md#2-adornos",
    "TITULO_MARCADOR": "references/reglas.md#1-composición",
    "TITULO_PREGUNTA": "references/redaccion.md#títulos-que-afirman",
    "TITULO_PALABRAS": "references/redaccion.md#títulos-que-afirman",
    "TITULO_LINEAS": "references/redaccion.md#títulos-que-afirman",
    "TITULO_PUNTUACION": "references/redaccion.md#títulos-que-afirman",
    "IDIOMA": "references/redaccion.md#convenciones-por-idioma",
    "TIPOGRAFIA": "references/redaccion.md#convenciones-por-idioma",
    "DURACION_GUION": "references/redaccion.md#tiempo",
    "MARGEN_GUION": "references/redaccion.md#tiempo",
}


class Hallazgos:
    def __init__(self):
        self.items = []
        self._vistos = set()

    def agregar(self, codigo, nivel, mensaje, **ubicacion):
        clave = (codigo, nivel, mensaje, tuple(sorted(ubicacion.items())))
        if clave not in self._vistos:
            self._vistos.add(clave)
            seccion = REFERENCIAS[codigo]
            self.items.append(dict(codigo=codigo, nivel=nivel, mensaje=mensaje,
                                   seccion=seccion, referencia=REFERENCIAS_ESPECIFICAS.get(codigo, SECCIONES[seccion]),
                                   **ubicacion))


def normalizar(texto):
    return " ".join(unicodedata.normalize("NFC", texto).split())


def palabras(texto):
    return PALABRA.findall(texto)


def leer_json(ruta):
    with Path(ruta).open(encoding="utf-8-sig") as archivo:
        return json.load(archivo)


def compilar_perfil(perfil):
    listas = ("comodines", "conectores", "causales")
    reglas = {}
    for clave in listas:
        reglas[clave] = [
            re.compile(r"(?<!\w)" + re.escape(t).replace(r"\ ", r"\s+") + r"(?!\w)", re.IGNORECASE)
            for t in perfil.get(clave, []) if t.strip()
        ]
    for clave in ("formulas", "titulo_pregunta", "fin_guion"):
        reglas[clave] = [re.compile(t, re.IGNORECASE) for t in perfil.get(clave, [])]
    reglas["tipografia"] = {
        clave: re.compile(p) for clave, p in perfil.get("tipografia", {}).items()
    }
    return reglas


def leer_ficha(ruta):
    ficha = leer_json(ruta)
    idioma = ficha["idioma"]
    if not isinstance(idioma, str) or not re.fullmatch(r"[a-zA-Z]{2,8}(?:-[a-zA-Z0-9]{1,8})*", idioma):
        raise ValueError("«idioma» debe ser un código como es-ES o en-US.")
    guion = ficha["guion"]
    for clave in ("duracion_min", "palabras_por_minuto", "segundos_por_cambio", "margen_min"):
        valor = guion[clave]
        minimo = 0 if clave in ("segundos_por_cambio", "margen_min") else 1
        if isinstance(valor, bool) or not isinstance(valor, (int, float)) or not math.isfinite(valor) or valor < minimo:
            raise ValueError(f"«guion.{clave}» debe ser un número de al menos {minimo}.")
    if guion["margen_min"] >= guion["duracion_min"]:
        raise ValueError("«guion.margen_min» debe ser menor que «guion.duracion_min».")
    return ficha


def etiqueta(elemento):
    return etree.QName(elemento).localname


@dataclass
class Tema:
    colores: dict
    alias: dict
    fuentes: dict
    rellenos: tuple
    fondos: tuple
    existe: bool

    def resolver(self, elemento, referencia=None):
        tipo = etiqueta(elemento)
        valor = elemento.get("val", "")
        if tipo == "schemeClr":
            hex_ = referencia if valor == "phClr" else self.colores.get(self.alias.get(valor, valor))
        elif tipo == "srgbClr":
            hex_ = valor
        elif tipo == "sysClr":
            hex_ = elemento.get("lastClr", "")
        else:
            return INCIERTO
        if not hex_ or not HEX.fullmatch(hex_):
            return INCIERTO
        rgb = tuple(int(hex_[i:i + 2], 16) / 255 for i in (0, 2, 4))
        for ajuste in elemento:
            nombre = etiqueta(ajuste)
            cantidad = int(ajuste.get("val", "0")) / 100000
            if nombre == "alpha" and cantidad == 0:
                return None
            if nombre == "alpha" and cantidad == 1:
                continue
            if nombre in ("lumMod", "lumOff"):
                tono, luminosidad, saturacion = colorsys.rgb_to_hls(*rgb)
                luminosidad = luminosidad * cantidad if nombre == "lumMod" else luminosidad + cantidad
                rgb = colorsys.hls_to_rgb(tono, max(0, min(luminosidad, 1)), saturacion)
            else:
                return INCIERTO
        return "".join(f"{round(c * 255):02X}" for c in rgb)

    def relleno_referido(self, referencia):
        indice = int(referencia.get("idx", "0"))
        if indice in (0, 1000):
            return None
        opciones = self.fondos if indice > 1000 else self.rellenos
        indice -= 1001 if indice > 1000 else 1
        if not 0 <= indice < len(opciones) or not len(referencia):
            return INCIERTO
        base = self.resolver(referencia[0])
        relleno = opciones[indice]
        if etiqueta(relleno) != "solidFill" or not len(relleno):
            return INCIERTO
        return self.resolver(relleno[0], base)


def tema_de(lamina, cache):
    """Lee tema por patrón y aplica las reasignaciones de color de layout y lámina."""
    layout = lamina.slide_layout
    patron = layout.slide_master
    clave = str(patron.part.partname)
    if clave not in cache:
        mapa = patron._element.find("./p:clrMap", NS)
        alias = dict(mapa.attrib) if mapa is not None else {}
        tema = Tema({}, alias, {}, (), (), False)
        try:
            parte_tema = patron.part.part_related_by(RT.THEME)
        except KeyError:
            cache[clave] = tema
        else:
            xml = etree.fromstring(parte_tema.blob)
            esquema = xml.find("./a:themeElements/a:clrScheme", NS)
            if esquema is not None:
                tema.existe = True
                for color in esquema:
                    if len(color):
                        tema.colores[etiqueta(color)] = tema.resolver(color[0])
            for nombre, token in (("majorFont", "+mj-lt"), ("minorFont", "+mn-lt")):
                fuente = xml.find(f"./a:themeElements/a:fontScheme/a:{nombre}/a:latin", NS)
                if fuente is not None and fuente.get("typeface"):
                    tema.fuentes[token] = fuente.get("typeface")
            for nombre, atributo in (("fillStyleLst", "rellenos"), ("bgFillStyleLst", "fondos")):
                lista = xml.find(f"./a:themeElements/a:fmtScheme/a:{nombre}", NS)
                if lista is not None:
                    setattr(tema, atributo, tuple(lista))
            cache[clave] = tema
    tema = cache[clave]
    alias = dict(tema.alias)
    for nivel in (layout._element, lamina._element):
        sobre = nivel.find("./p:clrMapOvr", NS)
        if sobre is not None:
            mapa = sobre.find("./a:overrideClrMapping", NS)
            if mapa is not None:
                alias.update(mapa.attrib)
            elif sobre.find("./a:masterClrMapping", NS) is not None:
                alias = dict(tema.alias)
    return Tema(tema.colores, alias, tema.fuentes, tema.rellenos, tema.fondos, tema.existe)


def relleno(declaracion, tema):
    """Devuelve (presente, color), distinguiendo transparente de desconocido."""
    if declaracion is None:
        return False, None
    for hijo in declaracion:
        nombre = etiqueta(hijo)
        if nombre == "noFill":
            return True, None
        if nombre == "solidFill":
            return True, tema.resolver(hijo[0]) if len(hijo) else INCIERTO
        if nombre in ("gradFill", "blipFill", "pattFill", "grpFill"):
            return True, INCIERTO
    return False, None


def fondo_lamina(lamina, tema):
    for nivel in (lamina, lamina.slide_layout, lamina.slide_layout.slide_master):
        fondo = nivel._element.find("./p:cSld/p:bg", NS)
        if fondo is None:
            continue
        propiedades = fondo.find("./p:bgPr", NS)
        declarado, color = relleno(propiedades, tema)
        if declarado:
            return color or INCIERTO
        referencia = fondo.find("./p:bgRef", NS)
        if referencia is not None:
            return tema.relleno_referido(referencia) or INCIERTO
    return tema.colores.get(tema.alias.get("bg1", "lt1"), INCIERTO)


def contraste(texto, fondo):
    def luminancia(hex_):
        rgb = [int(hex_[i:i + 2], 16) / 255 for i in (0, 2, 4)]
        lineal = [c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
        return sum(c * peso for c, peso in zip(lineal, (0.2126, 0.7152, 0.0722)))
    oscuro, claro = sorted((luminancia(texto), luminancia(fondo)))
    return (claro + 0.05) / (oscuro + 0.05)


@dataclass(frozen=True)
class Caja:
    x: float
    y: float
    ancho: float
    alto: float

    def cruza(self, otra):
        return (
            min(self.x + self.ancho, otra.x + otra.ancho) - max(self.x, otra.x) > TOLERANCIA_PT
            and min(self.y + self.alto, otra.y + otra.alto) - max(self.y, otra.y) > TOLERANCIA_PT
        )

    def contiene(self, otra):
        return (
            self.x <= otra.x + TOLERANCIA_PT and self.y <= otra.y + TOLERANCIA_PT
            and self.x + self.ancho >= otra.x + otra.ancho - TOLERANCIA_PT
            and self.y + self.alto >= otra.y + otra.alto - TOLERANCIA_PT
        )


def caja_de(forma, transformacion):
    if transformacion is None:
        return None
    medidas = (forma.left, forma.top, forma.width, forma.height)
    if any(valor is None for valor in medidas) or forma.rotation % 360:
        return None  # No interpretar los límites de formas rotadas como su render.
    x, y, ancho, alto = (valor / EMU_PT for valor in medidas)
    dx, dy, sx, sy = transformacion
    return Caja(dx + x * sx, dy + y * sy, ancho * sx, alto * sy)


def transformacion_del_grupo(grupo, caja):
    if caja is None:
        return None
    xml = grupo._element.find("./p:grpSpPr/a:xfrm", NS)
    if xml is None or any(xml.get(a) in ("1", "true") for a in ("flipH", "flipV")):
        return None
    origen = xml.find("./a:chOff", NS)
    tamano = xml.find("./a:chExt", NS)
    if origen is None or tamano is None:
        return None
    ancho, alto = (int(tamano.get(coordenada, "0")) / EMU_PT for coordenada in ("cx", "cy"))
    if not ancho or not alto:
        return None
    sx, sy = caja.ancho / ancho, caja.alto / alto
    x, y = (int(origen.get(coordenada, "0")) / EMU_PT for coordenada in ("x", "y"))
    return caja.x - x * sx, caja.y - y * sy, sx, sy


def formas_y_cajas(formas, transformacion=(0, 0, 1, 1)):
    for forma in formas:
        caja = caja_de(forma, transformacion)
        if etiqueta(forma._element) == "grpSp":
            yield from formas_y_cajas(forma.shapes, transformacion_del_grupo(forma, caja))
        else:
            yield forma, caja


def relleno_forma(forma, tema):
    if etiqueta(forma._element) == "pic":
        return INCIERTO
    declarado, color = relleno(forma._element.find("./p:spPr", NS), tema)
    if declarado:
        return color
    referencia = forma._element.find("./p:style/a:fillRef", NS)
    return tema.relleno_referido(referencia) if referencia is not None else None


def fondo_efectivo(formas, indice, base, tema):
    forma, caja = formas[indice]
    propio = relleno_forma(forma, tema)
    if propio is not None:
        return propio
    if caja is None:
        return INCIERTO
    for otra, rect in reversed(formas[:indice]):
        color = relleno_forma(otra, tema)
        if color is not None and (rect is None or caja.cruza(rect)):
            return color if rect is not None and rect.contiene(caja) else INCIERTO
    return base


def estilo_lista(nodo, nivel):
    if nodo is None:
        return []
    resultado = []
    for nombre in (f"lvl{nivel + 1}pPr", "defPPr"):
        estilo = nodo.find(f"./a:{nombre}/a:defRPr", NS)
        if estilo is not None:
            resultado.append(estilo)
    return resultado


def estilos_heredados(parrafo, marco, forma, lamina, presentacion, es_titulo):
    nivel = parrafo.level
    local = parrafo._p.find("./a:pPr/a:defRPr", NS)
    propiedades = [local] if local is not None else []
    propiedades += estilo_lista(marco._txBody.find("./a:lstStyle", NS), nivel)
    if forma.is_placeholder:
        indice = forma.placeholder_format.idx
        prototipo = next((p for p in lamina.slide_layout.placeholders
                          if p.placeholder_format.idx == indice and p.has_text_frame), None)
        if prototipo is not None:
            cuerpo = prototipo._element.find("./p:txBody", NS)
            propiedades += estilo_lista(cuerpo.find("./a:lstStyle", NS), nivel)
            directo = cuerpo.find("./a:p/a:pPr/a:defRPr", NS)
            if directo is not None:
                propiedades.append(directo)
    patron = lamina.slide_layout.slide_master._element
    tipo = "titleStyle" if es_titulo else "bodyStyle" if forma.is_placeholder else "otherStyle"
    propiedades += estilo_lista(patron.find(f"./p:txStyles/p:{tipo}", NS), nivel)
    propiedades += estilo_lista(presentacion._element.find("./p:defaultTextStyle", NS), nivel)
    return propiedades


def color_del_texto(propiedades, tema):
    for el in propiedades:
        definido, color = relleno(el, tema)
        if definido:
            return color or INCIERTO
    return tema.colores.get(tema.alias.get("tx1", "dk1"), INCIERTO)


def revisar_texto(marco, forma, fondo, minimo, es_titulo, marca, aud, ubicacion):
    """Revisa cada tramo con texto y devuelve la cantidad de énfasis en negrita."""
    negritas = 0
    tema = aud["tema"]
    ficha = aud["ficha"]
    agregar = aud["hallazgos"].agregar
    for parrafo in marco.paragraphs:
        heredados = estilos_heredados(parrafo, marco, forma, aud["lamina"], aud["prs"], es_titulo)
        anterior_en_negrita = False
        for run in parrafo.runs:
            texto = run.text.strip()
            if not texto:
                continue
            directo = run._r.find("./a:rPr", NS)
            propiedades = ([directo] if directo is not None else []) + heredados
            tamano = next((int(e.get("sz")) / 100 for e in propiedades if e.get("sz")), None)
            if tamano is not None and tamano < minimo:
                agregar("TEXTO_PEQUENO", "error",
                        f"Texto a {tamano:g} pt; mínimo {minimo:g} pt («{texto[:40]}»).", **ubicacion)
            # Un nombre fijado en el run o en su párrafo impide que el texto siga el tema.
            explicitos = propiedades[:len(propiedades) - len(heredados)]
            parrafo_local = parrafo._p.find("./a:pPr/a:defRPr", NS)
            if parrafo_local is not None:
                explicitos = explicitos + [parrafo_local]
            for elemento in explicitos:
                familia = elemento.find("./a:latin", NS)
                if familia is not None:
                    fuente = familia.get("typeface", "")
                    if fuente and not fuente.startswith(("+mj-", "+mn-")):
                        agregar("FUENTE_FUERA_TEMA", "error",
                                f"Fuente fija «{fuente}» en el texto.", **ubicacion)
                    break
            if any(e.find("./a:solidFill/a:srgbClr", NS) is not None for e in explicitos):
                agregar("COLOR_FIJO", "aviso", "Color de texto fijado en RGB.", **ubicacion)
            fg = color_del_texto(propiedades, tema)
            if fondo and fg:
                regla = ficha["contraste"]
                fondo_de_marca = aud["layout"] in ("Portada", "Cierre")
                grande = tamano is not None and tamano >= regla["texto_grande_desde_pt"]
                umbral = regla["texto_grande_minimo"] if fondo_de_marca and grande else regla["texto_minimo"]
                razon = contraste(fg, fondo)
                if razon < umbral:
                    agregar("CONTRASTE", "error",
                            f"{razon:.2f}:1 ({fg} sobre {fondo}); mínimo {umbral:g}:1.", **ubicacion)
            else:
                aud["contraste_incierto"] = True
            negrita = next((e.get("b") in ("1", "true") for e in propiedades if e.get("b") is not None), False)
            if negrita and not anterior_en_negrita and not es_titulo and not marca:
                negritas += 1
            anterior_en_negrita = negrita
            if not marca and texto.isupper() and len(palabras(texto)) > 2:
                agregar("MAYUSCULAS", "aviso", "Frase en mayúsculas sostenidas.", **ubicacion)
    return negritas


def sin_literales(texto, patrones):
    texto = normalizar(texto)
    for patron in patrones:
        texto = patron.sub(" ", texto)
    return normalizar(texto)


def revisar_redaccion(texto, perfil, agregar, ubicacion, causales):
    texto = URL.sub(" ", texto)
    listas = [("comodines", "COMODIN"), ("formulas", "FORMULA"), ("conectores", "CONECTOR")]
    if causales:
        listas.append(("causales", "CAUSAL"))
    for lista, codigo in listas:
        for patron in perfil.get(lista, ()):
            coincidencia = patron.search(texto)
            if coincidencia:
                agregar(codigo, "aviso", f"Revisar «{coincidencia.group().strip()[:125]}» en contexto.", **ubicacion)
    for nombre, patron in perfil.get("tipografia", {}).items():
        if patron.search(texto):
            agregar("TIPOGRAFIA", "aviso", f"Revisar {nombre.replace('_', ' ')}.", **ubicacion)


def parte_hablada(nota, perfil):
    hablado = []
    for linea in nota.replace("\v", "\n").splitlines():
        if any(p.search(linea) for p in perfil.get("fin_guion", ())):
            break
        hablado.append(linea)
    return ACOTACION.sub(" ", "\n".join(hablado)).strip()


def nota_de(lamina):
    if not lamina.has_notes_slide:
        return ""
    marco = lamina.notes_slide.notes_text_frame
    return marco.text if marco is not None else ""


def revisar_titulo(titulo, aud, registro, argumentativa):
    agregar = aud["hallazgos"].agregar
    ubi = {"lamina": registro["lamina"]}
    if titulo is None or not titulo.text_frame.text.strip():
        agregar("TITULO_MARCADOR", "error", "Falta un título en el marcador del layout.", **ubi)
        return ""
    texto = titulo.text_frame.text.strip()
    nombre = titulo.name or ""
    protegido = "" if nombre.startswith("literal_") else sin_literales(texto, aud["literales"])
    if not protegido:
        return texto
    perfil = aud["perfil"]
    limites = aud["ficha"]["limites"]
    if argumentativa:
        if any(p.search(protegido) for p in perfil.get("titulo_pregunta", ())):
            agregar("TITULO_PREGUNTA", "aviso", "Título con forma de pregunta; comprobar su función.", **ubi)
        inferior, superior = limites["palabras_titulo"]
        cuenta = len(palabras(protegido))
        if not inferior <= cuenta <= superior:
            agregar("TITULO_PALABRAS", "aviso", f"Título de {cuenta} palabras; rango {inferior}–{superior}.", **ubi)
        lineas = sum(bool(t.strip()) for t in texto.splitlines())
        if lineas > limites["lineas_titulo"]:
            agregar("TITULO_LINEAS", "aviso", f"Título con {lineas} líneas explícitas; revisar el render.", **ubi)
        if re.search(r"(?<!\d):|:(?!\d)", protegido) or protegido.endswith("."):
            agregar("TITULO_PUNTUACION", "aviso", "Revisar la puntuación del título.", **ubi)
    return texto


def revisar_forma(forma, caja, ubicacion, aud, es_titulo):
    xml = forma._element
    agregar = aud["hallazgos"].agregar
    if caja is not None and not aud["limite_lamina"].contiene(caja):
        agregar("FUERA_DE_LAMINA", "error", "Los límites de la forma salen de la lámina.", **ubicacion)
    if (caja is not None and aud["argumentativa"] and not es_titulo and caja.alto > 0
            and forma.has_text_frame and forma.text_frame.text.strip()
            and caja.y < aud["ficha"]["reticula_pt"]["zona_util"][1] - TOLERANCIA_PT):
        agregar("ENCABEZADO_INVADIDO", "aviso", f"Texto por encima de la zona útil ({caja.y:g} pt).", **ubicacion)
    if xml.find(".//a:normAutofit", NS) is not None:
        agregar("AUTOAJUSTE", "error", "El autoajuste puede reducir el tamaño de letra.", **ubicacion)
    if any(xml.find(f".//a:{e}", NS) is not None for e in ("outerShdw", "innerShdw", "gradFill")):
        agregar("SOMBRA_DEGRADADO", "aviso", "Sombra o degradado definidos en el objeto.", **ubicacion)
    geometria = xml.find("./p:spPr/a:prstGeom", NS)
    if geometria is not None and geometria.get("prst") in ("roundRect", "snip1Rect", "round2SameRect"):
        agregar("ADORNOS", "aviso", "Revisar el uso del rectángulo alterado.", **ubicacion)
    propiedades = xml.find("./p:spPr", NS)
    if propiedades is not None and any(
        propiedades.find(ruta, NS) is not None
        for ruta in ("./a:solidFill/a:srgbClr", "./a:ln/a:solidFill/a:srgbClr")
    ):
        agregar("COLOR_FIJO", "aviso", "Relleno o trazo fijado en RGB.", **ubicacion)
    if etiqueta(xml) == "cxnSp":
        extremos = [xml.find(f"./p:spPr/a:ln/a:{t}", NS) for t in ("headEnd", "tailEnd")]
        if any(e is not None and e.get("type") not in (None, "none") for e in extremos):
            anclajes = [xml.find(f"./p:nvCxnSpPr/p:cNvCxnSpPr/a:{t}", NS) for t in ("stCxn", "endCxn")]
            if not all(a is not None and a.get("id") in aud["ids"] for a in anclajes):
                agregar("FLECHA_SIN_ANCLAR", "aviso", "Flecha con anclajes ausentes o inválidos.", **ubicacion)


def revisar_solapes(cajas, agregar, numero):
    for (a, nombre_a), (b, nombre_b) in combinations(cajas, 2):
        if not a.cruza(b):
            continue
        # Se permite un rótulo contenido. Dos cajas prácticamente idénticas sí se marcan.
        if a.contiene(b) != b.contiene(a):
            continue
        agregar("SOLAPE", "aviso", f"Se cruzan las cajas con texto «{nombre_a}» y «{nombre_b}».", lamina=numero)


def revisar_tabla(forma, fondo, minimo, marca, aud, ubicacion):
    textos = []
    for fila in forma.table.rows:
        for celda in fila.cells:
            if celda.is_spanned:
                continue
            definido, color = relleno(celda._tc.find("./a:tcPr", NS), aud["tema"])
            # Sin relleno de celda, el estilo de tabla puede aportar uno que no está en el XML local.
            fondo_celda = (color if color is not None else fondo) if definido else INCIERTO
            revisar_texto(celda.text_frame, forma, fondo_celda, minimo, False, marca, aud, ubicacion)
            textos.append(celda.text)
    return " ".join(textos)


def revisar_lamina(lamina, numero, aud, oculta):
    ficha = aud["ficha"]
    layout = lamina.slide_layout.name
    argumentativa = not oculta and layout not in ("Portada", "Cierre", "Respaldo")
    formas = list(formas_y_cajas(lamina.shapes))
    ids = {e.get("id") for e in lamina._element.iter(f"{{{NS['p']}}}cNvPr") if e.get("id")}
    aud = dict(aud, lamina=lamina, layout=layout, argumentativa=argumentativa, ids=ids, contraste_incierto=False)
    agregar = aud["hallazgos"].agregar
    titulo = lamina.shapes.title
    registro = dict(lamina=numero, layout=layout, oculta=oculta)
    registro["titulo"] = revisar_titulo(titulo, aud, registro, argumentativa)
    negritas = 0
    cuerpo, evidencia, cajas = [], [], []
    base = fondo_lamina(lamina, aud["tema"])
    for i, (forma, caja) in enumerate(formas):
        nombre = forma.name or f"Forma {i + 1}"
        ubicacion = dict(lamina=numero, objeto=nombre)
        es_titulo = titulo is not None and forma._element is titulo._element
        revisar_forma(forma, caja, ubicacion, aud, es_titulo)
        literal = nombre.startswith("literal_")
        credito = nombre in ("fuente", "credito", "crédito") or nombre.startswith(("fuente_", "credito_"))
        rotulo = nombre.startswith("ev_")
        tamanos = ficha["tamanos_pt"]
        minimo = tamanos["minimo_titulo"] if es_titulo else tamanos["minimo_credito"] if credito else tamanos["minimo_texto"]
        fondo = fondo_efectivo(formas, i, base, aud["tema"])
        texto = ""
        if forma.has_table:
            texto = revisar_tabla(forma, fondo, minimo, literal or rotulo, aud, ubicacion)
        elif forma.has_text_frame:
            marco = forma.text_frame
            texto = marco.text
            negritas += revisar_texto(marco, forma, fondo, minimo, es_titulo, literal or rotulo or credito, aud, ubicacion)
        if caja is not None and texto.strip():
            cajas.append((caja, nombre))
        editable = "" if literal else sin_literales(texto, aud["literales"])
        if credito or not editable:
            continue
        revisar_redaccion(editable, aud["perfil"], agregar, ubicacion, aud["causales"])
        if not es_titulo:
            (evidencia if rotulo else cuerpo).append(editable)
    revisar_solapes(cajas, agregar, numero)
    if aud["contraste_incierto"]:
        agregar("CONTRASTE_REVISION", "aviso",
                "Revisar en el render el contraste que depende de imágenes, estilos o capas no resueltas.",
                lamina=numero)
    registro["palabras_cuerpo"] = len(palabras(" ".join(cuerpo)))
    registro["palabras_evidencia"] = len(palabras(" ".join(evidencia)))
    lim = ficha["limites"]
    if argumentativa and registro["palabras_cuerpo"] > lim["palabras_cuerpo"]:
        agregar("PALABRAS_CUERPO", "error",
                f"{registro['palabras_cuerpo']} palabras de cuerpo; máximo {lim['palabras_cuerpo']}.", lamina=numero)
    if argumentativa and negritas > lim["negritas_por_lamina"]:
        agregar("NEGRITAS", "aviso", f"{negritas} tramos en negrita fuera del título y los rótulos.", lamina=numero)
    nota = nota_de(lamina)
    hablado = parte_hablada(nota, aud["perfil"])
    registro["palabras_habladas"] = len(palabras(hablado))
    nota_editable = sin_literales(hablado, aud["literales"])
    registro["palabras_notas"] = len(palabras(nota_editable))
    if argumentativa and not lim["palabras_notas"][0] <= registro["palabras_notas"] <= lim["palabras_notas"][1]:
        agregar("NOTAS_PALABRAS", "aviso",
                f"{registro['palabras_notas']} palabras habladas de notas sin literales; revisar extensión.", lamina=numero)
    revisar_redaccion(sin_literales(nota, aud["literales"]), aud["perfil"], agregar,
                     {"lamina": numero, "objeto": "Notas del orador"}, aud["causales"])
    visibles = {w.casefold() for w in palabras(" ".join(cuerpo + [
        sin_literales(registro["titulo"], aud["literales"]) if titulo is not None
        and not (titulo.name or "").startswith("literal_") else ""
    ])) if len(w) > 3}
    en_notas = {w.casefold() for w in palabras(nota_editable)}
    if len(visibles) >= 8 and len(visibles & en_notas) / len(visibles) > 0.8:
        agregar("NOTAS_REPITEN", "aviso", "Las notas repiten gran parte del vocabulario visible.", lamina=numero)
    firma = Counter((
        int(forma.shape_type), bool(forma.has_text_frame and forma.text_frame.text.strip())
    ) for forma, _ in formas)
    return registro, tuple(sorted(firma.items()))


def comparar_idioma(xml, parte, esperado, agregar):
    for nombre in ("rPr", "endParaRPr", "defRPr"):
        for elemento in xml.iter(f"{{{NS['a']}}}{nombre}"):
            valor = elemento.get("lang", "")
            if valor and valor.casefold() != esperado.casefold():
                agregar("IDIOMA", "error", f"Idioma explícito {valor}; esperado {esperado}.", parte=parte)


def revisar_grafico(xml, parte, ficha, agregar):
    activado = ("1", "true")
    desactivado = ("0", "false")
    for serie in xml.findall(".//c:barChart/c:ser", NS):
        invierte = serie.find("./c:invertIfNegative", NS)
        if invierte is None or invierte.get("val") not in desactivado:
            agregar("GRAFICO_INVERT", "error", "Serie de barras sin invertIfNegative=0.", parte=parte)
    if any(etiqueta(n) == "invertSolidFillFmt" for n in xml.iter() if isinstance(n.tag, str)):
        agregar("GRAFICO_INVERT", "error", "El gráfico contiene invertSolidFillFmt.", parte=parte)
    automatico = xml.find("./c:chart/c:autoTitleDeleted", NS)
    if automatico is None or automatico.get("val") not in activado:
        agregar("GRAFICO_TITULO_AUTO", "error", "El título automático no está desactivado.", parte=parte)
    idioma = xml.find("./c:lang", NS)
    esperado = ficha["idioma"]
    if idioma is None or (idioma.get("val") or "").casefold() != esperado.casefold():
        agregar("IDIOMA", "error", f"Falta c:lang={esperado} en el gráfico.", parte=parte)
    minimo = ficha["tamanos_pt"]["minimo_texto"]
    for regla in ("rPr", "defRPr"):
        for elemento in xml.iter(f"{{{NS['a']}}}{regla}"):
            if elemento.get("sz"):
                tamano = int(elemento.get("sz")) / 100
                if tamano < minimo:
                    agregar("TEXTO_PEQUENO", "error",
                            f"Texto del gráfico a {tamano:g} pt; mínimo {minimo:g} pt.", parte=parte)


def revisar_xml(ruta, ficha, agregar):
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    with ZipFile(ruta) as archivo:
        for parte in archivo.namelist():
            if not parte.startswith("ppt/") or not parte.endswith(".xml"):
                continue
            xml = etree.fromstring(archivo.read(parte), parser=parser)
            comparar_idioma(xml, parte, ficha["idioma"], agregar)
            if xml.tag == f"{{{NS['c']}}}chartSpace":
                revisar_grafico(xml, parte, ficha, agregar)


def revisar_duracion(registros, guion, agregar):
    visibles = [r for r in registros if not r["oculta"]]
    cuenta = sum(r["palabras_habladas"] for r in visibles)
    cambios = max(0, len(visibles) - 1)
    transiciones = cambios * guion["segundos_por_cambio"]
    objetivo = 60 * (guion["duracion_min"] - guion["margen_min"])
    limite = 60 * guion["duracion_min"]
    total = 60 * cuenta / guion["palabras_por_minuto"] + transiciones
    if total > limite:
        agregar("DURACION_GUION", "error", f"Guion de {total:.1f} s frente a {limite:.1f} s de duración.")
    elif total > objetivo:
        agregar("MARGEN_GUION", "aviso", f"Guion de {total:.0f} s: quedan {limite - total:.0f} s de margen, "
                f"menos que los {60 * guion['margen_min']:.0f} s de la ficha.")
    return dict(palabras_habladas=cuenta, laminas_visibles=len(visibles),
                cambios=cambios, palabras_por_minuto=guion["palabras_por_minuto"],
                segundos_transiciones=transiciones, segundos_estimados=round(total, 1),
                segundos_disponibles=limite, margen_objetivo_segundos=60 * guion["margen_min"],
                margen_estimado_segundos=round(limite - total, 1))


def auditar(presentacion, ficha, perfil=None, *, causales=False):
    """Devuelve un informe JSON serializable; no guarda ni modifica el mazo."""
    ruta = Path(presentacion) if isinstance(presentacion, (str, Path)) else presentacion
    prs = Presentation(ruta)
    hallazgos = Hallazgos()
    if perfil is None:
        lengua = ficha["idioma"].split("-", 1)[0].lower()
        local = RAIZ / "assets" / "idiomas" / f"{lengua}.json"
        if local.is_file():
            perfil = compilar_perfil(leer_json(local))
        else:
            perfil = {}
            hallazgos.agregar("PERFIL_IDIOMA", "aviso",
                              f"Sin patrones editoriales para «{lengua}»; se mantiene la revisión técnica.")
    protegidos = sorted({normalizar(t) for t in ficha["literales"] if t.strip()}, key=lambda t: (-len(t), t))
    limites = ficha["tamano_pt"]
    caja = Caja(0, 0, prs.slide_width.pt, prs.slide_height.pt)
    if abs(caja.ancho - limites["ancho"]) > TOLERANCIA_PT or abs(caja.alto - limites["alto"]) > TOLERANCIA_PT:
        hallazgos.agregar("TAMANO_LAMINA", "error",
                          f"El PPTX mide {caja.ancho:g} × {caja.alto:g} pt y difiere de la ficha.")
    contexto = dict(prs=prs, ficha=ficha, perfil=perfil, hallazgos=hallazgos, limite_lamina=caja,
                    literales=[re.compile(r"(?<!\w)" + re.escape(t) + r"(?!\w)") for t in protegidos])
    laminas = []
    cache = {}
    anterior = None
    consecutivas = 0
    for n, lamina in enumerate(prs.slides, 1):
        tema = tema_de(lamina, cache)
        if not tema.existe:
            hallazgos.agregar("SIN_TEMA", "error", "No se encontró el esquema de color del patrón.", lamina=n)
        oculta = lamina._element.get("show") in ("0", "false")
        reg, firma = revisar_lamina(lamina, n, dict(contexto, tema=tema, causales=causales), oculta)
        laminas.append(reg)
        identidad = (oculta, firma)
        consecutivas = consecutivas + 1 if identidad == anterior else 1
        if consecutivas == 3:
            hallazgos.agregar("COMPOSICION_REPETIDA", "aviso",
                              f"Las láminas {n - 2} a {n} tienen la misma firma de formas.", lamina=n)
        anterior = identidad
    guion = revisar_duracion(laminas, ficha["guion"], hallazgos.agregar)
    revisar_xml(ruta, ficha, hallazgos.agregar)
    resultado = Counter(h["nivel"] for h in hallazgos.items)
    nombre = str(ruta) if isinstance(ruta, Path) else getattr(ruta, "name", "<en memoria>")
    return dict(mazo=nombre, idioma=ficha["idioma"], laminas=laminas, guion=guion,
                resumen=dict(errores=resultado["error"], avisos=resultado["aviso"]),
                hallazgos=hallazgos.items)


def imprimir(informe):
    for h in informe["hallazgos"]:
        lugar = f"L{h['lamina']}" if "lamina" in h else h.get("parte", "Mazo")
        if "objeto" in h:
            lugar += f" · {h['objeto']}"
        nivel = "ERROR" if h["nivel"] == "error" else "Aviso"
        print(f"{nivel} {h['codigo']} · {lugar}: {h['mensaje']}")
    voz = informe["guion"]
    print(f"Guion: {voz['palabras_habladas']} palabras, {voz['segundos_estimados']:.0f} s, "
          f"{voz['laminas_visibles']} láminas visibles.")
    resumen = informe["resumen"]
    print(f"Total: {resumen['errores']} errores y {resumen['avisos']} avisos.")


def main(argv=None):
    cli = argparse.ArgumentParser(
        description="Comprueba una presentación editable contra su ficha de estilo, sin COM."
    )
    cli.add_argument("mazo", type=Path, help="archivo PPTX que se va a revisar")
    cli.add_argument("--ficha", type=Path, required=True, help="ficha JSON del proyecto")
    cli.add_argument("--causales", action="store_true", help="marcar expresiones causales para revisión manual")
    cli.add_argument("--json", nargs="?", type=Path, const=Path("-"), metavar="RUTA",
                     help="escribir el informe JSON en RUTA; sin ruta, imprimirlo en la consola")
    args = cli.parse_args(argv)
    try:
        ficha = leer_ficha(args.ficha)
        if args.json is not None and args.json != Path("-"):
            if args.json.resolve() in (args.mazo.resolve(), args.ficha.resolve()):
                raise ValueError("La salida JSON debe ser un archivo distinto del PPTX y de la ficha.")
        informe = auditar(args.mazo, ficha, causales=args.causales)
        if args.json == Path("-"):
            print(json.dumps(informe, ensure_ascii=True, indent=2))
        else:
            if args.json is not None:
                args.json.write_text(json.dumps(informe, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            imprimir(informe)
        return int(informe["resumen"]["errores"] > 0)
    except (OSError, ValueError, TypeError, KeyError, re.error, BadZipFile,
            etree.XMLSyntaxError, PackageNotFoundError) as exc:
        cli.exit(2, f"Error de entrada: {exc}\n")


if __name__ == "__main__":
    sys.exit(main())
