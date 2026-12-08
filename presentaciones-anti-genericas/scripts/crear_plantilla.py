"""Genera una plantilla PPTX limpia sin PowerPoint ni COM.

Uso: python crear_plantilla.py ficha.json salida.pptx
Las rutas de marca de la ficha se resuelven respecto del propio JSON.
"""
from __future__ import annotations

import argparse
from copy import deepcopy
from pathlib import Path
import re
from struct import unpack_from
from uuid import uuid4

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.parts.image import ImagePart
from pptx.shapes.autoshape import Shape
from pptx.util import Pt

from pptx_kit import (
    _NOMBRE_TOTAL, _estilo_fuente, _sin_vineta, color_tema, configurar_marco, fijar_idioma, leer_ficha,
)


_COLORES_TEMA = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4",
                 "accent5", "accent6", "hlink", "folHlink")
_DISEÑOS = (("Portada", 0), ("Interior", 1), ("Respaldo", 5), ("Cierre", 2))


def _tema(patron, ficha):
    parte = patron.part.part_related_by(RT.THEME)
    xml = etree.fromstring(parte.blob)
    esquema = xml.find(".//" + qn("a:clrScheme"))
    for nombre in _COLORES_TEMA:
        hexa = ficha["tema"][nombre].removeprefix("#")
        if not re.fullmatch(r"[0-9a-fA-F]{6}", hexa):
            raise ValueError(f"El color de tema «{nombre}» debe tener seis dígitos hexadecimales.")
        color = esquema.find(qn(f"a:{nombre}"))
        for viejo in list(color):
            color.remove(viejo)
        etree.SubElement(color, qn("a:srgbClr"), val=hexa.upper())
    fuentes = xml.find(".//" + qn("a:fontScheme"))
    for nodo, clave in (("majorFont", "titulos"), ("minorFont", "cuerpo")):
        fuentes.find(qn(f"a:{nodo}") + "/" + qn("a:latin")).set("typeface", ficha["fuentes"][clave])
    nombre = ficha.get("nombre", "Tema de proyecto")
    for nodo in (xml, esquema, fuentes):
        nodo.set("name", nombre)
    parte._blob = etree.tostring(xml, encoding="UTF-8", xml_declaration=True, standalone=True)


def _rectangulo(datos, etiqueta, ancho, alto):
    if len(datos) != 4:
        raise ValueError(f"«{etiqueta}» requiere [x, y, ancho, alto].")
    x, y, w, h = (float(v) for v in datos)
    if not (0 <= x < ancho and 0 <= y < alto and 0 < w <= ancho - x and 0 < h <= alto - y):
        raise ValueError(f"«{etiqueta}» debe quedar dentro de la lámina.")
    return x, y, w, h


def _configurar_marcador(marcador, rectangulo, ficha, rol, *, es_titulo, tam=None, ancla="arriba"):
    for atributo, valor in zip(("left", "top", "width", "height"), rectangulo):
        setattr(marcador, atributo, Pt(valor))
    marco = marcador.text_frame
    configurar_marco(marco, ancla)
    marco.clear()
    parrafo = marco.paragraphs[0]
    # También se aplica cuando el usuario añade la lámina a mano en PowerPoint.
    parrafo.alignment = PP_ALIGN.LEFT
    _sin_vineta(parrafo)
    parrafo.space_before = parrafo.space_after = Pt(0)
    parrafo.line_spacing = 1.15
    tam = tam or ficha["tamanos_pt"]["titulo" if es_titulo else "cuerpo"]
    _estilo_fuente(parrafo.font, tam, rol, ficha, titular=es_titulo)
    estilos = marco._txBody.find(qn("a:lstStyle"))
    for hijo in list(estilos):
        estilos.remove(hijo)
    estilo = deepcopy(parrafo._p.pPr)
    estilo.tag = qn("a:lvl1pPr")
    estilos.append(estilo)
    parrafo.add_run().text = "Título" if es_titulo else "Texto secundario"


def _limpiar_marcadores(lamina, conservar):
    for figura in list(lamina.shapes):
        if not figura.is_placeholder or figura.placeholder_format.idx not in conservar:
            figura._element.getparent().remove(figura._element)


def _siguiente_id(lamina):
    return max(int(el.get("id")) for el in lamina._element.spTree.iter(qn("p:cNvPr"))) + 1


def _imagen(lamina, ruta, cache):
    """Relaciona la imagen y devuelve el aspecto intrínseco, manteniendo los EMF nativos."""
    if ruta.suffix.lower() == ".emf":
        if ruta not in cache:
            contenido = ruta.read_bytes()
            if len(contenido) < 88 or contenido[40:44] != b" EMF":
                raise ValueError(f"El archivo no tiene un encabezado EMF válido: {ruta}")
            izquierda, arriba, derecha, abajo = unpack_from("<4i", contenido, 24)
            ancho, alto = derecha - izquierda, abajo - arriba
            if ancho <= 0 or alto <= 0:
                raise ValueError(f"Dimensiones EMF inválidas: {ruta}")
            paquete = lamina.part.package
            parte = ImagePart(paquete.next_image_partname("emf"), "image/x-emf", paquete, contenido, ruta.name)
            cache[ruta] = parte, ancho / alto
        parte, aspecto = cache[ruta]
        return lamina.part.relate_to(parte, RT.IMAGE), aspecto
    with Image.open(ruta) as imagen:
        aspecto = imagen.width / imagen.height
    _, relacion = lamina.part.get_or_add_image_part(str(ruta))
    return relacion, aspecto


def _poner_logo(lamina, ruta, rectangulo, cache):
    relacion, aspecto = _imagen(lamina, ruta, cache)
    x, y, w, h = rectangulo
    ancho = min(w, h * aspecto)
    alto = ancho / aspecto
    caja = (x + (w - ancho) / 2, y + (h - alto) / 2, ancho, alto)
    lamina._element.spTree.add_pic(_siguiente_id(lamina), "logo_marca", "Logotipo indicado en la ficha",
                                  relacion, *[Pt(v) for v in caja])


def _poner_fondo(lamina, ruta, ancho, alto, cache):
    relacion, aspecto = _imagen(lamina, ruta, cache)
    datos = lamina._element.find(qn("p:cSld"))
    fondo = datos.find(qn("p:bg"))
    if fondo is not None:
        datos.remove(fondo)
    fondo = etree.Element(qn("p:bg"))
    datos.insert(0, fondo)
    propiedades = etree.SubElement(fondo, qn("p:bgPr"))
    relleno = etree.SubElement(propiedades, qn("a:blipFill"))
    etree.SubElement(relleno, qn("a:blip"), {qn("r:embed"): relacion})
    # Recorte centrado que cubre la lámina y mantiene la relación de aspecto.
    destino = ancho / alto
    recorte = {}
    if aspecto > destino:
        recorte["l"] = recorte["r"] = str(round(50000 * (1 - destino / aspecto)))
    elif aspecto < destino:
        recorte["t"] = recorte["b"] = str(round(50000 * (1 - aspecto / destino)))
    if recorte:
        etree.SubElement(relleno, qn("a:srcRect"), recorte)
    ampliar = etree.SubElement(relleno, qn("a:stretch"))
    etree.SubElement(ampliar, qn("a:fillRect"))
    etree.SubElement(propiedades, qn("a:effectLst"))


def _numero(patron, caja, ficha):
    total = ficha["numeracion"]["mostrar_total"]
    nombre = _NOMBRE_TOTAL if total else "numero_lamina"
    elemento = patron._element.spTree.add_textbox(_siguiente_id(patron), nombre, *[Pt(v) for v in caja])
    figura = Shape(elemento, patron.shapes)
    marco = figura.text_frame
    configurar_marco(marco, "medio")
    parrafo = marco.paragraphs[0]
    parrafo.alignment = PP_ALIGN.RIGHT
    parrafo.space_before = parrafo.space_after = Pt(0)
    corrida = parrafo.add_run()
    tam = ficha["tamanos_pt"]["credito"]
    _estilo_fuente(corrida.font, tam, "texto_secundario", ficha)
    # Equivale a InsertSlideNumber del patrón original. PowerPoint resuelve el campo.
    campo = etree.Element(qn("a:fld"), id="{" + str(uuid4()).upper() + "}", type="slidenum")
    campo.append(deepcopy(corrida._r.get_or_add_rPr()))
    etree.SubElement(campo, qn("a:t")).text = "‹Nº›"
    parrafo._p.replace(corrida._r, campo)
    if total:
        sufijo = parrafo.add_run()
        sufijo.text = "/0"
        _estilo_fuente(sufijo.font, tam, "texto_secundario", ficha)


def _estilo_por_omision(presentacion, idioma):
    raiz = presentacion._element
    estilo = raiz.find(qn("p:defaultTextStyle"))
    if estilo is None:
        estilo = etree.Element(qn("p:defaultTextStyle"))
        raiz.insert_element_before(estilo, "p:extLst")
    parrafo = estilo.find(qn("a:defPPr"))
    if parrafo is None:
        parrafo = etree.Element(qn("a:defPPr"))
        estilo.insert(0, parrafo)
    propiedades = parrafo.find(qn("a:defRPr"))
    if propiedades is None:
        propiedades = etree.SubElement(parrafo, qn("a:defRPr"))
    propiedades.set("lang", idioma)


def crear_plantilla(ficha, salida):
    """Construye y guarda los cuatro diseños. salida acepta una ruta o un flujo binario."""
    base = Path.cwd() if not isinstance(ficha, (str, Path)) else Path(ficha).resolve().parent
    ficha = leer_ficha(ficha)
    tamano, reticula = ficha["tamano_pt"], ficha["reticula_pt"]
    ancho, alto = float(tamano["ancho"]), float(tamano["alto"])
    titulo = _rectangulo(reticula["titulo"], "reticula_pt.titulo", ancho, alto)
    zona = _rectangulo(reticula["zona_util"], "reticula_pt.zona_util", ancho, alto)
    numero = _rectangulo(reticula["numero"], "reticula_pt.numero", ancho, alto)
    marca = ficha.get("marca", {})
    logo = base / marca["logo"] if marca.get("logo") else None
    fondo = base / marca["fondo_portada"] if marca.get("fondo_portada") else None
    if logo is not None and not marca.get("logo_rect_pt"):
        raise ValueError("Indique marca.logo_rect_pt para colocar el logo.")
    caja_logo = _rectangulo(marca["logo_rect_pt"], "marca.logo_rect_pt", ancho, alto) if logo else None
    rol_portada = marca.get("rol_texto_portada", "texto")
    color_tema(ficha, rol_portada)

    presentacion = Presentation()
    presentacion.slide_width, presentacion.slide_height = Pt(ancho), Pt(alto)
    presentacion.core_properties.title = ficha.get("nombre", "")
    presentacion.core_properties.author = ""
    presentacion.core_properties.last_modified_by = ""
    presentacion.core_properties.language = ficha["idioma"]
    presentacion._element.set("embedTrueTypeFonts", "1")
    presentacion._element.set("saveSubsetFonts", "0")
    _estilo_por_omision(presentacion, ficha["idioma"])
    patron = presentacion.slide_master
    _tema(patron, ficha)
    _limpiar_marcadores(patron, (0, 1))
    _configurar_marcador(patron.placeholders[0], titulo, ficha, "texto", es_titulo=True)
    _configurar_marcador(patron.placeholders[1], zona, ficha, "texto", es_titulo=False)
    patron.background.fill.solid()
    patron.background.fill.fore_color.theme_color = color_tema(ficha, "fondo")
    cache = {}
    if logo is not None:
        _poner_logo(patron, logo, caja_logo, cache)
    _numero(patron, numero, ficha)

    originales = list(presentacion.slide_layouts)
    usados = {indice for _, indice in _DISEÑOS}
    for i, diseno in enumerate(originales):
        if i not in usados:
            presentacion.slide_layouts.remove(diseno)
    disposiciones = patron._element.find(qn("p:sldLayoutIdLst"))
    por_id = {el.get(qn("r:id")): el for el in disposiciones}
    maestro = patron.part

    zx, zy, zw, zh = zona
    # Portada y cierre: título más grande, con alto para las líneas permitidas.
    tam_portada = ficha["tamanos_pt"].get("titulo_portada", 40)
    lineas = ficha.get("limites", {}).get("lineas_titulo", 2)
    alto_titulo = min(max(titulo[3], tam_portada * 1.15 * lineas + 8), zh * .55)
    caja_portada = (zx, zy + zh * .12, zw, alto_titulo)
    caja_secundaria = (zx, caja_portada[1] + alto_titulo + zh * .07, zw, zh * .3)
    for nombre, indice in _DISEÑOS:
        diseno = originales[indice]
        diseno.name = nombre
        relacion = next(rId for rId, rel in maestro.rels.items()
                        if rel.reltype == RT.SLIDE_LAYOUT and rel.target_part is diseno.part)
        disposiciones.append(por_id[relacion])
        especial = nombre in ("Portada", "Cierre")
        _limpiar_marcadores(diseno, (0, 1) if especial else (0,))
        marcador = diseno.placeholders[0]
        marcador._element.find(".//" + qn("p:ph")).set("type", "title")
        _configurar_marcador(marcador, caja_portada if especial else titulo, ficha,
                             rol_portada if especial else "texto", es_titulo=True,
                             tam=tam_portada if especial else None, ancla="abajo" if especial else "arriba")
        if especial:
            _configurar_marcador(diseno.placeholders[1], caja_secundaria, ficha, rol_portada, es_titulo=False)
            mostrar = ficha["numeracion"]["en_portada" if nombre == "Portada" else "en_cierre"]
            if not mostrar:
                diseno._element.set("showMasterSp", "0")
                if logo is not None:
                    _poner_logo(diseno, logo, caja_logo, cache)
            if fondo is not None:
                _poner_fondo(diseno, fondo, ancho, alto, cache)

    fijar_idioma(presentacion, ficha["idioma"])
    presentacion.save(str(salida) if isinstance(salida, (str, Path)) else salida)
    return salida


def main():
    parser = argparse.ArgumentParser(description="Genera una plantilla PPTX editable a partir de una ficha JSON, sin COM.")
    parser.add_argument("ficha", type=Path, help="ficha de estilo JSON")
    parser.add_argument("salida", type=Path, help="ruta de salida de la plantilla .pptx")
    args = parser.parse_args()
    try:
        crear_plantilla(args.ficha, args.salida)
    except (OSError, ValueError, KeyError, TypeError) as exc:
        parser.exit(1, f"Error al generar la plantilla: {exc}\n")
    print(f"Plantilla creada: {args.salida}")


if __name__ == "__main__":
    main()
