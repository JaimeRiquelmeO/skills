"""Construye láminas editables sobre una plantilla generada con la misma ficha.

Uso como biblioteca: kit = Kit("ficha.json", "plantilla.pptx").
Uso como CLI: python pptx_kit.py contraste 000000 FFFFFF.
Las coordenadas están en puntos; los colores se pasan por nombre de rol.
"""
from __future__ import annotations

import argparse
import json
import math
import os
import re
import subprocess
import sys
import warnings
from collections import defaultdict
from collections.abc import Mapping
from pathlib import Path

from lxml import etree
from PIL import ImageFont
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_LINE_DASH_STYLE, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt


_ALINEAR = {"izq": PP_ALIGN.LEFT, "centro": PP_ALIGN.CENTER, "der": PP_ALIGN.RIGHT}
_ANCLAS = {"arriba": MSO_ANCHOR.TOP, "medio": MSO_ANCHOR.MIDDLE, "abajo": MSO_ANCHOR.BOTTOM}
_FORMAS = {"rect": MSO_SHAPE.RECTANGLE, "rombo": MSO_SHAPE.DIAMOND, "elipse": MSO_SHAPE.OVAL,
           "triangulo": MSO_SHAPE.ISOSCELES_TRIANGLE}
# Estilo nativo de PowerPoint «Sin estilo, sin cuadrícula».
_TABLA_SIN_ESTILO = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
_HOLGURA_TEXTO = 1.03
_INTERLINEA = 1.15
_RESOLUCION_MEDICION = 4
_NOMBRE_TOTAL = "numero_lamina_total"


def leer_ficha(ficha):
    """Recibe un diccionario de configuración o la ruta a un JSON UTF-8."""
    valores = ficha if isinstance(ficha, Mapping) else json.loads(Path(ficha).read_text(encoding="utf-8-sig"))
    if not isinstance(valores, Mapping):
        raise ValueError("La ficha debe contener un objeto JSON.")
    return valores


def color_tema(ficha, rol):
    """Traduce un rol de la ficha a un color de esquema de PowerPoint."""
    try:
        return MSO_THEME_COLOR.from_xml(ficha["roles"][rol])
    except (KeyError, ValueError) as exc:
        raise ValueError(f"Rol de color ausente o inválido en la ficha: {rol}") from exc


def contraste(hex_a, hex_b):
    """Relación de contraste sRGB entre dos colores de seis dígitos."""
    def luminancia(color):
        h = color.strip().removeprefix("#")
        if not re.fullmatch(r"[0-9a-fA-F]{6}", h):
            raise ValueError(f"Color hexadecimal inválido: {color}")
        canales = [int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)]
        r, g, b = [c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in canales]
        return .2126 * r + .7152 * g + .0722 * b

    claro, oscuro = sorted((luminancia(hex_a), luminancia(hex_b)), reverse=True)
    return (claro + .05) / (oscuro + .05)


def configurar_marco(marco, ancla="arriba", margen_horizontal=0, margen_vertical=0):
    """Fija márgenes, anclaje y ajuste de línea sin reducir la tipografía."""
    marco.word_wrap = True
    marco.auto_size = MSO_AUTO_SIZE.NONE
    marco.vertical_anchor = _ANCLAS[ancla]
    marco.margin_left = marco.margin_right = Pt(margen_horizontal)
    marco.margin_top = marco.margin_bottom = Pt(margen_vertical)


def fijar_idioma(presentacion, idioma):
    """Normaliza corridas, estilos, campos y gráficos en las partes DrawingML."""
    for parte in presentacion.part.package.iter_parts():
        raiz = getattr(parte, "_element", None)
        if raiz is None:
            continue
        for tag in ("a:r", "a:fld"):
            for corrida in raiz.iter(qn(tag)):
                if corrida.find(qn("a:rPr")) is None:
                    corrida.insert(0, etree.Element(qn("a:rPr")))
        for tag in ("a:rPr", "a:defRPr", "a:endParaRPr"):
            for elemento in raiz.iter(qn(tag)):
                elemento.set("lang", idioma)
        if raiz.tag == qn("c:chartSpace"):
            fijar_idioma_en_grafico(raiz, idioma)


def _parrafos(contenido):
    """Convierte texto o párrafos con trozos de estilo en listas de corridas."""
    if isinstance(contenido, str):
        contenido = contenido.split("\n")
    elif isinstance(contenido, Mapping):
        contenido = [contenido]
    return [
        [{"t": trozo} if isinstance(trozo, str) else dict(trozo)
         for trozo in ([parrafo] if isinstance(parrafo, (str, Mapping)) else parrafo)]
        for parrafo in contenido
    ]


def _estilo_fuente(fuente, tam, rol, ficha, titular=False, negrita=False):
    fuente.name = "+mj-lt" if titular else "+mn-lt"
    fuente.size = Pt(tam)
    fuente.bold = negrita
    fuente.color.theme_color = color_tema(ficha, rol)


def _plano(forma):
    """Elimina el estilo heredado y fija una lista vacía de efectos."""
    elemento = forma._element
    estilo = elemento.find(qn("p:style"))
    if estilo is not None:
        elemento.remove(estilo)
    propiedades = elemento.find(qn("p:spPr"))
    if propiedades.find(qn("a:effectLst")) is None:
        propiedades.insert_element_before(etree.Element(qn("a:effectLst")), "a:scene3d", "a:sp3d", "a:extLst")


def _borde(propiedades, lado, color=None, grosor=1):
    borde = etree.SubElement(propiedades, qn(f"a:ln{lado}"), w=str(int(Pt(grosor))))
    if color is None:
        etree.SubElement(borde, qn("a:noFill"))
    else:
        relleno = etree.SubElement(borde, qn("a:solidFill"))
        etree.SubElement(relleno, qn("a:schemeClr"), val=color.xml_value)


def _tramos(semanas):
    """Agrupa semanas contiguas de igual dedicación."""
    bloques = []
    for semana, horas in sorted(semanas.items()):
        if bloques and bloques[-1][1] == semana - 1 and bloques[-1][2] == horas:
            bloques[-1] = (bloques[-1][0], semana, horas)
        else:
            bloques.append((semana, semana, horas))
    return bloques


class Kit:
    """Biblioteca de láminas y primitivas. Cada instancia mantiene su propio mazo."""

    def __init__(self, ficha, plantilla):
        self.ficha = leer_ficha(ficha)
        self._base = Path(ficha).resolve().parent if not isinstance(ficha, Mapping) else Path.cwd()
        self.prs = Presentation(str(plantilla) if isinstance(plantilla, (str, Path)) else plantilla)
        self.idioma = self.ficha["idioma"]
        self.tamanos = self.ficha["tamanos_pt"]
        self.zona_util = tuple(self.ficha["reticula_pt"]["zona_util"])
        self._fuentes_medicion = {}
        self._layouts = {layout.name: layout for layout in self.prs.slide_layouts}
        faltan = {"Portada", "Interior", "Respaldo", "Cierre"} - self._layouts.keys()
        if faltan:
            raise ValueError("Faltan diseños en la plantilla: " + ", ".join(sorted(faltan)))
        ancho, alto = (self.ficha["tamano_pt"][clave] for clave in ("ancho", "alto"))
        if (self.prs.slide_width, self.prs.slide_height) != (Pt(ancho), Pt(alto)):
            raise ValueError("El tamaño de la plantilla no coincide con la ficha.")

    def _fuente_medicion(self, tam, titular, negrita=False):
        px = max(1, round(tam * _RESOLUCION_MEDICION))
        clave = (px, titular, negrita)
        if clave not in self._fuentes_medicion:
            fuentes = self.ficha["fuentes"]
            familia = "titulos" if titular else "cuerpo"
            archivo = fuentes.get(f"archivo_{familia}")
            candidatos = [str(self._base / archivo)] if archivo else []
            candidatos += _archivos_de_familia(fuentes[familia]) + [fuentes[familia] + ".ttf", fuentes[familia]]
            for candidato in candidatos:
                try:
                    self._fuentes_medicion[clave] = ImageFont.truetype(candidato, px)
                    break
                except OSError:
                    continue
            else:
                warnings.warn(f"No se encontró el archivo de «{fuentes[familia]}»: se mide con una fuente sustituta. "
                              f"Indique fuentes.archivo_{familia} en la ficha.", stacklevel=4)
                sustituta = "DejaVuSans-Bold.ttf" if negrita else "DejaVuSans.ttf"
                try:
                    self._fuentes_medicion[clave] = ImageFont.truetype(sustituta, px)
                except OSError:
                    self._fuentes_medicion[clave] = ImageFont.load_default(size=px)
        return self._fuentes_medicion[clave]

    def _ancho(self, texto, tam, titular=False, negrita=False):
        fuente = self._fuente_medicion(tam, titular, negrita)
        return fuente.getlength(texto) / _RESOLUCION_MEDICION

    def partir(self, texto, tam, ancho, *, titular=False, negrita=False):
        """Estima el corte voraz por espacios sin modificar el texto del PPTX."""
        lineas = []
        for segmento in re.split(r"[\n\v]", texto):
            actual = ""
            for palabra in segmento.split():
                prueba = f"{actual} {palabra}" if actual else palabra
                if actual and self._ancho(prueba, tam, titular, negrita) * _HOLGURA_TEXTO > ancho:
                    lineas.append(actual)
                    actual = palabra
                else:
                    actual = prueba
            lineas.append(actual)
        return lineas

    def _medir(self, parrafos, ancho, tam, titular, negrita):
        lineas, alto, excede_ancho = 0, 0., False
        for trozos in parrafos:
            tam_parrafo = max((d.get("tam", tam) for d in trozos), default=tam)
            usa_titular = any(d.get("titular", titular) for d in trozos)
            usa_negrita = any(d.get("negrita", negrita) for d in trozos)
            texto = "".join(d["t"] for d in trozos)
            cortes = self.partir(texto, tam_parrafo, ancho, titular=usa_titular, negrita=usa_negrita)
            lineas += len(cortes)
            alto += len(cortes) * tam_parrafo * _INTERLINEA
            excede_ancho |= any(self._ancho(l, tam_parrafo, usa_titular, usa_negrita) * _HOLGURA_TEXTO > ancho
                                for l in cortes)
        return lineas, alto, excede_ancho

    def _escribir(self, forma, contenido, tam, rol, titular=False, negrita=False, alinear="izq",
                  ancho=None, alto=None, max_lineas=None, nombre=None):
        marco = forma.text_frame
        parrafos = _parrafos(contenido)
        utilizar_ancho = forma.width.pt if ancho is None else ancho
        utilizar_alto = forma.height.pt if alto is None else alto
        lineas, altura, excede_ancho = self._medir(
            parrafos, utilizar_ancho - marco.margin_left.pt - marco.margin_right.pt, tam, titular, negrita
        )
        if (altura > utilizar_alto - marco.margin_top.pt - marco.margin_bottom.pt or excede_ancho
                or (max_lineas is not None and lineas > max_lineas)):
            etiqueta = nombre or forma.name
            warnings.warn(f"El texto de «{etiqueta}» puede desbordar ({lineas} líneas estimadas). "
                          "Revise el render.", stacklevel=3)
        marco.clear()
        for i, trozos in enumerate(parrafos):
            parrafo = marco.paragraphs[0] if i == 0 else marco.add_paragraph()
            parrafo.alignment = _ALINEAR[alinear]
            _sin_vineta(parrafo)
            parrafo.space_before = parrafo.space_after = Pt(0)
            parrafo.line_spacing = _INTERLINEA
            for trozo in trozos:
                for j, parte in enumerate(re.split(r"[\n\v]", trozo["t"])):
                    if j:
                        parrafo.add_line_break()
                    corrida = parrafo.add_run()
                    corrida.text = parte
                    _estilo_fuente(corrida.font, trozo.get("tam", tam), trozo.get("rol", rol), self.ficha,
                                   trozo.get("titular", titular), trozo.get("negrita", negrita))
                    corrida._r.get_or_add_rPr().set("lang", self.idioma)

    def _lamina(self, nombre, texto_titulo, secundario=None):
        lamina = self.prs.slides.add_slide(self._layouts[nombre])
        portada_cierre = nombre in ("Portada", "Cierre")
        rol = self.ficha.get("marca", {}).get("rol_texto_portada", "texto") if portada_cierre else "texto"
        if secundario is not None:
            marcador = lamina.placeholders[1]
            configurar_marco(marcador.text_frame)
            self._escribir(marcador, secundario, self.tamanos["cuerpo"], rol)
        marcador = lamina.shapes.title
        # En portada y cierre el título se apoya abajo: con una o dos líneas queda a la misma distancia del secundario.
        configurar_marco(marcador.text_frame, "abajo" if portada_cierre else "arriba")
        tam_titulo = self.tamanos.get("titulo_portada", 40) if portada_cierre else self.tamanos["titulo"]
        self._escribir(marcador, texto_titulo, tam_titulo, rol, titular=True,
                       max_lineas=self.ficha.get("limites", {}).get("lineas_titulo"),
                       nombre=f"título de la lámina {len(self.prs.slides)}")
        return lamina

    def portada(self, titulo, secundario=None):
        return self._lamina("Portada", titulo, secundario)

    def interior(self, titulo):
        return self._lamina("Interior", titulo)

    def respaldo(self, titulo, *, oculto=True):
        lamina = self._lamina("Respaldo", titulo)
        self.ocultar(lamina, oculto)
        return lamina

    def cierre(self, titulo, secundario=None):
        return self._lamina("Cierre", titulo, secundario)

    def notas(self, lamina, texto):
        """Escribe las notas propias del orador."""
        lamina.notes_slide.notes_text_frame.text = texto

    @staticmethod
    def ocultar(lamina, oculto=True):
        """Excluye o reincorpora la lámina a la exposición."""
        if oculto:
            lamina._element.set("show", "0")
        else:
            lamina._element.attrib.pop("show", None)

    def texto(self, lamina, x, y, w, h, contenido, *, tam=None, rol="texto", negrita=False,
              titular=False, alinear="izq", ancla="arriba", nombre=None):
        """Cuadro editable. Las corridas admiten t, rol, tam, titular y negrita."""
        caja = lamina.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
        if nombre:
            caja.name = nombre
        configurar_marco(caja.text_frame, ancla)
        self._escribir(caja, contenido, tam or self.tamanos["cuerpo"], rol, titular, negrita, alinear)
        return caja

    def credito(self, lamina, contenido, *, x=None, y=None, w=None, nombre="fuente_datos"):
        """Crédito editable al pie de la zona útil o en la posición indicada."""
        zx, zy, zw, zh = self.zona_util
        tam = self.tamanos["credito"]
        ancho = zw if w is None else w
        _, alto, _ = self._medir(_parrafos(contenido), ancho, tam, False, False)
        alto += 2
        return self.texto(lamina, zx if x is None else x, zy + zh - alto if y is None else y,
                          ancho, alto, contenido, tam=tam, rol="texto_secundario", nombre=nombre)

    def forma(self, lamina, x, y, w, h, *, relleno=None, borde=None, grosor=1.5, tipo="rect", nombre=None):
        """Forma plana con relleno y borde opcionales por rol."""
        forma = lamina.shapes.add_shape(_FORMAS[tipo], Pt(x), Pt(y), Pt(w), Pt(h))
        if relleno is None:
            forma.fill.background()
        else:
            forma.fill.solid()
            forma.fill.fore_color.theme_color = color_tema(self.ficha, relleno)
        if borde is None:
            forma.line.fill.background()
        else:
            forma.line.color.theme_color = color_tema(self.ficha, borde)
            forma.line.width = Pt(grosor)
        _plano(forma)
        if nombre:
            forma.name = nombre
        return forma

    def nodo(self, lamina, x, y, w, h, titulo, detalle=None, *, nombre=None, relleno="fondo_suave"):
        """Nodo editable con título y detalle opcional."""
        forma = self.forma(lamina, x, y, w, h, relleno=relleno, nombre=nombre)
        configurar_marco(forma.text_frame, "medio", 8, 4)
        parrafos = [{"t": titulo, "negrita": True, "titular": True, "tam": self.tamanos["cuerpo"]}]
        if detalle:
            parrafos.append(detalle)
        self._escribir(forma, parrafos, self.tamanos["rotulo"], "texto", alinear="centro")
        return forma

    def _conector(self, lamina, a, sitio_a, b, sitio_b, rol, grosor, guiones, codo, punta, nombre):
        if any(forma._element.getparent() is not lamina._element.spTree for forma in (a, b)):
            raise ValueError("Los dos extremos del conector deben pertenecer a la lámina.")
        if any(forma._element.tag not in (qn("p:sp"), qn("p:pic")) for forma in (a, b)):
            raise ValueError("Sólo se anclan formas o imágenes. Para señalar un punto de un gráfico "
                             "use anotar(..., hacia=(x, y)).")
        if punta is not None and punta not in ("sm", "med", "lg"):
            raise ValueError("El tamaño de punta debe ser sm, med o lg.")
        tipo = MSO_CONNECTOR.ELBOW if codo else MSO_CONNECTOR.STRAIGHT
        conector = lamina.shapes.add_connector(tipo, 0, 0, 0, 0)
        conector.begin_connect(a, sitio_a)
        conector.end_connect(b, sitio_b)
        conector.line.color.theme_color = color_tema(self.ficha, rol)
        conector.line.width = Pt(grosor)
        if guiones:
            conector.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        if punta:
            linea = conector.line._get_or_add_ln()
            extremo = etree.Element(qn("a:tailEnd"), type="triangle", w=punta, len=punta)
            linea.insert_element_before(extremo, "a:extLst")
        _plano(conector)
        if nombre:
            conector.name = nombre
        return conector

    def flecha(self, lamina, a, sitio_a, b, sitio_b, *, rol="estructura", grosor=2,
               guiones=False, codo=False, punta="lg", nombre=None):
        """Conector anclado con punta. Rectángulos: 0 arriba, 1 izq., 2 abajo, 3 der."""
        return self._conector(lamina, a, sitio_a, b, sitio_b, rol, grosor, guiones, codo, punta, nombre)

    def linea(self, lamina, a, sitio_a, b, sitio_b, *, rol="linea", grosor=1,
              guiones=False, codo=False, nombre=None):
        """Conector anclado sin punta; usa los mismos sitios que flecha()."""
        return self._conector(lamina, a, sitio_a, b, sitio_b, rol, grosor, guiones, codo, None, nombre)

    def anotar(self, lamina, x, y_centro, w, contenido, *, desde=None, sitio_desde=3, hacia=None,
               nombre="ev_anotacion"):
        """Ajusta el alto de una anotación y la une con una guía a una forma (desde) o a un punto (hacia),
        por ejemplo el extremo de una barra dentro de un gráfico, calculado con su escala."""
        tam = self.tamanos["rotulo"]
        _, alto, _ = self._medir(_parrafos(contenido), w, tam, False, False)
        alto += 2
        caja = self.texto(lamina, x, y_centro - alto / 2, w, alto, contenido, tam=tam,
                          ancla="medio", nombre=nombre)
        if desde is not None:
            # La guía llega por el lado de la caja que mira al objeto, para no cruzar el texto.
            sitio_caja = 3 if x + w <= desde.left.pt else 1
            self.linea(lamina, desde, sitio_desde, caja, sitio_caja, rol="texto_secundario",
                       nombre=f"{nombre}_guia")
        elif hacia is not None:
            px, py = hacia
            inicio = x if px <= x else x + w
            guia = lamina.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(inicio), Pt(y_centro), Pt(px), Pt(py))
            guia.line.color.theme_color = color_tema(self.ficha, "texto_secundario")
            guia.line.width = Pt(1)
            _plano(guia)
            guia.name = f"{nombre}_guia"
        return caja

    def barras(self, lamina, x, y, w, h, categorias, valores, *, horizontal=True, rol="estructura",
               resaltar=None, etiquetas=True, formato="General", hueco=60, nombre="ev_grafico",
               nombre_serie="Datos"):
        """Crea barras nativas de una serie con datos editables y etiquetas de valores."""
        categorias, valores = list(categorias), list(valores)
        if not valores or len(categorias) != len(valores):
            raise ValueError("Las barras requieren una categoría por valor y al menos un valor.")
        if any(isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v) for v in valores):
            raise ValueError("Los valores de las barras deben ser números finitos.")
        destacados = resaltar or {}
        if any(not isinstance(i, int) or not 0 <= i < len(valores) for i in destacados):
            raise ValueError("Cada barra destacada debe indicar un índice 0-based válido.")
        datos = CategoryChartData()
        datos.categories = categorias
        datos.add_series(nombre_serie, valores, number_format=formato)
        tipo = XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
        marco = lamina.shapes.add_chart(tipo, Pt(x), Pt(y), Pt(w), Pt(h), datos)
        marco.name = nombre
        chart = marco.chart
        chart.has_title = chart.has_legend = False
        tam = self.tamanos["rotulo"]
        _estilo_fuente(chart.font, tam, "texto", self.ficha)
        plot = chart.plots[0]
        plot.gap_width = hueco
        serie = plot.series[0]
        serie.invert_if_negative = False
        serie.format.fill.solid()
        serie.format.fill.fore_color.theme_color = color_tema(self.ficha, rol)
        for indice, color in destacados.items():
            relleno = serie.points[indice].format.fill
            relleno.solid()
            relleno.fore_color.theme_color = color_tema(self.ficha, color)
        eje = chart.value_axis
        # Con etiquetas directas el eje de valores sobra; sin ellas, hace falta la escala.
        eje.visible = not etiquetas
        eje.has_major_gridlines = eje.has_minor_gridlines = False
        if not etiquetas:
            _estilo_fuente(eje.tick_labels.font, tam, "texto", self.ficha)
            eje.tick_labels.number_format = formato
            eje.tick_labels.number_format_is_linked = False
        if min(valores) >= 0:
            eje.minimum_scale = 0
        elif max(valores) <= 0:
            eje.maximum_scale = 0
        categorias_eje = chart.category_axis
        categorias_eje.major_tick_mark = XL_TICK_MARK.NONE
        categorias_eje.format.line.color.theme_color = color_tema(self.ficha, "linea")
        _estilo_fuente(categorias_eje.tick_labels.font, tam, "texto", self.ficha)
        if horizontal:
            categorias_eje.reverse_order = True
        if min(valores) < 0:
            # Con negativos, los rótulos de categoría van al borde y no sobre las barras que bajan del cero.
            categorias_eje.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        if etiquetas:
            plot.has_data_labels = True
            rotulos = plot.data_labels
            rotulos.position = XL_LABEL_POSITION.OUTSIDE_END
            rotulos.number_format = formato
            rotulos.number_format_is_linked = False
            _estilo_fuente(rotulos.font, tam, "texto", self.ficha)
        espacio_grafico = chart._chartSpace
        fijar_idioma_en_grafico(espacio_grafico, self.idioma)
        # python-pptx escribe IDs de eje negativos. OOXML pide unsignedInt, pero PowerPoint rechaza el archivo
        # si un ID supera 2**31 - 1 (lo lee como entero con signo). Se remapean a enteros positivos pequeños,
        # válidos para ambos.
        nuevos = {}
        for tag in ("c:axId", "c:crossAx"):
            for referencia in espacio_grafico.iter(qn(tag)):
                viejo = referencia.get("val")
                nuevos.setdefault(viejo, str(50000001 + len(nuevos)))
                referencia.set("val", nuevos[viejo])
        return marco

    def tabla(self, lamina, x, y, w, filas, *, anchos=None, tam=None, encabezado=True,
              alto_fila=None, nombre="ev_tabla"):
        """Tabla nativa sin cebra. Cada celda admite los mismos trozos que texto()."""
        if not filas or not filas[0] or any(len(f) != len(filas[0]) for f in filas):
            raise ValueError("La tabla requiere filas de igual longitud y al menos una celda.")
        n = len(filas[0])
        anchos = [w / n] * n if anchos is None else anchos
        if len(anchos) != n or min(anchos) <= 12 or abs(sum(anchos) - w) > .05:
            raise ValueError("Indique un ancho útil por columna. La suma debe coincidir con el ancho total.")
        tam = tam or self.tamanos["rotulo"]
        alturas = [
            alto_fila if alto_fila is not None else 10 + max(
                self._medir(_parrafos(c), ancho - 12, tam, encabezado and i == 0, False)[1]
                for c, ancho in zip(fila, anchos))
            for i, fila in enumerate(filas)
        ]
        if min(alturas) <= 8:
            raise ValueError("El alto de fila debe superar los márgenes verticales de la celda.")
        marco = lamina.shapes.add_table(len(filas), n, Pt(x), Pt(y), Pt(w), Pt(sum(alturas)))
        marco.name = nombre
        tabla = marco.table
        tabla.first_row = encabezado
        tabla.horz_banding = tabla.vert_banding = False
        propiedades_tabla = tabla._tbl.tblPr
        estilo = propiedades_tabla.find(qn("a:tableStyleId"))
        if estilo is None:
            estilo = etree.SubElement(propiedades_tabla, qn("a:tableStyleId"))
        estilo.text = _TABLA_SIN_ESTILO
        for columna, ancho in zip(tabla.columns, anchos):
            columna.width = Pt(ancho)
        for i, fila in enumerate(filas):
            tabla.rows[i].height = Pt(alturas[i])
            for j, contenido in enumerate(fila):
                celda = tabla.cell(i, j)
                celda.margin_left = celda.margin_right = Pt(6)
                celda.margin_top = celda.margin_bottom = Pt(4)
                configurar_marco(celda.text_frame)
                cabecera = encabezado and i == 0
                self._escribir(celda, contenido, tam, "texto", titular=cabecera, ancho=anchos[j] - 12,
                               alto=alturas[i] - 8, nombre=f"{nombre}_{i+1}_{j+1}")
                propiedades = celda._tc.get_or_add_tcPr()
                for hijo in list(propiedades):
                    propiedades.remove(hijo)
                for lado in ("L", "R", "T"):
                    _borde(propiedades, lado)
                _borde(propiedades, "B", color_tema(self.ficha, "estructura" if cabecera else "linea"),
                       grosor=1.5 if cabecera else .75)
                etree.SubElement(propiedades, qn("a:noFill"))
        return marco

    def gantt(self, lamina, x, y, w, h, datos, *, ancho_etiqueta=None, nombre="ev_gantt"):
        """Gantt de semanas numeradas y dedicación por actividad, con hitos opcionales.

        datos = {"semanas": N, "actividades": [{"nombre": str, "semanas": {"1": horas}}],
                 "hitos": [{"semana": 1, "id": str}], "horas_semana": horas_de_referencia}.
        """
        semanas = datos["semanas"]
        actividades = datos["actividades"]
        if not isinstance(semanas, int) or isinstance(semanas, bool) or semanas < 1 or not actividades:
            raise ValueError("El Gantt requiere un número entero positivo de semanas y actividades.")
        filas = []
        for actividad in actividades:
            dedicacion = {int(k): float(v) for k, v in actividad["semanas"].items()}
            if any(not 1 <= k <= semanas or not math.isfinite(v) or v < 0 for k, v in dedicacion.items()):
                raise ValueError("Dedicación inválida o semana fuera del Gantt.")
            filas.append((actividad["nombre"], {k: v for k, v in dedicacion.items() if v > 0}))
        nivel_maximo = max((v for _, fila in filas for v in fila.values()), default=1)
        referencia = float(datos.get("horas_semana", nivel_maximo))
        if not math.isfinite(referencia) or referencia <= 0:
            raise ValueError("Las horas semanales de referencia deben ser positivas.")
        hitos_por_semana = defaultdict(list)
        for hito in datos.get("hitos", []):
            semana = hito["semana"]
            if not isinstance(semana, int) or isinstance(semana, bool) or not 1 <= semana <= semanas:
                raise ValueError("Hito fuera del Gantt.")
            hitos_por_semana[semana].append(str(hito["id"]))
        tam = self.tamanos["rotulo"]
        ancho_nombre = w * .32 if ancho_etiqueta is None else ancho_etiqueta
        unidad = (w - ancho_nombre) / semanas
        alto_cab = tam * 1.6
        alto_hito = tam * _INTERLINEA + 20  # rombo de hasta 14 pt, separación y rótulo
        niveles = max(map(len, hitos_por_semana.values()), default=0)
        alto_fila = (h - alto_cab - niveles * alto_hito) / len(filas)
        if ancho_nombre <= 8 or unidad <= 4 or alto_fila <= 4:
            raise ValueError("Espacio insuficiente para el Gantt. Amplíelo o reduzca su alcance.")
        x_semana = lambda k: x + ancho_nombre + (k - 1) * unidad
        y_filas = y + alto_cab
        alto_actividades = alto_fila * len(filas)
        for k in range(1, semanas + 2):
            self.forma(lamina, x_semana(k) - .25, y_filas, .5, alto_actividades, relleno="linea",
                       nombre=f"{nombre}_guia_{k}")
            if k <= semanas:
                self.texto(lamina, x_semana(k), y, unidad, alto_cab, str(k), tam=tam, alinear="centro",
                           nombre=f"{nombre}_semana_{k}")
        for i, (etiqueta, dedicacion) in enumerate(filas):
            techo = y_filas + i * alto_fila
            self.texto(lamina, x, techo, ancho_nombre - 8, alto_fila, etiqueta, tam=tam, ancla="medio",
                       nombre=f"{nombre}_actividad_{i+1}")
            for inicio, fin, horas in _tramos(dedicacion):
                intensidad = min(horas / referencia, 1)
                barra = max(4, alto_fila * .56 * intensidad)
                self.forma(lamina, x_semana(inicio) + 1, techo + (alto_fila - barra) / 2,
                           unidad * (fin - inicio + 1) - 2, barra,
                           relleno="estructura" if intensidad >= 1 else "estructura_clara",
                           nombre=f"{nombre}_barra_{i+1}_{inicio}")
        for semana, hitos in hitos_por_semana.items():
            for nivel, etiqueta in enumerate(hitos):
                centro = x_semana(semana) + unidad / 2
                techo = y_filas + alto_actividades + nivel * alto_hito
                talla = min(14, unidad / 3)  # visible desde el fondo de la sala
                self.forma(lamina, centro - talla / 2, techo + 2, talla, talla, relleno="acento", tipo="rombo",
                           nombre=f"{nombre}_hito_{semana}_{nivel+1}")
                ancho_rotulo = max(unidad, 64)
                self.texto(lamina, centro - ancho_rotulo / 2, techo + talla + 4, ancho_rotulo,
                           alto_hito - talla - 4, etiqueta, tam=tam, alinear="centro",
                           nombre=f"{nombre}_rotulo_{semana}_{nivel+1}")

    def guardar(self, destino):
        """Fija el idioma y guarda el PPTX. Actualiza el total, si se solicitó."""
        for forma in self.prs.slide_master.shapes:
            if forma.name == _NOMBRE_TOTAL:
                tramo = forma._element.find(".//" + qn("a:r") + "/" + qn("a:t"))
                visibles = sum(1 for s in self.prs.slides if s._element.get("show") != "0")
                tramo.text = f"/{visibles}"
        fijar_idioma(self.prs, self.idioma)
        self.prs.save(str(destino) if isinstance(destino, (str, Path)) else destino)
        return destino


_CACHE_FAMILIAS = {}


def _archivos_de_familia(familia):
    """Rutas candidatas del archivo de una familia instalada, para medir el texto con su métrica real.
    En Windows el nombre de archivo no coincide con el de la familia (FRADM.TTF para «Franklin Gothic Demi»):
    se busca en el registro de fuentes del sistema y del usuario. En Linux y macOS se consulta fc-match."""
    if familia in _CACHE_FAMILIAS:
        return _CACHE_FAMILIAS[familia]
    rutas = []
    objetivo = familia.lower()
    if sys.platform.startswith("win"):
        try:
            import winreg
            carpeta = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
            claves = ((winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
                      (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"))
            for raiz, ruta_clave in claves:
                try:
                    with winreg.OpenKey(raiz, ruta_clave) as clave:
                        i = 0
                        while True:
                            try:
                                nombre, valor, _ = winreg.EnumValue(clave, i)
                            except OSError:
                                break
                            i += 1
                            base = re.sub(r"\s*\((TrueType|OpenType)\)\s*$", "", nombre).lower()
                            if objetivo in [n.strip() for n in base.split("&")]:
                                archivo = Path(valor)
                                rutas.append(str(archivo if archivo.is_absolute() else carpeta / archivo))
                except OSError:
                    continue
        except ImportError:
            pass
    else:
        try:
            salida = subprocess.run(["fc-match", "-f", "%{file}", familia], capture_output=True, text=True,
                                    timeout=5)
            if salida.returncode == 0 and salida.stdout.strip():
                rutas.append(salida.stdout.strip())
        except (OSError, subprocess.SubprocessError):
            pass
    _CACHE_FAMILIAS[familia] = rutas
    return rutas


def _sin_vineta(parrafo):
    """Quita la viñeta y la sangría que los marcadores heredan del patrón (las viñetas no van por omisión)."""
    pPr = parrafo._p.get_or_add_pPr()
    for etiqueta in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buBlip", "a:buFont", "a:buFontTx",
                     "a:buClr", "a:buClrTx", "a:buSzTx", "a:buSzPct", "a:buSzPts"):
        for viejo in pPr.findall(qn(etiqueta)):
            pPr.remove(viejo)
    pPr.set("marL", "0")
    pPr.set("indent", "0")
    # buNone va después de lnSpc/spcBef/spcAft y de bu*; insertarlo al final de esos permite que
    # python-pptx agregue luego el espaciado en su orden. Se inserta antes de tabLst/defRPr/extLst.
    sin = etree.SubElement(pPr, qn("a:buNone"))
    for posterior in ("a:tabLst", "a:defRPr", "a:extLst"):
        nodo = pPr.find(qn(posterior))
        if nodo is not None:
            nodo.addprevious(sin)
            break


def fijar_idioma_en_grafico(raiz, idioma):
    """Inserta c:lang antes de los elementos posteriores de chartSpace."""
    elemento = raiz.find(qn("c:lang"))
    if elemento is None:
        elemento = etree.Element(qn("c:lang"))
        fecha = raiz.find(qn("c:date1904"))
        if fecha is None:
            raiz.insert(0, elemento)
        else:
            fecha.addnext(elemento)
    elemento.set("val", idioma)


def main():
    parser = argparse.ArgumentParser(description="Utilidades del kit de presentaciones editables.")
    sub = parser.add_subparsers(dest="comando", required=True)
    contraste_cli = sub.add_parser("contraste", help="calcula la relación de contraste entre dos colores sRGB")
    contraste_cli.add_argument("primer_color", help="color hexadecimal, por ejemplo 000000")
    contraste_cli.add_argument("segundo_color", help="color hexadecimal, por ejemplo FFFFFF")
    args = parser.parse_args()
    try:
        print(f"Contraste: {contraste(args.primer_color, args.segundo_color):.2f}:1")
    except ValueError as exc:
        parser.error(str(exc))


if __name__ == "__main__":
    main()
