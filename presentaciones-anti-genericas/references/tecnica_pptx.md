# Técnica: python-pptx, PowerPoint y LibreOffice

Trampas comprobadas en una producción real (python-pptx 1.0.2, PowerPoint de Microsoft 365 en Windows 11, pywin32) y documentadas por los fabricantes, con su solución. Los scripts de la skill ya aplican casi todas; esta referencia sirve para entender por qué y para cuando haya que salirse de los scripts.

## Contenido

- [Elegir el motor](#elegir-el-motor)
- [Plantilla](#plantilla)
- [python-pptx](#python-pptx)
- [Gráficos](#gráficos)
- [Conectores y diagramas](#conectores-y-diagramas)
- [Idioma](#idioma)
- [Fuentes incrustadas](#fuentes-incrustadas)
- [PowerPoint por COM](#powerpoint-por-com)
- [LibreOffice como alternativa](#libreoffice-como-alternativa)
- [Una sola fuente de datos](#una-sola-fuente-de-datos)
- [Fuentes](#fuentes)

## Elegir el motor

| Necesidad | Motor | Por qué |
| --- | --- | --- |
| PPTX editable, con plantilla, notas, gráficos y diagramas nativos | **python-pptx** + PowerPoint por COM para el cierre (o LibreOffice para el PDF) | Es lo único que da todo nativo y editable. Ruta por omisión de la skill. |
| Mazo desde cero en Node.js, sin plantilla previa | PptxGenJS | No importa plantillas `.pptx` ni crea conectores anclados (`p:cxnSp`). |
| Charla rápida en PDF o HTML desde Markdown | Marp | Su PPTX rasteriza cada lámina; el modo editable depende de LibreOffice y pierde las notas. |
| Charla técnica en navegador con código vivo | Slidev | Su PPTX «editable» rasteriza SVG, diagramas y fórmulas, y no incrusta fuentes. |
| Informe reproducible en R o Python | Quarto o Pandoc | En PPTX se limita a siete layouts fijos. |

Evitar como ruta principal: puentes HTML→PPTX (convierten formas y gráficos en imágenes; la propia skill `pptx` de Anthropic retiró su `html2pptx`), motores SVG→DrawingML (flechas sueltas, muchos tokens), servidores MCP de PowerPoint (despliegue sin ventaja sobre los scripts) y láminas como imagen.

## Plantilla

- **Un patrón, un tema y layouts con nombre**: Portada, Interior, Respaldo, Cierre. `crear_plantilla.py` la crea desde la ficha.
- El tema tiene los 12 colores (`dk1`, `lt1`, `dk2`, `lt2`, `accent1`–`accent6`, `hlink`, `folHlink`) y las fuentes de títulos y cuerpo. Los objetos usan `+mj-lt` y `+mn-lt` y colores del tema, así que cambiar el tema actualiza el mazo.
- python-pptx **no** edita el tema ni la herencia efectiva (las propiedades heredadas leen `None`): se edita el XML del tema con lxml, o se parte de una plantilla ya hecha.
- El **Respaldo** necesita marcador de título; un layout «en blanco» con un cuadro de texto deja la lámina fuera del esquema y de la navegación accesible.
- Revisa que el marcador de título **no quede bajo el logo** de la marca; ajusta su posición en el layout.
- Logo para fondos oscuros: un PNG con fondo blanco se ve como un recuadro; pide la versión transparente o en negativo.
- En `ppt/presentation.xml`: `embedTrueTypeFonts="1" saveSubsetFonts="0"` (ver Fuentes incrustadas).

## python-pptx

- **Título**: `slide.shapes.title` (o el marcador por `placeholder_format.idx`), nunca un cuadro de texto suelto ni un índice posicional de la lista de formas.
- **Espaciado heredado**: fija `space_before` y `space_after` explícitamente; si no, el texto hereda los del patrón.
- **Autoajuste**: desactívalo (`MSO_AUTO_SIZE.NONE`, sin `normAutofit`). Si no cabe, acorta o divide; achicar la letra rompe el mínimo legible.
- **Medir antes de escribir**: python-pptx no calcula saltos de línea. `pptx_kit.py` estima el ancho con las métricas de la fuente (Pillow) y avisa si un texto no cabe en su caja; el render es la comprobación final. Busca el archivo de la fuente en el registro de Windows o con `fc-match`; si no lo encuentra, indica la ruta en la ficha con `fuentes.archivo_titulos` y `fuentes.archivo_cuerpo` (relativas a la ficha).
- **Portada y cierre** usan `tamanos_pt.titulo_portada` (40 pt por omisión) y la plantilla les da alto para las líneas de `limites.lineas_titulo`.
- **Notas**: `slide.notes_slide.notes_text_frame` (se crea al pedirla).
- **Ocultar**: atributo `show="0"` en `p:sld`.
- **Colores**: `MSO_THEME_COLOR`, no `RGBColor`, en todo lo editable. Los activos de marca (imágenes) quedan como están.
- **Formas planas**: sin sombra (python-pptx hereda la del estilo de forma; hay que quitar `p:style` o poner `a:effectLst` vacío) y sin rectángulos redondeados salvo que el contenido lo pida.

## Gráficos

- **Barras que pierden el tema.** python-pptx no escribe `c:invertIfNegative`; al guardar, PowerPoint escribe `invertIfNegative="1"` y agrega `c14:invertSolidFillFmt`, y desde la segunda sesión un cambio de tema congela el color de la serie en `srgbClr`. *Solución*, desde la generación: `serie.invert_if_negative = False`. Arreglarlo en un gráfico ya guardado no basta.
- **IDs de eje.** python-pptx escribe `c:axId` negativos. El esquema pide enteros sin signo, pero **PowerPoint no abre el archivo** si un ID supera 2³¹ − 1 (pasó en la prueba de esta skill al convertir los negativos a su equivalente sin signo). `pptx_kit.py` los remapea a enteros positivos pequeños, en `c:axId` y en `c:crossAx` a la vez.
- **Formato de número**: los códigos usan la notación invariante (`#,##0`; Office muestra los miles según el idioma del sistema) y los literales no ASCII van entre comillas: `'+#,##0;"−"#,##0;0'`.
- **Negativos**: con valores bajo cero, el kit pone los rótulos de categoría al borde del gráfico (`tick_label_position = LOW`), no sobre la línea del cero.
- **Anotar un gráfico**: un conector no se puede anclar a un `graphicFrame` (sale de su borde, no de la barra). `anotar(..., hacia=(x, y))` dibuja una guía suelta hasta el punto calculado con la escala del gráfico.
- **Título automático**: `chart.has_title = False`; si no, PowerPoint muestra el nombre de la serie como título (`autoTitleDeleted` debe quedar en 1).
- **Aspecto**: etiquetas de datos directas, sin leyenda con una serie, sin cuadrícula o con una muy suave, ejes con 18 pt o más, colores del tema, `c:lang` del idioma.
- El color de un gráfico **leído por COM puede estar rezagado**; verifica en el render o en el XML guardado.
- **Editar datos**: el gráfico lleva un libro xlsx incrustado. Si cambias valores en el XML, sincroniza el libro, o regenera desde los datos.
- Evita gráficos combinados, ejes dobles y 3D salvo que el contenido lo exija y estén probados.

## Conectores y diagramas

- python-pptx no expone las **puntas de flecha** y `begin_connect`/`end_connect` es básico. Se agregan `a:tailEnd`/`a:headEnd` con lxml **en el orden del esquema** de `a:ln` (después del relleno y el tipo de línea), y se anclan ambos extremos (`stCxn`, `endCxn`) a los sitios de conexión de los nodos.
- Al **mover un nodo**, una flecha recta anclada queda diagonal. Si el usuario moverá nodos, usa conectores en codo o una retícula de nodos.
- Un **retorno en codo** que une la parte superior de un nodo con la inferior de otro recorre los bordes y deja la punta sobre el borde. Usa sitios laterales y revisa siempre el render.
- **Hito y rótulo** son formas separadas: agrúpalos o pon el texto en la forma, para que se muevan juntos.
- Prueba en una copia: mover un nodo y comprobar que las flechas lo siguen sin cruzar texto.

## Idioma

- python-pptx deja `en-US` en el estilo predeterminado y no expone `lang`: hay que fijarlo en cada `a:rPr`/`a:endParaRPr` (`run.font._rPr.set("lang", "es-CL")`), en `defaultTextStyle`, en el patrón y los layouts, y `c:lang` en cada gráfico.
- **PowerPoint lo reescribe al guardar**: pone en los gráficos `c:lang` con el idioma de edición de Office y `lang="en-US"` en el texto de los ejes. `finalizar.py` repone `c:lang` y `lang`/`altLang` en todo `ppt/*.xml` con el idioma de `--idioma` o de la ficha (`--ficha`); si no recibe ninguno, avisa y no reescribe. Si el mazo tiene citas en otro idioma a propósito, revísalas después.
- El idioma del archivo define el corrector ortográfico y la lectura con lector de pantalla. El `/Lang` del PDF puede quedar sólo con el idioma, sin la variante (`es` en vez de `es-CL`); si importa, compruébalo después de exportar.

## Fuentes incrustadas

- python-pptx y LibreOffice **no** incrustan fuentes. Sólo PowerPoint (`SaveAs(ruta, 24, msoTrue)`).
- Por omisión PowerPoint incrusta un **subconjunto** (`saveSubsetFonts="1"`), que según Microsoft «limita la edición del archivo con la misma fuente». Con `saveSubsetFonts="0"` en `presentation.xml` **antes** de abrir por COM, incrusta la fuente completa.
- Se verifica en los `ppt/fonts/*.fntdata`: la bandera EOT sin el bit 0x1 (0x4 completa frente a 0x5 subconjunto, con compresión MTX). Tras guardar, PowerPoint omite el atributo porque «0» es el valor por omisión del esquema; no es un error.
- Usa fuentes TrueType estáticas con permiso de incrustación editable, instaladas para todos los usuarios. Las fuentes variables y las de permiso «sólo vista previa» no se incrustan bien.
- El PDF sí puede llevar subconjuntos; es lo normal.

## PowerPoint por COM

- **Un solo proceso a la vez.** Con varios agentes, sólo el coordinador usa COM.
- Respeta un PowerPoint ya abierto (`GetActiveObject`) y ciérralo sólo si lo abriste tú y no le quedan presentaciones. `try/finally` por presentación y por libro de Excel (tras `ChartData.Activate`, Excel puede quedar abierto). Comprueba `FullName` antes de abrir y revisa procesos residuales con `tasklist` si algo falla.
- **`ExportAsFixedFormat` falla en pywin32** antes de llegar a PowerPoint («The Python instance can not be converted to a COM object»). Usa `SaveCopyAs(pdf, 32)`.
- **Un segundo `SaveCopyAs(…, 32)` en la misma apertura no escribe nada**, sin error. Un PDF por apertura.
- `PrintOptions.PrintHiddenSlides` no afecta a `SaveCopyAs`. Para un PDF con el respaldo oculto: abre en sólo lectura y sin ventana (`Open(ruta, -1, 0, 0)`), pon `SlideShowTransition.Hidden = 0` en memoria, exporta y cierra sin guardar (`Saved = -1`).
- `Slide.Export(png, "PNG", 1920, 1080)` exporta también las ocultas: sirve para revisar el respaldo.
- No funciona en la sesión 0 de Windows (servicios) ni sin una licencia de Office activa.

## Opciones de los scripts de render y cierre

- `renderizar.py salida mazo.pptx [mazo2 …]`: PNG por lámina (también las ocultas), hoja de contactos numerada y, con varios mazos, una comparación por filas. Opciones: `--motor auto|powerpoint|libreoffice`, `--ancho` (1920), `--cols`, `--dpi` (LibreOffice), `--sin-comparacion`, y `--diagnosticar` para ver qué motores hay sin abrir nada.
- `finalizar.py generado.pptx final.pptx final.pdf`: PPTX con fuentes completas, idioma repuesto y PDF con el respaldo visible. Opciones: `--sin-respaldo otro.pdf` (segundo PDF, sólo las láminas visibles), `--ficha` o `--idioma`, `--motor auto|powerpoint|libreoffice` y `--solo-verificar final.pptx final.pdf` (revisa banderas EOT y páginas de un par ya exportado, sin abrir PowerPoint).
- Con `--motor libreoffice`, LibreOffice puede omitir las láminas ocultas al exportar; el script lo avisa si el número de páginas no cuadra.

## LibreOffice como alternativa

- Render y PDF en Linux, macOS o Windows sin PowerPoint: `soffice --headless -env:UserInstallation=file:///<carpeta_temporal> --convert-to pdf mazo.pptx`, y luego `pdftoppm -png -r 150` (o PyMuPDF) para los PNG. El perfil temporal evita bloqueos si hay otra instancia abierta.
- **Sustituye las fuentes que no tiene** y cambia los saltos de línea: instala la familia del tema o una con métricas compatibles (Carlito por Calibri, Caladea por Cambria) y comprueba en el render.
- No incrusta fuentes en el PPTX ni reproduce exactamente PowerPoint: el render de LibreOffice es una aproximación. Si el destino es PowerPoint, la última revisión se hace en PowerPoint o en su PDF.
- Evita SmartArt, WordArt y degradados complejos (además, ya están prohibidos por diseño).

## Una sola fuente de datos

- Toda cifra, fecha o hito que aparezca en más de un lugar (número grande y su barra, Gantt y tabla de respaldo, portada y cierre) se genera desde un mismo archivo de datos (`datos.json`) o constante.
- Las notas también pueden vivir fuera (`guion.json`), para revisarlas y contarlas sin abrir PowerPoint.
- Prueba: cambia un valor en la fuente, regenera y comprueba que cambie en todos sus lugares.
- No edites a mano el PPTX generado: el siguiente ciclo borra el arreglo. Si el usuario editará a mano después de la entrega, dile que los generadores ya no reproducirán sus cambios.

## Fuentes

- python-pptx: <https://python-pptx.readthedocs.io/en/latest/>, gráficos <https://python-pptx.readthedocs.io/en/latest/user/charts.html>, marcadores <https://python-pptx.readthedocs.io/en/latest/user/placeholders-using.html>
- PowerPoint VBA: `SaveAs` <https://learn.microsoft.com/en-us/office/vba/api/powerpoint.presentation.saveas>, `SaveCopyAs` <https://learn.microsoft.com/en-us/office/vba/api/powerpoint.presentation.savecopyas>, `ExportAsFixedFormat` <https://learn.microsoft.com/en-us/office/vba/api/powerpoint.presentation.exportasfixedformat>
- Incrustar fuentes (Microsoft): <https://support.microsoft.com/en-us/office/embed-fonts-in-documents-or-presentations-cb3982aa-ea76-4323-b008-86670f222dbc>
- Formato EOT (W3C): <https://www.w3.org/submissions/EOT/>
- LibreOffice, parámetros de inicio: <https://help.libreoffice.org/latest/en-US/text/shared/guide/start_parameters.html>
- PptxGenJS <https://github.com/gitbrent/PptxGenJS>; Marp CLI <https://github.com/marp-team/marp-cli>; Slidev <https://sli.dev/guide/exporting>; Quarto <https://quarto.org/docs/presentations/powerpoint.html>
- Skills públicas revisadas: [`anthropics/skills/pptx`](https://github.com/anthropics/skills/tree/main/skills/pptx) (ciclo de render e inspección, validación OOXML), [`thesis-defense-pptx-skill`](https://github.com/zouchenzhen/thesis-defense-pptx-skill) (auditoría de desbordes por COM), [`slide-wright`](https://github.com/arifszn/slide-wright) (direcciones de estilo sobre contenido real), [`academic-pptx-skill`](https://github.com/Gabberflast/academic-pptx-skill).
