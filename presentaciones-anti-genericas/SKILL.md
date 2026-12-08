---
name: presentaciones-anti-genericas
description: Crea presentaciones de PowerPoint (PPTX editable con notas del orador, más PDF) que no se ven genéricas ni «hechas por IA», con títulos que afirman, una evidencia por lámina, gráficos y diagramas nativos, color por función, redacción sin muletillas, guion cronometrado y verificación sobre el render. Úsala siempre que el usuario pida una presentación, diapositivas, láminas, slides, un deck, una defensa, exposición, charla, clase o pitch, o quiera rehacer una presentación que «se ve de IA», «se ve de plantilla» o «se ve genérica», aunque no nombre PowerPoint. También sirve para escribir notas del orador, guion y preguntas previsibles, o para auditar el diseño y el render de un PPTX existente. Use it for any slide deck creation, redesign or presentation style review (PPTX/PDF) where the result should look deliberate and original rather than AI-generated. Para sólo leer, resumir o extraer el contenido de un PPTX, basta la skill pptx.
---

# Presentaciones que no se ven genéricas

Una presentación «se ve de IA» por causas concretas y verificables: la misma composición repetida, el mismo peso en todo, títulos que sólo nombran un tema, tarjetas con ícono, adornos (degradados, sombras, emojis, kickers), gráficos con el aspecto por omisión de Office y frases hechas («no se trata de X, sino de Y», tríadas, «cabe destacar»). Esta skill evita esas causas desde el diseño y las comprueba al final, sobre el archivo y sobre el render.

El resultado es siempre **editable**: títulos en su marcador, gráficos, tablas y diagramas nativos, colores y fuentes del tema, idioma correcto y notas del orador. Una presentación hecha como imágenes no se puede corregir y su texto sale con errores; no se hace así.

## Qué se entrega

Cuando se crea o rediseña un mazo (en una revisión, un guion o un ajuste puntual, entrega sólo lo pedido):

1. `*.pptx` editable: láminas principales con notas habladas y, si se piden, láminas de respaldo ocultas.
2. `*.pdf` exportado de esa misma versión (con el respaldo visible, o sin él si así se acuerda).
3. Un registro breve de verificación: avisos del verificador revisados, excepciones con su razón, lo que queda pendiente para el usuario (ensayo, prueba en sala).

## Antes de empezar: lo que hay que saber

Pregunta sólo lo que no puedas deducir del contexto o de los archivos, y no frenes por lo que tiene un valor razonable por omisión.

- **Público y propósito**: quién escucha y qué debe entender o decidir al final.
- **Uso**: en vivo con orador (poco texto, explicación en las notas) o autónomo para leer (más contexto en pantalla).
- **Duración** y si incluye preguntas.
- **Idioma** y variante (`es-CL`, `es-ES`, `en-US`…): fija ortografía, comillas, decimales e idioma del archivo.
- **Marca**: plantilla institucional, logo, colores o tipografía obligatorios. Lo institucional se usa tal cual; no es «adorno».
- **Fuente del contenido**: documento, datos, informe. Las cifras salen de ahí y de ningún otro lado.
- **Textos literales** que no se pueden reescribir (título oficial, pregunta, objetivo, citas).
- **Sala**: tamaño de pantalla y distancia de la última fila, si se conocen.

## Dos caminos

- **Corto** (hasta unas 8 láminas, o cuando el usuario quiere algo rápido): una sola pasada con plan, producción, verificación y cierre. El estilo sale de la ficha de ejemplo o de la marca.
- **Completo** (presentaciones importantes, defensas, más de 10 minutos): por etapas, y **cada etapa termina con una decisión del usuario** antes de seguir. Ver `references/proceso.md`.

Si hay varios agentes disponibles (Herdr, subagentes), el reparto que funcionó está en `references/coordinacion.md`. La skill funciona igual con un solo agente.

## Flujo

Los scripts están en `scripts/` de esta skill; en los comandos de abajo, antepón la ruta de la skill y usa las rutas de los archivos del proyecto. Requieren Python 3 con `python-pptx`, `lxml`, `Pillow` y `pypdf`. El render y el cierre usan PowerPoint por COM (Windows, PowerPoint instalado y `pywin32`) o, como alternativa, LibreOffice con `pymupdf` o `pdftoppm`. `python scripts/renderizar.py --diagnosticar` dice qué motores hay. Cada script tiene `--help`.

### 1. Ficha de estilo y plantilla

Copia `assets/ficha_ejemplo.json` a la carpeta de trabajo y ajústala: idioma, fuentes (una sola familia), colores del tema por **rol** (texto, estructura, acento, texto secundario, línea, fondo suave), tamaños, retícula, límites y duración. Comprueba el contraste de cada color que vaya a llevar texto (`python scripts/pptx_kit.py contraste 17476E FFFFFF`). La paleta de ejemplo es neutra; no es una recomendación para todo.

```bash
python scripts/crear_plantilla.py ficha.json plantilla.pptx
```

Si el usuario tiene una plantilla institucional, lleva a la ficha sus colores y fuentes y conserva sus activos (logo, fondos) tal cual, sin redibujarlos. `pptx_kit.py` necesita una plantilla con los layouts Portada, Interior, Respaldo y Cierre y el tamaño de la ficha: lo más simple es pasar el logo y el fondo de portada a la ficha (`marca`) y generar la plantilla con `crear_plantilla.py`; si no, adapta los layouts de la institucional a esos nombres y marcadores.

### 2. Inventario y plan, antes de dibujar

Una tabla con una fila por lámina: **mensaje** (el título, como afirmación), **evidencia** que lo sostiene (cifra, gráfico, diagrama, ejemplo, cita), **forma** que sale de esa evidencia, qué va a la **voz** (notas), qué va al **respaldo** y qué se **omite**, y los **segundos**. Clasificar el material así evita meterlo todo en pantalla.

Lee los títulos seguidos: deben contar la historia por sí solos. Distingue lo que ya existe de lo que se propone y de lo pendiente, y rotula «hipotético» todo ejemplo inventado. En el camino completo basta, antes del estilo, un plan breve que identifique las láminas difíciles; el plan completo con sus tiempos se cierra después de elegir la dirección y antes de producir el resto.

### 3. Estilo (sólo en el camino completo o si el usuario lo pide)

Prepara 2 o 3 direcciones que se distingan por **cómo organizan la información** (ancho completo con la evidencia dominante, evidencia con lectura guiada al costado, capas o particiones…), no por el color, y aplícalas a las **mismas** láminas reales más difíciles (una cifra con su gráfico, una cronología, un diagrama de proceso). Muéstralas renderizadas lado a lado y deja que el usuario elija o combine. Registra la elección en la ficha.

### 4. Producción

Genera el mazo con `scripts/pptx_kit.py`: una función por lámina, colores sólo por rol, títulos en el marcador, objetos nativos y nombres de forma con prefijo (`ev_` para rótulos de evidencia, `fuente_`/`credito_` para créditos, `literal_` para textos literales). Todo dato que aparezca en más de un lugar (una cifra, un hito, una fecha) sale de **una sola fuente** de datos, nunca copiado a mano. `scripts/ejemplo_demo.py` muestra el patrón completo. El generador vive en la carpeta del proyecto e importa el kit así:

```python
import sys; sys.path.insert(0, r"<ruta de la skill>/scripts")
from crear_plantilla import crear_plantilla
from pptx_kit import Kit
```

Las primitivas son `texto`, `credito`, `forma`, `nodo`, `flecha`/`linea` (ancladas a formas), `anotar` (a una forma con `desde` o a un punto de un gráfico con `hacia`), `barras`, `tabla` y `gantt`; para lo que no cubren, se dibuja con `forma` y `texto` en el generador. El plan de la tabla anterior tiene su plantilla en `references/proceso.md`.

### 5. Verificación: archivo y render

```bash
python scripts/verificar.py mazo.pptx --ficha ficha.json          # --json informe.json para guardarlo
python scripts/renderizar.py renders/ mazo.pptx                  # varios mazos: comparación lado a lado
```

`verificar.py` da **errores** (corregir o justificar) y **avisos** (revisar uno por uno; muchos serán aceptables). No ve todo: solapes finos, rótulos que flotan, ritmo entre láminas y si un título se sostiene en su evidencia sólo se ven mirando. **Abre la hoja de contactos y cada PNG** y revisa con `references/verificacion.md`. Corrige en el generador y repite; no edites a mano el PPTX generado, porque el siguiente ciclo borraría el arreglo.

### 6. Cierre

```bash
python scripts/finalizar.py mazo.pptx final.pptx final.pdf --sin-respaldo final_sin_respaldo.pdf --ficha ficha.json
```

Con PowerPoint guarda el PPTX con las fuentes **completas** incrustadas (no subconjunto), devuelve el idioma que PowerPoint reescribe en los gráficos y exporta un PDF por apertura. Sin PowerPoint, exporta el PDF con LibreOffice y avisa que el PPTX queda sin fuentes incrustadas. Usa rutas distintas para el origen y cada salida: el cierre reemplaza las salidas que ya existan. Después vuelve a renderizar el **final** y revisa ese PDF, no uno anterior. Para auditar un par ya exportado sin abrir PowerPoint: `python scripts/finalizar.py --solo-verificar final.pptx final.pdf`.

Termina con un resumen al usuario: qué se entregó, qué avisos se aceptaron y por qué, y qué le toca a él (ensayar con cronómetro, probar en la sala, revisar la vista del moderador).

## Lo que más delata una presentación genérica

Son prohibiciones por omisión. Una excepción vale si el contenido de esa lámina la exige, y se anota. Que una plantilla, otra skill o un generador lo haga así no es razón. El detalle, con el «en su lugar» de cada una y sus fuentes, está en `references/reglas.md`.

1. **Molde repetido.** La forma de cada lámina sale de su contenido (cifra con gráfico, secuencia, comparación, cronología, definición con ejemplo). Tres láminas seguidas con la misma composición sólo si la comparación es deliberada.
2. **Todo en tabla o en dos columnas de texto.** La tabla es para comparar varios atributos de varias cosas; dos columnas, para un contraste real.
3. **Mismo peso en todo.** Un elemento dominante por lámina (la evidencia); lo demás, subordinado por tamaño, peso y color.
4. **Títulos que nombran un tema** («Metodología», «Resultados») **o preguntas indirectas.** En las láminas que argumentan, el título es una oración que afirma el mensaje, de una o dos líneas. Portada, divisores, literales y respaldo pueden llevar títulos de función.
5. **Frase destacada al pie** para «cerrar» la lámina. La conclusión va en el título; al pie sólo la fuente y el número.
6. **Tarjetas iguales con ícono, título y texto**, tarjetas dentro de tarjetas, cifras gigantes con tarjetas de apoyo.
7. **Adornos de generador**: kickers sobre el título, subtítulos por costumbre, numeración decorativa (01, 02), degradados, sombras, vidrio, rectángulos redondeados con sombra, bordes laterales de color, líneas bajo el título, emojis, íconos en círculos, flechas Unicode como iconografía, fotos de banco y robots/cerebros/redes luminosas.
8. **Imágenes generadas por IA para datos, procesos o texto**, y láminas completas como imagen.
9. **Demasiado texto.** En una presentación en vivo, unas 40 palabras de cuerpo como máximo (`limites.palabras_cuerpo` de la ficha); lo demás va a las notas o al respaldo. Sin viñetas por defecto.
10. **Texto pequeño o con poco contraste.** Los mínimos salen de la ficha; por omisión, nada que el público deba leer bajo 18 pt (incluidos ejes, rótulos y leyendas) y contraste de al menos 4,5:1 sobre su fondo real.
11. **Color por estética.** Cada color tiene una función (estructura, acento único, texto secundario); todo lo demás en el color de texto.
12. **Más de una familia tipográfica**, Title Case en español, mayúsculas sostenidas, títulos con punto final, negrita repartida.
13. **Gráficos con el aspecto por omisión**: título automático, leyenda de una sola serie, cuadrícula densa, 3D. Etiquetas directas, ejes mínimos, colores del tema; barras con eje desde cero.
14. **Diagramas de cajas genéricas con flechas en todas direcciones o SmartArt.** La forma sigue la secuencia real; flechas ancladas que no crucen texto.
15. **Cifras sin definición, período y fuente**, o ejemplos inventados que parecen reales.
16. **Cerrar con «Muchas gracias»** a secas. La última lámina queda proyectada durante las preguntas: que muestre la síntesis (qué se propone o concluye y qué falta). El agradecimiento se dice.

## Redacción y notas

El detalle en español e inglés está en `references/redaccion.md`. Lo esencial:

- Sujeto, verbo y dato. Fuera las fórmulas de contraste armado, las tríadas por inercia, las palabras comodín («clave», «crucial», «robusto», «potenciar», *delve*, *leverage*), los conectores de relleno, los títulos con dos puntos y las preguntas retóricas, el tono publicitario y los gerundios encadenados.
- Las **notas no leen la lámina**: dicen qué debe entender el público, qué señalar en la evidencia y cómo pasar a la siguiente. Nada de «En esta lámina veremos…».
- **Tiempo**: lo estima `verificar.py` con la fórmula de `references/redaccion.md` (palabras habladas de las láminas visibles, palabras por minuto y cambios de lámina de la ficha; por omisión 120 ppm y 1,5 min de margen). El ensayo con cronómetro lo confirma.
- **Preguntas previsibles**: respuestas breves que empiezan por la contestación y remiten a la lámina o al respaldo exacto; van en las notas del cierre, fuera del tiempo.
- Respeta la ortografía del idioma: en español, comillas angulares « », coma decimal y mayúscula sólo inicial.

## Técnica que evita sorpresas

El detalle y sus soluciones está en `references/tecnica_pptx.md`. Las trampas que más cuestan:

- Títulos siempre en el **marcador** del layout (accesibilidad, esquema, posición fija), nunca en cuadros sueltos.
- Colores y fuentes **del tema**, no fijos: así un cambio de tema o de acento no rompe el mazo.
- Gráficos de barras de python-pptx: `invert_if_negative = False` y `has_title = False`; si no, PowerPoint congela el color de la serie al guardar.
- Idioma: python-pptx deja `en-US`; hay que fijar `lang` en cada texto y `c:lang` en cada gráfico, y PowerPoint lo vuelve a cambiar al guardar (`finalizar.py` lo repone).
- Sin autoajuste que achique la letra: se acorta el texto o se divide la lámina.
- Fuentes incrustadas **completas** sólo con PowerPoint (`saveSubsetFonts="0"`); python-pptx y LibreOffice no las incrustan.
- PDF por COM: un `SaveCopyAs(…, 32)` por apertura; para incluir el respaldo oculto, mostrarlo sólo en memoria.
- Un solo proceso usa PowerPoint a la vez.

## Lo que no hace esta skill

- No inventa cifras, resultados ni compromisos que no estén en la fuente. Si falta un dato, lo dice.
- No presenta propuestas como resultados ni una revisión técnica como aprobación de nadie.
- No cambia textos literales, aunque sean largos o usen palabras que aquí se desaconsejan.
- No convierte HTML a PPTX ni entrega láminas como imágenes cuando se espera un archivo editable.
