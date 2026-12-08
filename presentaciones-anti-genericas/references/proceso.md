# Proceso por etapas

Cómo pasar de un documento fuente (informe, tesis, artículo, propuesta) a un PPTX editable con notas y su PDF, sin que la presentación se vea genérica. Cada etapa termina con **una decisión del usuario**. El agente no la toma por él, ni presenta un consenso de agentes como aprobación del usuario.

Hay dos versiones:
- **Corta**, en una sola pasada: hasta unas 8 láminas, o cuando el usuario quiere algo rápido y el estilo ya lo dan la ficha de ejemplo o la marca.
- **Completa:** presentaciones importantes o evaluadas, defensas, más de 10 minutos, estilo abierto, o cuando la anterior «se veía de IA».

## Contenido

- [Antes de empezar: qué preguntar](#antes-de-empezar-qué-preguntar)
- [Versión completa](#versión-completa): etapas 0 a 6
- [Versión corta: una pasada](#versión-corta-una-pasada)
- [Plantillas](#plantillas): ficha en prosa, plan, inventario, fidelidad, excepciones
- [Lecciones de un caso real (ejemplo)](#lecciones-de-un-caso-real-ejemplo)

Las reglas están en `reglas.md` y `redaccion.md`, la técnica en `tecnica_pptx.md`, la lista final en `verificacion.md` y el reparto entre agentes en `coordinacion.md`.

## Antes de empezar: qué preguntar

Pregunta sólo lo que no se pueda deducir del material:

| Dato | Por qué importa | Dónde queda |
|---|---|---|
| Documento fuente y su versión | Todo lo que se diga sale de ahí | Registro de decisiones |
| Audiencia y propósito | Decide qué va en pantalla, qué en la voz y qué en el respaldo | Plan de contenido |
| Uso: en vivo o como PDF autónomo | En vivo, la explicación va a las notas; autónomo, la pantalla necesita más contexto | Ficha (`limites`) |
| Duración y si incluye preguntas | Presupuesto de palabras | Ficha (`guion`) |
| Sala, distancia y proyector, si se saben | Tamaños mínimos | Ficha (`tamanos_pt`) |
| Marca: logo, fondos, paleta y fuente institucionales | Marco fijo; se usa tal cual, sin recolorear ni estirar | Ficha (`marca`, `tema`, `fuentes`) |
| Idioma y convenciones (decimales, comillas) | Verificador, idioma del PPTX | Ficha (`idioma`) |
| Textos literales (título, pregunta, objetivo, citas) | Se copian sin tocar, aunque contradigan una regla de redacción | Ficha (`literales`) |
| Presentación anterior y comentarios recibidos | Diagnóstico de la etapa 0 | Registro de decisiones |

Parte de `assets/ficha_ejemplo.json`. Copia la ficha al proyecto y ajústala: es el único lugar donde viven la marca, la paleta, la fuente y el idioma.

## Versión completa

### Etapa 0. Diagnóstico y reglas del proyecto

1. Si hay una presentación anterior:
   - pásale `scripts/verificar.py` y `scripts/renderizar.py`, y mira su hoja de contactos;
   - cuenta los moldes: láminas con la misma composición, títulos que son temas o preguntas, frases destacadas al pie, tablas y dos columnas, densidad pareja;
   - anota los comentarios de quien la evaluó.

   *(Ejemplo: en un caso real, 8 de 19 láminas eran tablas y 11 cerraban con una frase en negrita al pie; ese molde fue lo que más delató la generación automática.)*
2. Lee `references/reglas.md` y `references/redaccion.md` y marca las reglas que el proyecto necesita precisar: umbrales, palabras propias del campo que no son comodines, convenciones de la institución.
3. No generes láminas completas como imagen para «ver ideas». No son editables y el texto sale con errores.

**Decide el usuario:**
- los criterios dudosos de las reglas;
- el marco de marca (qué elementos institucionales van y dónde);
- la fuente y los literales.

Se anotan en el registro de decisiones.

### Etapa 1. Herramientas (sólo si hace falta)

La ruta por omisión es python-pptx sobre una plantilla creada con `scripts/crear_plantilla.py`, y el cierre con `scripts/finalizar.py` (ver `references/tecnica_pptx.md`). Esta etapa se hace sólo si:
- el entorno no tiene PowerPoint ni LibreOffice;
- la presentación necesita algo que el kit no cubre, como gráficos poco comunes, ecuaciones o vídeo;
- el usuario quiere evaluar otra herramienta.

**Piloto:** con datos ficticios, genera las cuatro láminas más difíciles:
- una cifra con gráfico nativo;
- una cronología;
- un flujo con conectores anclados;
- un respaldo oculto con tabla y notas.

Después ábrelas en PowerPoint y comprueba que:
- «Editar datos» funciona;
- al mover un nodo, las flechas lo siguen;
- un cambio de acento del tema llega al gráfico;
- las notas aparecen en la Vista del moderador;
- el PDF sale con y sin respaldo, con las fuentes incrustadas.

**Decide el usuario:** la herramienta, y si autoriza instalar algo, dónde y con qué cuentas.

### Etapa 2. Estilo con direcciones comparadas

1. Crea la plantilla desde la ficha (`crear_plantilla.py ficha.json plantilla.pptx`) y renderízala.
2. Elige **las mismas tres láminas reales** para todas las direcciones, las que más exigen al diseño: por ejemplo, una cifra, una cronología y un proceso. Sus datos van en un JSON común, sin cifras nuevas.
3. Prepara **dos o tres direcciones que difieran en cómo organizan la información**, no en el color ni en la fuente. Por ejemplo:
   - **Una evidencia por lámina:** un solo objeto ocupa la zona útil y la explicación va a las notas.
   - **Evidencia con lectura guiada:** la evidencia en unos dos tercios y dos o tres anotaciones cortas, cada una ligada visiblemente a la parte que comenta.
   - **Un diagrama que vuelve:** un esquema del proceso como hilo, que reaparece en forma compacta para decir dónde estamos. Sólo vale si informa; si no, es adorno.
4. Cada dirección entrega su generador, la salida del verificador con 0 errores y una ficha en prosa (plantilla A).
5. Renderiza las tres direcciones en una hoja comparativa. Un revisor que no produjo ninguna las audita frente a las reglas y la fuente.

**Decide el usuario:** la dirección, o una combinación. *(Ejemplo: una dirección como base, con dos láminas tomadas de otra.)* El resultado es la ficha de estilo final: el JSON más la prosa.

### Etapa 3. Plan de contenido lámina por lámina

El contenido se decide antes de dibujar el resto.
1. **Inventario** (plantilla C): cada apartado del documento y cada requisito de la pauta, si la hay, va a pantalla, voz, respaldo u omisión, con su motivo.
2. **Narrativa:**
   - primero el contexto (quién usaría la información y qué dificultad tiene), después la pregunta;
   - los conceptos centrales se definen con un ejemplo;
   - la línea base y el criterio de evaluación quedan en el cuerpo, no sólo en el respaldo.
3. **Preguntas previsibles:** su respuesta breve y dónde se apoya (lámina o respaldo).
4. **Tabla de fidelidad** (plantilla D): cada cifra y afirmación delicada, con la formulación fiel, lo que hay que evitar decir y su línea en la fuente. Se escribe **antes** de producir.
5. **Presupuesto del guion:** la fórmula de `redaccion.md` («Tiempo»), despejada: `palabras = (duración − margen − preguntas dentro del turno) × ppm − cambios × segundos_por_cambio × ppm / 60`, con cambios = láminas visibles − 1. Se reparte por lámina.

   *(Ejemplo: 15 min con 1,5 de margen, a 120 ppm y 2 s por cambio en 16 láminas (15 cambios), dan unas 1.560 palabras; se planificaron 1.450 para tener holgura a 112 ppm.)*
6. **Plan** (plantilla B): una fila por lámina, con título-afirmación, evidencia y su forma, texto en pantalla, segundos, palabras de notas, fuente y respaldo.

**Decide el usuario:** el plan. Desde aquí, un cambio de contenido vuelve al plan; no se improvisa en la producción.

### Etapa 4. Producción

1. Los textos y cifras que aparecen en más de un lugar van en `datos.json`; las notas, en `guion.json` con una clave por lámina.
2. Cada lámina sale de una función con el identificador del plan. Usa `scripts/pptx_kit.py`: título en el marcador, colores por rol, gráficos nativos, conectores anclados.
3. El ciclo es: generar, `verificar.py` y `renderizar.py`, mirar la hoja de contactos y las láminas a tamaño real, y corregir. **0 errores del verificador no basta**: no ve todos los solapes, cortes, rótulos que flotan ni el ritmo entre láminas.
4. Las notas se escriben o revisan con los renders a la vista. No repiten la pantalla: explican, dan el ejemplo y llevan la transición.
5. Toda excepción a una regla va al registro (plantilla E).

### Etapa 5. Auditoría del render

La hace alguien que no produjo esas láminas, sobre una versión identificada por su huella (ver `references/coordinacion.md`):
- la lista de `references/verificacion.md`, lámina por lámina;
- la fidelidad frente a la tabla de la etapa 3;
- las notas frente a la pantalla, y el total hablado frente al presupuesto;
- el dictamen: CONFORME o NO CONFORME, con correcciones exactas («cambiar X por Y en la lámina n»).

**Decide el usuario:** qué correcciones se aplican y qué excepciones acepta.

### Etapa 6. Cierre

1. `finalizar.py`:
   - fuentes completas incrustadas en el PPTX;
   - PDF con respaldo y, si sirve, sin él;
   - idioma restaurado en los gráficos;
   - comprobación de las banderas de fuente y del número de páginas.
2. Un README breve con:
   - los archivos y la lista de láminas;
   - el guion con tiempos acumulados, redondeados una sola vez;
   - qué cifras son preliminares o hipotéticas;
   - cómo reexportar si se edita a mano.
3. Pendientes del usuario, que el agente no puede hacer por él:
   - ensayar con cronómetro;
   - revisar la Vista del moderador;
   - leer las láminas a la distancia de la sala;
   - probar una edición y un cambio de acento del tema en PowerPoint.

**Decide el usuario:** la entrega.

## Versión corta: una pasada

1. Pide los datos de la primera tabla, ajusta la ficha y crea la plantilla.
2. Si el estilo no está dado, prueba dos direcciones sobre **una** lámina difícil y deja que el usuario elija.
3. Escribe el plan (plantilla B) con la tabla de fidelidad integrada en la columna «Fuente». **Lo aprueba el usuario.**
4. Produce, verifica, renderiza y corrige en ciclos cortos.
5. Haz una pasada de auditoría separada de la producción, con la lista de `verificacion.md`. Si es posible, encárgasela a un subagente con contexto limpio que lea sólo los archivos.
6. Finaliza y entrega con la lista de pendientes. **El usuario aprueba la entrega.**

## Plantillas

### A. Ficha de estilo en prosa (complementa el JSON)

```markdown
# Ficha de estilo: <nombre>
- Principio: <una frase: cómo se organiza la información>
- Retícula: título en <rect>; zona útil <rect>; qué zonas no se usan
- Escala: título <pt>; cuerpo <pt>; rótulos, ejes e hitos <pt>; créditos <pt>
- Color por rol: texto, estructura, acento (cuándo y cuántos), qué roles no llevan texto
- Composición por tipo de lámina: evidencia / definición / literal / proceso / cronología / tabla de respaldo
- Tratamiento de objetos: gráficos, cronologías, diagramas, tablas
- Preliminar e hipotético: cómo se rotulan en pantalla
- Notas: qué llevan y extensión
- Dónde sirve mal esta dirección y qué se hace allí
- Excepciones pedidas
```

### B. Plan de contenido

| N.º | Id | Título (afirmación o función) | En pantalla (≤ 40 palabras) | Forma de la evidencia | s | Palabras de notas | Fuente | Respaldo |
|---|---|---|---|---|---|---|---|---|
| 2 | l02_contexto | *(ejemplo)* «Al planificar turnos hay que decidir qué registros mirar» | Quién decide; qué registro da la respuesta | Diagrama de actores | 50 | 95 | §1, l. 80–92 | r1 |

### C. Inventario

| Apartado o requisito (con líneas) | Destino | Motivo |
|---|---|---|
| *(ejemplo)* Estado del arte, l. 105–130 | Pantalla, 1 lámina; voz: dos antecedentes; respaldo: tabla | Justifica la elección del método |

Los destinos son: **pantalla**, **voz** (sólo notas), **respaldo** u **omitir**.

### D. Tabla de fidelidad

| Punto | Formulación fiel | Evitar | Fuente (archivo y línea) | Aparece en |
|---|---|---|---|---|
| *(ejemplo)* Cifra preliminar | «En un recuento preliminar, 12 de 30 sucursales registran los cinco indicadores» | «12 sucursales participan en el estudio» | informe, l. 210 | l09, notas l09, r1 |

La columna «Evitar» recoge las paráfrasis que cambian el sentido. *(Ejemplo: un mismo error de alcance reapareció en dos etapas porque esta tabla llegó tarde.)*

### E. Registro de excepciones y decisiones

| Fecha | Lámina | Regla o código | Qué se hace distinto | Por qué lo exige el contenido | Aprobó |
|---|---|---|---|---|---|
| *(ejemplo)* | l15 | Composición repetida | Dos cronologías seguidas | La comparación entre ambas es el mensaje | usuario |

Que una plantilla, una skill o un generador lo haga así no es razón para una excepción. Ninguna excepción altera los literales, los datos ni el alcance.

## Lecciones de un caso real (ejemplo)

- El molde repetido delató más que cualquier adorno: la forma de cada lámina debe salir de su contenido.
- Fijar las prohibiciones antes del estilo evitó discutir el gusto en cada ronda.
- Probar la técnica con datos ficticios antes de producir encontró las trampas (gráfico que pierde el tema, PDF sin láminas ocultas, idioma en inglés) cuando todavía eran baratas.
- Comparar direcciones sobre las mismas láminas reales hizo visible la diferencia de organización; sobre portadas no se ve.
- El guion se pasó en unas 120 palabras porque se escribió antes de ver los renders: conviene presupuestar por lámina y revisarlo con las imágenes.
- El cierre necesitó tres rondas para caber en tres líneas: las líneas se miden en el render, no en el texto.
