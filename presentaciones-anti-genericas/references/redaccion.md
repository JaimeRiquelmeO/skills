# Redacción, notas y guion

Vale para el texto de las láminas y para las notas del orador. Las listas de palabras que usa `verificar.py` están en `assets/idiomas/<idioma>.json`; aquí está el criterio para juzgarlas. Una coincidencia es un aviso, no un error: se lee en contexto y se conserva si dice algo preciso.

## Contenido

- [Principio](#principio)
- [Tics que suenan a IA](#tics-que-suenan-a-ia)
- [Títulos que afirman](#títulos-que-afirman)
- [Convenciones por idioma](#convenciones-por-idioma)
- [Notas del orador](#notas-del-orador)
- [Tiempo](#tiempo)
- [Preguntas previsibles](#preguntas-previsibles)
- [Fuentes](#fuentes)

## Principio

Sujeto, verbo y dato. Cada frase dice quién hace qué, o qué muestra la evidencia. Las cadenas de sustantivos y las promesas vagas son lo que más delata un texto generado (los modelos escriben más nominalizado y rígido que las personas, en español y en inglés).

- «Comprobación integral de los registros» → «El equipo comprobó 24 registros».
- *"Comprehensive records verification"* → *"The team checked 24 records."*

Usa la cifra sólo si tiene fuente. Conserva los términos técnicos del área y los textos literales.

## Tics que suenan a IA

1. **Contraste armado**: «No se trata de X, sino de Y», «no solo X, sino también Y», «más que X, es Y»; *"It's not just X, it's Y"*, *"not only… but also"*. Pregunta qué distinción aporta evidencia; si ninguna, di Y directamente. Se conservan los contrastes que el contenido exige.
2. **Tríadas por inercia**: «preciso, escalable y explicable»; todas las láminas con exactamente tres puntos paralelos. Cada elemento de una enumeración necesita contenido propio. Se conservan las enumeraciones reales (tres años, tres grupos).
3. **Palabras comodín**: en español «clave» como adjetivo, crucial, fundamental, esencial, integral, potenciar, aprovechar, impulsar, transformar, innovador, sinergia, holístico, robusto, desafío, «toma de decisiones», «significativo» fuera de su sentido estadístico; en inglés *delve, leverage, unlock, harness, robust, seamless, crucial, pivotal, landscape, realm, tapestry, game-changer, cutting-edge, actionable insights*. *En su lugar:* qué hace o qué muestra la cosa.
4. **Fórmulas de relleno**: «cabe destacar», «es importante señalar», «en el marco de», «en resumen», «en conclusión», «sin duda», «en un mundo cada vez más…»; *"it is important to note that"*, *"in today's fast-paced world"*, *"in conclusion"*, *"let's dive in"*. Se borran: la frase funciona sin ellas.
5. **Títulos con dos puntos** del tipo «Datos: la base de todo» y **preguntas retóricas encadenadas** («¿Por qué importa?»). *En su lugar:* una afirmación específica.
6. **Tono publicitario**: exclamaciones, superlativos («el más completo»), adjetivos de propaganda («revolucionario»), promesas. También los giros defensivos y las repeticiones.
7. **Gerundio de posterioridad y «, lo que permite…»**: «se integran las fuentes, permitiendo seleccionar». *En su lugar:* dos oraciones, o una coordinada con «y».
8. **Anglicismos innecesarios** en español (*insight*, *framework*, *pipeline*, *dashboard*) cuando hay término propio. Los técnicos del área se mantienen.
9. **Raya (—) como recurso de estilo y datos encadenados con «·»**. En español la raya tiene usos propios (incisos); como muletilla de énfasis delata. En listas de datos, coma o punto.
10. **Repetición entre títulos consecutivos o entre la lámina y sus notas.** Lee los títulos seguidos y las notas con la lámina abierta.

## Títulos que afirman

- Una oración, una o dos líneas, unas 8 a 14 palabras, sin punto final.
- Dice lo que la evidencia de la lámina permite afirmar; nada más. Prueba: leyendo sólo el título, alguien debe poder señalar qué dato, comparación o paso lo sostiene.
- Si el resultado no existe aún, el título describe el plan: «El piloto comparará los tiempos de espera de ambos turnos», no «El turno de tarde redujo la espera».
- Leídos en secuencia, los títulos cuentan la presentación completa.
- Títulos de función (sin afirmación) sólo en portada, divisores, pregunta u objetivo literales, agradecimientos y respaldo.

## Convenciones por idioma

| | Español | Inglés |
| --- | --- | --- |
| Mayúsculas en títulos | Sólo inicial y nombres propios | Sentence case por omisión; Title Case si la marca lo exige |
| Comillas | Angulares « », luego “ ” | “ ” (EE. UU.) o ‘ ’ (RU) |
| Decimales y miles | Coma decimal (0,05); punto o espacio fino en miles según la norma local | Punto decimal; coma en miles |
| Rangos | 2019–2025 con raya corta (–) | 2019–2025 |
| Idioma del archivo | `es-CL`, `es-ES`, `es-MX`… en todo el texto y los gráficos | `en-US`, `en-GB`… |

## Notas del orador

- **No leen la lámina.** Explican, dan el ejemplo, señalan qué mirar en la evidencia y llevan la transición a la siguiente.
- Van en el **panel de notas**, nunca en cuadros de texto de la lámina.
- Nada de notas genéricas («En esta lámina veremos…», «Como podemos observar…»).
- Por lámina de evidencia, unas 60 a 140 palabras, según el tiempo asignado en el plan. Si el usuario quiere guion completo, frases pronunciables; las acotaciones (qué señalar, cuándo avanzar) entre corchetes, que no se cuentan como habla.
- Se leen en voz alta con la lámina abierta y se quitan las frases que sólo duplican la pantalla.

## Tiempo

- Se mide sólo lo **hablado en las láminas principales**: notas sin acotaciones, sin respaldo y sin las respuestas preparadas.
- Segundos estimados = 60 × palabras habladas ÷ palabras por minuto + (láminas visibles − 1) × segundos por cambio. Es la fórmula de `verificar.py`; las pausas y demostraciones que no estén en las notas se suman a mano.
- Tasas publicadas entre unas 100 y 160 palabras por minuto. Por omisión, 120; mejor medir al orador con un tramo representativo y poner su tasa en la ficha (`guion.palabras_por_minuto`).
- El total debe caber en `guion.duracion_min` menos `guion.margen_min` (por omisión 1,5). Si las preguntas caen dentro del turno, fija `duracion_min` en los minutos que quedan para exponer después de descontarlas, una sola vez. Ejemplo: a 120 ppm, 1.080 palabras son 9 minutos; con 16 láminas y 2 s por cambio se suman 30 s.
- La estimación no reemplaza el **ensayo con cronómetro**, de principio a fin, con marcas por sección.

## Preguntas previsibles

- Para cada decisión discutible, una respuesta breve que **empieza por la contestación** y remite a la lámina o al respaldo exacto.
- Incluye las definiciones de los conceptos centrales, la comparación base, los límites de la evidencia y lo que falta.
- Van en las notas de la lámina de cierre, separadas del guion con una línea aparte que diga «Respuestas preparadas» (en inglés, «Prepared answers»). `verificar.py` deja fuera del tiempo todo lo que sigue a ese encabezado.
- Las tablas largas para consulta van al respaldo, no a las notas.

## Fuentes

- Rigidez y nominalización en textos generados en español: <https://dialnet.unirioja.es/servlet/articulo?codigo=10972020>
- Rasgos gramaticales de modelos ajustados por instrucciones (inglés): <https://arxiv.org/html/2410.16107v2>
- Aumento de *delves* y *underscores* en resúmenes biomédicos: <https://arxiv.org/html/2406.07016v4>
- Lenguaje claro en español: <https://www.gub.uy/ayuda/comunicacion/publicaciones/guia-lenguaje-claro/pautas-para-redaccion-clara/preferir-voz-activa>
- Plain Language, Australian Government Style Manual: <https://www.stylemanual.gov.au/style-manual-resources/quick-guides/quick-guide-plain-language>
- Aserción–evidencia aplicada a diapositivas científicas: <https://catalyst.harvard.edu/writing-communication-center/visualize-science/slides>
- Notas y ensayo: <https://www.uow.edu.au/student/support-services/academic-skills/online-resources/assessments/presentations/>
- Ritmo y ensayo: <https://my.uq.edu.au/information-and-services/student-support/study-skills-and-learning-advice/study-skills-and-learning-advice-overview/presentation-skills?p=2>, <https://students.unimelb.edu.au/academic-skills/communication-skills-study-assessment/oral-assessments/speaking-clearly>
- Preguntas: <https://uniskills.library.curtin.edu.au/study/presentations/delivering/>
