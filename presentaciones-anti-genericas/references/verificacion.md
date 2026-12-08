# Verificación antes de entregar

`verificar.py` revisa el archivo y `renderizar.py` produce las imágenes, pero muchas cosas sólo se ven mirando: el ritmo entre láminas, un rótulo que flota, si un título se sostiene en su evidencia. En una producción real el verificador daba cero errores y el PDF todavía tenía un título de cuatro líneas. Esta lista es la que se recorre al final, **sobre la versión que se entrega**.

## Cómo registrar

Por cada punto: *cumple*, *excepción justificada* o *pendiente*, con la evidencia y el número de lámina. Los avisos automáticos (palabras, adornos, coincidencias entre notas y láminas) se revisan uno por uno; no se «arreglan» en bloque. Un registro breve basta:

| Punto | Estado | Lámina | Evidencia o razón |
| --- | --- | --- | --- |

## La lista

### Secuencia (hoja de contactos)

1. ¿Se distingue cada lámina de las otras por su forma, sin una composición repetida más de dos veces seguidas salvo comparación deliberada?
2. ¿Los títulos leídos en orden cuentan la presentación? ¿Hay láminas duplicadas o que sobran?
3. ¿El respaldo (si lo hay) está oculto en el PPTX y numerado a continuación?

### Cada lámina, a tamaño real

4. ¿Cada título argumentativo afirma algo que su evidencia sostiene, ocupa como mucho dos líneas, no es una pregunta indirecta y está en la misma posición que los de su tipo?
5. ¿Hay un elemento dominante y el resto subordinado?
6. ¿Nada de frases destacadas al pie, subtítulos de costumbre, kickers, tarjetas iguales, números decorativos, íconos genéricos, degradados, sombras ni imágenes generadas para representar datos, procesos o texto? (Una ilustración generada aceptada por el usuario se registra como excepción.)
7. ¿Todo lo que el público lee (incluidos ejes, rótulos, semanas, hitos) mide al menos el mínimo de la ficha (18 pt por omisión) y los créditos al menos 12 pt?
8. ¿El contraste del texto es de al menos 4,5:1 sobre su fondo real (o la excepción de texto grande en portada y cierre), y el color nunca es la única señal?
9. ¿Cada color cumple su rol: la estructura, un solo acento por lámina, el resto en el color de texto?
10. ¿No hay texto cortado, desbordado, tapado ni solapado; flechas que crucen texto o recorran bordes; elementos fuera de la lámina o pegados al logo? (El aviso `SOLAPE` señala cajas con texto que se cruzan aunque las letras se vean separadas: se resuelve mirando el render.)
11. ¿Tildes, signos, comillas y decimales según el idioma? ¿Alguna fuente sustituida en el render?

### Fidelidad

12. ¿Cada cifra empírica tiene definición, período y fuente, y coincide con el material de origen? ¿Los ejemplos inventados dicen «hipotético» en la lámina?
13. ¿Se distingue lo que existe, lo que se propone y lo que falta? ¿Nada de resultados que no existen ni lenguaje causal sin sustento?
14. ¿Los textos literales están copiados tal cual?
15. ¿La comparación base y el criterio de evaluación (si los hay) están en el cuerpo?

### Redacción y notas

16. ¿Cada aparición de palabras comodín, fórmulas de relleno o contrastes armados (avisos del verificador) está revisada y justificada o corregida?
17. ¿Las notas no repiten la lámina, explican qué mirar y llevan a la siguiente?
18. ¿El guion hablado cabe en el tiempo con margen? ¿Las respuestas preparadas están separadas y fuera del recuento?
19. ¿Las notas del PPTX final son las del guion aprobado, en la lámina que corresponde? (Pasó: notas antiguas en 12 láminas con el guion corregido ya escrito.)

### Archivo

20. ¿Títulos en marcadores, colores y fuentes del tema (salvo activos de marca), sin autoajuste, gráficos sin título automático y con `invertIfNegative` en 0?
21. ¿Idioma correcto en todo el texto y los gráficos?
22. ¿Fuentes incrustadas completas en el PPTX final (si se cerró con PowerPoint), o advertencia al usuario si no?
23. ¿El PDF es de **esta** versión y se revisó renderizado? Registra la huella SHA-256 del PPTX del que se exportó y la del PDF, y coteja orden, títulos y número de páginas (todas, o sólo las visibles, según lo acordado).
24. ¿Reabriendo el PPTX en PowerPoint se puede editar un texto, un gráfico (Editar datos) y mover un nodo sin romper las flechas? (En una copia.)

### Lo que queda para el usuario

25. Ensayar con cronómetro, de principio a fin.
26. Probar en la sala o con la proporción equivalente: lo esencial se lee desde la última fila.
27. Revisar la Vista del moderador.
28. Si cambiará colores a mano, probar Diseño › Variantes › Colores en una copia.

## Errores que ya ocurrieron

- Auditar un PDF de una versión anterior al PPTX entregado.
- Integrar el PPTX y olvidar el cierre con fuentes incrustadas.
- Dar por buenas las notas sin extraerlas del archivo final.
- Confiar en el verificador para cosas que sólo se ven en el render (títulos de cuatro líneas, rótulos flotantes).
- Que un mismo agente produzca y verifique su propio trabajo.
