"""Genera seis láminas editables con datos ficticios, sin COM.

Uso: python ejemplo_demo.py [ficha.json] [salida.pptx]
La plantilla intermedia se genera en memoria con la misma ficha.
"""
from __future__ import annotations

import argparse
from io import BytesIO
from pathlib import Path

from crear_plantilla import crear_plantilla
from pptx_kit import Kit


def crear_demo(ficha, salida):
    plantilla = BytesIO()
    crear_plantilla(ficha, plantilla)
    plantilla.seek(0)
    kit = Kit(ficha, plantilla)
    x, y, w, h = kit.zona_util
    turnos = (("Mañana", 18, 9), ("Mediodía", 18, 11), ("Tarde", 18, 6))

    def rect(u, v, ancho, alto):
        return x + w * u, y + h * v, w * ancho, h * alto

    s = kit.portada("Cómo medir la espera en una biblioteca", "Ejemplo hipotético con datos ficticios")
    kit.notas(s, "Voy a mostrar cómo se podría medir la espera en una biblioteca municipal. "
              "Todos los datos son ficticios. La idea es definir una unidad que cualquiera pueda registrar "
              "y mostrar qué decisiones se podrían revisar después de un piloto. "
              "Primero veremos una comparación de ejemplo. Después recorreremos el registro y el calendario "
              "del piloto, y cerraré con una tabla para consultar los valores.")

    s = kit.interior("El turno de tarde registra seis minutos de espera")
    minimo = min(fila[2] for fila in turnos)
    kit.texto(s, *rect(0, .20, .28, .24), f"{minimo:g} min", tam=kit.tamanos["titulo"] * 2.1,
              rol="texto_estructura", titular=True, nombre="ev_cifra")
    kit.texto(s, *rect(0, .48, .28, .18), "Mediana del turno de tarde", tam=kit.tamanos["rotulo"],
              nombre="ev_unidad")
    kit.barras(s, *rect(.33, .04, .67, .78), [f[0] for f in turnos], [f[2] for f in turnos],
               resaltar={2: "acento"}, nombre_serie="Mediana (min)")
    kit.credito(s, "Datos hipotéticos. Espera mediana en minutos.")
    kit.notas(s, "El ejemplo usa la mediana de espera en minutos. Señalo primero la barra de tarde "
              "y luego las de mañana y mediodía. La cifra destacada sale del mismo conjunto de datos "
              "que el gráfico y la tabla. Cada turno tiene dieciocho registros simulados. "
              "La comparación sirve para practicar la lectura del indicador. En un piloto real habría "
              "que revisar la cobertura por día y por turno antes de interpretar una diferencia.")

    s = kit.interior("El registro sigue cada solicitud hasta su atención")
    etiquetas = (("Llegada", "Anotar hora"), ("Espera", "Conservar el registro"), ("Atención", "Cerrar la solicitud"))
    nodos = [kit.nodo(s, *rect(i * .36, .27, .28, .28), titulo, detalle, nombre=f"ev_nodo_{i+1}")
             for i, (titulo, detalle) in enumerate(etiquetas)]
    for i, (origen, destino) in enumerate(zip(nodos, nodos[1:]), start=1):
        kit.flecha(s, origen, 3, destino, 1, nombre=f"ev_flecha_{i}")
    kit.texto(s, *rect(0, .66, 1, .14), "La espera se calcula con las horas de llegada y atención.",
              nombre="ev_definicion_espera")
    kit.notas(s, "Voy a seguir una solicitud de izquierda a derecha. Al llegar se anota una hora. "
              "Si cambian los turnos mientras la persona espera, se conserva el registro inicial. "
              "Al comenzar la atención se anota la segunda hora y se cierra la solicitud. "
              "La resta produce los minutos de espera. Conviene ensayar primero con unos pocos registros "
              "para que todo el personal anote los dos momentos con el mismo criterio.")

    s = kit.interior("El piloto cabe en cuatro semanas de trabajo")
    datos = {
        "semanas": 4,
        "horas_semana": 8,
        "actividades": [
            {"nombre": "Preparación", "semanas": {"1": 8}},
            {"nombre": "Registro", "semanas": {"2": 8, "3": 8}},
            {"nombre": "Revisión", "semanas": {"3": 4, "4": 8}},
        ],
        "hitos": [{"semana": 1, "id": "Inicio"}, {"semana": 4, "id": "Cierre"}],
    }
    kit.gantt(s, *rect(0, .04, 1, .77), datos)
    kit.credito(s, "Calendario hipotético. La altura indica dedicación semanal.")
    kit.notas(s, "La primera semana servirá para preparar el registro y explicar el criterio al personal. "
              "Las dos siguientes se reservan para recoger casos. La última se dedica a la revisión. "
              "El tramo más delgado indica media dedicación durante la tercera semana. Los rombos "
              "marcan el inicio y el cierre. Este calendario es una propuesta de ejemplo. Su duración "
              "dependería de los turnos cubiertos y del número de registros incompletos.")

    s = kit.respaldo("La tabla reúne las cifras de cada turno")  # oculta: sólo sale en el PDF con respaldo
    kit.tabla(s, x, y + h * .12, w, [("Turno", "Registros", "Mediana (min)"),
                                     *[(turno, str(n), f"{minutos:g}") for turno, n, minutos in turnos]])
    kit.credito(s, "Datos hipotéticos del ejemplo de espera.")
    kit.notas(s, "Esta tabla permite consultar los valores exactos que se dibujaron en las barras. "
              "En cada fila se indica el turno, el número de registros ficticios y la mediana. "
              "Tener el mismo número por turno facilita esta demostración. En una revisión real "
              "mostraríamos también cuántos registros quedaron incompletos. Si alguien pregunta "
              "por la escala, basta identificar el turno y leer el valor en minutos de la última columna.")

    s = kit.cierre("El piloto pondrá a prueba el registro común",
                   "Definir la espera, registrar ambos momentos y comprobar la cobertura.")
    kit.notas(s, "La siguiente decisión sería si el registro funciona de la misma forma en todos los turnos. "
              "Para tomarla, revisaría que cada solicitud tenga las dos horas y que la cobertura sea "
              "suficiente durante la semana. Con esa comprobación se puede decidir cómo ampliar el piloto. "
              "El gráfico y el calendario de esta presentación son ejemplos hipotéticos. "
              "Aquí quedan como referencia para describir el procedimiento y responder preguntas.")

    salida = Path(salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    kit.guardar(salida)
    return salida


def main():
    parser = argparse.ArgumentParser(description="Ejemplo de seis láminas con datos hipotéticos y notas, sin COM.")
    ejemplo = Path(__file__).resolve().parents[1] / "assets" / "ficha_ejemplo.json"
    parser.add_argument("ficha", type=Path, nargs="?", default=ejemplo, help="ficha JSON (por omisión, la de ejemplo)")
    parser.add_argument("salida", type=Path, nargs="?", default=Path("demo.pptx"), help="ruta del PPTX de ejemplo")
    args = parser.parse_args()
    try:
        salida = crear_demo(args.ficha, args.salida)
    except (OSError, ValueError, KeyError, TypeError) as exc:
        parser.exit(1, f"Error al generar el ejemplo: {exc}\n")
    print(f"Ejemplo guardado: {salida}")


if __name__ == "__main__":
    main()
