#!/usr/bin/env python3
"""
Fase 1B del POC Inventor + MCP — primer parámetro maestro real.

Enlaza la restricción Coincidencia:48 (Offset = 3100 mm, posición del
tercer caballete) a un parámetro de usuario llamado
`posicion_caballete_3`, sin cambiar su valor: el modelo no se mueve.

Después, con --valor, cambia el parámetro desde código y reconstruye,
para ver el caballete moverse en pantalla:

    python fase1b_enlazar_parametro.py              # solo enlaza (3100 mm)
    python fase1b_enlazar_parametro.py --valor 3200 # mueve a 3200 mm
    python fase1b_enlazar_parametro.py --valor 3100 # vuelve a su sitio

No guarda el documento. Cierra sin guardar para dejarlo todo intacto.
"""

import argparse
import sys

RESTRICCION = "Coincidencia:48"
PARAMETRO = "posicion_caballete_3"
VALOR_ORIGINAL = 3100


def conectar():
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        print("Falta pywin32. Instálalo con:  pip install pywin32")
        sys.exit(1)

    pythoncom.CoInitialize()
    try:
        return win32com.client.GetActiveObject("Inventor.Application")
    except Exception:
        print("No hay ningún Inventor abierto. Ábrelo con tu multilift y reintenta.")
        sys.exit(1)


def buscar_restriccion(documento):
    restricciones = documento.ComponentDefinition.Constraints
    for i in range(1, restricciones.Count + 1):
        r = restricciones.Item(i)
        if r.Name == RESTRICCION:
            return r
    return None


def buscar_o_crear_parametro(documento):
    parametros = documento.ComponentDefinition.Parameters.UserParameters
    for i in range(1, parametros.Count + 1):
        if parametros.Item(i).Name == PARAMETRO:
            return parametros.Item(i)
    return parametros.AddByExpression(PARAMETRO, f"{VALOR_ORIGINAL} mm", "mm")


def main() -> None:
    parser = argparse.ArgumentParser(description="Fase 1B: enlazar parámetro maestro")
    parser.add_argument(
        "--valor",
        type=float,
        default=None,
        help="nuevo valor en mm para posicion_caballete_3",
    )
    args = parser.parse_args()

    app = conectar()
    documento = app.ActiveDocument
    if documento is None:
        print("Inventor abierto pero sin documento activo. Abre el multilift.")
        return

    restriccion = buscar_restriccion(documento)
    if restriccion is None:
        print(f"No se encontró la restricción {RESTRICCION}.")
        print("¿Cambió el ensamble desde la Fase 1? Vuelve a listar restricciones.")
        return

    print(f"Restricción encontrada: {RESTRICCION}, Offset = {restriccion.Offset.Expression}")

    parametro = buscar_o_crear_parametro(documento)
    print(f"Parámetro: {PARAMETRO} = {parametro.Expression}")

    # Enlazar: el Offset deja de ser un número suelto y pasa a obedecer
    # al parámetro. Como el valor es el mismo, el modelo no se mueve.
    if restriccion.Offset.Expression != PARAMETRO:
        restriccion.Offset.Expression = PARAMETRO
        documento.Update()
        print(f"Enlazado: {RESTRICCION}.Offset ahora obedece a {PARAMETRO}.")
    else:
        print("Ya estaba enlazado.")

    if args.valor is not None:
        parametro.Expression = f"{args.valor:g} mm"
        documento.Update()
        print(f"Valor cambiado desde código: {PARAMETRO} = {parametro.Expression}")
        print("Mira el tercer caballete en pantalla: debe haberse movido.")
        if args.valor != VALOR_ORIGINAL:
            print(f"Para volver:  python fase1b_enlazar_parametro.py --valor {VALOR_ORIGINAL}")

    print("\nNo se ha guardado nada: cierra sin guardar y todo queda intacto.")


if __name__ == "__main__":
    main()
