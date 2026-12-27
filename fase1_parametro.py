#!/usr/bin/env python3
"""
Fase 1 del POC Inventor + MCP — primera escritura controlada.

Hace tres cosas, en orden:
  1. Lista las restricciones y planos de trabajo del ensamble activo
     (solo lectura: nos dice qué cotas mandan hoy en el multilift).
  2. Crea un parámetro de usuario de prueba, `prueba_fase1`, si no existe.
  3. Cambia su valor de 250 mm a 300 mm desde código, reconstruye
     y lo vuelve a leer para verificar.

El parámetro de prueba NO está enlazado a ninguna geometría todavía:
es una escritura inofensiva para validar el canal antes de tocar
medidas reales. No guarda el documento: si cierras sin guardar,
el ensamble queda como estaba.

Uso (con Inventor abierto y el multilift activo):
    python fase1_parametro.py
"""

import sys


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


def listar_restricciones(documento) -> None:
    print("\n--- Restricciones del ensamble ---")
    try:
        restricciones = documento.ComponentDefinition.Constraints
    except Exception:
        print("No disponibles en este documento.")
        return

    print(f"Total: {restricciones.Count}")
    for i in range(1, restricciones.Count + 1):
        r = restricciones.Item(i)
        detalle = ""
        # Coincidencia/Nivelación tienen Offset; Ángulo tiene Angle.
        for atributo in ("Offset", "Angle"):
            try:
                valor = getattr(r, atributo)
                detalle = f"  {atributo} = {valor.Expression}"
                break
            except Exception:
                continue
        estado = "suprimida" if r.Suppressed else "activa"
        print(f"  - {r.Name}  [{estado}]{detalle}")


def listar_planos(documento) -> None:
    print("\n--- Planos de trabajo del ensamble ---")
    try:
        planos = documento.ComponentDefinition.WorkPlanes
    except Exception:
        print("No disponibles en este documento.")
        return

    for i in range(1, planos.Count + 1):
        plano = planos.Item(i)
        print(f"  - {plano.Name}")


def prueba_parametro(documento) -> None:
    print("\n--- Prueba de escritura: parámetro prueba_fase1 ---")
    parametros = documento.ComponentDefinition.Parameters.UserParameters

    parametro = None
    for i in range(1, parametros.Count + 1):
        if parametros.Item(i).Name == "prueba_fase1":
            parametro = parametros.Item(i)
            break

    if parametro is None:
        # AddByExpression(nombre, expresión, unidades)
        parametro = parametros.AddByExpression("prueba_fase1", "250 mm", "mm")
        print("Parámetro creado: prueba_fase1 = 250 mm")
    else:
        print(f"Parámetro ya existía: prueba_fase1 = {parametro.Expression}")

    parametro.Expression = "300 mm"
    documento.Update()
    print(f"Valor cambiado desde código y reconstruido: prueba_fase1 = {parametro.Expression}")
    print("Mira en Inventor: Parámetros (fx) debe mostrar prueba_fase1 = 300 mm.")
    print("No se ha guardado nada: cierra sin guardar y el ensamble queda intacto.")


def main() -> None:
    app = conectar()
    documento = app.ActiveDocument
    if documento is None:
        print("Inventor abierto pero sin documento activo. Abre el multilift.")
        return

    print(f"Documento activo: {documento.DisplayName}")
    listar_restricciones(documento)
    listar_planos(documento)
    prueba_parametro(documento)
    print("\nFase 1 OK si el parámetro cambió a 300 mm sin errores.")


if __name__ == "__main__":
    main()
