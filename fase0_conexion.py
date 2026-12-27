#!/usr/bin/env python3
"""
Fase 0 del POC Inventor + MCP — conexión de solo lectura.

Se conecta al Autodesk Inventor abierto en este PC (Windows) mediante
la API COM y muestra:
  - versión de Inventor
  - documento activo (nombre, ruta, tipo)
  - parámetros de usuario del documento activo
  - número de componentes si es un ensamble
  - masa y dimensiones envolventes, si la API las ofrece

No modifica el modelo. No guarda nada. Solo lee.

Uso:
    python fase0_conexion.py              # conecta al Inventor abierto
    python fase0_conexion.py --arrancar   # si no hay Inventor abierto, lo arranca

Requisitos:
    - Windows con Autodesk Inventor instalado
    - Python 3.10+  (python --version)
    - pywin32       (pip install pywin32)
"""

import argparse
import sys


# Tipos de documento de Inventor (DocumentTypeEnum)
TIPOS_DOCUMENTO = {
    12289: "Desconocido",
    12290: "Pieza (.ipt)",
    12291: "Ensamble (.iam)",
    12292: "Plano (.idw/.dwg)",
    12293: "Presentación (.ipn)",
    12294: "Proyecto (.ipj)",
}


def conectar(arrancar: bool):
    """Devuelve el objeto Application de Inventor o termina con un mensaje claro."""
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        print("Falta pywin32. Instálalo con:")
        print("    pip install pywin32")
        sys.exit(1)

    pythoncom.CoInitialize()
    try:
        # Primero: instancia ya abierta (lo normal en el POC)
        try:
            app = win32com.client.GetActiveObject("Inventor.Application")
            print("Conectado al Inventor que ya estaba abierto.")
            return app
        except Exception:
            pass

        if not arrancar:
            print("No hay ningún Inventor abierto.")
            print("Abre Inventor con tu multilift y vuelve a ejecutar el script,")
            print("o ejecútalo con --arrancar para que lo abra él.")
            sys.exit(1)

        print("Arrancando Inventor...")
        app = win32com.client.Dispatch("Inventor.Application")
        app.Visible = True
        return app
    except Exception as exc:
        print(f"No se pudo conectar con Inventor: {exc}")
        print("Comprueba que Inventor está instalado y que no hay un diálogo")
        print("modal abierto en pantalla bloqueando la API.")
        sys.exit(1)


def mostrar_parametros(documento) -> None:
    """Lista los parámetros de usuario del documento activo."""
    try:
        definicion = documento.ComponentDefinition
        parametros = definicion.Parameters.UserParameters
    except Exception:
        print("\nParámetros de usuario: no disponibles en este tipo de documento.")
        return

    print(f"\nParámetros de usuario: {parametros.Count}")
    if parametros.Count == 0:
        print("  (ninguno todavía; en la Fase 1 crearemos los primeros)")
        return

    for i in range(1, parametros.Count + 1):
        p = parametros.Item(i)
        # p.Expression es el texto tal como se ve en Inventor, con unidades.
        # p.Value viene en unidades internas (cm para longitudes).
        print(f"  - {p.Name} = {p.Expression}")


def mostrar_ensamble(documento) -> None:
    """Si es un ensamble, cuenta componentes y lista sus nombres."""
    if documento.DocumentType != 12291:  # no es ensamble
        return
    try:
        ocurrencias = documento.ComponentDefinition.Occurrences
    except Exception:
        return

    print(f"\nComponentes en el ensamble: {ocurrencias.Count}")
    for i in range(1, ocurrencias.Count + 1):
        ocurrencia = ocurrencias.Item(i)
        estado = "fijo" if ocurrencia.Grounded else "libre/restringido"
        print(f"  - {ocurrencia.Name}  ({estado})")


def mostrar_masa_y_dimensiones(documento) -> None:
    """Masa y caja envolvente, si el documento las ofrece."""
    try:
        definicion = documento.ComponentDefinition
        masa = definicion.MassProperties.Mass  # kg
        caja = definicion.RangeBox
        # RangeBox viene en cm (unidades internas de Inventor)
        dx = (caja.MaxPoint.X - caja.MinPoint.X) * 10
        dy = (caja.MaxPoint.Y - caja.MinPoint.Y) * 10
        dz = (caja.MaxPoint.Z - caja.MinPoint.Z) * 10
        print(f"\nMasa: {masa:.2f} kg")
        print(f"Dimensiones envolventes: {dx:.0f} x {dy:.0f} x {dz:.0f} mm")
    except Exception:
        print("\nMasa/dimensiones: no disponibles (¿material sin asignar?)")


def main() -> None:
    parser = argparse.ArgumentParser(description="Fase 0: conexión de solo lectura con Inventor")
    parser.add_argument(
        "--arrancar",
        action="store_true",
        help="arranca Inventor si no está abierto",
    )
    args = parser.parse_args()

    app = conectar(args.arrancar)

    try:
        print(f"Versión de Inventor: {app.SoftwareVersion.DisplayName}")
    except Exception:
        print("Versión de Inventor: no se pudo leer")

    documento = app.ActiveDocument
    if documento is None:
        print("\nInventor está abierto pero sin documento activo.")
        print("Abre tu multilift y vuelve a ejecutar el script.")
        return

    tipo = TIPOS_DOCUMENTO.get(documento.DocumentType, f"Tipo {documento.DocumentType}")
    print(f"\nDocumento activo: {documento.DisplayName}")
    print(f"Tipo: {tipo}")
    print(f"Ruta: {documento.FullFileName or '(sin guardar)'}")

    mostrar_parametros(documento)
    mostrar_ensamble(documento)
    mostrar_masa_y_dimensiones(documento)

    print("\nFase 0 OK: conexión de solo lectura funcionando.")
    print("Siguiente paso (Fase 1): cambiar un parámetro desde código y reconstruir.")


if __name__ == "__main__":
    main()
