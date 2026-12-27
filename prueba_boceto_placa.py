#!/usr/bin/env python3
"""Crea en Inventor un boceto 2D basado en la imagen compartida."""

import sys


RADIO_EXTERIOR_MM = 17.0
DIAMETRO_AGUJERO_MM = 18.0
BAJADA_CUERPO_MM = 24.0
ALTURA_PATA_MM = 10.0
ANCHO_PATA_MM = 24.0
ANCHO_RANURA_MM = 12.0
PROFUNDIDAD_RANURA_MM = 5.0
ALTURA_LINEA_INTERIOR_MM = 6.0

TIPO_DOCUMENTO_PIEZA = 12290
INDICE_PLANO_XY = 3


def punto_boceto(geometria, x_mm, y_mm):
    """Convierte coordenadas del plano en mm a unidades internas de Inventor."""
    return geometria.CreatePoint2d(x_mm / 10.0, y_mm / 10.0)


def agregar_linea(boceto, geometria, inicio, fin):
    boceto.SketchLines.AddByTwoPoints(
        punto_boceto(geometria, *inicio),
        punto_boceto(geometria, *fin),
    )


def crear_boceto(app):
    documento = app.Documents.Add(TIPO_DOCUMENTO_PIEZA, "", True)
    definicion = documento.ComponentDefinition
    boceto = definicion.Sketches.Add(
        definicion.WorkPlanes.Item(INDICE_PLANO_XY)
    )
    geometria = app.TransientGeometry

    radio = RADIO_EXTERIOR_MM
    x_pata = ANCHO_PATA_MM / 2
    x_ranura = ANCHO_RANURA_MM / 2
    y_base_cuerpo = -BAJADA_CUERPO_MM
    y_base_pata = y_base_cuerpo - ALTURA_PATA_MM
    y_fondo_ranura = y_base_pata + PROFUNDIDAD_RANURA_MM
    y_linea_interior = y_base_cuerpo + ALTURA_LINEA_INTERIOR_MM

    # Contorno cerrado: arco superior, cuerpo y muesca inferior.
    puntos_contorno = [
        (radio, 0),
        (radio, y_base_cuerpo),
        (x_pata, y_base_cuerpo),
        (x_pata, y_base_pata),
        (x_ranura, y_base_pata),
        (x_ranura, y_fondo_ranura),
        (-x_ranura, y_fondo_ranura),
        (-x_ranura, y_base_pata),
        (-x_pata, y_base_pata),
        (-x_pata, y_base_cuerpo),
        (-radio, y_base_cuerpo),
        (-radio, 0),
    ]
    for inicio, fin in zip(puntos_contorno, puntos_contorno[1:]):
        agregar_linea(boceto, geometria, inicio, fin)

    boceto.SketchArcs.AddByCenterStartEndPoint(
        punto_boceto(geometria, 0, 0),
        punto_boceto(geometria, -radio, 0),
        punto_boceto(geometria, radio, 0),
        False,
    )

    # Agujero central y línea horizontal a 6 mm de la base del cuerpo.
    boceto.SketchCircles.AddByCenterRadius(
        punto_boceto(geometria, 0, 0),
        DIAMETRO_AGUJERO_MM / 20.0,
    )
    agregar_linea(
        boceto,
        geometria,
        (-radio, y_linea_interior),
        (radio, y_linea_interior),
    )

    documento.Update()
    return documento


def main():
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        print("Falta pywin32. Instálalo con:  python -m pip install pywin32")
        return 1

    pythoncom.CoInitialize()
    try:
        app = win32com.client.GetActiveObject("Inventor.Application")
    except Exception as exc:
        raise RuntimeError(
            "No se encontró Inventor abierto. Inicia Inventor y vuelve a ejecutar."
        ) from exc

    documento = crear_boceto(app)
    print(f"Boceto creado en el documento nuevo: {documento.DisplayName}")
    print(
        "Geometría: ancho 34 mm, alto 51 mm, agujero Ø18 mm, "
        "pata 24 x 10 mm y ranura 12 x 5 mm."
    )
    print("El documento no se ha guardado. Revísalo en Inventor antes de guardarlo.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
