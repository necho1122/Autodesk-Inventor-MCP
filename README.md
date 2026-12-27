# Autodesk Inventor MCP

## Qué es

Proyecto para automatizar diseños de Autodesk Inventor 2023 con una IA
configurada vía MCP y la API COM de Inventor mediante `pywin32`.

**Principio:** la IA decide qué se quiere; el código determinista decide
cómo se construye. No se ejecuta código libre generado por la IA.

## Estado actual

- **Fase 0:** conexión de solo lectura con Inventor y consulta del documento
  activo, sus parámetros y, si están disponibles, sus componentes, masa y
  dimensiones.
- **Fase 1:** creación y cambio controlados de un parámetro de usuario desde
  código.
- **Fase 1B:** enlace de la cota de 3100 mm al parámetro maestro
  `posicion_caballete_3` y movimiento del caballete desde código.

Las tres fases se han probado con un multilift real de estructura UPN-180.

## Requisitos

- Windows
- Autodesk Inventor 2023
- Python 3.10 o posterior
- `pywin32`

Instala la dependencia desde la carpeta del proyecto:

```powershell
python -m pip install -r requirements.txt
```

## Ejecución

Abre Inventor con el multilift activo antes de ejecutar las fases 1 y 1B.
Ejecuta los comandos desde esta carpeta, en orden:

```powershell
python fase0_conexion.py
python fase1_parametro.py
python fase1b_enlazar_parametro.py
```

En Fase 0, si Inventor no está abierto, se puede iniciar con:

```powershell
python fase0_conexion.py --arrancar
```

Fase 1B enlaza la cota manteniendo el valor de 3100 mm. Para probar un
movimiento, se puede indicar otro valor en milímetros y después volver al
original:

```powershell
python fase1b_enlazar_parametro.py --valor 3200
python fase1b_enlazar_parametro.py --valor 3100
```

## Seguridad

- Los scripts no guardan el documento. Para conservar o descartar los cambios,
  decide manualmente en Inventor; cerrar sin guardar deja intacto el archivo.
- Antes de aplicar valores a medidas reales, comprueba que están dentro de los
  rangos aprobados para el diseño. Fase 1B acepta el valor indicado por línea
  de comandos y todavía no impone automáticamente esos límites.
- Revisa el diseño y sus cambios como persona responsable antes de fabricar.

## Hoja de ruta

- Parametrizar el resto de las cotas maestras.
- Crear un servidor MCP mínimo.
- Preparar una plantilla de multilift.
- Generar piezas simples.
