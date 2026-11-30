# Integración sencilla de FreeCAD con Excel(VBA) utilizando Python como bridge

Edita en Excel los parámetros de cualquier modelo paramétrico de FreeCAD y exporta el resultado a `.3mf`, sin modificar el modelo.

Excel (tabla de parámetros) → VBA → `FreeCADCmd.exe` + scripts de `tools/` → `.3mf` en `output/`.

## Requisito del modelo
El `.FCStd` debe tener una hoja Spreadsheet con la etiqueta `Params`, con la descripción en la columna A y el valor en la columna B, y un **alias** en cada celda de valor. Los sketches y operaciones se enlazan a esos alias mediante expresiones (`<<Params>>.Alias`).

## Estructura
- `Parametros.xlsm`: libro con la hoja `Params` (Descripción | Alias | Valor | Unidad opcional) y la ruta del modelo en `G1`.
- `vba/ExportarFreeCAD.bas`: macros `SeleccionarModelo`, `ImportarDeFreeCAD` y `ExportarA3MF`.
- `tools/import_params.py`: lee la hoja `Params` del modelo y la vuelca para Excel.
- `tools/export_params.py`: aplica los valores del Excel por alias, recalcula y exporta un `.3mf` por cada Body.
- `libs/`: openpyxl para el Python de FreeCAD (`<FreeCAD>\bin\python.exe -m pip install --target libs openpyxl`).

## Puesta en marcha en otra hoja de Excel habilitada para macros (una vez)
1. Alt+F11 → Archivo → Importar archivo… → `vba/ExportarFreeCAD.bas`.
2. Crea botones y asígnales las macros.
3. Si FreeCAD no está en `D:\Portable\FreeCAD`, edita `FREECAD_CMD` en la macro.

## Uso
1. **Elegir modelo**: selecciona el `.FCStd` (se guarda en `G1`).
2. **Importar**: trae la tabla de parámetros del modelo a la hoja `Params`.
3. Edita los valores en Excel.
4. **Exportar**: genera los `.3mf` en `output/` junto a `export.log`.

Los alias que no existan en el modelo se avisan en el log.