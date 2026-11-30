# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.2.0] - 2026-11-30

### Added

- Límites **Min/Max** por parámetro, definidos en las columnas C y D de la hoja `Params` del modelo FreeCAD (vacío = sin límite; pueden ser números o fórmulas).
- La importación trae Min y Max a Excel y da formato a la hoja: columna Valor editable (amarilla), el resto en gris, validación de datos con el rango permitido como mensaje de entrada, y formato condicional en rojo para valores fuera de rango.
- Macro `ComprobarValores` (cuarto botón): envía los valores de Excel a FreeCAD y actualiza Min/Max con los límites recalculados, útil cuando un límite depende de otros parámetros. Avisa de los valores fuera de rango y selecciona el primero.
- Scripts `tools/check_params.py` (cálculo de límites) y `tools/fcx_common.py` (código compartido).
- `requirements.txt` con las dependencias de Python.
- Nota en el README sobre la generación del código con Claude Code.

### Changed

- `ExportarA3MF` recalcula los límites con FreeCAD y valida los valores antes de exportar; si algo está fuera de rango no se exporta nada.
- `export_params.py` valida **después** de aplicar los valores (antes lo hacía con los valores guardados en el modelo), de modo que los límites con fórmulas se evalúan con los datos nuevos. La validación usa los límites del modelo, no los del Excel.
- README reescrito: características, requisitos, instalación, formato del modelo, uso de cada botón y limitaciones.
- `.gitignore`: se ignoran `output/`, `libs/` y las copias de seguridad `*.FCBak` de FreeCAD.

### Removed

- **Cambio incompatible:** la columna D de la hoja `Params` de Excel pasa de "Unidad" a "Min" y se elimina el soporte de unidad por parámetro. Los valores se envían como números sin unidad. Hay que volver a pulsar *Importar* y reimportar el módulo VBA.
- `tools/make_template.py`, sustituido por la macro `ImportarDeFreeCAD`.

## [0.1.0] - 2026-11-30

### Added

- Integración Excel (VBA) → Python → FreeCAD para editar los parámetros de un modelo paramétrico y exportar a `.3mf`, sin modificar el modelo original.
- Macro `ImportarDeFreeCAD`: vuelca la tabla de parámetros (descripción, alias, valor) del modelo a la hoja `Params`.
- Macro `ExportarA3MF`: aplica los valores por alias, recalcula y exporta un `.3mf` por cada Body.
- Macro `SeleccionarModelo`: selector de archivo `.FCStd`; la ruta se guarda en la celda `G1`.
- Nombre base de los archivos de salida configurable en `G2` (por defecto, el nombre del modelo).
- Funciona con cualquier modelo que tenga una hoja Spreadsheet `Params` con alias.
- Archivo de ejemplo `ESP32Case.FCStd`, licencia MIT y changelog.
