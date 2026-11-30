# Integración sencilla de FreeCAD con Excel(VBA) utilizando Python como bridge

Edita en Excel los parámetros de **cualquier modelo paramétrico de FreeCAD** y exporta el resultado a `.3mf`, sin modificar nunca el `.FCStd` original. Excel (VBA) se encarga de la interfaz y Python hace de puente con FreeCAD.

```
Excel (tabla Params) ──VBA──► FreeCADCmd.exe + tools/*.py ──► output/<base>_<Body>.3mf
        ▲                              │
        └──── Importar / Comprobar ◄───┘   (parámetros y límites Min/Max del modelo)
```

> **Nota:** el código de este proyecto (scripts de Python y macros VBA) ha sido generado con [Claude Code](https://claude.com/claude-code), el asistente de programación de Anthropic, bajo la dirección y revisión del autor.

## Características
- **Importa** la tabla de parámetros del modelo a Excel (valor, mínimo y máximo).
- **Valida** los valores: Excel impide escribir números fuera de rango, los marca en rojo y muestra el rango permitido al seleccionar la celda.
- **Límites dinámicos**: los Min/Max pueden ser fórmulas de FreeCAD que dependen de otros parámetros (p. ej. `=B2 - 2`); FreeCAD los recalcula con tus valores.
- **Exporta** un `.3mf` por cada Body del modelo, con el nombre base que elijas.
- **Seguro**: el modelo se abre, se modifica solo en memoria y no se guarda; la validación definitiva la hace Python contra los límites del propio modelo, no contra los del Excel.
- Funciona con cualquier `.FCStd` que cumpla el [formato de hoja](#requisito-del-modelo) (se elige con un selector de archivo).

## Requisitos
- Windows y Excel con macros (el libro es `.xlsm`).
- FreeCAD 1.x (probado con 1.1.4, incluida la versión portable). Se usa `FreeCADCmd.exe`, no hace falta abrir la interfaz.
- Dependencias de Python (`openpyxl`), instaladas en el Python de FreeCAD en la carpeta local `libs/`.

## Instalación
1. Clona el repositorio.
2. Instala las dependencias en el Python de FreeCAD:
   ```
   <FreeCAD>\bin\python.exe -m pip install --target libs -r requirements.txt
   ```
3. Abre `Parametros.xlsm` (habilita las macros). Si usas tu propio libro, importa `vba/ExportarFreeCAD.bas` (Alt+F11 → Archivo → Importar archivo…) y crea un botón por macro.
4. Si FreeCAD no está en `D:\Portable\FreeCAD`, edita la constante `FREECAD_CMD` al principio de la macro.

## Requisito del modelo
El `.FCStd` debe tener una hoja Spreadsheet con la etiqueta **`Params`**:

| A: Descripción | B: Valor (con **alias**) | C: Min (opcional) | D: Max (opcional) |
|---|---|---|---|
| Ancho Exterior | 60 (`AnchoExterior`) | 1 | 100 |
| Distancia Entre Pines | 25 (`DistanciaEntrePines`) | 1 | `=B2 - 2` |

- Cada parámetro necesita un alias en la columna B; los sketches y operaciones se enlazan a él (`<<Params>>.Alias`).
- Min/Max vacío = sin límite. Pueden ser números o fórmulas.

## Uso
Los botones corresponden a las macros de [vba/ExportarFreeCAD.bas](vba/ExportarFreeCAD.bas):

| Botón (macro) | Qué hace |
|---|---|
| **Elegir modelo** (`SeleccionarModelo`) | Selector de archivo `.FCStd`; guarda la ruta en `G1`. Las demás macros lo piden solas si falta. |
| **Importar** (`ImportarDeFreeCAD`) | Trae Descripción, Alias, Valor, Min y Max del modelo a la hoja `Params` y le da formato. |
| **Comprobar valores** (`ComprobarValores`) | Envía tus valores a FreeCAD, actualiza Min/Max con los límites recalculados y avisa de lo que quede fuera de rango. |
| **Exportar** (`ExportarA3MF`) | Recalcula los límites, valida y genera los `.3mf` en `output/` junto a `export.log`. |

Flujo habitual:
1. **Elegir modelo** → **Importar**.
2. Edita **solo la columna Valor** (amarilla). Alias, Min y Max (gris) vienen del modelo.
3. Opcional: escribe en `G2` el **nombre base** de los archivos (vacío = nombre del modelo). Los archivos salen como `<base>_<Body>.3mf`; si repites el nombre base se sobrescriben.
4. **Comprobar valores** si has cambiado un parámetro del que dependen otros límites.
5. **Exportar**.

### Sobre los límites
- Excel muestra el **último valor calculado** de cada Min/Max (al importar o al comprobar). Si cambias un parámetro del que depende otro límite, pulsa *Comprobar valores* para refrescarlos; si no, Excel puede rechazar un valor que sí sería válido.
- Al exportar, la macro recalcula los límites y no exporta si algo está fuera de rango. Además, `export_params.py` vuelve a validar contra los Min/Max del propio modelo, así que editar esas celdas del Excel no permite saltarse los rangos.
- Los alias que no existan en el modelo se ignoran y se avisan en `export.log`.

## Estructura del repositorio
| Ruta | Contenido |
|---|---|
| `Parametros.xlsm` | Libro con la hoja `Params`; `G1` = ruta del modelo, `G2` = nombre base. |
| `vba/ExportarFreeCAD.bas` | Macros `SeleccionarModelo`, `ImportarDeFreeCAD`, `ComprobarValores` y `ExportarA3MF`. |
| `tools/import_params.py` | Vuelca los parámetros y límites del modelo para Excel. |
| `tools/check_params.py` | Aplica los valores al modelo (en memoria) y devuelve los Min/Max recalculados. |
| `tools/export_params.py` | Aplica valores, valida límites, recalcula y exporta un `.3mf` por Body. |
| `tools/fcx_common.py` | Funciones compartidas (lectura del Excel, aplicar valores, comprobar límites). |
| `requirements.txt` | Dependencias de Python. |
| `libs/`, `output/` | Dependencias instaladas y salidas generadas (no versionadas). |

Puedes probar la exportación sin Excel con variables de entorno:
```
set FCX_XLSX=Parametros.xlsx & set FCX_FCSTD=<ruta\modelo.FCStd> & set FCX_OUTDIR=output
<FreeCAD>\bin\FreeCADCmd.exe tools\export_params.py
```
La precisión del mallado se ajusta con `LINEAR_DEFLECTION` y `ANGULAR_DEFLECTION` en `tools/export_params.py`.

## Limitaciones
- Solo Windows (VBA + `WScript.Shell`).
- Los valores se tratan como números sin unidad; la unidad es la que use el modelo (normalmente mm).
- Las dependencias circulares entre límites son responsabilidad del diseño del modelo.
- Se exporta cada Body del documento.

## Archivo de ejemplo
`ESP32Case.FCStd` es un diseño paramétrico de cajas con tapa deslizante para placas de desarrollo ESP32, con un vaciado lateral para el cable USB. Incluye parámetros con límites Min/Max, algunos definidos como fórmulas.

## Licencia
MIT, ver [LICENSE.md](LICENSE.md).
