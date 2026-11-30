"""Genera Parametros.xlsx a partir de la hoja 'Params' del modelo FreeCAD.
Uso (con FreeCADCmd): FCX_FCSTD=... FCX_XLSX=... FreeCADCmd tools/make_template.py
"""
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "libs"))
import FreeCAD  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Font, PatternFill  # noqa: E402

doc = FreeCAD.openDocument(os.environ["FCX_FCSTD"])
sheet = doc.getObjectsByLabel("Params")[0]
wb = Workbook()
ws = wb.active
ws.title = "Params"
ws.append(["Descripcion", "Alias", "Valor", "Unidad"])
for c in ws[1]:
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="305496")
r = 2
while True:
    desc = sheet.getContents(f"A{r}")
    if not desc:
        break
    alias = sheet.getAlias(f"B{r}")
    value = sheet.get(f"B{r}")  # numeros sin unidad (el "mm" del modelo es solo de visualizacion)
    ws.append([desc.lstrip("'"), alias, value, ""])
    r += 1
for col, w in zip("ABCD", (28, 24, 12, 10)):
    ws.column_dimensions[col].width = w
wb.save(os.environ["FCX_XLSX"])
print("Guardado", os.environ["FCX_XLSX"], "filas:", r - 2)
