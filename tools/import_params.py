"""Vuelca la hoja 'Params' del modelo FreeCAD a un fichero TSV (UTF-8) para que lo lea Excel.
Entrada por entorno: FCX_FCSTD (modelo), FCX_TSV (fichero de salida).
Cada linea: Descripcion <tab> Alias <tab> Valor.  No modifica ni guarda el modelo.
"""
import os
import traceback

import FreeCAD

out = os.environ["FCX_TSV"]
try:
    doc = FreeCAD.openDocument(os.environ["FCX_FCSTD"])
    sheet = doc.getObjectsByLabel("Params")[0]
    lines = []
    r = 2
    while sheet.getContents(f"A{r}"):
        desc = sheet.getContents(f"A{r}").lstrip("'")
        alias = sheet.getAlias(f"B{r}") or ""
        q = sheet.get(f"B{r}")
        value = getattr(q, "Value", q)
        if alias:
            lines.append(f"{desc}\t{alias}\t{value}")
        r += 1
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\nOK")
except Exception:
    with open(out, "w", encoding="utf-8") as f:
        f.write("ERROR\n" + traceback.format_exc())
