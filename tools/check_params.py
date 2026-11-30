"""Aplica los valores del Excel al modelo (en memoria), recalcula y devuelve los Min/Max evaluados.
Entrada por entorno: FCX_XLSX (parametros), FCX_FCSTD (modelo), FCX_TSV (salida).
Cada linea de salida: Alias <tab> Min <tab> Max (vacio = sin limite); la ultima linea es 'OK'.
No modifica ni guarda el modelo.
"""
import os
import sys
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import FreeCAD  # noqa: E402
import fcx_common as fx  # noqa: E402

out = os.environ["FCX_TSV"]
try:
    doc = FreeCAD.openDocument(os.environ["FCX_FCSTD"])
    params = fx.read_params(os.environ["FCX_XLSX"])
    fx.apply_params(doc, params, log=lambda m: None)
    lines = []
    for alias, _value in params:
        lo, hi = fx.limits(doc, alias)
        lines.append(f"{alias}\t{'' if lo is None else lo}\t{'' if hi is None else hi}")
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\nOK")
except Exception:
    with open(out, "w", encoding="utf-8") as f:
        f.write("ERROR\n" + traceback.format_exc())
