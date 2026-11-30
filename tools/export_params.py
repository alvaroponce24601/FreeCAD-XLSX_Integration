"""Lee parametros de un .xlsx, los aplica a la hoja 'Params' de un .FCStd y exporta .3mf.

Se ejecuta con FreeCADCmd.exe (lo lanza la macro VBA). Entrada por variables de entorno:
    FCX_XLSX    ruta del .xlsx con los parametros (hoja 'Params')
    FCX_FCSTD   ruta del modelo .FCStd
    FCX_OUTDIR  carpeta de salida
    FCX_BASE    nombre base de los ficheros de salida (opcional; por defecto, el nombre del modelo)
    FCX_SAVE    "1" para guardar tambien el .FCStd parametrizado en OUTDIR (opcional)
Salida: ficheros .3mf en OUTDIR y un log de texto en OUTDIR\\export.log.
Formato de la hoja 'Params': fila 1 cabecera; columnas A=Descripcion, B=Alias, C=Valor, D=Unidad.
"""
import os
import sys
import traceback

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "libs"))  # openpyxl instalado en el proyecto

import FreeCAD  # noqa: E402
import Mesh  # noqa: E402
import MeshPart  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

SHEET_NAME = "Params"        # hoja de Excel
FC_SHEET_LABEL = "Params"    # hoja Spreadsheet dentro del FCStd
LINEAR_DEFLECTION = 0.05     # mm, precision del mallado
ANGULAR_DEFLECTION = 0.2     # rad

log_lines = []


def log(msg):
    print(msg)
    log_lines.append(str(msg))


def read_params(xlsx):
    ws = load_workbook(xlsx, data_only=True)[SHEET_NAME]
    params = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        _desc, alias, value, unit = (list(row) + [None] * 4)[:4]
        if not alias or value is None:
            continue
        params.append((str(alias).strip(), value, (str(unit).strip() if unit else "")))
    return params


def apply_params(doc, params):
    sheet = doc.getObjectsByLabel(FC_SHEET_LABEL)[0]
    for alias, value, unit in params:
        cell = sheet.getCellFromAlias(alias)
        if cell is None:
            log(f"AVISO: alias '{alias}' no existe en la hoja de FreeCAD, se ignora")
            continue
        sheet.set(cell, f"{value} {unit}".strip())
        log(f"  {alias} = {value} {unit}".rstrip())
    doc.recompute()


def export_bodies(doc, outdir, base):
    bodies = [o for o in doc.Objects if o.TypeId == "PartDesign::Body"]
    for body in bodies:
        if not body.Shape.isValid() or body.Shape.isNull():
            log(f"ERROR: el cuerpo '{body.Label}' tiene una forma invalida")
            continue
        mesh = MeshPart.meshFromShape(
            Shape=body.Shape,
            LinearDeflection=LINEAR_DEFLECTION,
            AngularDeflection=ANGULAR_DEFLECTION,
        )
        path = os.path.join(outdir, f"{base}_{body.Label}.3mf")
        mesh.write(path)
        log(f"Exportado: {path} ({mesh.CountFacets} triangulos)")


def main():
    xlsx = os.environ["FCX_XLSX"]
    fcstd = os.environ["FCX_FCSTD"]
    outdir = os.environ["FCX_OUTDIR"]
    os.makedirs(outdir, exist_ok=True)
    try:
        log(f"Leyendo {xlsx}")
        params = read_params(xlsx)
        doc = FreeCAD.openDocument(fcstd)
        log(f"Aplicando {len(params)} parametros a {fcstd}")
        apply_params(doc, params)
        bad = [o.Label for o in doc.Objects if "Invalid" in o.State or "Error" in o.State]
        if bad:
            raise RuntimeError("Fallo al recalcular: " + ", ".join(bad))
        base = os.environ.get("FCX_BASE", "").strip() or os.path.splitext(os.path.basename(fcstd))[0]
        base = "".join("_" if c in '<>:"/\\|?*' else c for c in base)  # nombre valido en Windows
        export_bodies(doc, outdir, base)
        if os.environ.get("FCX_SAVE") == "1":
            doc.saveAs(os.path.join(outdir, base + "_param.FCStd"))
        log("OK")
    except Exception:
        log("ERROR:\n" + traceback.format_exc())
    finally:
        with open(os.path.join(outdir, "export.log"), "w", encoding="utf-8") as f:
            f.write("\n".join(log_lines))


main()
