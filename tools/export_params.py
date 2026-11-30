"""Lee parametros de un .xlsx, los aplica a la hoja 'Params' de un .FCStd y exporta .3mf.

Se ejecuta con FreeCADCmd.exe (lo lanza la macro VBA). Entrada por variables de entorno:
    FCX_XLSX    ruta del .xlsx con los parametros (hoja 'Params')
    FCX_FCSTD   ruta del modelo .FCStd
    FCX_OUTDIR  carpeta de salida
    FCX_BASE    nombre base de los ficheros de salida (opcional; por defecto, el nombre del modelo)
    FCX_SAVE    "1" para guardar tambien el .FCStd parametrizado en OUTDIR (opcional)
Salida: ficheros .3mf en OUTDIR y un log de texto en OUTDIR\\export.log.
Formato de la hoja 'Params' del Excel: fila 1 cabecera; A=Descripcion, B=Alias, C=Valor (D/E = Min/Max informativos).
Los limites que se aplican son las columnas C (Min) y D (Max) de la hoja Params del modelo FreeCAD, evaluados
con los valores nuevos (pueden ser formulas); si algun valor los incumple no se exporta nada.
"""
import os
import sys
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import FreeCAD  # noqa: E402
import MeshPart  # noqa: E402
import fcx_common as fx  # noqa: E402

LINEAR_DEFLECTION = 0.05     # mm, precision del mallado
ANGULAR_DEFLECTION = 0.2     # rad

log_lines = []


def log(msg):
    print(msg)
    log_lines.append(str(msg))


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
        params = fx.read_params(xlsx)
        doc = FreeCAD.openDocument(fcstd)
        log(f"Aplicando {len(params)} parametros a {fcstd}")
        fx.apply_params(doc, params, log)
        # Se comprueba DESPUES de aplicar: los limites pueden ser formulas que dependen de otros valores
        errors = fx.check_limits(doc, params)
        if errors:
            raise RuntimeError("Parametros fuera de rango (limites del modelo):\n  " + "\n  ".join(errors))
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
