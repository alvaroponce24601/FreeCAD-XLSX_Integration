"""Funciones compartidas por export_params.py y check_params.py (se ejecutan con FreeCADCmd)."""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "libs"))  # openpyxl instalado en el proyecto

from openpyxl import load_workbook  # noqa: E402

SHEET_NAME = "Params"        # hoja de Excel
FC_SHEET_LABEL = "Params"    # hoja Spreadsheet dentro del FCStd


def read_params(xlsx):
    """Lee (alias, valor) de la hoja Params del Excel: A desc, B alias, C valor (D/E = Min/Max, ignorados)."""
    ws = load_workbook(xlsx, data_only=True)[SHEET_NAME]
    params = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        _desc, alias, value = (list(row) + [None] * 3)[:3]
        if not alias or value is None:
            continue
        params.append((str(alias).strip(), value))
    return params


def apply_params(doc, params, log=print):
    """Escribe los valores en la hoja Params del modelo (en memoria) y recalcula."""
    sheet = doc.getObjectsByLabel(FC_SHEET_LABEL)[0]
    for alias, value in params:
        cell = sheet.getCellFromAlias(alias)
        if cell is None:
            log(f"AVISO: alias '{alias}' no existe en la hoja de FreeCAD, se ignora")
            continue
        sheet.set(cell, str(value))
        log(f"  {alias} = {value}")
    doc.recompute()


def fc_limit(sheet, col, row):
    """Min/Max EVALUADO (puede ser una formula) de la hoja de FreeCAD, o None si no hay limite."""
    addr = f"{col}{row}"
    if not sheet.getContents(addr):
        return None
    try:
        q = sheet.get(addr)
        return float(getattr(q, "Value", q))
    except Exception:
        return None


def row_of(cell):
    return int("".join(ch for ch in cell if ch.isdigit()))


def limits(doc, alias):
    """(min, max) evaluados para un alias, segun los valores actuales del modelo. None = sin limite."""
    sheet = doc.getObjectsByLabel(FC_SHEET_LABEL)[0]
    cell = sheet.getCellFromAlias(alias)
    if cell is None:
        return None, None
    r = row_of(cell)
    return fc_limit(sheet, "C", r), fc_limit(sheet, "D", r)


def check_limits(doc, params):
    """Valida los valores contra Min/Max del MODELO (ya recalculado con esos valores)."""
    errors = []
    for alias, value in params:
        sheet = doc.getObjectsByLabel(FC_SHEET_LABEL)[0]
        if sheet.getCellFromAlias(alias) is None:
            continue
        try:
            v = float(value)
        except (TypeError, ValueError):
            errors.append(f"{alias}: '{value}' no es un numero")
            continue
        lo, hi = limits(doc, alias)
        if lo is not None and v < lo:
            errors.append(f"{alias} = {v:g} es menor que el minimo ({lo:g})")
        if hi is not None and v > hi:
            errors.append(f"{alias} = {v:g} es mayor que el maximo ({hi:g})")
    return errors
