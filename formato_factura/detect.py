# -*- coding: utf-8 -*-
"""Auto-detect source format from workbook contents / filename."""
from __future__ import annotations

from pathlib import Path
from typing import Union

import openpyxl


def detect_format(path: Union[str, Path]) -> str:
    path = Path(path)
    name = path.name.lower()

    if "partidas" in name:
        return "partidas"
    if "cipl" in name or "packing" in name:
        return "cipl"
    if name.startswith("factura") or "factura " in name:
        return "factura"
    if "expo-" in name or name.startswith("expo"):
        return "expo"
    if "layout" in name:
        return "layout"

    suffix = path.suffix.lower()
    if suffix == ".xls":
        # Heuristic: partidas vs expo
        try:
            import xlrd

            wb = xlrd.open_workbook(str(path), encoding_override="cp1252")
            sh = wb.sheet_by_index(0)
            sample = " ".join(
                str(sh.cell_value(r, c))
                for r in range(min(5, sh.nrows))
                for c in range(min(10, sh.ncols))
            ).lower()
            if "partida" in sample and ("fracción" in sample or "fraccion" in sample):
                return "partidas"
            sample2 = " ".join(
                str(sh.cell_value(r, c))
                for r in range(min(40, sh.nrows))
                for c in range(min(8, sh.ncols))
            ).lower()
            if "invoice/factura" in sample2 or "mexican hts" in sample2:
                return "expo"
            if "partida" in sample2:
                return "partidas"
        except Exception:
            return "partidas"
        return "expo"

    # xlsx
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sheets = [s.lower() for s in wb.sheetnames]
    wb.close()
    if any("pack" in s for s in sheets) or "inv" in sheets:
        return "cipl"
    if "layout" in sheets:
        return "layout"

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    blob = []
    for r in range(1, min(20, (ws.max_row or 1) + 1)):
        for c in range(1, min(10, (ws.max_column or 1) + 1)):
            v = ws.cell(r, c).value
            if v is not None:
                blob.append(str(v))
    wb.close()
    text = " ".join(blob).upper()
    if "INVOICE N" in text or "DATE OF INVOICE" in text:
        return "factura"
    if "SUPPLIER" in text and "PART NUMBER" in text:
        return "cipl"
    return "factura"
