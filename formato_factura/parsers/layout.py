# -*- coding: utf-8 -*-
"""Internal LAYOUT workbook used for SIMPLUS_53291D ground-truth validation."""
from __future__ import annotations

from pathlib import Path
from typing import Union

import openpyxl

from ..models import LineItem, Shipment
from ..utils import clean_str, normalize_fraccion, parse_number


def parse_layout(path: Union[str, Path]) -> Shipment:
    path = Path(path)
    wb = openpyxl.load_workbook(path, data_only=True)
    if "LAYOUT" not in wb.sheetnames:
        raise ValueError(f"No LAYOUT sheet in {path.name}")
    ws = wb["LAYOUT"]

    lines: list[LineItem] = []
    for r in range(2, (ws.max_row or 0) + 1):
        factura = clean_str(ws.cell(r, 1).value)
        part = clean_str(ws.cell(r, 3).value)
        qty = parse_number(ws.cell(r, 4).value)
        if not factura or not part or qty is None:
            continue
        price = parse_number(ws.cell(r, 5).value)
        unidad = clean_str(ws.cell(r, 7).value)
        total = parse_number(ws.cell(r, 10).value)
        peso_neto = parse_number(ws.cell(r, 12).value)
        desc_ped = clean_str(ws.cell(r, 15).value)
        fraccion_raw = clean_str(ws.cell(r, 19).value)

        lines.append(
            LineItem(
                factura=factura,
                numero_parte=part,
                descripcion=None,  # English commercial desc not in LAYOUT
                descripcion_pedimento=desc_ped,
                cantidad=qty,
                unidad=unidad,
                precio_unitario=price,
                total=total if total is not None else (qty * price if qty and price else None),
                fraccion=normalize_fraccion(fraccion_raw),
                peso_total_kgs=peso_neto,
            )
        )

    wb.close()
    return Shipment(source_format="layout", source_path=str(path), lines=lines)
