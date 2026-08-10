# -*- coding: utf-8 -*-
"""Kohler-style commercial invoice (FACTURA ####.xlsx)."""
from __future__ import annotations

from pathlib import Path
from typing import Union

import openpyxl

from ..models import LineItem, Shipment
from ..utils import (
    cell_near_label,
    clean_str,
    format_fecha,
    normalize_country,
    normalize_fraccion,
    parse_number,
)


def parse_factura(path: Union[str, Path]) -> Shipment:
    path = Path(path)
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    factura = None
    fecha = None
    for r in range(1, 15):
        a = clean_str(ws.cell(r, 1).value)
        b = ws.cell(r, 2).value
        if a and "invoice" in a.lower():
            factura = clean_str(b)
        c = clean_str(ws.cell(r, 3).value)
        if c and "date" in c.lower():
            fecha = format_fecha(ws.cell(r, 5).value or ws.cell(r, 4).value)

    incoterm = clean_str(cell_near_label(ws, "incoterm", max_row=ws.max_row or 40))
    pais = normalize_country(cell_near_label(ws, "pa", max_row=ws.max_row or 40))
    # Prefer explicit "País de origen"
    for r in range(1, (ws.max_row or 0) + 1):
        a = clean_str(ws.cell(r, 1).value)
        if a and "origen" in a.lower():
            pais = normalize_country(ws.cell(r, 2).value) or pais
        if a and a.lower().startswith("incoterm"):
            incoterm = clean_str(ws.cell(r, 2).value) or incoterm

    # Find header row
    header_row = None
    for r in range(1, (ws.max_row or 0) + 1):
        vals = [clean_str(ws.cell(r, c).value) or "" for c in range(1, 10)]
        joined = " ".join(vals).upper()
        if "DESCRIPCION" in joined and ("QTY" in joined or "CANTIDAD" in joined):
            header_row = r
            break
    if header_row is None:
        raise ValueError(f"Could not find line header row in {path.name}")

    lines: list[LineItem] = []
    for r in range(header_row + 1, (ws.max_row or 0) + 1):
        part = clean_str(ws.cell(r, 1).value)
        desc = clean_str(ws.cell(r, 2).value)
        hs = ws.cell(r, 3).value
        qty = parse_number(ws.cell(r, 4).value)
        # stop on totals / footer
        if not part and not desc:
            continue
        if part and part.upper() in {"IN", "INCOTERM:", "PAÍS DE ORIGEN:", "PAIS DE ORIGEN:"}:
            break
        if qty is None and not desc:
            continue
        if part and not desc and qty is None:
            # likely footer label
            continue
        # totals row often has blank part and qty total in D
        if not part and qty is not None and clean_str(ws.cell(r, 7).value):
            # summary row
            continue
        if not part:
            continue

        unit = clean_str(ws.cell(r, 5).value)
        price = parse_number(ws.cell(r, 6).value)
        total = parse_number(ws.cell(r, 7).value)
        peso = parse_number(ws.cell(r, 8).value)
        po = clean_str(ws.cell(r, 9).value)

        lines.append(
            LineItem(
                factura=factura,
                fecha=fecha,
                incoterm=incoterm,
                moneda="USD",
                numero_parte=part,
                descripcion=desc,
                descripcion_pedimento=desc,
                cantidad=qty,
                unidad=unit,
                precio_unitario=price,
                total=total if total is not None else (qty * price if qty and price else None),
                pais=pais,
                orden_compra=po,
                fraccion=normalize_fraccion(hs),
                peso_total_kgs=peso,
            )
        )

    wb.close()
    ship = Shipment(source_format="factura", source_path=str(path), lines=lines)
    if not lines:
        ship.notes.append("No line items parsed")
    return ship
