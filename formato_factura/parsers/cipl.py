# -*- coding: utf-8 -*-
"""Tuopu-style commercial invoice + packing list workbook."""
from __future__ import annotations

from pathlib import Path
from typing import Union

import openpyxl

from ..models import LineItem, Shipment
from ..utils import (
    clean_str,
    format_fecha,
    normalize_country,
    normalize_fraccion,
    parse_number,
)


def _find_sheet(wb, *candidates: str):
    lower = {n.lower(): n for n in wb.sheetnames}
    for c in candidates:
        if c.lower() in lower:
            return wb[lower[c.lower()]]
    return wb[wb.sheetnames[0]]


def parse_cipl(path: Union[str, Path]) -> Shipment:
    path = Path(path)
    wb = openpyxl.load_workbook(path, data_only=True)
    inv = _find_sheet(wb, "INV", "INVOICE")
    pl = None
    for name in wb.sheetnames:
        if "pack" in name.lower():
            pl = wb[name]
            break

    # Header fields from INV
    factura = None
    fecha = None
    incoterm = None
    moneda = None
    clave = None
    for r in range(1, 30):
        for c in range(1, 14):
            label = clean_str(inv.cell(r, c).value)
            if not label:
                continue
            low = label.lower().replace("：", ":")
            val = inv.cell(r, c + 1).value
            if "invoice no" in low:
                factura = clean_str(val)
            elif low.startswith("fecha") or "fecha" in low and "factura" not in low:
                fecha = format_fecha(val)
            elif "terms of delievery" in low or "terms of delivery" in low or "incoterm" in low:
                incoterm = clean_str(val)
            elif low.startswith("moneda"):
                moneda = clean_str(val)
            elif low.startswith("clave"):
                clave = clean_str(val)

    # Line header on INV
    header_row = None
    for r in range(1, (inv.max_row or 0) + 1):
        row = [clean_str(inv.cell(r, c).value) or "" for c in range(1, 14)]
        joined = " ".join(row).upper()
        if "PART NUMBER" in joined and "QUANTITY" in joined:
            header_row = r
            break
    if header_row is None:
        raise ValueError(f"Could not find INV line header in {path.name}")

    inv_lines = []
    for r in range(header_row + 1, (inv.max_row or 0) + 1):
        no = clean_str(inv.cell(r, 3).value)
        po = clean_str(inv.cell(r, 4).value)
        part = clean_str(inv.cell(r, 5).value)
        desc_es = clean_str(inv.cell(r, 6).value)
        desc_en = clean_str(inv.cell(r, 7).value)
        hs = inv.cell(r, 8).value
        qty = parse_number(inv.cell(r, 9).value)
        um = clean_str(inv.cell(r, 10).value)
        price = parse_number(inv.cell(r, 11).value)
        total = parse_number(inv.cell(r, 12).value)
        if not part or qty is None:
            continue
        inv_lines.append(
            {
                "no": no,
                "po": po,
                "part": part,
                "desc_es": desc_es,
                "desc_en": desc_en,
                "hs": hs,
                "qty": qty,
                "um": um,
                "price": price,
                "total": total,
            }
        )

    # Packing list enrichment keyed by part (+ qty when duplicated)
    pl_by_part: dict[str, list[dict]] = {}
    if pl is not None:
        pl_header = None
        for r in range(1, (pl.max_row or 0) + 1):
            row = [clean_str(pl.cell(r, c).value) or "" for c in range(1, 16)]
            joined = " ".join(row).upper()
            if "PART NUMBER" in joined and ("N.W" in joined or "PESO" in joined or "N.W(KG)" in joined):
                pl_header = r
                break
        if pl_header:
            for r in range(pl_header + 1, (pl.max_row or 0) + 1):
                part = clean_str(pl.cell(r, 5).value)
                if not part:
                    continue
                qty = parse_number(pl.cell(r, 10).value)
                entry = {
                    "fraccion": pl.cell(r, 6).value,
                    "desc_es": clean_str(pl.cell(r, 7).value),
                    "pais": normalize_country(pl.cell(r, 9).value),
                    "qty": qty,
                    "um": clean_str(pl.cell(r, 11).value),
                    "nw": parse_number(pl.cell(r, 12).value),
                    "gw": parse_number(pl.cell(r, 13).value),
                }
                pl_by_part.setdefault(part, []).append(entry)

    lines: list[LineItem] = []
    used_pl: dict[str, int] = {}
    for item in inv_lines:
        part = item["part"]
        pl_list = pl_by_part.get(part, [])
        idx = used_pl.get(part, 0)
        pl_row = pl_list[idx] if idx < len(pl_list) else (pl_list[0] if pl_list else {})
        used_pl[part] = idx + 1

        hs = item["hs"] or pl_row.get("fraccion")
        lines.append(
            LineItem(
                clave_prv_com=clave,
                factura=factura,
                fecha=fecha,
                incoterm=incoterm,
                moneda=moneda or "USD",
                numero_parte=part,
                descripcion=item["desc_en"] or item["desc_es"],
                descripcion_pedimento=item["desc_es"] or item["desc_en"],
                cantidad=item["qty"],
                unidad=item["um"] or pl_row.get("um"),
                precio_unitario=item["price"],
                total=item["total"],
                pais=pl_row.get("pais") or "CHN",
                orden_compra=item["po"],
                fraccion=normalize_fraccion(hs),
                peso_total_kgs=pl_row.get("nw"),
            )
        )

    wb.close()
    ship = Shipment(source_format="cipl", source_path=str(path), lines=lines)
    if not pl:
        ship.notes.append("No packing list sheet found; pesos/país may be missing")
    return ship
