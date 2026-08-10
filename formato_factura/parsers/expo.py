# -*- coding: utf-8 -*-
"""Kohler ImpFacEx export invoice (.xls) — SIMPLUS_EXPO ground truth."""
from __future__ import annotations

from pathlib import Path
from typing import Union

import xlrd

from ..models import LineItem, Shipment
from ..utils import clean_str, format_fecha, normalize_country, normalize_fraccion, parse_number


def parse_expo(path: Union[str, Path]) -> Shipment:
    path = Path(path)
    wb = xlrd.open_workbook(str(path), encoding_override="cp1252")
    sh = wb.sheet_by_index(0)

    factura = None
    fecha = None
    incoterm = None
    for r in range(min(40, sh.nrows)):
        for c in range(sh.ncols):
            v = clean_str(sh.cell_value(r, c))
            if not v:
                continue
            up = v.upper()
            if "INVOICE/FACTURA" in up or up.endswith("FACTURA:"):
                factura = clean_str(sh.cell_value(r, c + 1)) or clean_str(sh.cell_value(r, 7))
            if "DATE/FECHA" in up or up.startswith("DATE/FECHA"):
                fecha = format_fecha(sh.cell_value(r, c + 1))
            if up.startswith("INCOTERM"):
                incoterm = clean_str(sh.cell_value(r, c + 1)) or clean_str(sh.cell_value(r, 4))

    # Fracción often appears as a section header before line groups
    current_fraccion = None
    lines: list[LineItem] = []

    for r in range(sh.nrows):
        c0 = sh.cell_value(r, 0)
        c3 = clean_str(sh.cell_value(r, 3))
        if isinstance(c0, str) and "Mexican HTS" in c0:
            current_fraccion = normalize_fraccion(c3 or sh.cell_value(r, 3))
            continue

        qty = parse_number(c0)
        unidad = clean_str(sh.cell_value(r, 1))
        model = clean_str(sh.cell_value(r, 2))
        if qty is None or not model or not unidad:
            continue
        if " / " not in model and ":::" not in model:
            # not a product line
            continue

        # PART / SPANISH:::ENGLISH
        part = model
        desc_ped = None
        desc_en = None
        if " / " in model:
            part, rest = model.split(" / ", 1)
            if ":::" in rest:
                desc_ped, desc_en = rest.split(":::", 1)
            else:
                desc_ped = rest
        part = part.strip()

        pais = normalize_country(sh.cell_value(r, 6))
        peso_unit = parse_number(sh.cell_value(r, 7))
        peso_total = parse_number(sh.cell_value(r, 10))
        price = parse_number(sh.cell_value(r, 11))
        valor_agregado = parse_number(sh.cell_value(r, 13))
        total = parse_number(sh.cell_value(r, 14))

        if peso_total is None and peso_unit is not None and qty is not None:
            peso_total = peso_unit * qty

        lines.append(
            LineItem(
                factura=factura,
                fecha=fecha,
                incoterm=incoterm or "EXW",
                moneda="USD",
                numero_parte=part,
                descripcion=desc_en.strip() if desc_en else desc_ped,
                descripcion_pedimento=desc_ped.strip() if desc_ped else None,
                cantidad=qty,
                unidad=unidad,
                precio_unitario=price,
                total=total,
                pais=pais,
                valor_agregado=valor_agregado,
                fraccion=current_fraccion,
                peso_total_kgs=peso_total,
            )
        )

    return Shipment(source_format="expo", source_path=str(path), lines=lines)
