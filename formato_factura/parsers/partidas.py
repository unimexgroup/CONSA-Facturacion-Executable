# -*- coding: utf-8 -*-
"""Mexican customs PARTIDAS export (.xls)."""
from __future__ import annotations

from pathlib import Path
from typing import Union

import xlrd

from ..models import LineItem, Shipment
from ..utils import clean_str, format_fecha, normalize_country, normalize_fraccion, parse_number


def parse_partidas(path: Union[str, Path], aggregate: bool = True) -> Shipment:
    path = Path(path)
    wb = xlrd.open_workbook(str(path))
    sh = wb.sheet_by_index(0)

    header_row = None
    for r in range(min(5, sh.nrows)):
        vals = [str(sh.cell_value(r, c)) for c in range(min(10, sh.ncols))]
        if any("Partida" in v for v in vals) and any("Factura" in v for v in vals):
            header_row = r
            break
    if header_row is None:
        raise ValueError(f"Could not find PARTIDAS header in {path.name}")

    headers = {str(sh.cell_value(header_row, c)).strip(): c for c in range(sh.ncols)}

    def col(*names: str) -> int | None:
        for n in names:
            if n in headers:
                return headers[n]
        return None

    c_partida = col("Partida")
    c_factura = col("Factura")
    c_fecha = col("Fecha Fact.")
    c_parte = col("No. Parte")
    c_desc = col("Descripción en Español", "Descripcion en Espanol")
    c_frac = col("Fracción", "Fraccion")
    c_um = col("UM")
    c_cant = col("Cant. UM")
    c_costo = col("Costo Unit.")
    c_total = col("Costo Total")
    c_pais = col("País Origen", "Pais Origen")
    c_pn = col("P.N. Kg")

    data_start = header_row + 1
    if data_start < sh.nrows and str(sh.cell_value(data_start, c_parte or 5)) in {
        "No. Parte",
        "Partida",
    }:
        data_start += 1

    raw: list[dict] = []
    for r in range(data_start, sh.nrows):
        part = clean_str(sh.cell_value(r, c_parte)) if c_parte is not None else None
        if not part or part.lower().startswith("no. parte"):
            continue
        factura = clean_str(sh.cell_value(r, c_factura)) if c_factura is not None else None
        if factura and factura.lower() == "factura":
            continue
        raw.append(
            {
                "partida": parse_number(sh.cell_value(r, c_partida)) if c_partida is not None else None,
                "factura": factura,
                "fecha": format_fecha(sh.cell_value(r, c_fecha)) if c_fecha is not None else None,
                "part": part,
                "desc": clean_str(sh.cell_value(r, c_desc)) if c_desc is not None else None,
                "frac": normalize_fraccion(sh.cell_value(r, c_frac)) if c_frac is not None else None,
                "um": clean_str(sh.cell_value(r, c_um)) if c_um is not None else None,
                "qty": parse_number(sh.cell_value(r, c_cant)) if c_cant is not None else None,
                "price": parse_number(sh.cell_value(r, c_costo)) if c_costo is not None else None,
                "total": parse_number(sh.cell_value(r, c_total)) if c_total is not None else None,
                "pais": normalize_country(sh.cell_value(r, c_pais)) if c_pais is not None else None,
                "peso": parse_number(sh.cell_value(r, c_pn)) if c_pn is not None else None,
            }
        )

    lines: list[LineItem] = []
    notes: list[str] = []

    if aggregate:
        notes.append("Aggregated duplicate warehouse rows by (factura, part, price)")
        buckets: dict[tuple, dict] = {}
        for row in raw:
            key = (row["factura"], row["part"], row["price"], row["frac"], row["pais"])
            if key not in buckets:
                buckets[key] = dict(row)
                buckets[key]["qty"] = row["qty"] or 0
                buckets[key]["total"] = row["total"] or 0
                buckets[key]["peso"] = row["peso"] or 0
            else:
                buckets[key]["qty"] = (buckets[key]["qty"] or 0) + (row["qty"] or 0)
                buckets[key]["total"] = (buckets[key]["total"] or 0) + (row["total"] or 0)
                buckets[key]["peso"] = (buckets[key]["peso"] or 0) + (row["peso"] or 0)
        rows = list(buckets.values())
    else:
        rows = raw

    for row in rows:
        qty = row["qty"]
        price = row["price"]
        total = row["total"]
        if total is None and qty is not None and price is not None:
            total = qty * price
        lines.append(
            LineItem(
                factura=row["factura"],
                fecha=row["fecha"],
                moneda="USD",
                numero_parte=row["part"],
                descripcion=row["desc"],
                descripcion_pedimento=row["desc"],
                cantidad=qty,
                unidad=row["um"],
                precio_unitario=price,
                total=total,
                pais=row["pais"],
                fraccion=row["frac"],
                peso_total_kgs=row["peso"],
            )
        )

    return Shipment(
        source_format="partidas",
        source_path=str(path),
        lines=lines,
        notes=notes,
    )
