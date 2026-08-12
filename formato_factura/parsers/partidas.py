# -*- coding: utf-8 -*-
"""Mexican customs PARTIDAS export (.xls)."""
from __future__ import annotations

from pathlib import Path
from typing import Union

import xlrd

from ..models import LineItem, Shipment
from ..utils import clean_str, format_fecha, normalize_country, normalize_fraccion, parse_number

# Full PARTIDAS exports include these; thin "Sheet1" summaries do not.
_REQUIRED_HEADER_MARKERS = ("Factura", "Fracción", "Fraccion", "Cant. UM", "No. Parte")


def _header_score(sh, max_rows: int = 5) -> tuple[int, int | None]:
    """Return (score, header_row) for how well a sheet looks like a full PARTIDAS table."""
    best = (0, None)
    for r in range(min(max_rows, sh.nrows)):
        vals = [str(sh.cell_value(r, c)).strip() for c in range(sh.ncols)]
        joined = " | ".join(vals)
        if "Partida" not in joined and "No. Parte" not in joined:
            continue
        score = 0
        for marker in _REQUIRED_HEADER_MARKERS:
            if any(marker.lower() == v.lower() for v in vals):
                score += 2
            elif any(marker.lower() in v.lower() for v in vals):
                score += 1
        # Prefer wider sheets (full export ~40 cols vs summary ~5)
        score += min(sh.ncols // 5, 8)
        if "factura" in joined.lower():
            score += 3
        if score > best[0]:
            best = (score, r)
    return best


def _pick_partidas_sheet(wb: xlrd.Book):
    """
    Prefer the full PARTIDAS sheet over thin summary sheets.

    Some client exports (e.g. KOCU) put a 5-column summary on Sheet1 and the
    real Consecutivo/Factura/Fracción table on a second sheet named
    'Partidas Fac …'. Older single-sheet files still work.
    """
    scored: list[tuple[int, int, object, int | None]] = []
    for i, name in enumerate(wb.sheet_names()):
        sh = wb.sheet_by_index(i)
        score, header_row = _header_score(sh)
        # Slight boost if the sheet name itself says Partidas
        if "partida" in name.lower():
            score += 5
        scored.append((score, i, sh, header_row))

    scored.sort(key=lambda t: t[0], reverse=True)
    best_score, _idx, sh, header_row = scored[0]
    if best_score <= 0 or header_row is None:
        raise ValueError("Could not find PARTIDAS header in any sheet")
    return sh, header_row


def parse_partidas(path: Union[str, Path], aggregate: bool = False) -> Shipment:
    path = Path(path)
    wb = xlrd.open_workbook(str(path))
    sh, header_row = _pick_partidas_sheet(wb)

    headers = {str(sh.cell_value(header_row, c)).strip(): c for c in range(sh.ncols)}

    def col(*names: str) -> int | None:
        for n in names:
            if n in headers:
                return headers[n]
        # case-insensitive fallback
        lower = {k.lower(): v for k, v in headers.items()}
        for n in names:
            if n.lower() in lower:
                return lower[n.lower()]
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

    if c_parte is None or c_factura is None:
        raise ValueError(
            f"PARTIDAS sheet '{sh.name}' is missing Factura / No. Parte columns "
            f"(found: {list(headers.keys())[:12]})"
        )

    data_start = header_row + 1
    if data_start < sh.nrows and str(sh.cell_value(data_start, c_parte)).strip() in {
        "No. Parte",
        "Partida",
    }:
        data_start += 1

    raw: list[dict] = []
    for r in range(data_start, sh.nrows):
        part = clean_str(sh.cell_value(r, c_parte))
        if not part or part.lower().startswith("no. parte"):
            continue
        if part.lower() in {"(blank)", "blank", "total"}:
            continue
        factura = clean_str(sh.cell_value(r, c_factura)) if c_factura is not None else None
        if not factura or factura.lower() == "factura":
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
    notes: list[str] = [f"PARTIDAS sheet: {sh.name}"]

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

    if not lines:
        raise ValueError(f"No line items parsed from PARTIDAS file {path.name}")

    return Shipment(
        source_format="partidas",
        source_path=str(path),
        lines=lines,
        notes=notes,
    )
