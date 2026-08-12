# -*- coding: utf-8 -*-
"""Validate parsers against filled SIMPLUS examples and generate tere outputs."""
from __future__ import annotations

import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from formato_factura.detect import detect_format
from formato_factura.parsers import PARSERS
from formato_factura.writer import write_formato
from formato_factura.utils import parse_number


DOWNLOADS = Path(r"C:\Users\Andres\Downloads")
TERE = ROOT
TEMPLATE = TERE / "FormatoDocumentoFacturaCompleto.xlsx"
OUT = TERE / "out"


def read_simplus(path: Path) -> list[dict]:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = []
    for r in range(3, (ws.max_row or 0) + 1):
        part = ws.cell(r, 13).value  # M
        if part is None:
            continue
        rows.append(
            {
                "factura": ws.cell(r, 2).value,
                "fecha": ws.cell(r, 3).value,
                "incoterm": ws.cell(r, 4).value,
                "moneda": ws.cell(r, 5).value,
                "partida": ws.cell(r, 12).value,
                "part": str(ws.cell(r, 13).value).strip(),
                "desc": ws.cell(r, 14).value,
                "qty": parse_number(ws.cell(r, 15).value),
                "unidad": ws.cell(r, 16).value,
                "price": parse_number(ws.cell(r, 17).value),
                "total": parse_number(ws.cell(r, 18).value),
                "pais": ws.cell(r, 19).value,
                "valor_agregado": parse_number(ws.cell(r, 21).value),
                "fraccion": str(ws.cell(r, 22).value).strip() if ws.cell(r, 22).value else None,
                "desc_ped": ws.cell(r, 23).value,
                "peso": parse_number(ws.cell(r, 24).value),
            }
        )
    wb.close()
    return rows


def nearly_eq(a, b, tol=0.02) -> bool:
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    try:
        return abs(float(a) - float(b)) <= tol
    except Exception:
        return str(a).strip() == str(b).strip()


def compare(expected: list[dict], actual_lines, fields: list[str], label: str) -> dict:
    print(f"\n=== VALIDATE {label} ===")
    print(f"expected rows: {len(expected)}  parsed rows: {len(actual_lines)}")
    mismatches = []
    if len(expected) != len(actual_lines):
        mismatches.append(f"row count {len(actual_lines)} != {len(expected)}")

    n = min(len(expected), len(actual_lines))
    field_hits = {f: 0 for f in fields}
    field_miss = {f: 0 for f in fields}

    for i in range(n):
        exp = expected[i]
        got = actual_lines[i]
        for f in fields:
            exp_v = exp.get(f)
            if f == "part":
                got_v = got.numero_parte
            elif f == "desc":
                got_v = got.descripcion
            elif f == "desc_ped":
                got_v = got.descripcion_pedimento
            elif f == "qty":
                got_v = got.cantidad
            elif f == "price":
                got_v = got.precio_unitario
            elif f == "peso":
                got_v = got.peso_total_kgs
            elif f == "factura":
                got_v = got.factura
            elif f == "fecha":
                got_v = got.fecha
            elif f == "incoterm":
                got_v = got.incoterm
            elif f == "moneda":
                got_v = got.moneda
            elif f == "unidad":
                got_v = got.unidad
            elif f == "total":
                got_v = got.total
            elif f == "pais":
                got_v = got.pais
            elif f == "fraccion":
                got_v = got.fraccion
            elif f == "valor_agregado":
                got_v = got.valor_agregado
            else:
                got_v = getattr(got, f, None)

            if f in {"qty", "price", "total", "peso", "valor_agregado"}:
                ok = nearly_eq(exp_v, got_v, tol=0.05 if f == "peso" else 0.02)
            else:
                ok = (str(exp_v).strip() if exp_v is not None else None) == (
                    str(got_v).strip() if got_v is not None else None
                )
                # case-insensitive desc pedimento
                if not ok and f in {"desc", "desc_ped"} and exp_v and got_v:
                    ok = str(exp_v).strip().casefold() == str(got_v).strip().casefold()

            if ok:
                field_hits[f] += 1
            else:
                field_miss[f] += 1
                if len(mismatches) < 12:
                    mismatches.append(f"row{i+1} {f}: got={got_v!r} expected={exp_v!r}")

    for f in fields:
        total = field_hits[f] + field_miss[f]
        pct = 100 * field_hits[f] / total if total else 0
        print(f"  {f:16s}  {field_hits[f]}/{total}  ({pct:.0f}%)")
    if mismatches:
        print("  sample mismatches:")
        for m in mismatches[:8]:
            print(f"    - {m}")
    else:
        print("  OK: all compared fields match")
    return {"hits": field_hits, "miss": field_miss, "mismatches": mismatches}


def generate_tere_outputs():
    print("\n=== GENERATE tere outputs ===")
    OUT.mkdir(exist_ok=True)
    inputs = [
        TERE / "FACTURA 202603743.xlsx",
        TERE / "8570260728300H-02_CIPL_IN.xlsx",
        TERE / "PARTIDAS FACTURA MIM26-0048.xls",
    ]
    for src in inputs:
        fmt = detect_format(src)
        parser = PARSERS[fmt]
        if fmt == "partidas":
            ship = parser(src, aggregate=False)
        else:
            ship = parser(src)
        factura = next((ln.factura for ln in ship.lines if ln.factura), src.stem)
        safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in str(factura))
        out = OUT / f"SIMPLUS_{safe}_FormatoDocumentoFactura.xlsx"
        write_formato(ship, TEMPLATE, out)
        print(f"  [{fmt}] {src.name} -> {out.name} ({len(ship.lines)} lines)")
        for n in ship.notes:
            print(f"         note: {n}")


def main() -> int:
    # Ground-truth pairs
    expo_src = DOWNLOADS / "expo-000309-xls.xls"
    expo_gt = DOWNLOADS / "SIMPLUS_EXPO-000309_FormatoDocumentoFactura.xlsx"
    layout_src = DOWNLOADS / "LAYOUT 53291D.xlsx"
    layout_gt = DOWNLOADS / "SIMPLUS_53291D_FormatoDocumentoFactura.xlsx"

    if expo_src.exists() and expo_gt.exists():
        ship = PARSERS["expo"](expo_src)
        # also write output for inspection
        OUT.mkdir(exist_ok=True)
        write_formato(ship, TEMPLATE, OUT / "SIMPLUS_EXPO-000309_FormatoDocumentoFactura.xlsx")
        compare(
            read_simplus(expo_gt),
            ship.lines,
            fields=[
                "factura",
                "fecha",
                "incoterm",
                "moneda",
                "part",
                "desc",
                "desc_ped",
                "qty",
                "unidad",
                "price",
                "total",
                "pais",
                "valor_agregado",
                "fraccion",
                "peso",
            ],
            label="EXPO-000309",
        )
    else:
        print("SKIP EXPO validation (source/example missing)")

    if layout_src.exists() and layout_gt.exists():
        ship = PARSERS["layout"](layout_src)
        write_formato(ship, TEMPLATE, OUT / "SIMPLUS_53291D_FormatoDocumentoFactura.xlsx")
        compare(
            read_simplus(layout_gt),
            ship.lines,
            fields=["factura", "part", "qty", "unidad", "price", "total", "fraccion", "desc_ped", "peso"],
            label="53291D LAYOUT",
        )
    else:
        print("SKIP 53291D validation (source/example missing)")

    generate_tere_outputs()
    print("\nDone.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
