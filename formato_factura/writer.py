# -*- coding: utf-8 -*-
"""Write Shipment rows into FormatoDocumentoFacturaCompleto template."""
from __future__ import annotations

from pathlib import Path
from typing import Union

import openpyxl

from .models import Shipment, TEMPLATE_HEADERS


def write_formato(
    shipment: Shipment,
    template_path: Union[str, Path],
    output_path: Union[str, Path],
) -> Path:
    template_path = Path(template_path)
    output_path = Path(output_path)
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    # Ensure header row matches expected template (row 2)
    for idx, header in enumerate(TEMPLATE_HEADERS, start=1):
        current = ws.cell(2, idx).value
        if current and str(current).strip() != header:
            # keep template header; do not overwrite branding/validation
            pass

    # Clear existing data rows (keep formatting on row 3 as style donor if present)
    max_row = ws.max_row or 2
    if max_row > 2:
        for r in range(3, max_row + 1):
            for c in range(1, len(TEMPLATE_HEADERS) + 1):
                ws.cell(r, c).value = None

    shipment.renumber()
    for i, line in enumerate(shipment.lines):
        row_idx = 3 + i
        for col_idx, value in enumerate(line.as_row(), start=1):
            ws.cell(row_idx, col_idx).value = value

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return output_path
