# -*- coding: utf-8 -*-
"""Parsing helpers."""
from __future__ import annotations

import re
from datetime import datetime, date, timedelta
from typing import Any, Optional


COUNTRY_MAP = {
    "CHINA": "CHN",
    "CN": "CHN",
    "CHN": "CHN",
    "USA": "USA",
    "US": "USA",
    "UNITED STATES": "USA",
    "TAIWAN": "TWN",
    "TWN": "TWN",
    "TW": "TWN",
    "JAPAN": "JP",
    "JP": "JP",
    "VIETNAM": "VN",
    "VN": "VN",
    "PHILIPPINES": "PH",
    "PH": "PH",
    "THAILAND": "TH",
    "TH": "TH",
    "INDONESIA": "ID",
    "ID": "ID",
    "MEXICO": "MEX",
    "MX": "MEX",
    "MEX": "MEX",
}


def clean_str(value: Any) -> Optional[str]:
    if value is None:
        return None
    if isinstance(value, float) and value == int(value):
        value = int(value)
    text = str(value).strip()
    if not text or text.lower() in {"none", "nan"}:
        return None
    return text


def parse_number(value: Any) -> Optional[float]:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def digits_only(value: Any) -> Optional[str]:
    text = clean_str(value)
    if not text:
        return None
    digits = re.sub(r"\D", "", text)
    return digits or None


def normalize_fraccion(value: Any) -> Optional[str]:
    """Mexican fracción for SIMPLUS column V: first 8 digits."""
    digits = digits_only(value)
    if not digits:
        return None
    # LAYOUT style: 83024291//99
    if "//" in str(value):
        left = digits_only(str(value).split("//", 1)[0])
        if left:
            return left[:8] if len(left) >= 8 else left
    if len(digits) >= 8:
        return digits[:8]
    return digits


def normalize_fraccion_americana(value: Any) -> Optional[str]:
    digits = digits_only(value)
    if not digits:
        return None
    if len(digits) >= 10:
        return digits[:10]
    return digits


def normalize_country(value: Any) -> Optional[str]:
    text = clean_str(value)
    if not text:
        return None
    key = text.upper()
    if key in COUNTRY_MAP:
        return COUNTRY_MAP[key]
    # already a 2-3 letter code
    if re.fullmatch(r"[A-Z]{2,3}", key):
        return COUNTRY_MAP.get(key, key)
    return COUNTRY_MAP.get(key, key)


def excel_serial_to_date(serial: float) -> date:
    # Excel 1900 date system (with the 1900 leap-year bug): day 1 = 1899-12-31
    return date(1899, 12, 30) + timedelta(days=int(serial))


def format_fecha(value: Any) -> Optional[str]:
    """Normalize many date inputs to MM/DD/YYYY."""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.strftime("%m/%d/%Y")
    if isinstance(value, date):
        return value.strftime("%m/%d/%Y")
    if isinstance(value, (int, float)) and value > 20000:
        return excel_serial_to_date(float(value)).strftime("%m/%d/%Y")

    text = clean_str(value)
    if not text:
        return None

    # 2026-07-30 / 2026/07/30
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%d/%m/%Y", "%m-%d-%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text[:10], fmt).strftime("%m/%d/%Y")
        except ValueError:
            pass

    # 28/06/2026 already tried; also 8/5/2026
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$", text)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        # Prefer MDY if first > 12 is impossible; else if second > 12 assume DMY
        if a > 12:
            return date(y, b, a).strftime("%m/%d/%Y")
        if b > 12:
            return date(y, a, b).strftime("%m/%d/%Y")
        # ambiguous: prefer MDY (US / SIMPLUS convention) for 8/5/2026-style
        return date(y, a, b).strftime("%m/%d/%Y")

    # 23/jul./2026
    m = re.search(r"(\d{1,2})/([A-Za-z]{3})\.?/(\d{4})", text)
    if m:
        months = {
            "jan": 1,
            "ene": 1,
            "feb": 2,
            "mar": 3,
            "apr": 4,
            "abr": 4,
            "may": 5,
            "jun": 6,
            "jul": 7,
            "aug": 8,
            "ago": 8,
            "sep": 9,
            "oct": 10,
            "nov": 11,
            "dec": 12,
            "dic": 12,
        }
        mon = months.get(m.group(2).lower()[:3])
        if mon:
            return date(int(m.group(3)), mon, int(m.group(1))).strftime("%m/%d/%Y")

    return text


def cell_near_label(ws, label_substr: str, max_row: int = 40, max_col: int = 20):
    """Find a value to the right of a label containing label_substr."""
    needle = label_substr.lower()
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            v = ws.cell(r, c).value
            if v is None:
                continue
            if needle in str(v).lower():
                # same cell after colon?
                text = str(v)
                if ":" in text:
                    after = text.split(":", 1)[1].strip()
                    if after:
                        return after
                for dc in range(1, 4):
                    right = ws.cell(r, c + dc).value
                    if right is not None and str(right).strip() != "":
                        return right
    return None
