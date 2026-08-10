# -*- coding: utf-8 -*-
from __future__ import annotations

from .factura import parse_factura
from .cipl import parse_cipl
from .partidas import parse_partidas
from .layout import parse_layout
from .expo import parse_expo

PARSERS = {
    "factura": parse_factura,
    "cipl": parse_cipl,
    "partidas": parse_partidas,
    "layout": parse_layout,
    "expo": parse_expo,
}

__all__ = [
    "PARSERS",
    "parse_factura",
    "parse_cipl",
    "parse_partidas",
    "parse_layout",
    "parse_expo",
]
