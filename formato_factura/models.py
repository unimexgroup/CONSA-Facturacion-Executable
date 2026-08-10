# -*- coding: utf-8 -*-
"""Shared data model for FormatoDocumentoFactura rows."""
from __future__ import annotations

from dataclasses import dataclass, field, asdict
from typing import Any, Optional


TEMPLATE_HEADERS = [
    "CLAVE DE PRV/COM",  # A
    "FACTURA",  # B
    "FECHA (MM/DD/YYYY)",  # C
    "INCOTERM",  # D
    "MONEDA",  # E
    "FLETE",  # F
    "SEGURO",  # G
    "EMBALAJE",  # H
    "OTRO",  # I
    "FUNGE COMO CERTIFICADO DE ORIGEN (S/N)",  # J
    "OBSERVACIONES DE LA VUCEM",  # K
    "NO. PARTIDA",  # L
    "NUMERO DE PARTE",  # M
    "DESCRIPCION",  # N
    "CANTIDAD",  # O
    "UNIDAD",  # P
    "PRECIO UNITARIO",  # Q
    "TOTAL",  # R
    "PAIS",  # S
    "ORDEN DE COMPRA",  # T
    "VALOR AGREGADO",  # U
    "FRACCION",  # V
    "DESCRIPCION DE PEDIMENTO",  # W
    "PESO TOTAL KGS",  # X
    "IDENTIFICADOR (1)",  # Y
    "COMPLEMENTO I (1)",  # Z
    "COMPLEMENTO II (1)",  # AA
    "COMPLEMENTO III (1)",  # AB
    "IDENTIFICADOR (2)",  # AC
    "COMPLEMENTO I (2)",  # AD
    "COMPLEMENTO II (2)",  # AE
    "COMPLEMENTO III (2)",  # AF
    "IDENTIFICADOR (3)",  # AG
    "COMPLEMENTO I (3)",  # AH
    "COMPLEMENTO II (3)",  # AI
    "COMPLEMENTO III (3)",  # AJ
    "FRACCION AMERICANA",  # AK
    "MARCA COVE (SEPARAR CON | )",  # AL
    "MODELO COVE (SEPARAR CON | )",  # AM
    "SUBMODELO COVE (SEPARAR CON | )",  # AN
    "NUMERO DE SERIE COVE (SEPARAR CON | )",  # AO
    "MARCA PEDIMENTO",  # AP
    "MODELO PEDIMENTO",  # AQ
    "CODIGO PRODUCTO PEDIMENTO",  # AR
    "DIFERENCIADOR",  # AS
]


@dataclass
class LineItem:
    clave_prv_com: Optional[str] = None
    factura: Optional[str] = None
    fecha: Optional[str] = None  # MM/DD/YYYY
    incoterm: Optional[str] = None
    moneda: Optional[str] = None
    flete: Optional[float] = None
    seguro: Optional[float] = None
    embalaje: Optional[float] = None
    otro: Optional[float] = None
    cert_origen: Optional[str] = None
    obs_vucem: Optional[str] = None
    no_partida: Optional[int] = None
    numero_parte: Optional[str] = None
    descripcion: Optional[str] = None
    cantidad: Optional[float] = None
    unidad: Optional[str] = None
    precio_unitario: Optional[float] = None
    total: Optional[float] = None
    pais: Optional[str] = None
    orden_compra: Optional[str] = None
    valor_agregado: Optional[float] = None
    fraccion: Optional[str] = None
    descripcion_pedimento: Optional[str] = None
    peso_total_kgs: Optional[float] = None
    fraccion_americana: Optional[str] = None
    marca_cove: Optional[str] = None
    modelo_cove: Optional[str] = None
    submodelo_cove: Optional[str] = None
    serie_cove: Optional[str] = None
    marca_pedimento: Optional[str] = None
    modelo_pedimento: Optional[str] = None
    codigo_producto_pedimento: Optional[str] = None
    diferenciador: Optional[str] = None
    extras: dict[str, Any] = field(default_factory=dict)

    def as_row(self) -> list[Any]:
        return [
            self.clave_prv_com,
            self.factura,
            self.fecha,
            self.incoterm,
            self.moneda,
            self.flete,
            self.seguro,
            self.embalaje,
            self.otro,
            self.cert_origen,
            self.obs_vucem,
            self.no_partida,
            self.numero_parte,
            self.descripcion,
            self.cantidad,
            self.unidad,
            self.precio_unitario,
            self.total,
            self.pais,
            self.orden_compra,
            self.valor_agregado,
            self.fraccion,
            self.descripcion_pedimento,
            self.peso_total_kgs,
            None,  # Y
            None,
            None,
            None,
            None,  # AC
            None,
            None,
            None,
            None,  # AG
            None,
            None,
            None,
            self.fraccion_americana,
            self.marca_cove,
            self.modelo_cove,
            self.submodelo_cove,
            self.serie_cove,
            self.marca_pedimento,
            self.modelo_pedimento,
            self.codigo_producto_pedimento,
            self.diferenciador,
        ]


@dataclass
class Shipment:
    source_format: str
    source_path: str
    lines: list[LineItem] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    def renumber(self) -> None:
        """Assign sequential partida numbers per factura group."""
        counters: dict[str, int] = {}
        for line in self.lines:
            key = str(line.factura or "")
            counters[key] = counters.get(key, 0) + 1
            line.no_partida = counters[key]
