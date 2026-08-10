# -*- coding: utf-8 -*-
"""Portable folder layout next to the .exe."""
from __future__ import annotations

import shutil
import sys
from datetime import datetime
from pathlib import Path

# Spanish folder names for the team drop zone
DIR_ENTRADA = "entrada"
DIR_SALIDA = "salida"
DIR_REGISTROS = "registros"
DIR_PLANTILLA = "plantilla"
TEMPLATE_NAME = "FormatoDocumentoFacturaCompleto.xlsx"

INPUT_GLOBS = ("*.xlsx", "*.xls")


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def resource_path(*parts: str) -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS, *parts)  # type: ignore[attr-defined]
    return app_dir().joinpath(*parts)


def workspace_paths(root: Path | None = None) -> dict[str, Path]:
    base = root or app_dir()
    return {
        "root": base,
        "entrada": base / DIR_ENTRADA,
        "salida": base / DIR_SALIDA,
        "registros": base / DIR_REGISTROS,
        "plantilla": base / DIR_PLANTILLA,
        "template_file": base / DIR_PLANTILLA / TEMPLATE_NAME,
    }


def ensure_workspace(root: Path | None = None) -> tuple[dict[str, Path], bool]:
    """
    Create entrada/salida/registros/plantilla if missing.
    Returns (paths, created_folders). created_folders=True means this was the
    first setup pass and the user should be asked to drop files into entrada/.
    """
    paths = workspace_paths(root)
    created_folders = False

    for key in ("entrada", "salida", "registros", "plantilla"):
        folder = paths[key]
        if not folder.exists():
            folder.mkdir(parents=True, exist_ok=True)
            created_folders = True

    template_dst = paths["template_file"]
    if not template_dst.exists():
        bundled = resource_path(TEMPLATE_NAME)
        if bundled.is_file():
            shutil.copy2(bundled, template_dst)
        else:
            # Dev fallback: template may sit in project root
            alt = app_dir() / TEMPLATE_NAME
            if alt.is_file():
                shutil.copy2(alt, template_dst)

    # Small readme markers (only if empty / missing)
    _write_if_missing(
        paths["entrada"] / "LEEME.txt",
        "Coloca aqui los archivos del cliente (.xlsx / .xls):\n"
        "- FACTURA ####.xlsx\n"
        "- CIPL / packing list .xlsx\n"
        "- PARTIDAS FACTURA *.xls\n\n"
        "Luego vuelve a ejecutar FormatoDocumentoFactura.exe\n",
    )
    _write_if_missing(
        paths["salida"] / "LEEME.txt",
        "Aqui se guardan los archivos SIMPLUS generados.\n",
    )
    _write_if_missing(
        paths["registros"] / "LEEME.txt",
        "Aqui se guardan las bitacoras de cada ejecucion.\n",
    )
    _write_if_missing(
        paths["plantilla"] / "LEEME.txt",
        f"Deja aqui la plantilla {TEMPLATE_NAME}.\n"
        "Se copia automaticamente la primera vez que corres el programa.\n",
    )

    return paths, created_folders


def _write_if_missing(path: Path, text: str) -> None:
    if not path.exists():
        path.write_text(text, encoding="utf-8")


def list_input_files(entrada: Path) -> list[Path]:
    files: list[Path] = []
    for pattern in INPUT_GLOBS:
        files.extend(entrada.glob(pattern))
    # Skip Excel lock files and readmes
    cleaned = []
    for f in files:
        name = f.name
        if name.startswith("~$"):
            continue
        if name.lower() == "leeme.txt":
            continue
        cleaned.append(f)
    return sorted(set(cleaned), key=lambda p: p.name.lower())


def new_log_path(registros: Path) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return registros / f"ejecucion_{stamp}.log"


class TeeLogger:
    """Write to console and a log file."""

    def __init__(self, log_path: Path):
        self.log_path = log_path
        self._fh = log_path.open("w", encoding="utf-8")

    def write(self, message: str) -> None:
        print(message)
        self._fh.write(message + "\n")
        self._fh.flush()

    def close(self) -> None:
        self._fh.close()
