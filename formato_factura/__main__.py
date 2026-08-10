# -*- coding: utf-8 -*-
"""
CONSA Facturacion Executable — portable FormatoDocumentoFactura converter.

Double-click workflow:
  1) First run creates entrada / salida / registros / plantilla next to the .exe
  2) User drops client files into entrada/
  3) Next double-click processes them into salida/ and writes a log in registros/

Self-update (same pattern as UnimexFTZ): only after a run with problems does the
frozen exe check GitHub Releases. If a newer build exists it installs, relaunches,
and reprocesses entrada/.
"""
from __future__ import annotations

import argparse
import sys
import traceback
from pathlib import Path

from formato_factura.detect import detect_format
from formato_factura.gui import show_error, show_info, show_warning
from formato_factura.parsers import PARSERS
from formato_factura.paths import (
    DIR_ENTRADA,
    DIR_PLANTILLA,
    DIR_REGISTROS,
    DIR_SALIDA,
    TEMPLATE_NAME,
    TeeLogger,
    ensure_workspace,
    list_input_files,
    new_log_path,
)
from formato_factura.writer import write_formato

try:
    from _version import VERSION as __version__
except ImportError:
    __version__ = "0.0.0"

TOOL_PREFIX = "consa"
ASSET_NAME = "CONSA-Facturacion.exe"
APP_TITLE = "CONSA Facturacion"


def convert_one(
    src: Path,
    template: Path,
    output_dir: Path,
    force_format: str | None = None,
    no_aggregate: bool = False,
) -> Path:
    if not src.exists():
        raise FileNotFoundError(f"No se encontro el archivo de entrada: {src}")
    if not template.exists():
        raise FileNotFoundError(
            f"No se encontro la plantilla: {template}\n"
            f"Coloca {TEMPLATE_NAME} en la carpeta '{DIR_PLANTILLA}'."
        )

    fmt = force_format or detect_format(src)
    if fmt not in PARSERS:
        raise ValueError(f"Formato desconocido: {fmt}")

    parser = PARSERS[fmt]
    if fmt == "partidas":
        shipment = parser(src, aggregate=not no_aggregate)
    else:
        shipment = parser(src)

    if not shipment.lines:
        raise ValueError(f"No se leyeron partidas de {src.name}")

    factura = next((ln.factura for ln in shipment.lines if ln.factura), src.stem)
    safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in str(factura))
    out = output_dir / f"SIMPLUS_{safe}_FormatoDocumentoFactura.xlsx"
    write_formato(shipment, template, out)
    return out


def _maybe_self_update(problem_count: int, log: TeeLogger | None = None) -> bool:
    """After a troubled run, check GitHub Releases. True => relaunch scheduled."""
    if problem_count <= 0 or not getattr(sys, "frozen", False):
        return False
    try:
        import updater

        updated = updater.check_and_update(TOOL_PREFIX, ASSET_NAME, __version__)
        if updated and log is not None:
            log.write("[update] Nueva version instalada; reiniciando...")
        return updated
    except Exception as e:
        msg = f"[update] omitido ({type(e).__name__})."
        print(msg)
        if log is not None:
            log.write(msg)
        return False


def run_folder_workflow(
    force_format: str | None = None,
    no_aggregate: bool = False,
) -> int:
    paths, first_run = ensure_workspace()
    log = TeeLogger(new_log_path(paths["registros"]))

    try:
        log.write(f"{APP_TITLE}  v{__version__}")
        log.write(f"Carpeta de trabajo: {paths['root']}")
        log.write(
            f"Carpetas: {DIR_ENTRADA}/ {DIR_SALIDA}/ {DIR_REGISTROS}/ {DIR_PLANTILLA}/"
        )

        if first_run:
            msg = (
                f"{APP_TITLE}  v{__version__}\n\n"
                "Se crearon las carpetas de trabajo junto al ejecutable:\n\n"
                f"  {DIR_ENTRADA}/     ← coloca aqui los archivos del cliente\n"
                f"  {DIR_PLANTILLA}/   ← plantilla SIMPLUS (ya se copio)\n"
                f"  {DIR_SALIDA}/      ← aqui saldran los archivos generados\n"
                f"  {DIR_REGISTROS}/   ← bitacoras de cada ejecucion\n\n"
                f"1) Copia los archivos del cliente a '{DIR_ENTRADA}'\n"
                "2) Vuelve a dar doble clic al .exe"
            )
            log.write("Primera ejecucion: carpetas inicializadas.")
            show_info("Configuracion inicial", msg)
            return 0

        if not paths["template_file"].exists():
            msg = (
                f"Falta la plantilla '{TEMPLATE_NAME}' en la carpeta '{DIR_PLANTILLA}'.\n"
                "Copiala ahi y vuelve a ejecutar."
            )
            log.write("ERROR: " + msg.replace("\n", " "))
            # Missing plantilla counts as a problem → may self-update
            if _maybe_self_update(1, log):
                show_info(
                    "Actualizacion",
                    "Se encontro una version nueva. El programa se reiniciara solo.",
                )
                return 0
            show_error("Falta plantilla", msg)
            return 1

        inputs = list_input_files(paths["entrada"])
        if not inputs:
            msg = (
                f"No hay archivos en '{DIR_ENTRADA}'.\n\n"
                "Coloca ahi los .xlsx / .xls del cliente y vuelve a ejecutar."
            )
            log.write("Sin archivos de entrada.")
            show_warning("Sin archivos", msg)
            return 0

        results: list[str] = []
        errors: list[str] = []

        for src in inputs:
            log.write(f"\nProcesando: {src.name}")
            try:
                out = convert_one(
                    src,
                    paths["template_file"],
                    paths["salida"],
                    force_format=force_format,
                    no_aggregate=no_aggregate,
                )
                line = f"OK  {src.name} -> {out.name}"
                log.write(line)
                results.append(line)
            except Exception as e:
                line = f"ERROR  {src.name}: {e}"
                log.write(line)
                log.write(traceback.format_exc())
                errors.append(line)

        problem_count = len(errors)
        summary = (
            f"{APP_TITLE}  v{__version__}\n\n"
            f"Procesados: {len(results)}  |  Errores: {len(errors)}\n\n"
            + ("\n".join(results + errors) if (results or errors) else "Sin cambios.")
            + f"\n\nSalida: {paths['salida']}\nBitacora: {log.log_path.name}"
        )
        log.write("\n" + summary.replace("\n\n", "\n"))

        # Self-heal: only after problems, then relaunch reprocesses entrada/
        if _maybe_self_update(problem_count, log):
            show_info(
                "Actualizacion",
                "Hubo archivos que no se pudieron procesar y hay una version "
                "nueva disponible.\n\nSe instalara y reiniciara sola para "
                "reintentarlos.",
            )
            return 0

        if errors and not results:
            show_error("Error al procesar", summary)
            return 1
        if errors:
            show_warning("Completado con errores", summary)
            return 1

        show_info("Listo", summary)
        return 0
    finally:
        log.close()


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description=(
            f"{APP_TITLE} v{__version__} — convierte facturas del cliente al "
            "FormatoDocumentoFacturaCompleto. Sin argumentos usa las carpetas "
            "entrada/salida/registros/plantilla."
        )
    )
    p.add_argument(
        "input",
        type=Path,
        nargs="*",
        help="(Opcional) archivo(s) sueltos; si se omiten, se usa la carpeta entrada/",
    )
    p.add_argument(
        "-t",
        "--template",
        type=Path,
        default=None,
        help="Plantilla (por defecto: plantilla/FormatoDocumentoFacturaCompleto.xlsx)",
    )
    p.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Archivo o carpeta de salida (por defecto: salida/)",
    )
    p.add_argument(
        "-f",
        "--format",
        choices=sorted(PARSERS.keys()),
        default=None,
        help="Forzar formato de origen",
    )
    p.add_argument(
        "--no-aggregate",
        action="store_true",
        help="En partidas: no agregar filas duplicadas",
    )
    p.add_argument(
        "--version",
        action="version",
        version=f"{APP_TITLE} {__version__}",
    )
    return p


def run_cli(args: argparse.Namespace) -> int:
    """Advanced path: explicit files on the command line."""
    print(f"{APP_TITLE}  v{__version__}")
    paths, _ = ensure_workspace()
    template = args.template or paths["template_file"]
    output_dir = args.output if args.output and args.output.is_dir() else paths["salida"]
    if args.output and args.output.suffix.lower() in {".xlsx", ".xls"}:
        if len(args.input) != 1:
            print("ERROR: -o archivo.xlsx solo aplica con un archivo de entrada")
            return 1
        out = convert_one(
            Path(args.input[0]),
            Path(template),
            Path(args.output).parent,
            force_format=args.format,
            no_aggregate=args.no_aggregate,
        )
        target = Path(args.output)
        if out.resolve() != target.resolve():
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(out.read_bytes())
            if out.exists() and out.resolve() != target.resolve():
                out.unlink()
            out = target
        print(f"output: {out}")
        return 0

    results = []
    errors = 0
    for src in args.input:
        try:
            out = convert_one(
                Path(src),
                Path(template),
                Path(output_dir),
                force_format=args.format,
                no_aggregate=args.no_aggregate,
            )
            print(f"OK {src} -> {out}")
            results.append(out)
        except Exception as e:
            print(f"ERROR {src}: {e}")
            errors += 1

    if _maybe_self_update(errors):
        return 0
    return 0 if results and not errors else 1


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    try:
        args = build_parser().parse_args(argv)
        if args.input:
            return run_cli(args)
        return run_folder_workflow(
            force_format=args.format,
            no_aggregate=args.no_aggregate,
        )
    except SystemExit as e:
        code = int(e.code) if isinstance(e.code, int) else 1
        return code
    except Exception as e:
        traceback.print_exc()
        # Crash counts as a problem → try self-update before surfacing the error
        if _maybe_self_update(1):
            try:
                show_info(
                    "Actualizacion",
                    "Ocurrio un error y hay una version nueva. Reiniciando...",
                )
            except Exception:
                pass
            return 0
        try:
            show_error("Error", str(e))
        except Exception:
            pass
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
