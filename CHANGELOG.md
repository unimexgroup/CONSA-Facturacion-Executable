# CONSA Facturacion Executable

## [v1.0.2] — 2026-08-12

### Changed
- **PARTIDAS default is now one output row per source line** (no aggregation).
  Team confirmed this matches how they review the file. Use `--aggregate` only
  if you want the old roll-up by (factura, part, price).

## [v1.0.1] — 2026-08-11

### Fixed
- **Multi-sheet PARTIDAS exports** (e.g. `Partidas Fac KOCU4884272.xls`) are
  now read from the full partidas table instead of the thin `Sheet1` summary.
  Those files put Factura / Fracción / Cant. UM on a second sheet named
  `Partidas Fac …`; v1.0.0 always used sheet 0 and failed with "Could not find
  PARTIDAS header". Single-sheet exports (e.g. MIM26) are unchanged.

## [v1.0.0] — 2026-08-10

### Added
- Portable Windows executable that creates `entrada/`, `salida/`, `registros/`,
  and `plantilla/` next to itself on first run.
- Parsers for Kohler-style `FACTURA`, Tuopu `CIPL` (+ packing list), and Mexican
  `PARTIDAS` exports; fills `FormatoDocumentoFacturaCompleto.xlsx`.
- **Automatic updates from GitHub Releases** (same pattern as UnimexFTZ): the
  exe only checks for a newer version after a run that had a problem (failed /
  skipped file). If a newer build exists it downloads, installs, relaunches,
  and reprocesses `entrada/`. Clean runs never touch the network. Offline
  machines keep the current version with a short note.

*Note:* install v1.0.0 once manually; later versions arrive on their own. Keep
the exe in a **user-writable** folder (not Program Files).
