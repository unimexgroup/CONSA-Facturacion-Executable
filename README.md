# CONSA Facturacion Executable

Portable Windows tool that fills `FormatoDocumentoFacturaCompleto.xlsx` from
client invoice workbooks. Same distribution / self-update pattern as
[`unimexgroup/UnimexFTZ`](https://github.com/unimexgroup/UnimexFTZ).

## For the team

1. Download `CONSA-Facturacion.exe` from the latest
   [Release](https://github.com/unimexgroup/CONSA-Facturacion-Executable/releases).
2. Put it in a writable folder (Documents, Desktop, shared drive — **not**
   Program Files).
3. Double-click once → creates:

```
entrada/      ← put client .xlsx / .xls here
plantilla/    ← SIMPLUS template (copied automatically)
salida/       ← generated SIMPLUS files
registros/    ← run logs
```

4. Drop files into `entrada/` and double-click again.

If a file fails and a newer release exists, the exe updates itself and retries.

## For developers

```powershell
pip install -r requirements.txt
python -m formato_factura path\to\factura.xlsx
python validate.py
python -m PyInstaller --noconfirm --clean CONSA-Facturacion.spec
```

### Shipping a new version

1. Bump `VERSION` in `_version.py` and add a `CHANGELOG.md` entry.
2. Commit and push to `master`.
3. Tag and push: `git tag consa-vX.Y.Z && git push origin consa-vX.Y.Z`
4. GitHub Actions builds the exe and publishes the Release. Team machines pick
   it up on the next failed run.

Tag number **must** match `_version.py` or the workflow fails.
