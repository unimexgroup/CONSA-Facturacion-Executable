# -*- mode: python ; coding: utf-8 -*-
# One-file build for CONSA-Facturacion.exe

hidden = [
    'formato_factura',
    'formato_factura.__main__',
    'formato_factura.detect',
    'formato_factura.models',
    'formato_factura.utils',
    'formato_factura.writer',
    'formato_factura.paths',
    'formato_factura.gui',
    'formato_factura.parsers',
    'formato_factura.parsers.factura',
    'formato_factura.parsers.cipl',
    'formato_factura.parsers.partidas',
    'formato_factura.parsers.layout',
    'formato_factura.parsers.expo',
    '_version',
    'updater',
    'openpyxl',
    'xlrd',
    'tkinter',
]

a = Analysis(
    ['run_consa_facturacion.py'],
    pathex=[],
    binaries=[],
    datas=[('FormatoDocumentoFacturaCompleto.xlsx', '.')],
    hiddenimports=hidden,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'pandas',
        'numpy',
        'scipy',
        'matplotlib',
        'PIL',
        'IPython',
        'pytest',
    ],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='CONSA-Facturacion',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
