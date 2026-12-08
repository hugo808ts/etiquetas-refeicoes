# -*- mode: python ; coding: utf-8 -*-
# Gera uma PASTA dist\Etiquetas com o Etiquetas.exe dentro (abre em 1-2 s).
# O .exe de arquivo único levava ~9 s para abrir porque se descompactava a cada vez.
from PyInstaller.utils.hooks import collect_data_files

datas = []
datas += collect_data_files('pdfminer')


a = Analysis(
    ['etiquetas_app.py'],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # bibliotecas instaladas no Python mas que o programa não usa (só deixavam maior e mais lento)
    excludes=['llvmlite', 'numba', 'pyarrow', 'scipy', 'pandas', 'matplotlib', 'numpy',
              'IPython', 'jupyter', 'notebook', 'pytest', 'sklearn', 'torch'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='Etiquetas',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='Etiquetas',
)
