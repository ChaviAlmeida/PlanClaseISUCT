# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import copy_metadata, collect_all, collect_submodules
import os
import streamlit

streamlit_dir = os.path.dirname(streamlit.__file__)
static_dir = os.path.join(streamlit_dir, "static")

datas = [
    (static_dir, 'streamlit/static'),
    ('app.py', '.'),
    ('pea_extractor.py', '.'),
    ('calendar_engine.py', '.'),
    ('content_distributor.py', '.'),
    ('excel_writer.py', '.'),
    ('AMCT-603 INDUSTRIA 4.0 resumen old.docx', '.'),
    ('MCTNC-72 INDUSTRIA 4.0-1.docx', '.'),
]
datas += copy_metadata('streamlit')
datas += copy_metadata('openpyxl')
datas += copy_metadata('python-docx')
datas += copy_metadata('pypdf')
datas += copy_metadata('pandas')

st_datas, st_binaries, st_hidden = collect_all('streamlit')
datas += st_datas

extra_hidden = list(st_hidden)
for pkg in ['openpyxl', 'pypdf', 'docx', 'pandas']:
    try:
        extra_hidden += collect_submodules(pkg)
    except Exception:
        pass

a = Analysis(
    ['run_app.py'],
    pathex=[],
    binaries=st_binaries,
    datas=datas,
    hiddenimports=extra_hidden + [
        'streamlit',
        'streamlit.web.cli',
        'streamlit.runtime.scriptrunner.magic_funcs',
        'openpyxl',
        'pypdf',
        'docx',
        'pandas',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['matplotlib', 'scipy', 'IPython', 'torch'],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='PlanificadorClases',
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
    name='PlanificadorClases',
)
