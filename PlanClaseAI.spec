# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import copy_metadata, collect_all, collect_submodules
import os
import streamlit

streamlit_dir = os.path.dirname(streamlit.__file__)
static_dir = os.path.join(streamlit_dir, "static")

datas = [
    (static_dir, 'streamlit/static'),
    ('Plantilla.xlsx', '.'),
    ('Plantilla.md', '.'),
    ('Rubrica.md', '.'),
    ('donacion_qr.jpg', '.'),
    ('app.py', '.'),
    ('catalog_service.py', '.'),
    ('pea_parser.py', '.'),
    ('gemini_service.py', '.'),
    ('excel_generator.py', '.'),
    ('PEA.md', '.'),
    ('PEA.pdf', '.'),
]
datas += copy_metadata('streamlit')
datas += copy_metadata('google-genai')
datas += copy_metadata('openpyxl')
datas += copy_metadata('requests')

# Streamlit importa módulos internos de forma dinámica (p. ej. magic_funcs),
# por lo que se recolectan TODOS sus submódulos, datos y binarios.
st_datas, st_binaries, st_hidden = collect_all('streamlit')
datas += st_datas

extra_hidden = list(st_hidden)
for pkg in ['google.genai', 'openpyxl', 'pypdf', 'docx', 'mammoth', 'requests']:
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
        'google.genai',
        'google.genai.types',
        'google.genai.errors',
        'requests',
        'requests.adapters',
        'urllib3',
        'certifi',
        'charset_normalizer',
        'idna',
        'pypdf',
        'mammoth',
        'docx',
        'catalog_service',
        'pea_parser',
        'gemini_service',
        'excel_generator'
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='PlanClaseAI',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=True,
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
    name='PlanClaseAI',
)
