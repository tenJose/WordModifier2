# -*- mode: python ; coding: utf-8 -*-
"""
Spec para PyInstaller: genera un unico .exe autónomo (onefile) que funciona en
cualquier PC Windows sin Python ni dependencias externas instaladas.

Estrategia:
  - Embebe TODOS los modulos Python y sus dependencias nativas (PyMuPDF, pypdf,
    python-docx, pandas, numpy, lxml, openpyxl, CustomTkinter, tksheet, PIL,
    pywin32 win32com/pythoncom, etc.).
  - Recolecta y embebe explicitamente las DLLs del VC++ Runtime (vcruntime140,
    vcruntime140_1, msvcp140, concrt140) y python3.dll del entorno de build,
    de modo que la PC destino no necesite el Microsoft Visual C++ Redist.
  - Deshabilita UPX (corrompe DLLs nativas y causa crashes silenciosos en
    maquinas limpias; pesa mas pero es mas portable).
  - console=False (app windowed; no abre terminal).
  - datas: lang.json para i18n y assets/ para iconos de la UI.
"""
import glob
import os
import sys

from PyInstaller.config import CONF
from PyInstaller.utils.hooks import collect_all


PROJECT_ROOT = os.path.abspath(SPECPATH)
CONF['distpath'] = os.path.join(PROJECT_ROOT, 'bins')

customtkinter_datas, customtkinter_binaries, customtkinter_hiddenimports = (
    collect_all('customtkinter')
)
messagebox_datas, messagebox_binaries, messagebox_hiddenimports = collect_all(
    'CTkMessagebox'
)
fitz_datas, fitz_binaries, fitz_hiddenimports = collect_all('fitz')


def _collect_runtime_dlls():
    """Busca DLLs del VC++ Runtime y python3.dll en el entorno de build.

    Returns una lista de tuplas (src_path, '.') lista para `binaries=` de
    Analysis. Si las DLLs no se encuentran (ej. CI con VCRuntime ya en PATH),
    simplemente no se añaden y el exe caera al sistema host — pero en PCs sin
    el redist, tenerlas embebidas evita el error 0xc000007b al arranque.
    """
    candidates = [
        'vcruntime140.dll',
        'vcruntime140_1.dll',
        'msvcp140.dll',
        'concrt140.dll',
        'python3.dll',
        'python313.dll',
    ]
    py_dir = os.path.dirname(sys.executable)
    dlls_dir = os.path.join(py_dir, 'DLLs')
    search_dirs = [py_dir, dlls_dir]
    found = []
    seen = set()
    for name in candidates:
        for d in search_dirs:
            p = os.path.join(d, name)
            if os.path.isfile(p) and p not in seen:
                found.append((p, '.'))
                seen.add(p)
                break
    return found


a = Analysis(
    [os.path.join(PROJECT_ROOT, 'main.py')],
    pathex=[PROJECT_ROOT],
    binaries=(
        _collect_runtime_dlls()
        + customtkinter_binaries
        + messagebox_binaries
        + fitz_binaries
    ),
    datas=[
        (os.path.join(PROJECT_ROOT, 'Util', 'config', 'lang.json'), 'config'),
        (os.path.join(PROJECT_ROOT, 'assets'), 'assets'),
    ] + customtkinter_datas + messagebox_datas + fitz_datas,
    hiddenimports=[
        # --- Motor PDF (Windows: Word COM; multiplataforma: fitz/pypdf) ---
        'fitz',
        'pypdf',
        'pdf2docx',
        'cv2',
        'win32com',
        'win32com.client',
        'win32com.client.util',
        'pythoncom',
        'pywintypes',
        # --- Subpackage Util.pdf: imports relativos que PyInstaller a veces
        #     no resuelve al analizar el bytecode estaticamente.
        'Util.pdf',
        'Util.pdf.PdfManager',
        'Util.pdf.PdfWindow',
        'Util.pdf.MacroWindow',
        'Util.pdf.macro',
        'Util.pdf.pdf_ops',
        'Util.pdf.win_com',
        'Util.pdf.sequence',
        # --- Subpackage Util (submodulos cargados en runtime por MyApp/DataProcess) ---
        'Util.FileManager',
        'Util.MyApp',
        'Util.DataProcess',
        'Util.TableSelector',
        'Util.office',
        'Util.template_scan',
        'Util.recent_values',
        'Util.data_import',
        'Util.data_import.csv_reader',
        'Util.data_import.errors',
        'Util.data_import.excel_reader',
        'Util.data_import.json_reader',
        'Util.data_import.models',
        'Util.data_import.service',
        'Util.data_import.table_detection',
        'Util.data_import.word_reader',
        'Util.LanguageManager',
        'Util.ui_theme',
        'Util.config',
        'Util.DataEntity',
        # --- DataProcess.loaders: XLSX/DOCX/SPSS/JSON ---
        'openpyxl',
        'docx2txt',
        # --- UI: CustomTkinter / CTkMessagebox / tksheet / darkdetect / pillow ---
        'customtkinter',
        'CTkMessagebox',
        'tkinter',
        'tkinter.ttk',
        'tkinter.filedialog',
        'tkinter.messagebox',
        'tkinter.simpledialog',
        'tksheet',
        'darkdetect',
        'PIL',
        'PIL._tkinter_finder',
        # --- Otros deps transitorios ---
        'lxml',
        'lxml.etree',
        'pandas',
        'numpy',
        'dateutil',
        'json',
    ] + customtkinter_hiddenimports + messagebox_hiddenimports + fitz_hiddenimports,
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
    a.binaries,
    a.datas,
    [],
    name='DockGen',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
