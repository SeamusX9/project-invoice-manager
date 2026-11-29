# -*- mode: python ; coding: utf-8 -*-
from pathlib import Path

from PyInstaller.utils.hooks import collect_all, collect_data_files

block_cipher = None
root = Path(SPECPATH)

ctk_datas, ctk_binaries, ctk_hidden = collect_all("customtkinter")
dnd_datas = collect_data_files("tkinterdnd2")

a = Analysis(
    [str(root / "run_project.py")],
    pathex=[str(root), str(root / "app")],
    binaries=ctk_binaries,
    datas=[
        (str(root / "sea.ico"), "."),
        *ctk_datas,
        *dnd_datas,
    ],
    hiddenimports=[
        "parser",
        "exporter",
        "verify",
        "project",
        "project.ui",
        "project.models",
        "project.store",
        "project.logic",
        "project.excel_io",
        "tkinterdnd2",
        "PIL",
        "pymupdf",
        "fitz",
        "openpyxl",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "torch", "torchvision", "torchaudio", "tensorflow", "onnxruntime",
        "transformers", "pandas", "scipy", "matplotlib", "cv2", "av",
        "yt_dlp", "sympy", "IPython", "notebook", "pytest", "sqlalchemy",
        "pyarrow", "sklearn", "numba", "llvmlite",
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name="项目进销项发票管理",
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
    icon=str(root / "sea.ico"),
)
