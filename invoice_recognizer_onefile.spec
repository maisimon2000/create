# -*- mode: python ; coding: utf-8 -*-
# invoice_recognizer_onefile.spec
#
# 打包为单个 EXE 文件，双击直接运行
# 打包命令：pyinstaller invoice_recognizer_onefile.spec --clean

import os
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

# ══ 修改为你的 Tesseract 安装路径 ═════════════════════════════════════════════
TESSERACT_DIR = r"C:\Program Files\Tesseract-OCR"

# ── 收集 Tesseract 所有文件 ───────────────────────────────────────────────────
tess_binaries = []
tess_datas    = []

if os.path.isdir(TESSERACT_DIR):
    for root, dirs, files in os.walk(TESSERACT_DIR):
        rel = os.path.relpath(root, TESSERACT_DIR)
        dst = os.path.join("tesseract", rel).rstrip("\\.")
        for f in files:
            src_f = os.path.join(root, f)
            if f.lower().endswith((".exe", ".dll")):
                tess_binaries.append((src_f, dst))
            else:
                tess_datas.append((src_f, dst))
else:
    print(f"[警告] 未找到 Tesseract 目录：{TESSERACT_DIR}")
    print("  请修改 spec 文件顶部的 TESSERACT_DIR")

# ── Python 包数据文件 ─────────────────────────────────────────────────────────
extra_datas = (
      collect_data_files("pdfplumber")
    + collect_data_files("pdfminer")
    + collect_data_files("PIL")
    + collect_data_files("openpyxl")
    + tess_datas
)

hidden_imports = (
      collect_submodules("pdfplumber")
    + collect_submodules("pdfminer")
    + collect_submodules("PIL")
    + collect_submodules("openpyxl")
    + ["pytesseract", "xml.etree.ElementTree",
       "tkinter", "tkinter.filedialog", "tkinter.messagebox", "tkinter.ttk",
       "threading", "pathlib", "re"]
)

# ═════════════════════════════════════════════════════════════════════════════
a = Analysis(
    ["invoice_recognizer.py"],
    pathex=["."],
    binaries=tess_binaries,
    datas=extra_datas,
    hiddenimports=hidden_imports,
    hookspath=[],
    runtime_hooks=[],
    excludes=["matplotlib", "numpy", "scipy", "pandas",
              "IPython", "jupyter", "PyQt5", "wx"],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,    # 全部打入单文件
    a.datas,       # 全部打入单文件
    [],
    name="发票识别工具",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,   # 不弹黑窗口
    icon=None,       # 可填 "invoice.ico" 自定义图标
)
