# -*- mode: python ; coding: utf-8 -*-
# PyInstaller · COLLAR·3D (un solo .exe, sin consola)
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

datas = [("app/ui", "ui"), ("assets", "assets")]
for pkg in ("plotly", "docx", "pptx", "pdfminer", "ezdxf", "webview"):
    datas += collect_data_files(pkg)
hidden = collect_submodules("ezdxf") + collect_submodules("webview") + ["pytesseract", "cv2", "fitz", "pdfplumber"]

a = Analysis(["app/main.py"], pathex=["app"], binaries=[], datas=datas, hiddenimports=hidden,
             excludes=["tkinter", "IPython", "jupyter", "notebook", "pytest"], noarchive=False)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name="COLLAR3D", icon="assets/collar3d.ico",
          console=False, upx=False, runtime_tmpdir=None, disable_windowed_traceback=False)
