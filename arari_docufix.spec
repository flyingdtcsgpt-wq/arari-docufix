# PyInstaller 설정 (Windows)   pyinstaller arari_docufix.spec --noconfirm
#  engine/node/node.exe 와 engine/node_modules(kordoc)를 함께 넣는다 (CI 가 준비)
import os
import sys
from PyInstaller.utils.hooks import collect_submodules

datas = [("assets", "assets")]
for sub in ("engine/node_modules", "engine/node"):
    if os.path.isdir(sub):
        datas.append((sub, sub))
hidden = ["docufix.selftest", "fontTools.subset", "lxml._elementpath", "docx", "pptx", "openpyxl", "markdown",
          "pytesseract"]
if sys.platform == "win32":
    hidden += collect_submodules("winrt") + ["win32com", "win32com.client", "pythoncom", "pywintypes"]
excludes = ["onnxruntime", "networkx", "pymupdf4llm", "pymupdf_layout", "pymupdf.layout", "tkinter", "matplotlib",
            "scipy", "pandas", "IPython", "pytest", "PySide6.QtWebEngineCore", "PySide6.QtQml", "PySide6.QtQuick",
            "PySide6.QtPdf", "PySide6.QtMultimedia", "PySide6.Qt3DCore"]
a = Analysis(["arari_docufix.py"], pathex=["."], datas=datas, hiddenimports=hidden, excludes=excludes)
_DROP = ("pymupdf/layout", "pymupdf\\layout", "mupdf-devel", "Qt/translations", "Qt\\translations",
         "QtWebEngine", "Qt6Pdf", "Qt6Quick", "Qt6Qml")
a.datas = [d for d in a.datas if not any(x in d[0] for x in _DROP)]
a.binaries = [b for b in a.binaries if not any(x in b[0] for x in _DROP)]
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name="ArariDocuFix", console=False,
          icon="assets/icon.ico", upx=False)
coll = COLLECT(exe, a.binaries, a.datas, name="ArariDocuFix", upx=False)
