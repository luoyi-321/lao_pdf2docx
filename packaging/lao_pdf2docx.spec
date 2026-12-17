# PyInstaller spec — run from the project root:  pyinstaller packaging/lao_pdf2docx.spec
import os
from PyInstaller.utils.hooks import collect_all

ROOT = os.path.abspath(os.path.join(SPECPATH, ".."))

datas = [(os.path.join(ROOT, "web"), "web"), (os.path.join(ROOT, "fonts"), "fonts")]
binaries = []
hiddenimports = ["waitress", "fontTools.ttLib", "fontTools.pens.recordingPen"]
# PyMuPDF 2.x ships extra packages with data/model files: take them whole
for pkg in ("pymupdf", "fitz", "pymupdf_layout", "pymupdf4llm"):
    try:
        d, b, h = collect_all(pkg)
        datas += d; binaries += b; hiddenimports += h
    except Exception:
        pass

a = Analysis(
    [os.path.join(ROOT, "webapp.py")],
    pathex=[ROOT],
    datas=datas,
    binaries=binaries,
    hiddenimports=hiddenimports,
    excludes=["tkinter", "matplotlib"],
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True,
    name="LaoPDF2Word",
    console=True,            # the window shows the address and closing it quits the app
    upx=False,
    icon=None,
)
coll = COLLECT(exe, a.binaries, a.datas, name="LaoPDF2Word", upx=False)
