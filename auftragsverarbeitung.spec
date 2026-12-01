# PyInstaller-Spezifikation fuer die Auftragsverarbeitung.
#
# Lokaler Build (Tesseract muss separat installiert sein):
#   pyinstaller auftragsverarbeitung.spec
#
# Build mit eingebauter Tesseract-Kopie (kein separates Tesseract-Setup auf dem
# Zielrechner noetig, nur fuer eingescannte PDF-Auftraege): vorher einen vollstaendigen Tesseract-Ordner (tesseract.exe,
# DLLs, tessdata/) nach vendor/tesseract legen - das macht automatisch die
# GitHub-Actions-Pipeline unter .github/workflows/build-windows.yml.

from pathlib import Path

vendor_tesseract = Path("vendor/tesseract")
extra_datas = [("installer/auftragsverarbeitung.ico", ".")]
if vendor_tesseract.exists():
    extra_datas.append((str(vendor_tesseract), "tesseract"))

a = Analysis(
    ["app_auftrag.py"],
    pathex=[],
    binaries=[],
    datas=extra_datas,
    hiddenimports=["fitz", "win32com.client", "pythoncom", "pywintypes"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="Auftragsverarbeitung",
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
    icon="installer/auftragsverarbeitung.ico",
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="Auftragsverarbeitung",
)
