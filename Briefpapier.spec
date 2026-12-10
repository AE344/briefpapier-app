# -*- mode: python ; coding: utf-8 -*-
# PyInstaller-Bauplan fuer Briefpapier.app  
import os

ARCH = os.environ.get("BP_ARCH") or None          # "universal2" oder leer (= nur dieser Mac-Typ)
ICON = "build/Briefpapier.icns" if os.path.exists("build/Briefpapier.icns") else None

a = Analysis(
    ["Briefpapier.py"],
    datas=[("ui.html", ".")],
    hiddenimports=["webview.platforms.cocoa", "_version", "Quartz", "Foundation"],
    excludes=["tkinter"],
)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name="Briefpapier",
          console=False, target_arch=ARCH)
coll = COLLECT(exe, a.binaries, a.datas, name="Briefpapier")
app = BUNDLE(
    coll,
    name="Briefpapier.app",
    icon=ICON,
    bundle_identifier="at.egger.briefpapier",
    info_plist={
        "CFBundleDisplayName": "Briefpapier",
        "CFBundleShortVersionString": os.environ.get("BP_VERSION", "1.0"),
        "CFBundleVersion": os.environ.get("BP_VERSION", "1"),
        "LSMinimumSystemVersion": "11.0",
        "NSHighResolutionCapable": True,
        "NSRequiresAquaSystemAppearance": False,   # Dunkelmodus erlauben
        # Rueckfrage-Text, wenn die App Word/Excel/Pages … zum Umwandeln steuert
        "NSAppleEventsUsageDescription":
            "Briefpapier wandelt Word-, Excel- und PowerPoint-Dateien über das installierte Programm in PDF um.",
    },
)
