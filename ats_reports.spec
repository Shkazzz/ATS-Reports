# -*- mode: python ; coding: utf-8 -*-
import os
from pathlib import Path

from PyInstaller.utils.hooks import collect_all

root = Path(SPECPATH)
compact = os.environ.get("ATS_BUILD_COMPACT") == "1"
datas, binaries, hiddenimports = collect_all("playwright")
a = Analysis(
    [str(root / "ats_app.py")],
    pathex=[str(root)],
    binaries=binaries,
    datas=datas + [(str(root / asset), ".") for asset in ("ats.ico", "ats.png")],
    hiddenimports=hiddenimports,
)
if compact:
    node = "playwright/driver/" + ("node.exe" if os.name == "nt" else "node")
    a.binaries = [item for item in a.binaries if item[0].replace("\\", "/").lower() != node]
    a.datas = [item for item in a.datas if item[0].replace("\\", "/").lower() != node]

pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, a.binaries, a.datas, [],
    name="ATS_Reports_Compact" if compact else "ATS_Reports",
    console=False,
    icon=str(root / "ats.ico"),
    upx=False,
)
