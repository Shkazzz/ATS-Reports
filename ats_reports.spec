# -*- mode: python ; coding: utf-8 -*-
import os
from pathlib import Path

from PyInstaller.utils.hooks import collect_all

root = Path(SPECPATH)
public_key = root / "ats_license_public.bin"
if not public_key.is_file() or public_key.stat().st_size != 32:
    raise SystemExit("Missing or invalid ats_license_public.bin. See the licence provisioning instructions in README.md.")
compact = os.environ.get("ATS_BUILD_COMPACT") == "1"
datas, binaries, hiddenimports = collect_all("playwright")
a = Analysis(
    [str(root / "ats_app.py")],
    pathex=[str(root)],
    binaries=binaries,
    datas=datas + [(str(root / asset), ".") for asset in ("ats.ico", "ats.png", public_key.name)],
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
