# -*- mode: python ; coding: utf-8 -*-
import os
from pathlib import Path

root = Path(SPECPATH)
public_key = root / "ats_license_public.bin"
if not public_key.is_file() or public_key.stat().st_size != 32:
    raise SystemExit("Missing or invalid ats_license_public.bin. See the licence provisioning instructions in README.md.")
name = "ATS_Reports_Compact" if os.environ.get("ATS_BUILD_COMPACT") == "1" else "ATS_Reports"
a = Analysis(
    [str(root / "ats_app.py")],
    pathex=[str(root)],
    datas=[(str(root / asset), ".") for asset in ("ats.ico", "ats.png", public_key.name)],
    excludes=["playwright"],
)

pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, a.binaries, a.datas, [],
    name=name,
    console=False,
    icon=str(root / "ats.ico"),
    upx=False,
)
