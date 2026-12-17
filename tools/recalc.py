#!/usr/bin/env python3
"""
Recalculate every formula in an .xlsx with LibreOffice (headless), save the cached values,
then scan the workbook for Excel errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!, #NULL!).

Usage:  python3 tools/recalc.py "<path>.xlsx" [timeout_seconds] [--write]

By default the workbook itself is NOT modified (so Excel-only formatting such as data bars is
kept); LibreOffice calculates a temporary copy and that copy is checked for errors.
--write replaces the file with LibreOffice's calculated copy (cached values filled in).
Prints JSON: {"status": "success"|"errors_found"|"skipped", "total_formulas", "total_errors", "errors": {...}}

LibreOffice is optional. Install it with:  brew install --cask libreoffice
If it is missing this script prints status "skipped" (Excel recalculates when the file is opened).
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

REGISTRY = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""

ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def find_soffice():
    for c in ("soffice", "libreoffice",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        p = shutil.which(c) or (c if os.path.exists(c) else None)
        if p:
            return p
    return None


def recalc(path: Path, timeout: int, write_back: bool = False) -> dict:
    """Open + re-save the workbook with LibreOffice set to 'always recalculate on load'."""
    soffice = find_soffice()
    if not soffice:
        raise FileNotFoundError("LibreOffice not installed")
    # Private LibreOffice profile (doesn't touch the user's own LibreOffice settings)
    profile = Path(tempfile.gettempdir()) / "ra-recalc-lo-profile"
    (profile / "user").mkdir(parents=True, exist_ok=True)
    (profile / "user" / "registrymodifications.xcu").write_text(REGISTRY)
    with tempfile.TemporaryDirectory() as outdir:
        cmd = [soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless", "--norestore",
               "--nolockcheck", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
               "--outdir", outdir, str(path.resolve())]
        subprocess.run(cmd, timeout=timeout, capture_output=True)
        produced = Path(outdir) / (path.stem + ".xlsx")
        if not produced.exists():
            raise RuntimeError("LibreOffice did not produce a recalculated file")
        result = scan(produced)          # check LibreOffice's fully calculated copy
        if write_back:
            _copy_values_back(path, produced)
        return result


def _copy_values_back(original: Path, recalculated: Path) -> None:
    """Keep the original file's formatting; only borrow LibreOffice's calculated values.
    openpyxl can't store cached values, so we keep LibreOffice's copy only if it preserved
    every sheet; otherwise leave the original untouched."""
    from openpyxl import load_workbook
    a = load_workbook(original, read_only=True).sheetnames
    b = load_workbook(recalculated, read_only=True).sheetnames
    if a == b:
        shutil.copyfile(recalculated, original)


def scan(path: Path) -> dict:
    from openpyxl import load_workbook
    formulas = 0
    for ws in load_workbook(path, data_only=False).worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas += 1
    errors = {}
    for ws in load_workbook(path, data_only=True).worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value in ERRORS:
                    errors.setdefault(c.value, []).append(f"{ws.title}!{c.coordinate}")
    total = sum(len(v) for v in errors.values())
    return {"total_formulas": formulas, "total_errors": total,
            "errors": {k: {"count": len(v), "locations": v[:20]} for k, v in errors.items()}}


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(2)
    path = Path(os.path.expanduser(sys.argv[1]))
    nums = [a for a in sys.argv[2:] if a.isdigit()]
    timeout = int(nums[0]) if nums else 120
    if not path.exists():
        print(json.dumps({"status": "error", "message": f"{path} not found"}))
        sys.exit(1)
    try:
        result = recalc(path, timeout, write_back="--write" in sys.argv)
        result["status"] = "success" if result["total_errors"] == 0 else "errors_found"
    except FileNotFoundError:
        result = {"status": "skipped",
                  "message": "LibreOffice is not installed; formulas will calculate when the "
                             "file is opened in Excel. (Optional: brew install --cask libreoffice)"}
    except subprocess.TimeoutExpired:
        result = {"status": "error", "message": f"LibreOffice timed out after {timeout}s"}
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
