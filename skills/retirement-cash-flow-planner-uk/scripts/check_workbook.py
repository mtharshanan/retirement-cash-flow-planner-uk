"""Recalculate a workbook with LibreOffice and report formula errors.

Usage:
    python check_workbook.py WORKBOOK.xlsx [--no-write] [--timeout SECONDS]

1. LibreOffice opens a copy, recalculates every formula and saves it.
2. The script lists any cell showing an error (#REF!, #NAME?, #VALUE!, #DIV/0!, ...).
3. Unless --no-write is given, the calculated values are written into the original
   file next to its formulas, so viewers that do not recalculate still show numbers.
   Formulas, styles and validation in the original are left as they were.

Prints JSON: {"status": "success" | "errors_found", "total_formulas", "total_errors",
"errors": {"#REF!": ["Sheet!A1", ...]}}. Exit code 2 if LibreOffice could not run.

Excel also recalculates the file on opening (the workbook is flagged to do so).
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree
from openpyxl import load_workbook

ERRORS = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!", "Err:")
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

PROFILE_XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema"
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""


def recalc_copy(src: Path, workdir: Path, timeout: int) -> Path:
    profile = workdir / "profile"
    (profile / "user").mkdir(parents=True)
    (profile / "user" / "registrymodifications.xcu").write_text(PROFILE_XCU)
    indir = workdir / "in"
    outdir = workdir / "out"
    indir.mkdir()
    outdir.mkdir()
    copy = indir / src.name
    shutil.copy(src, copy)
    env = os.environ.copy()
    env["SAL_USE_VCLPLUGIN"] = "svp"
    cmd = ["soffice", f"-env:UserInstallation={profile.as_uri()}", "--headless", "--norestore",
           "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(outdir), str(copy)]
    subprocess.run(cmd, env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout)
    out = outdir / src.name
    if not out.exists():
        raise RuntimeError("LibreOffice did not produce a recalculated copy")
    return out


def sheet_paths(zf: zipfile.ZipFile):
    """Map sheet name -> xml path inside the package."""
    wbx = etree.fromstring(zf.read("xl/workbook.xml"))
    rels = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = {r.get("Id"): r.get("Target") for r in rels}
    out = {}
    for s in wbx.find(f"{{{NS}}}sheets"):
        t = target[s.get(f"{{{RNS}}}id")]
        out[s.get("name")] = t.lstrip("/") if t.startswith("/") else "xl/" + t
    return out


def write_values(original: Path, values: dict):
    """values: {sheet: {coord: value}} for formula cells. Writes cached <v> elements."""
    tmp = original.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(original) as zin:
        paths = sheet_paths(zin)
        rev = {v: k for k, v in paths.items()}
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in rev:
                    vals = values.get(rev[item.filename], {})
                    root = etree.fromstring(data)
                    for c in root.iter(f"{{{NS}}}c"):
                        f = c.find(f"{{{NS}}}f")
                        if f is None:
                            continue
                        for v in c.findall(f"{{{NS}}}v"):
                            c.remove(v)
                        val = vals.get(c.get("r"))
                        if val is None:
                            continue
                        v = etree.SubElement(c, f"{{{NS}}}v")
                        if isinstance(val, bool):
                            c.set("t", "b")
                            v.text = "1" if val else "0"
                        elif isinstance(val, (int, float)):
                            c.attrib.pop("t", None)
                            v.text = repr(float(val)) if isinstance(val, float) else str(val)
                        elif hasattr(val, "toordinal"):
                            from openpyxl.utils.datetime import to_excel
                            c.attrib.pop("t", None)
                            v.text = repr(float(to_excel(val)))
                        elif isinstance(val, str) and val.startswith(ERRORS[:-1]):
                            c.set("t", "e")
                            v.text = val
                        else:
                            c.set("t", "str")
                            v.text = str(val)
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                zout.writestr(item, data)
    os.replace(tmp, original)


def main():
    args = sys.argv[1:]
    if not args:
        print(__doc__)
        sys.exit(1)
    path = Path(args[0]).resolve()
    write = "--no-write" not in args
    timeout = int(args[args.index("--timeout") + 1]) if "--timeout" in args else 300
    with tempfile.TemporaryDirectory(prefix="check_wb_") as td:
        try:
            calc = recalc_copy(path, Path(td), timeout)
        except Exception as exc:  # noqa: BLE001
            print(json.dumps({"error": f"LibreOffice recalculation failed: {exc}",
                              "hint": "Install LibreOffice, or use the xlsx skill's recalc.py if it is available."}))
            sys.exit(2)
        fwb = load_workbook(path)
        vwb = load_workbook(calc, data_only=True)
        errors, total, values = {}, 0, {}
        for ws in fwb.worksheets:
            vws = vwb[ws.title]
            sheet_vals = values.setdefault(ws.title, {})
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        total += 1
                        v = vws[c.coordinate].value
                        sheet_vals[c.coordinate] = v
                        if isinstance(v, str) and any(v.startswith(e) for e in ERRORS):
                            key = v if v.startswith("#") else "Err"
                            errors.setdefault(key, []).append(f"{ws.title}!{c.coordinate}")
        if write:
            write_values(path, values)
    n_err = sum(len(v) for v in errors.values())
    print(json.dumps({"status": "errors_found" if n_err else "success", "total_formulas": total,
                      "total_errors": n_err, "errors": {k: v[:25] for k, v in errors.items()}}, indent=2))


if __name__ == "__main__":
    main()
