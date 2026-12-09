"""Re-open every workbook with openpyxl and check structure against the answer key."""
import glob
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile

import openpyxl
from openpyxl.utils import get_column_letter

ROOT = "/home/valtec/Ai agent build/data"
SRC = os.path.join(ROOT, "holdout_excel")
EXP = os.path.join(ROOT, "_answer_key", "excel_holdout", "expected")
RES = os.path.join(ROOT, "_answer_key", "excel_holdout", "verify")


def xls_to_xlsx(path):
    from verify_lo import lo_run
    work = tempfile.mkdtemp(prefix="xhs_", dir="/tmp")
    inp = os.path.join(work, "in.xls")
    shutil.copy(path, inp)
    out = os.path.join(work, "out")
    os.makedirs(out)
    lo_run(["--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", out, inp], 1, work)
    dst = os.path.join(work, "in.xlsx")
    shutil.copy(os.path.join(out, "in.xlsx"), dst)
    return dst, work


def check(exp):
    src = os.path.join(SRC, exp["file"])
    work = None
    if src.endswith(".xls"):
        src, work = xls_to_xlsx(src)
    probs, ok = [], 0
    wb = openpyxl.load_workbook(src)
    wbv = openpyxl.load_workbook(src, data_only=True)

    def eq(what, got, want):
        nonlocal ok
        if got == want:
            ok += 1
        else:
            probs.append({"check": what, "got": got, "want": want})

    eq("sheet order", wb.sheetnames, [s["name"] for s in exp["sheets"]])
    # defined names
    got_names = set(wb.defined_names.keys())
    eq("defined names", sorted(n for n in got_names if not n.startswith("_xlnm")),
       sorted(exp["defined_names"].keys()))
    zf = zipfile.ZipFile(src)
    for sh in exp["sheets"]:
        if sh["name"] not in wb.sheetnames:
            continue
        ws = wb[sh["name"]]
        wv = wbv[sh["name"]]
        eq(f"{sh['name']} state", ws.sheet_state, sh["state"])
        eq(f"{sh['name']} merged", sorted(str(r) for r in ws.merged_cells.ranges), sorted(sh["merged"]))
        hr = sorted(r for r, d in ws.row_dimensions.items() if d.hidden)
        eq(f"{sh['name']} hidden rows", hr, sh["hidden_rows"])
        hc = set()
        for k, d in ws.column_dimensions.items():
            if d.hidden:
                for c in range(d.min, d.max + 1):
                    hc.add(get_column_letter(c))
        eq(f"{sh['name']} hidden cols", sorted(hc, key=lambda x: (len(x), x)), sh["hidden_cols"])
        lv = {str(r): d.outline_level for r, d in ws.row_dimensions.items() if d.outline_level}
        eq(f"{sh['name']} outline rows", lv, sh["outline_rows"])
        com = sorted((c.coordinate, c.comment.text) for row in ws.iter_rows() for c in row if c.comment)
        eq(f"{sh['name']} comments", com, sorted((c["addr"], c["text"]) for c in sh["comments"]))
        dv = sorted(str(d.sqref) for d in ws.data_validations.dataValidation)
        eq(f"{sh['name']} validations", dv, sorted(v["range"].replace("$", "") for v in sh["validations"]))
        hl = sorted(c.coordinate for row in ws.iter_rows() for c in row if c.hyperlink)
        eq(f"{sh['name']} hyperlinks", hl, sorted(h["addr"] for h in sh["hyperlinks"]))
        eq(f"{sh['name']} protected", bool(ws.protection.sheet), sh["protected"])
        pa = ws.print_area or None
        want_pa = None
        if sh["print_area"]:
            a, b = sh["print_area"].split(":")
            want_pa = re.sub(r"([A-Z]+)(\d+)", r"$\1$\2", f"{a}:{b}")
        if pa:
            pa = pa.split("!")[-1] if isinstance(pa, str) else pa
        eq(f"{sh['name']} print area", pa, want_pa)
        eq(f"{sh['name']} images", len(ws._images), len(sh["images"]))
        # cells: formula text and cached values (data_only)
        for c in sh["cells"]:
            cell = ws[c["addr"]]
            if c.get("formula") and not exp["file"].endswith(".xls"):
                f = cell.value
                if hasattr(f, "text"):
                    f = "{=" + f.text.lstrip("=") + "}" if c.get("array") else f.text
                want = c["formula"]
                if isinstance(f, str) and f.replace("_xlfn.", "") != want:
                    probs.append({"check": f"{sh['name']}!{c['addr']} formula", "got": f, "want": want})
                else:
                    ok += 1
            cv = wv[c["addr"]].value
            if c.get("cached") == "none" and not exp["file"].endswith(".xls"):
                eq(f"{sh['name']}!{c['addr']} no cached value", cv, None)
            elif c.get("cached") == "stale":
                eq(f"{sh['name']}!{c['addr']} stale cached value", cv, c["value"])
    # drawings: textbox text and charts
    draw = " ".join(zf.read(n).decode("utf-8") for n in zf.namelist() if n.startswith("xl/drawings/drawing"))
    plain = re.sub(r"<[^>]+>", "", draw)
    for sh in exp["sheets"]:
        for tb in sh["textboxes"]:
            for line in tb["text"].split("\n"):
                eq(f"textbox text '{line[:12]}'", line in plain, True)
    ncharts = len([n for n in zf.namelist() if re.match(r"xl/charts/chart\d+\.xml", n)])
    eq("chart count", ncharts, sum(len(s["charts"]) for s in exp["sheets"]))
    tables = sorted(t.name for s in wb.worksheets for t in s.tables.values())
    eq("excel tables", tables, sorted(exp["excel_tables"]))
    if work:
        shutil.rmtree(work, ignore_errors=True)
    return ok, probs


def main(sel):
    total_ok, total_bad = 0, 0
    out = {}
    for jf in sorted(glob.glob(os.path.join(EXP, "*.json"))):
        exp = json.load(open(jf, encoding="utf-8"))
        if sel and not any(exp["file"].startswith(s) for s in sel):
            continue
        ok, probs = check(exp)
        total_ok += ok
        total_bad += len(probs)
        out[exp["file"]] = {"ok": ok, "problems": probs}
        print(f"{exp['file']}: ok={ok} problems={len(probs)}")
        for p in probs[:10]:
            print("   ", p)
    os.makedirs(RES, exist_ok=True)
    if not sel:
        json.dump(out, open(os.path.join(RES, "struct_openpyxl.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("TOTAL ok", total_ok, "problems", total_bad)


if __name__ == "__main__":
    main(sys.argv[1:])
