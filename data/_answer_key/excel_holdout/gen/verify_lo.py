"""Verify every recorded cell against LibreOffice's CSV 'as shown' export.
mode recalc: OOXMLRecalcMode=0 (always) -> compare with display_if_recalculated (or display)
mode cached: OOXMLRecalcMode=1 (never)  -> compare with display (cached value)"""
import csv
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

from xlsxwriter.utility import xl_cell_to_rowcol, xl_rowcol_to_cell

SOFFICE = "/home/valtec/Ai agent build/out/xlsx_tools_pkgs/libreoffice/opt/libreoffice26.2/program/soffice"
ROOT = "/home/valtec/Ai agent build/data"
SRC = os.path.join(ROOT, "holdout_excel")
EXP = os.path.join(ROOT, "_answer_key", "excel_holdout", "expected")
RES = os.path.join(ROOT, "_answer_key", "excel_holdout", "verify")
FILTER = "csv:Text - txt - csv (StarCalc):44,34,76,1,,1041,false,true,true,false,false,-1"

XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>{m}</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>{m}</value></prop></item>
<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>ja-JP</value></prop></item>
<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooLocale" oor:op="fuse"><value>ja-JP</value></prop></item>
</oor:items>
"""


def lo_run(args, recalc_mode, work):
    prof = os.path.join(work, "profile")
    os.makedirs(os.path.join(prof, "user"), exist_ok=True)
    with open(os.path.join(prof, "user", "registrymodifications.xcu"), "w") as fh:
        fh.write(XCU.format(m=recalc_mode))
    env = dict(os.environ, LANG="C.UTF-8", LC_ALL="C.UTF-8")
    cmd = [SOFFICE, f"-env:UserInstallation=file://{prof}", "--headless", "--norestore"] + args
    subprocess.run(cmd, env=env, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=900)


def export_csv(src, recalc_mode):
    work = tempfile.mkdtemp(prefix="xhv_", dir="/tmp")
    ext = os.path.splitext(src)[1]
    inp = os.path.join(work, "in" + ext)
    shutil.copy(src, inp)
    out = os.path.join(work, "out")
    os.makedirs(out)
    lo_run(["--convert-to", FILTER, "--outdir", out, inp], recalc_mode, work)
    res = {}
    for p in glob.glob(os.path.join(out, "*.csv")):
        sheet = os.path.basename(p)[len("in-"):-4]
        with open(p, encoding="utf-8", newline="") as fh:
            res[sheet] = list(csv.reader(fh))
    shutil.rmtree(work, ignore_errors=True)
    return res


ERA58 = re.compile(r"^(令和|平成|昭和)(\d+)年(\d+)月(\d+)日$")


def norm58(s):
    m = ERA58.match(s)
    if m:
        return f"{m.group(1)}{int(m.group(2))}年{int(m.group(3))}月{int(m.group(4))}日"
    return s


def compare(exp, grids, mode):
    matched, mism, accepted, extra = 0, [], [], []
    for sh in exp["sheets"]:
        g = grids.get(sh["name"])
        if g is None:
            mism.append({"sheet": sh["name"], "error": "sheet missing in CSV export"})
            continue
        seen = set()
        for c in sh["cells"]:
            r, col = xl_cell_to_rowcol(c["addr"])
            seen.add((r, col))
            got = g[r][col] if r < len(g) and col < len(g[r]) else ""
            if mode == "recalc":
                want = c.get("display_if_recalculated", c["display"])
            else:
                want = c["display"]
                if c.get("cached") == "none":
                    # LO computes cells without cached values even in never-recalc mode
                    want = c.get("display_if_recalculated")
            if c.get("covered"):
                # value hidden under a merge: Excel shows nothing; LO keeps the content
                if got in ("", want if want else c.get("value_text", "")):
                    accepted.append({"sheet": sh["name"], "addr": c["addr"], "got": got, "reason": "covered cell in merged range"})
                    continue
            if got == want:
                matched += 1
            elif want == "#REF!" and got == "#NAME?" and "#REF!" in (c.get("formula") or ""):
                accepted.append({"sheet": sh["name"], "addr": c["addr"], "got": got, "want": want,
                                 "reason": "LibreOffice imports a literal #REF! token in an OOXML formula as #NAME?; Excel shows #REF!"})
            elif c["number_format"] == 58 and norm58(got) == want:
                accepted.append({"sheet": sh["name"], "addr": c["addr"], "got": got, "want": want,
                                 "reason": "LibreOffice zero-pads month/day for built-in format 58"})
            else:
                mism.append({"sheet": sh["name"], "addr": c["addr"], "got": got, "want": want,
                             "formula": c.get("formula")})
        for r, row in enumerate(g):
            for col, v in enumerate(row):
                if v != "" and (r, col) not in seen:
                    extra.append({"sheet": sh["name"], "addr": xl_rowcol_to_cell(r, col), "got": v})
    return matched, mism, accepted, extra


def main(files):
    os.makedirs(RES, exist_ok=True)
    summary = {}
    for jf in sorted(glob.glob(os.path.join(EXP, "*.json"))):
        exp = json.load(open(jf, encoding="utf-8"))
        if files and not any(exp["file"].startswith(f) for f in files):
            continue
        src = os.path.join(SRC, exp["file"])
        out = {}
        for mode, m in (("recalc", 0), ("cached", 1)):
            if mode == "cached" and exp["file"].endswith(".xls"):
                continue
            grids = export_csv(src, m)
            matched, mism, acc, extra = compare(exp, grids, mode)
            out[mode] = {"matched": matched, "mismatched": len(mism), "accepted": len(acc),
                         "extra_unrecorded": len(extra), "mismatches": mism[:200], "accepted_list": acc,
                         "extra": extra[:100]}
            print(f"{exp['file']} [{mode}] matched={matched} mism={len(mism)} accepted={len(acc)} extra={len(extra)}")
            for x in mism[:8]:
                print("   MISM", x)
            for x in extra[:5]:
                print("   EXTRA", x)
        summary[exp["file"]] = out
        with open(os.path.join(RES, exp["file"] + ".lo.json"), "w", encoding="utf-8") as fh:
            json.dump(out, fh, ensure_ascii=False, indent=1)
    return summary


if __name__ == "__main__":
    main(sys.argv[1:])
