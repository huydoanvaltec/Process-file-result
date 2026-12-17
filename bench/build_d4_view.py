"""D4: the three layers of every formula cell, side by side, for the /days page.

Reads what bench.run_d4_tools wrote under out/d4_probe/<tool>/<file>.json, what bench.eval_d4_d3method wrote under
out/d4_d3method/ (the D3 method on the same workbooks) and the answer file next to each workbook
in data/excel_fake/d4_formula/. Writes out/d4_view/<file>.json (the sheet as drawn, every formula cell with each
tool's value, each tool's raw output) and out/d4_view/summary.json (counts per tool, per kind of formula, seconds).
The flags are shown with the D5 graph put on them (ingest.relations.annotate, as `--all` writes them): role of each
sum, cells an INDIRECT / OFFSET reads, cells after a flagged cell, the cells to review and the totals.

A tool "agrees" with a cell when its value equals the answer's value after recalculation (`value_if_recalculated`
when the answer has one, else `value`). Cells whose result depends on the day it is run (TODAY / NOW) have no fixed
answer and are not counted. External links count against the value saved in the file (the source is not opened).

Usage: .venv/bin/python -m bench.build_d4_view
"""

import json
import re
import statistics
from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string, coordinate_to_tuple

from bench.lo_tools import resolve_dynamic
from ingest import relations

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "data" / "excel_fake" / "d4_formula"
PROBE = ROOT / "out" / "d4_probe"
OUT = ROOT / "out" / "d4_view"
TOOLS = ["lo_recalc", "xlcalculator", "formulas"]
RAW = ["openpyxl", "calamine", "lo_recalc", "xlcalculator", "formulas", "exstruct"]
# kinds of formula, read from the formula text (and the answer's note for a circular reference); a cell can have several
KINDS = [
    ("plain", "Công thức thường trong cùng sheet"),
    ("cross", "Tham chiếu sheet khác"),
    ("name", "Tên định nghĩa"),
    ("indirect", "INDIRECT / OFFSET"),
    ("three_d", "Tham chiếu 3-D"),
    ("dynamic", "Mảng động, LET"),
    ("lambda", "LAMBDA"),
    ("external", "Liên kết ngoài"),
    ("circular", "Tham chiếu vòng"),
]


def load(tool: str, stem: str):
    p = PROBE / tool / f"{stem}.json"
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else None


def num(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    return None


def same(got, want) -> bool:
    """Equal as numbers (to 1e-9 relative) or as text; True / False and numbers stay different."""
    if isinstance(got, list):
        got = got[0][0] if got and isinstance(got[0], list) and got[0] else (got[0] if got else None)
    if isinstance(got, bool) or isinstance(want, bool):
        return got is want
    a, b = num(got), num(want)
    if a is not None and b is not None:
        return abs(a - b) <= Decimal("1e-9") * max(1, abs(b))
    return got is not None and str(got) == str(want)


def formulas_keyed(fo: dict) -> dict:
    """The `formulas` library names cells like '[book.xlsx]SHEET'!A1 in capitals."""
    out = {}
    for k, v in fo.items():
        m = re.search(r"'\[[^\]]*\](.+?)'!([A-Z]+\d+)$", k)
        if m:
            out[f"{m.group(1).upper()}!{m.group(2)}"] = v
    return out


def kinds_of(formula: str, names: list[str], note: str) -> list[str]:
    f = re.sub(r'"[^"]*"', '""', formula.replace("_xlfn.", "").replace("_xlws.", "").replace("_xlpm.", ""))
    k = []
    if re.search(r"\[\d+\]", f):
        k.append("external")
    if re.search(r"'[^']+:[^']+'!|\b\w+:\w+!", f):
        k.append("three_d")
    elif "!" in f and "external" not in k:
        k.append("cross")
    if any(re.search(rf"(?<![\w.]){re.escape(n)}(?![\w(])", f) for n in names):
        k.append("name")
    if re.search(r"\b(INDIRECT|OFFSET)\(", f):
        k.append("indirect")
    if re.search(r"\bLAMBDA\(", f):
        k.append("lambda")
    elif re.search(r"\b(FILTER|SORT|UNIQUE|LET|SEQUENCE|XLOOKUP)\(", f):
        k.append("dynamic")
    if "vòng" in note:
        k.append("circular")
    return k or ["plain"]


def colour(c):
    rgb = getattr(c, "rgb", None) if c is not None and getattr(c, "type", "") == "rgb" else None
    return "#" + rgb[-6:] if isinstance(rgb, str) and len(rgb) >= 6 and rgb[-6:] != "000000" else None


def sheet_of(ws, wf) -> dict:
    """The sheet as drawn on /days (same shape as bench.build_d3_view): values saved in the file, fill, bold,
    strike-through, merged ranges, column widths, formula text and number formats (openpyxl)."""
    cells = []
    for row in ws.iter_rows():
        for c in row:
            fill = colour(c.fill.fgColor) if c.fill and c.fill.fill_type == "solid" else None
            if c.value in (None, ""):
                if fill:
                    cells.append([c.row, c.column, "", fill, 0, 0])
                continue
            cells.append([c.row, c.column, str(c.value), fill, int(bool(c.font and c.font.b)), int(bool(c.font and c.font.strike))])
    formulas = []
    for r in wf.iter_rows():
        for c in r:
            v = c.value
            if type(v).__name__ == "ArrayFormula":
                formulas.append([c.row, c.column, v.text])
            elif isinstance(v, str) and v.startswith("="):
                formulas.append([c.row, c.column, v])
    return {"name": ws.title, "state": ws.sheet_state, "rows": max((c[0] for c in cells), default=1), "cols": ws.max_column,
            "cells": cells, "merged": [str(m) for m in ws.merged_cells.ranges],
            "widths": {str(column_index_from_string(k)): v.width for k, v in ws.column_dimensions.items() if v.width},
            "formulas": formulas,
            "formats": {f"{c.row},{c.column}": c.number_format for r in wf.iter_rows() for c in r
                        if c.value not in (None, "") and c.number_format != "General"}}


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    files = []
    tally = {t: {"ran": 0, "files": 0, "agree": 0, "cells": 0, "stale_found": 0, "stale": 0} for t in TOOLS}
    by_kind = {k: {t: [0, 0] for t in TOOLS} | {"n": 0} for k, _ in KINDS}
    seconds = {t: [] for t in RAW}
    for js in sorted(SRC.glob("*.json")):
        if js.name == "index.json":
            continue
        stem = js.stem
        ans = json.loads(js.read_text(encoding="utf-8"))
        op = load("openpyxl", stem)
        got = {t: load(t, stem) for t in TOOLS}
        for t in RAW:
            r = load(t, stem)
            if r and "ERROR" not in r and "_seconds" in r:
                seconds[t].append(r["_seconds"])
        fo_keyed = formulas_keyed(got["formulas"]) if got["formulas"] and "ERROR" not in got["formulas"] else {}
        names = list((op["meta"] if op else {}).get("defined_names", {}))
        rows, nstale, nvol = [], 0, 0
        for sh in ans["sheets"]:
            for c in sh["cells"]:
                if "formula" not in c:
                    continue
                key = f"{sh['name']}!{c['addr']}"
                oc = op["cells"].get(key, {})
                want = c.get("value_if_recalculated", c["value"])
                vol = bool(c.get("volatile"))
                kinds = kinds_of(oc.get("formula", c["formula"]), names, c.get("note", ""))
                r, col = coordinate_to_tuple(c["addr"])
                row = {"cell": key, "sheet": sh["name"], "r": r, "c": col, "formula": oc.get("formula", c["formula"]),
                       "saved": oc.get("cached"), "answer": None if vol else want, "volatile": vol,
                       "stale": bool(c.get("stale")), "link_changed": "value_if_link_updated" in c,
                       "override": "formula_inconsistency" in c, "kinds": kinds, "note": c.get("note", "")}
                if not vol:
                    for k in kinds:
                        by_kind[k]["n"] += 1
                for t in TOOLS:
                    g = got[t]
                    if g is None or "ERROR" in g:
                        v, ok = None, None
                    else:
                        v = fo_keyed.get(f"{sh['name'].upper()}!{c['addr']}") if t == "formulas" else g.get(key)
                        if isinstance(v, list):
                            v = v[0][0] if v and isinstance(v[0], list) and v[0] else (v[0] if v else None)
                        ok = None if vol else same(v, want)
                    row[t] = v
                    row[t + "_ok"] = ok
                    if ok is not None:
                        tally[t]["cells"] += 1
                        tally[t]["agree"] += ok
                        if c.get("stale"):
                            tally[t]["stale"] += 1
                            tally[t]["stale_found"] += ok
                        for k in kinds:
                            by_kind[k][t][0] += ok
                            by_kind[k][t][1] += 1
                nstale += bool(c.get("stale"))
                nvol += vol
                rows.append(row)
        for t in TOOLS:
            tally[t]["files"] += 1
            tally[t]["ran"] += got[t] is not None and "ERROR" not in got[t]
        errors = {t: got[t]["ERROR"] for t in TOOLS if got[t] and "ERROR" in got[t]}
        x = SRC / f"{stem}.xlsx"
        wv, wf = openpyxl.load_workbook(x, data_only=True), openpyxl.load_workbook(x)
        sheets = [sheet_of(ws, f) for ws, f in zip(wv.worksheets, wf.worksheets)]
        lo = got["lo_recalc"] if got["lo_recalc"] and "ERROR" not in got["lo_recalc"] else {}
        # LibreOffice's value of every cell (not only formula cells), to draw its whole sheet
        lo_all = {k: v for k, v in lo.items() if not k.startswith("_")}
        raw = {}
        for t in RAW:
            p = PROBE / t / f"{stem}.json"
            if p.exists():
                txt = p.read_text(encoding="utf-8")
                raw[t] = txt if len(txt) < 300_000 else txt[:300_000] + "\n… (cắt bớt)"
        # the D3 method on this workbook (bench.eval_d4_d3method): ks blocks, calamine rows, which answer table each block holds
        d3m = None
        q = ROOT / "out" / "d4_d3method" / f"{stem}.json"
        if q.exists():
            m = json.loads(q.read_text(encoding="utf-8"))
            d3m = {"ks": [{k: b[k] for k in ("sheet", "range", "kind")} for b in m["ks"]], "cal_rows": m["cal_rows"], "result": m["result"]}
            txt = json.dumps({"blocks": m["joined"]}, ensure_ascii=False, indent=1)
            raw["d3method"] = txt if len(txt) < 300_000 else txt[:300_000] + "\n… (cắt bớt)"
        # the reviewer flags of ingest.formula_layers (bench.eval_d4_flags)
        q = ROOT / "out" / "d4_flags" / "d4_formula" / f"{stem}.json"
        flags = json.loads(q.read_text(encoding="utf-8")) if q.exists() else None
        if flags:
            relations.annotate(flags, relations.analyse(x, resolved=resolve_dynamic(relations.Workbook(x))))
            raw["flags"] = json.dumps(flags, ensure_ascii=False, indent=1, default=str)
        entry = {"file": ans["file"], "stem": stem, "title": ans["title"], "description": ans["description"],
                 "features": ans.get("features", []), "meta": op["meta"] if op else {}, "errors": errors,
                 "stale": nstale, "volatile": nvol, "cells": rows, "sheets": sheets, "lo_all": lo_all, "raw": raw, "d3m": d3m, "flags": flags}
        (OUT / f"{stem}.json").write_text(json.dumps(entry, ensure_ascii=False, default=str), encoding="utf-8")
        files.append({"stem": stem, "file": ans["file"], "formulas": len(rows), "stale": nstale, "volatile": nvol, "errors": errors})
    med = {t: round(statistics.median(v), 3) if v else None for t, v in seconds.items()}
    summary = {"files": files, "tools": tally, "kinds": [{"id": k, "label": lb, **by_kind[k]} for k, lb in KINDS], "seconds_median": med}
    (OUT / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=1), encoding="utf-8")
    for t, v in tally.items():
        print(f"{t:13s} chạy {v['ran']}/{v['files']} file; khớp đáp án {v['agree']}/{v['cells']} ô; bắt đúng số cũ {v['stale_found']}/{v['stale']}")
    for k, lb in KINDS:
        print(f"  {lb:36s} n={by_kind[k]['n']:3d} " + "  ".join(f"{t}={by_kind[k][t][0]}/{by_kind[k][t][1]}" for t in TOOLS))
    print("giây (trung vị):", med)


if __name__ == "__main__":
    main()
