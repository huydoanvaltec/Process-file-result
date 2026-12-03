"""D8 pages for the /days page: each scan page as an image, beside what each of the three readings (Excel, native PDF,
scan) gave for it and how it scored (out/d8/holdout/scores.json from the separate scorer).

    .venv/bin/python -m bench.build_d8_view
        -> out/d8_view/{summary.json, <page>.json, pages/<page>.png}

PDF / scan: the tables as read (grids of the page). Excel: the workbook keeps no page, so the cells shown are those of
the sheet(s) the page's scored items name, or else of the sheet sharing the most texts with what the PDF / scan
readings found on the page, cut to the rows those cells are in. Only for looking at: nothing here is scored.
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import tempfile
from collections import Counter
from pathlib import Path

from openpyxl.utils.cell import get_column_letter, range_boundaries

from bench.eval_d6_tools import norm, rc

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "out" / "d8" / "holdout"
MORE = ROOT / "out" / "d8" / "holdout_more"  # the second set (11 pages picked for merged cells and total rows)
ALL = ROOT / "out" / "d8" / "holdout_all_summary.json"  # both sets scored together
SCAN = ROOT / "data" / "holdout_excel" / "scan"
OUT = ROOT / "out" / "d8_view"
DPI = 80  # page images only for looking at
ARMS = ("excel", "pdf", "scan")
MAX_ROWS, MAX_COLS = 250, 40  # an Excel range larger than this is cut (only for the page size)
CELL = re.compile(r"^(.+)!\$?([A-Z]{1,3})\$?(\d+)$")


def load(p: Path) -> dict:
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}


def render(pdf: Path, n: int, dest: Path) -> None:
    with tempfile.TemporaryDirectory() as t:
        subprocess.run(["pdftoppm", "-r", str(DPI), "-f", str(n), "-l", str(n), "-png", str(pdf), f"{t}/p"], check=True)
        shutil.move(next(Path(t).glob("p*.png")), dest)  # /tmp may be another device


def shown(v) -> str:
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return "" if v is None else str(v)


def page_of(d: dict, page: int) -> dict:
    return next((p for p in d.get("pages") or [] if p["page"] == page), {})


def grids_of(pg: dict) -> list[dict]:
    return [{"table": g.get("table"), "cells": g.get("cells") or {}, "merged": g.get("merged") or []} for g in pg.get("grids") or []]


def page_texts(pg: dict) -> set[str]:
    out = {norm(t.get("text") or "") for t in pg.get("texts") or []}
    for g in pg.get("grids") or []:
        out |= {norm(v) for v in (g.get("cells") or {}).values()}
    out |= {x.replace(",", "") for x in out}
    out.discard("")
    return out


def excel_grids(xl: dict, sc: dict, seen: set[str], span: int) -> list[dict]:
    """The cells of the sheet(s) on the page: named by the scored items, or else the sheet sharing most texts."""
    vals = xl.get("values") or {}
    sheets = [s["name"] for s in (xl.get("store") or {}).get("sheets") or []]
    by_sheet: dict[str, dict[str, str]] = {s: {} for s in sheets}
    for k, v in vals.items():
        m = CELL.match(k)
        if m and m[1] in by_sheet:
            by_sheet[m[1]][m[2] + m[3]] = shown(v)
    named = Counter(m[1] for x in sc.get("misses") or [] for m in [CELL.match(x.get("item") or "")] if m and m[1] in by_sheet)
    blob = "\n".join(seen)
    on = lambda v: bool(v) and (v in seen or len(v) >= 4 and v in blob)  # whole cell text, or a longer text inside a paragraph
    hits = {s: [a for a, v in cs.items() if on(norm(v))] for s, cs in by_sheet.items()}
    pick = list(named)
    if not pick and hits:
        best = max(len(h) for h in hits.values())
        pick = [s for s in sheets if best and len(hits[s]) == best][:1]
    formula = {f"{c['sheet']}!{c['cell']}": c.get("formula") for c in (xl.get("layers") or {}).get("cells") or []}
    out = []
    for s in pick:
        named_rows = [rc(m[2] + m[3])[0] for x in sc.get("misses") or [] for m in [CELL.match(x.get("item") or "")] if m and m[1] == s]
        hit = sorted(rc(a)[0] for a in hits[s])
        if span and hit:  # a sheet longer than the page: the rows where its texts are densest, as many as the page shows
            start = max(hit, key=lambda r0: sum(r0 <= r < r0 + span for r in hit))
            hit = [r for r in hit if start <= r < start + span]
        rows = hit + named_rows
        if not rows:
            continue
        used = next((x["used_range"] for x in xl["store"]["sheets"] if x["name"] == s), None)
        c1, _, c2, _ = range_boundaries(used) if used else (1, 1, MAX_COLS, 1)
        r1, r2 = min(rows), max(rows)
        r2, c2 = min(r2, r1 + MAX_ROWS - 1), min(c2, c1 + MAX_COLS - 1)
        cells, f = {}, {}
        for a, v in by_sheet[s].items():
            r, c = rc(a)
            if r1 <= r <= r2 and c1 <= c <= c2 and v != "":
                key = f"{get_column_letter(c - c1 + 1)}{r - r1 + 1}"
                cells[key] = v
                if formula.get(f"{s}!{a}"):
                    f[key] = formula[f"{s}!{a}"]
        merged = []
        for m in (xl.get("merged") or {}).get(s) or []:
            a1, b1, a2, b2 = range_boundaries(m)
            if b1 >= r1 and b2 <= r2 and a1 >= c1 and a2 <= c2:
                merged.append(f"{get_column_letter(a1 - c1 + 1)}{b1 - r1 + 1}:{get_column_letter(a2 - c1 + 1)}{b2 - r1 + 1}")
        out.append({"table": f"{s}!{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}", "sheet": s,
                    "origin": [r1, c1], "cells": cells, "merged": merged, "formula": f})
    return out


def cls_counts(misses: list[dict]) -> dict:
    out = {a: {"1": 0, "2": 0} for a in ARMS}
    for x in misses:
        out[x["arm"]][str(x["cls"])] += 1
    return out


def overall(summary: dict) -> dict:
    T, C = summary["totals"], summary["classes"]
    pairs = {"text": ("text_ok", "text"), "special": ("special_ok", "special"), "money": ("money_ok", "money"),
             "tables": ("tb_found", "tb_tables"), "header": ("header_ok", "header"), "formula": ("formula_expr_ok", "formula")}
    out = {}
    for a in ARMS:
        row = {}
        for k, (ok, n) in pairs.items():
            row[k] = [sum(T[g].get(a, {}).get(ok, 0) for g in T), sum(T[g].get(a, {}).get(n, 0) for g in T)]
        for c in ("1", "2"):
            row["cls" + c] = sum(v for g in C for k, v in C[g].get(a, {}).items() if k.endswith(":" + c))
        out[a] = row
    sp = summary["speed"].get("holdout", summary["speed"])  # the combined summary keeps each set's speed; the first set's is reported
    out["speed"] = {"excel_sec_file": sp["excel"]["sec_per_file"], "pdf_sec_page": sp["pdf"]["sec_per_page"],
                    "scan_sec_page": sp["scan"]["sec_per_page"], "gpu_holds_mb": sp["scan"]["gpu"]["mb_server_holds"],
                    "gpu_peak_over_mb": sp["scan"]["gpu"]["mb_peak_over_before"]}
    return out


def label(name: str) -> str:
    stem, _, p = name.rpartition("__p")
    return stem.removesuffix("_scan").replace("_", " ")


def main() -> None:
    if OUT.exists():
        shutil.rmtree(OUT)
    (OUT / "pages").mkdir(parents=True)
    pages = []
    for src in (SRC, MORE):
        perf, scores = load(src / "perf.json"), load(src / "scores.json")
        for name, meta in perf["pages"].items():
            book, page = meta["book"], meta["page"]
            sc = scores["pages"].get(name, {"counts": {}, "misses": []})
            pdf = page_of(load(src / "pdf" / f"{book}.json"), page)
            scan = page_of(load(src / "scan" / f"{name}.json"), page)
            seen = page_texts(pdf) | page_texts(scan)
            xl = load(src / "excel" / f"{book}.json")
            render(SCAN / f"{name.rpartition('__p')[0]}.pdf", page, OUT / "pages" / f"{name}.png")
            span = max(sum(len({rc(a)[0] for a in g.get("cells") or {}}) for g in pg.get("grids") or []) for pg in (pdf, scan))
            arms = {
                "excel": {"grids": excel_grids(xl, sc, seen, span + 5 if span >= 10 else 0) if xl else [], "missing": not xl},
                "pdf": {"grids": grids_of(pdf), "texts": [t.get("text") for t in pdf.get("texts") or [] if not t.get("table")], "missing": not pdf},
                "scan": {"grids": grids_of(scan), "texts": [t.get("text") for t in scan.get("texts") or [] if not t.get("table")], "missing": not scan},
            }
            for a in ARMS:
                arms[a]["counts"] = (sc.get("counts") or {}).get(a, {})
                arms[a]["misses"] = [{k: v for k, v in x.items() if k != "arm"} for x in sc.get("misses") or [] if x["arm"] == a]
            cc = cls_counts(sc.get("misses") or [])
            (OUT / f"{name}.json").write_text(json.dumps({"name": name, "book": book, "page": page, "label": label(name),
                                                          "wide": sc.get("wide", False), "img": f"pages/{name}.png", "arms": arms},
                                                         ensure_ascii=False), encoding="utf-8")
            pages.append({"name": name, "book": book, "page": page, "label": label(name), "wide": sc.get("wide", False), "cls": cc, "more": src == MORE})
    (OUT / "summary.json").write_text(json.dumps({"pages": pages, "overall": overall(load(ALL)["summary"])}, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"{len(pages)} pages -> {OUT}")


if __name__ == "__main__":
    main()
