"""D5: each dev workbook drawn with its relationship graph, for the /days page.

Reads the expected graph of bench.d5_expected (out/d5_expected/<set>/<file>.json), each tool's scored output
(out/d5_eval/<tool>.json, bench.eval_d5_relations) and the workbook itself
(data/excel_fake/<set>/; a .xls is converted to .xlsx by LibreOffice first, only to draw it). Writes
out/d5_view/<set>__<file>.json (the sheets as drawn, the graph, a short label for every cell of the graph) and
out/d5_view/summary.json (files and counts per set).

Long sheets are not drawn in full: rows 1-60, every row that holds a cell of the graph (with one row around it)
and the last rows with data; `segments` lists the rows drawn.

Usage: .venv/bin/python -m bench.build_d5_view
"""

from __future__ import annotations

import json
import shutil
import subprocess
import tempfile
import warnings
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

from bench.build_d4_view import sheet_of
from bench.d5_expected import DATA, OUT as EXP, SETS, parse_key
from bench.lo_tools import soffice

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "out" / "d5_view"
EVAL = ROOT / "out" / "d5_eval"  # bench.eval_d5_relations: each tool's references, scored
LONG = 400  # rows above which a sheet is drawn in pieces (the browser draws every cell of the table)


def workbook_path(st: str, stem: str) -> Path:
    """The workbook of an answer file: 'X.json' -> X.xlsx; the formats set names its answers 'X.xls.json'."""
    if Path(stem).suffix in (".xls", ".xlsx", ".xlsm"):
        return DATA / st / stem
    return DATA / st / (stem + ".xlsx")


def open_books(path: Path, tmp: Path):
    """(values, formulas) workbooks; a .xls goes through LibreOffice."""
    if path.suffix == ".xls":
        shutil.copy(path, tmp / "book.xls")
        prof = tmp / "profile"
        subprocess.run([soffice(), "--headless", f"-env:UserInstallation=file://{prof}", "--convert-to", "xlsx",
                        "--outdir", str(tmp / "o"), str(tmp / "book.xls")], capture_output=True, timeout=300)
        path = tmp / "o" / "book.xlsx"
    keep = path.suffix == ".xlsm"
    return (openpyxl.load_workbook(path, data_only=True, keep_vba=keep),
            openpyxl.load_workbook(path, keep_vba=keep))


def segments(rows: int, wanted: set[int], last: list[int]) -> list[list[int]]:
    if rows <= LONG:
        return [[1, max(rows, 1)]]
    keep = set(range(1, 61)) | set(last)
    for r in wanted:
        keep |= {r - 1, r, r + 1}
    keep = sorted(r for r in keep if 1 <= r <= rows)
    out = []
    for r in keep:
        if out and r == out[-1][1] + 1:
            out[-1][1] = r
        else:
            out.append([r, r])
    return out


def labels(ws, cells: set[tuple[int, int]]) -> dict[str, str]:
    """A short label for each cell: the nearest text to its left in the row, and the nearest text above it in
    its column (a header), as the sheet shows them."""
    text = {}
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.strip() and not c.value.startswith("="):
                text[(c.row, c.column)] = c.value.strip().replace("\n", " ")
    out = {}
    for r, c in cells:
        left = next((text[(r, x)] for x in range(c - 1, 0, -1) if (r, x) in text), "")
        up = next((text[(y, c)] for y in range(r - 1, max(0, r - 40), -1) if (y, c) in text), "")
        out[f"{get_column_letter(c)}{r}"] = " · ".join(x[:30] for x in (left, up) if x)
    return out


def main() -> None:
    warnings.filterwarnings("ignore")
    OUT.mkdir(parents=True, exist_ok=True)
    files = []
    evals = {p.stem: json.loads(p.read_text(encoding="utf-8")) for p in sorted(EVAL.glob("*.json"))}
    for st in SETS:
        for e_path in sorted((EXP / st).glob("*.json")):
            e = json.loads(e_path.read_text(encoding="utf-8"))
            stem = e_path.stem
            ans = json.loads((DATA / st / (stem + ".json")).read_text(encoding="utf-8"))
            src = workbook_path(st, stem)
            # every cell the graph names, per sheet
            used: dict[str, set[tuple[int, int]]] = {}

            def note(k: str):
                if k.startswith(("#", "[")):
                    return
                s, r = parse_key(k)
                if r[2] - r[0] <= 200 and r[3] - r[1] <= 400:
                    for row in range(r[0], r[2] + 1):
                        for col in range(r[1], r[3] + 1):
                            used.setdefault(s, set()).add((row, col))
                else:
                    used.setdefault(s, set()).update({(r[0], r[1]), (r[2], r[3])})

            for t, items in e["cell_edges"].items():
                note(t)
                for it in items:
                    for k in it[-1]:
                        note(k)
            for p, c in e["tree_edges"]:
                note(p)
                note(c)
            sheets, labs, err = [], {}, None
            with tempfile.TemporaryDirectory() as tmp:
                try:
                    wv, wf = open_books(src, Path(tmp))
                    for ws, wsf in zip(wv.worksheets, wf.worksheets):
                        sh = sheet_of(ws, wsf)
                        mine = used.get(ws.title, set())
                        data_rows = sorted({c[0] for c in sh["cells"]})
                        sh["segments"] = segments(sh["rows"], {r for r, _ in mine}, data_rows[-3:])
                        if len(sh["segments"]) > 1:
                            keep = set()
                            for a, b in sh["segments"]:
                                keep |= set(range(a, b + 1))
                            sh["cells"] = [c for c in sh["cells"] if c[0] in keep]
                            sh["formulas"] = [f for f in sh["formulas"] if f[0] in keep]
                            sh["formats"] = {k: v for k, v in sh["formats"].items() if int(k.split(",")[0]) in keep}
                        sheets.append(sh)
                        for a, lab in labels(ws, mine).items():
                            labs[f"{ws.title}!{a}"] = lab
                except Exception as x:  # noqa: BLE001 - shown on the page
                    err = f"{type(x).__name__}: {x}"
            units = e["units"]
            view = {"set": st, "stem": stem, "file": src.name, "title": ans.get("title", ""),
                    "title_vi": ans.get("title_vi", ""), "sheet_vi": ans.get("sheet_vi", {}),
                    "meaning": {r["target"]: r["meaning"] for r in ans.get("relations", []) if r.get("meaning")},
                    "description": ans.get("description", ""), "level": ans.get("level"), "error": err,
                    "sheets": sheets, "labels": labs,
                    "formulas": e["formulas"],
                    "refs_written": e["written"],
                    "cell_edges": {t: [it[-1] for it in items] for t, items in e["cell_edges"].items()},
                    "resolved": e["resolved"], "units": units, "table_edges": e["table_edges"],
                    "sheet_edges": e["sheet_edges"], "tree_edges": e["tree_edges"], "roles": e["roles"],
                    "without_formula": e["without_formula"], "sheet_order": e["sheets"]}
            view["tools"] = {}
            for tool, ev in evals.items():
                r = ev["files"].get(stem)
                if r:
                    view["tools"][tool] = {k: r.get(k) for k in ("error", "keys", "found", "found_resolved", "missing", "extra", "a1", "a2", "b1",
                                                                  "c", "d1", "d2", "b1_missing", "b1_extra",
                                                                  "c_missing", "c_extra", "b2", "b2_missing", "b2_extra",
                                                                  "blocks", "seconds")}
            (OUT / f"{st}__{stem}.json").write_text(json.dumps(view, ensure_ascii=False), encoding="utf-8")
            rc = lambda r: sum(1 for v in e["roles"].values() if v == r)
            files.append({"set": st, "stem": f"{st}__{stem}", "file": src.name, "title": ans.get("title", ""), "title_vi": ans.get("title_vi", ""),
                          "formulas": len(e["formulas"]),
                          "refs": sum(len(v) for v in e["cell_edges"].values()),
                          "table_edges": len(e["table_edges"]), "sheet_edges": len(e["sheet_edges"]),
                          "tree_edges": len(e["tree_edges"]), "totals": rc("total"), "subtotals": rc("subtotal"),
                          "without_formula": len(e["without_formula"]), "error": err})
            print(f"{st}/{src.name}: {len(sheets)} sheet{' ERROR ' + err if err else ''}")
    (OUT / "summary.json").write_text(json.dumps({"files": files, "tools": {t: e["summary"] for t, e in evals.items()}},
                                                 ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main()
