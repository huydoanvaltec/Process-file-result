"""The three layers of every formula cell of an .xlsx workbook, and flags for a reviewer (D4).

    saved          the value stored in the file: python-calamine (reads Japanese built-in date formats and values
                   hidden under merged cells); an Excel error (#N/A, #REF!...) from openpyxl, which calamine returns
                   as an empty string
    formula        the formula text: openpyxl (copied-down shared formulas translated, array formulas as text)
    recalculated   the value after LibreOffice headless recalculated every formula (OOXMLRecalcMode = always),
                   read back the same way as `saved`

Nothing is corrected and no side is chosen: a difference or a risk is a flag for a person to check.

Flags of a formula cell
    stale          saved != recalculated, and the cell neither depends on the day nor failed to recalculate
    volatile       the result depends on when it is computed: TODAY, NOW, RAND, RANDBETWEEN, or a cell that does
    external       the formula reads another workbook ([n]); LibreOffice uses the copy of that workbook's values
                   kept inside this file, so a change in the other workbook is not seen
    external_changed  with `companions` (files handed in together): the other workbook is among them and holds
                   another value now than the copy this formula reads (ingest.external_check; the cell keeps the copy)
    circular       the cell is on a reference cycle
    indirect       INDIRECT / OFFSET: the cells it reads are known only when computed (not followed here)
    recalc_failed  LibreOffice returns an error or nothing where the file saved a value (e.g. LAMBDA)
    error          the saved or the recalculated value is an Excel error
    masked_error   IFERROR / IFNA returns its fallback written in the formula: an error is hidden under the value
    uncached       the file has no saved value for the formula (written by a program, never opened in Excel)
Flags of a cell without formula
    stale          its value changes when the workbook is recalculated: the cell is filled by a formula elsewhere
                   (the spill range of a dynamic array) and the saved value is old
    override       a number typed in a column where the cell above and the cell below (or the two cells on one side,
                   at the end of the column) hold the same copied-down formula
Each formula cell also lists the cells it reads (`reads`, the cell edges of ingest.relations: the formula split by
openpyxl's Tokenizer; defined names, sheet-scoped names first, and 3-D references resolved; another workbook named
'[file]Sheet!A1'; INDIRECT not), so a block of cells can be read together with the cells its formulas take values from.
Workbook flags: calc_manual (the file is set to manual calculation), iterate (iterative calculation on),
external_links (target file names).

Blocks (with --blocks, the D3 method): ks-xlsx-parser splits each sheet into blocks (tables, text). Every formula
cell, spilled cell and override then names the block that holds it (`block`), and lists the cells it reads that lie
outside that block (`reads_outside_block`). ks runs in a child process from its own package directory; it is the
slowest step on large sheets (about 20 s for 50,000 rows).

Usage: .venv/bin/python -m ingest.formula_layers book.xlsx [out.json] [--blocks] [--with other.xlsx ...]
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string, coordinate_to_tuple, get_column_letter

from ingest.excel import formula_shape

ROOT = Path(__file__).resolve().parent.parent
PKGS = ROOT / "out" / "xlsx_tools_pkgs"  # python-calamine and LibreOffice unpacked here when not installed
try:
    from python_calamine import CalamineWorkbook
except ImportError:
    sys.path.append(str(PKGS / "calamine"))
    from python_calamine import CalamineWorkbook

ERRORS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!"}
VOLATILE = re.compile(r"\b(TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY)\(", re.I)
XCU = ('<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry" '
       'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
       '<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse">'
       '<value>0</value></prop></item></oor:items>')
# a reference: optional sheet ('quoted', 3-D 'A:B' or plain), then a cell, a range or whole columns / rows
REF = re.compile(r"(?:(?:'((?:[^']|'')+)'|([^\W\d][\w.]*(?::[^\W\d][\w.]*)?))!)?"
                 r"(?:\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?|\$?([A-Z]{1,3}):\$?([A-Z]{1,3})(?![\d(]))")
BIG = 1_048_576


def soffice() -> str:
    unpacked = sorted(PKGS.glob("libreoffice/opt/*/program/soffice"))
    found = os.environ.get("SOFFICE") or shutil.which("soffice") or (str(unpacked[-1]) if unpacked else None)
    if not found:
        raise RuntimeError("LibreOffice not found (set SOFFICE)")
    return found


def _plain(v):
    if isinstance(v, dt.datetime) and v.time() == dt.time(0):
        return v.date()
    return None if v == "" else v


def read_values(path: Path) -> dict[tuple[str, str], object]:
    """Every non-empty cell: calamine's value, or openpyxl's Excel error where calamine has nothing."""
    out = {}
    cal = CalamineWorkbook.from_path(str(path))
    for s in cal.sheet_names:
        for r, row in enumerate(cal.get_sheet_by_name(s).to_python(skip_empty_area=False), 1):
            for c, v in enumerate(row, 1):
                if v not in ("", None):
                    out[(s, f"{get_column_letter(c)}{r}")] = _plain(v)
    wv = openpyxl.load_workbook(path, data_only=True)
    for ws in wv.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value in ERRORS and (ws.title, c.coordinate) not in out:
                    out[(ws.title, c.coordinate)] = c.value
    return out


def recalculated(path: Path) -> dict[tuple[str, str], object]:
    """LibreOffice opens the file, recalculates every formula and saves it; the values are read back."""
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        shutil.copy(path, t / "book.xlsx")  # LibreOffice does not open some paths with spaces / Japanese
        prof = t / "profile"
        (prof / "user").mkdir(parents=True)
        (prof / "user" / "registrymodifications.xcu").write_text(XCU)
        subprocess.run([soffice(), "--headless", f"-env:UserInstallation=file://{prof}", "--convert-to", "xlsx",
                        "--outdir", str(t / "o"), str(t / "book.xlsx")], capture_output=True, timeout=300)
        if not (t / "o" / "book.xlsx").exists():
            raise RuntimeError("LibreOffice did not write the recalculated file")
        return read_values(t / "o" / "book.xlsx")


def same(a, b) -> bool:
    if isinstance(a, bool) or isinstance(b, bool):
        return a is b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        x, y = Decimal(str(a)), Decimal(str(b))
        return abs(x - y) <= Decimal("1e-9") * max(1, abs(y))
    if isinstance(a, dt.datetime) and isinstance(b, dt.datetime):
        return abs((a - b).total_seconds()) < 1
    return a == b


def _strip(formula: str) -> str:
    """The formula without Excel's future-function prefixes and with string literals emptied."""
    f = formula.replace("_xlfn.", "").replace("_xlws.", "").replace("_xlpm.", "")
    return re.sub(r'"(?:[^"]|"")*"', '""', f)


def _ranges(formula: str, sheet: str, sheets: list[str], names: dict[str, str]) -> list[tuple[str, int, int, int, int]]:
    """The first method of D4, kept to be measured against (bench.run_d5_tools d4_ranges); `analyse` uses
    ingest.relations. Cell ranges a formula reads: (sheet, c1, r1, c2, r2). A defined name is replaced by what it refers to;
    a 3-D reference gives one range per sheet; INDIRECT targets are not known and not returned."""
    f = _strip(formula)
    for n, target in names.items():
        f = re.sub(rf"(?<![\w.!'$]){re.escape(n)}(?![\w(!])", lambda _m, t=target: f"({t})", f)
    out = []
    for m in REF.finditer(f):
        q, plain = m.group(1), m.group(2)
        sh = (q.replace("''", "'") if q else plain) or sheet
        if m.group(3):
            c1, r1 = column_index_from_string(m.group(3)), int(m.group(4))
            c2 = column_index_from_string(m.group(5)) if m.group(5) else c1
            r2 = int(m.group(6)) if m.group(6) else r1
        else:
            c1, c2, r1, r2 = column_index_from_string(m.group(7)), column_index_from_string(m.group(8)), 1, BIG
        if ":" in sh and sh.split(":")[0] in sheets and sh.split(":")[1] in sheets:  # 3-D: every sheet from the first to the last
            i, j = sheets.index(sh.split(":")[0]), sheets.index(sh.split(":")[1])
            out += [(s, c1, r1, c2, r2) for s in sheets[min(i, j):max(i, j) + 1]]
        elif sh.startswith("[") or re.match(r"\[\d+\]", sh):
            continue  # another workbook
        else:
            out.append((sh, c1, r1, c2, r2))
    return out


def _fallback(formula: str) -> list[object]:
    """The literal second argument of every IFERROR( / IFNA( in the formula (text or number), if any."""
    out, f = [], formula.replace("_xlfn.", "")
    for m in re.finditer(r"\b(IFERROR|IFNA)\(", f, re.I):
        depth, i, start, args = 1, m.end(), m.end(), []
        in_str = False
        while i < len(f) and depth:
            ch = f[i]
            if ch == '"':
                in_str = not in_str
            elif not in_str:
                if ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                    if depth == 0:
                        args.append(f[start:i])
                elif ch == "," and depth == 1:
                    args.append(f[start:i])
                    start = i + 1
            i += 1
        if len(args) == 2:
            a = args[1].strip()
            if re.fullmatch(r'"(?:[^"]|"")*"', a):
                out.append(a[1:-1].replace('""', '"'))
            elif re.fullmatch(r"-?\d+(\.\d+)?", a):
                out.append(float(a) if "." in a else int(a))
    return out


def _cycles(nodes: list, edges: dict) -> set:
    """Nodes on a reference cycle (Tarjan's strongly connected components; a self reference counts)."""
    index, low, stack, on, out, n = {}, {}, [], set(), set(), [0]

    def visit(v):
        work = [(v, iter(edges.get(v, ())))]
        index[v] = low[v] = n[0]
        n[0] += 1
        stack.append(v)
        on.add(v)
        while work:
            node, it = work[-1]
            for w in it:
                if w not in index:
                    index[w] = low[w] = n[0]
                    n[0] += 1
                    stack.append(w)
                    on.add(w)
                    work.append((w, iter(edges.get(w, ()))))
                    break
                if w in on:
                    low[node] = min(low[node], index[w])
            else:
                work.pop()
                if work:
                    low[work[-1][0]] = min(low[work[-1][0]], low[node])
                if low[node] == index[node]:
                    comp = []
                    while True:
                        w = stack.pop()
                        on.discard(w)
                        comp.append(w)
                        if w == node:
                            break
                    if len(comp) > 1 or node in edges.get(node, ()):
                        out.update(comp)

    for v in nodes:
        if v not in index:
            visit(v)
    return out


KS = """
import sys, json, ks_xlsx_parser as k
r = k.parse_workbook(path=sys.argv[1])
print(json.dumps([{'sheet': c.sheet_name, 'range': c.cell_range and f'{c.top_left_cell}:{c.bottom_right_cell}',
                   'type': str(c.block_type)} for c in r.chunks], ensure_ascii=False))
"""


def ks_blocks(path: Path) -> list[dict]:
    """The blocks ks-xlsx-parser finds: sheet, range, kind ("bảng" for tables and mixed blocks, "chữ" for text)."""
    code = f"import sys; sys.path.insert(0, {str(PKGS / 'ks_xlsx_parser')!r})\n" + KS  # -I ignores PYTHONPATH
    r = subprocess.run([sys.executable, "-I", "-c", code, str(path)], capture_output=True, text=True, timeout=600)
    if r.returncode:
        raise RuntimeError(r.stderr.strip().splitlines()[-1][:200] if r.stderr.strip() else f"ks exit {r.returncode}")
    return [{"sheet": b["sheet"], "range": b["range"], "kind": "bảng" if "TABLE" in b["type"] or "MIXED" in b["type"] else "chữ"}
            for b in json.loads(r.stdout) if b["range"]]


def _box(rng: str) -> tuple[int, int, int, int]:
    """'A1:C5' or 'A:C' or 'B4' -> (c1, r1, c2, r2)."""
    m = re.fullmatch(r"([A-Z]{1,3})(\d*)(?::([A-Z]{1,3})(\d*))?", rng.replace("$", ""))
    c1, r1 = column_index_from_string(m.group(1)), int(m.group(2) or 1)
    c2 = column_index_from_string(m.group(3)) if m.group(3) else c1
    r2 = int(m.group(4)) if m.group(4) else (BIG if not m.group(2) else r1)
    return c1, r1, c2, r2


def _place(out: dict, blocks: list[dict]) -> None:
    """Name the block of every cell in the output, and the cells each formula reads from outside its block."""
    boxes = [(b["sheet"], _box(b["range"]), f"{b['sheet']}!{b['range']}") for b in blocks]
    for c in out["cells"] + out["spilled"] + out["overrides"]:
        r, col = coordinate_to_tuple(c["cell"])
        c["block"] = next((n for s, b, n in boxes if s == c["sheet"] and b[0] <= col <= b[2] and b[1] <= r <= b[3]), None)
        if "reads" in c and c["formula"]:
            here = next((b for s, b, n in boxes if n == c["block"]), None)
            c["reads_outside_block"] = [x for x in c["reads"] if not here or x.split("!")[0] != c["sheet"]
                                        or not (lambda q: here[0] <= q[0] and here[1] <= q[1] and q[2] <= here[2] and q[3] <= here[3])(_box(x.split("!", 1)[1]))]
    out["blocks"] = blocks


def analyse(path: str | Path, recalc: dict | None = None, blocks: bool = False, companions: list | None = None) -> dict:
    """Three layers and flags for every formula cell of `path`. `recalc` may be given (values after recalculation)
    to avoid running LibreOffice again. With `blocks`, the cells are placed in the blocks of ks-xlsx-parser. With
    `companions` (the other files handed in together), links to other workbooks are checked against them."""
    path = Path(path)
    wf = openpyxl.load_workbook(path)
    sheets = wf.sheetnames
    names = {k: d.attr_text for k, d in wf.defined_names.items()}
    saved = read_values(path)
    error = None
    if recalc is None:
        try:
            recalc = recalculated(path)
        except (RuntimeError, subprocess.TimeoutExpired) as e:
            recalc, error = {}, str(e)
    formulas, consts = {}, {}
    for ws in wf.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                text = v.text if type(v).__name__ == "ArrayFormula" else v if isinstance(v, str) and v.startswith("=") else None
                if text:
                    formulas[(ws.title, c.coordinate)] = (text, c.row, c.column)
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    consts[(ws.title, c.coordinate)] = (v, c.row, c.column)
    # what each formula reads, and which formula cells lie in it
    by_sheet: dict[str, list] = {}
    for k, (_, r, c) in formulas.items():
        by_sheet.setdefault(k[0], []).append((r, c, k))
    from ingest.relations import Workbook as Refs, operands, rect  # imported here: ingest.relations imports this module
    refs = Refs(path, wb=wf, values=False)
    read_keys = {k: list(dict.fromkeys(x for o in operands(f) for x in refs.refs(o, k[0]) if not x.startswith("#")))
                 for k, (f, _, _) in formulas.items()}
    reads = {k: [(x.rsplit("!", 1)[0], r[1], r[0], r[3], r[2]) for x in ks if not x.startswith("[")
                 for r in [rect(x.rsplit("!", 1)[1])]] for k, ks in read_keys.items()}
    edges = {k: {o for (s, c1, r1, c2, r2) in rs for (r, c, o) in by_sheet.get(s, ()) if c1 <= c <= c2 and r1 <= r <= r2}
             for k, rs in reads.items()}
    cyc = _cycles(list(formulas), edges)
    vol = {k for k, (f, _, _) in formulas.items() if VOLATILE.search(_strip(f))}
    grew = True
    while grew:  # a formula that reads a cell depending on the day depends on the day too
        new = {k for k in formulas if k not in vol and edges[k] & vol}
        vol |= new
        grew = bool(new)
    cells = []
    for k, (f, r, c) in formulas.items():
        s, a = saved.get(k), recalc.get(k)
        bare = _strip(f)
        flags = []
        if k in vol:
            flags.append("volatile")
        if re.search(r"\[\d+\]", f):
            flags.append("external")
        if k in cyc:
            flags.append("circular")
        if re.search(r"\b(INDIRECT|OFFSET)\(", bare) or any(re.search(r"\b(INDIRECT|OFFSET)\(", _strip(t)) for n, t in names.items()
                                                           if re.search(rf"(?<![\w.]){re.escape(n)}(?![\w(])", bare)):
            flags.append("indirect")
        if s is None:
            flags.append("uncached")
        failed = not error and s is not None and s not in ERRORS and (a is None or a in ERRORS)
        if failed:
            flags.append("recalc_failed")
        if s in ERRORS or a in ERRORS:
            flags.append("error")
        if not error and not failed and "volatile" not in flags and s is not None and a is not None and not same(s, a):
            flags.append("stale")
        shown = a if a is not None else s
        if shown is not None and any(same(shown, fb) for fb in _fallback(f)):
            flags.append("masked_error")
        cells.append({"sheet": k[0], "cell": k[1], "formula": f, "saved": s, "recalculated": a, "flags": flags, "reads": read_keys[k]})
    # a cell without formula whose value changes on recalculation is the output of a formula elsewhere (a spill)
    spilled = []
    if not error:
        for k in sorted(set(saved) | set(recalc)):
            if k in formulas:
                continue
            s, a = saved.get(k), recalc.get(k)
            if s is not None and not same(s, a) and not (s in ERRORS and a in ERRORS):
                spilled.append({"sheet": k[0], "cell": k[1], "formula": None, "saved": s, "recalculated": a, "flags": ["stale"], "reads": []})
    overrides = []
    shape = {k: formula_shape(f, r) for k, (f, r, _) in formulas.items()}
    at = {(k[0], r, c): k for k, (_, r, c) in list(formulas.items()) + list(consts.items())}
    for k, (v, r, c) in consts.items():
        near = lambda dr: shape.get(at.get((k[0], r + dr, c)))  # noqa: E731 - shape of the formula dr rows away, if any
        up, down = near(-1), near(1)
        pattern = up if up and up == down else up if up and up == near(-2) and not down else down if down and down == near(2) and not up else None
        if pattern:
            formula = re.sub(r"R\[(-?\d+)\]", lambda m: str(r + int(m.group(1))), pattern)
            overrides.append({"sheet": k[0], "cell": k[1], "value": v, "column_formula": formula, "flags": ["override"]})
    xcheck = None
    if companions is not None and wf._external_links:
        from ingest.external_check import check
        xcheck = check(path, companions)
        moved = {(c["sheet"], c["cell"]): c["changed"] for c in xcheck["cells"] if c["changed"]}
        for c in cells:
            if (c["sheet"], c["cell"]) in moved:
                c["flags"].append("external_changed")
                c["external_changed"] = moved[(c["sheet"], c["cell"])]
    calc = wf.calculation
    out = {"file": path.name, "recalc_error": error,
           "workbook": {"calc_manual": calc.calcMode == "manual", "iterate": bool(calc.iterate),
                        "external_links": [link.file_link.Target for link in wf._external_links],
                        "defined_names": names, "hidden_sheets": [ws.title for ws in wf.worksheets if ws.sheet_state != "visible"]},
           "cells": cells, "spilled": spilled, "overrides": overrides}
    if xcheck is not None:
        out["workbook"]["external_check"] = xcheck["links"]
    if blocks:
        _place(out, ks_blocks(path))
    return out


def _json(o):
    return o.isoformat() if isinstance(o, (dt.date, dt.datetime, dt.time)) else str(o)


if __name__ == "__main__":
    argv = sys.argv[1:]
    companions = argv[argv.index("--with") + 1:] if "--with" in argv else None
    argv = argv[:argv.index("--with")] if "--with" in argv else argv
    args = [a for a in argv if a != "--blocks"]
    res = analyse(args[0], blocks="--blocks" in argv, companions=companions)
    text = json.dumps(res, ensure_ascii=False, indent=1, default=_json)
    if len(args) > 1:
        Path(args[1]).write_text(text, encoding="utf-8")
    else:
        print(text)
