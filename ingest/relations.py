"""The relationship graph of an .xlsx workbook (D5): what every formula reads, lifted to sheets, and the tree of sums.

    cell edges   each formula cell -> the references it reads, from openpyxl's formula text (copied-down shared
                 formulas translated) split by openpyxl's formula Tokenizer:
                   - a defined name is replaced by the ranges it refers to (a name of the formula's own sheet before
                     a name of the workbook); a name that holds a constant stays a name ('#name:X')
                   - a 3-D reference ('S1:S3'!A1) gives one reference per sheet, in the workbook's sheet order
                   - a reference to another workbook ('[1]Sheet'!A1) names that workbook's file
                   - LET / LAMBDA parameter names (_xlpm.) are not references
                 INDIRECT / OFFSET: the cells they finally read are known only when the formula is computed. With
                 --resolve, LibreOffice computes them: every INDIRECT(...) / OFFSET(...) call of a formula (or of a
                 defined name it uses) is copied into helper cells below the used part of the same sheet as
                 ROW / COLUMN / ROWS / COLUMNS / SHEET of the call, in a copy of the workbook that LibreOffice
                 recalculates; the range they give is added to the cell's `resolved` and `reads`. Either way the
                 cell is flagged `indirect` for a reviewer (the cells read can change when the data changes)
    sheet edges  source sheet -> sheet of the formula, when a formula reads another sheet (another workbook is one
                 node)
    tree         parent <- child when the parent formula is a plain sum (SUM, SUBTOTAL 9/109, AGGREGATE 9, or
                 references joined by +) and the child is a number cell inside a summed range; a cell that only
                 copies another cell (=X) is not a level: as a child it stands for X. Roles: total (a sum that no
                 sum takes), subtotal (a sum another sum takes), line (a child that is not a sum). The labels of the
                 sheet (小計, 合計...) are not read, so the tree does not depend on the language or the trade.

    table edges  with --blocks: ks-xlsx-parser splits each sheet into blocks (the D3 method); a cell edge between two
                 blocks gives source block -> target block (a cell outside every block belongs to "Sheet!*")

Values (to know which cells hold numbers) are the values saved in the file (python-calamine, as in D4).

With --all, the days before are kept in the same run (`workbook_all`): ks-xlsx-parser splits the sheets once (D3),
ingest.formula_layers gives the three layers and flags of every formula cell placed in those blocks (D4), and this
module the graph over the same blocks (D5, with --resolve). Tools: openpyxl, python-calamine, LibreOffice,
ks-xlsx-parser, as in D4. The graph is then put on the D4 cells (`annotate`):
    role, parts      the cell's place in the tree of sums and the cells it adds up
    reads_resolved   the cells an INDIRECT / OFFSET of the cell finally reads
    affected_by      for a cell after a flagged one: [{cell, flags}] of the cells it takes a wrong or unsure number from
    review           the flagged cells a person has to look at, each with the cells it feeds: a cell flagged stale or
                     error only because a flagged cell before it is, is not listed again (it is in that cell's feeds)
    totals           every total of the tree, and every formula cell with a number that no formula reads (an end
                     result such as a margin rate), with the flagged cells upstream of it (none: nothing found to doubt)

Usage: .venv/bin/python -m ingest.relations book.xlsx [out.json] [--resolve] [--blocks] [--all] [--with other.xlsx ...]
"""

from __future__ import annotations

import json
import re
import sys
import tempfile
import time
from pathlib import Path

import openpyxl
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter

from ingest.formula_layers import _json, ks_blocks, read_values, recalculated

BIG = 1_048_576
CELL = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$")
COLS = re.compile(r"\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$")
ROWS = re.compile(r"\$?(\d+):\$?(\d+)$")


def rect(addr: str) -> tuple[int, int, int, int] | None:
    """A1 / A1:B5 / A:A / 3:3 -> (r1, c1, r2, c2); None when it is not a cell reference (a name)."""
    a = addr.replace("$", "")
    m = CELL.match(a)
    if m:
        r1, c1 = int(m.group(2)), column_index_from_string(m.group(1))
        r2 = int(m.group(4)) if m.group(4) else r1
        c2 = column_index_from_string(m.group(3)) if m.group(3) else c1
        return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)
    m = COLS.match(a)
    if m:
        c1, c2 = column_index_from_string(m.group(1)), column_index_from_string(m.group(2))
        return 1, min(c1, c2), BIG, max(c1, c2)
    m = ROWS.match(a)
    if m:
        return int(m.group(1)), 1, int(m.group(2)), 16384
    return None


def split_ref(ref: str, here: str) -> tuple[str, str]:
    """'Sheet'!A1 -> (Sheet, A1); a reference without sheet belongs to `here`."""
    if "!" not in ref:
        return here, ref
    s, _, a = ref.rpartition("!")
    if s.startswith("'") and s.endswith("'"):
        s = s[1:-1].replace("''", "'")
    return s, a


def key(sheet: str, r: tuple[int, int, int, int]) -> str:
    if r[2] == BIG:
        return f"{sheet}!{get_column_letter(r[1])}:{get_column_letter(r[3])}"
    a = f"{get_column_letter(r[1])}{r[0]}"
    if r[2:] != r[:2]:
        a += f":{get_column_letter(r[3])}{r[2]}"
    return f"{sheet}!{a}"


def operands(formula: str) -> list[str]:
    """Range operands of a formula (openpyxl Tokenizer), without LET / LAMBDA parameter names."""
    f = formula if formula.startswith("=") else "=" + formula
    try:
        toks = Tokenizer(f).items
    except Exception:  # noqa: BLE001 - a formula the tokenizer cannot split reads nothing we can tell
        return []
    return [t.value for t in toks if t.type == "OPERAND" and t.subtype == "RANGE" and not t.value.startswith("_xlpm.")]


def sum_shape(formula: str) -> list[str] | None:
    """The summed references when the formula is a plain sum, else None."""
    f = formula.replace("_xlfn.", "")
    try:
        toks = [t for t in Tokenizer(f if f.startswith("=") else "=" + f).items if t.type != "WHITE-SPACE"]
    except Exception:  # noqa: BLE001
        return None
    if not toks:
        return None
    if toks[0].type == "FUNC" and toks[0].subtype == "OPEN" and toks[-1].type == "FUNC" and toks[-1].subtype == "CLOSE":
        fn = toks[0].value[:-1].upper()
        args, cur = [], []
        for t in toks[1:-1]:
            if t.type == "SEP" and t.subtype == "ARG":
                args.append(cur)
                cur = []
            else:
                cur.append(t)
        args.append(cur)
        plain = lambda a: len(a) == 1 and a[0].type == "OPERAND" and a[0].subtype == "RANGE"
        if fn == "SUM" and all(plain(a) for a in args):
            return [a[0].value for a in args]
        if fn == "SUBTOTAL" and len(args) >= 2 and len(args[0]) == 1 and args[0][0].value in ("9", "109") \
                and all(plain(a) for a in args[1:]):
            return [a[0].value for a in args[1:]]
        if fn == "AGGREGATE" and len(args) >= 3 and len(args[0]) == 1 and args[0][0].value == "9" \
                and all(plain(a) for a in args[2:]):
            return [a[0].value for a in args[2:]]
        return None
    refs = []
    for t in toks:
        if t.type == "OPERAND" and t.subtype == "RANGE":
            refs.append(t.value)
        elif (t.type == "OPERATOR-INFIX" and t.value == "+") or t.type == "PAREN":
            continue
        else:
            return None
    return refs if len(refs) >= 2 else None


def copy_of(formula: str) -> str | None:
    """The one cell a formula only copies (=X), else None."""
    try:
        toks = [t for t in Tokenizer(formula if formula.startswith("=") else "=" + formula).items
                if t.type != "WHITE-SPACE"]
    except Exception:  # noqa: BLE001
        return None
    if len(toks) == 1 and toks[0].type == "OPERAND" and toks[0].subtype == "RANGE":
        r = rect(split_ref(toks[0].value, "")[1])
        if r and r[:2] == r[2:]:
            return toks[0].value
    return None


class Workbook:
    def __init__(self, path: Path, wb=None, values: bool = True):
        """`wb`: the workbook already opened by openpyxl (formulas); `values=False` skips the saved values."""
        self.path = path
        wb = wb or openpyxl.load_workbook(path)
        self.sheets = wb.sheetnames
        self.names = {(None, k): d.attr_text for k, d in wb.defined_names.items()}
        for ws in wb.worksheets:
            for k, d in ws.defined_names.items():
                self.names[(ws.title, k)] = d.attr_text
        self.ext = {str(i + 1): Path(l.file_link.Target).name for i, l in enumerate(wb._external_links)
                    if l.file_link is not None}
        self.formulas: dict[str, str] = {}
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    text = v.text if type(v).__name__ == "ArrayFormula" else v if isinstance(v, str) and v.startswith("=") else None
                    if text:
                        self.formulas[f"{ws.title}!{c.coordinate}"] = text
        self.values = {f"{s}!{a}": v for (s, a), v in read_values(path).items()} if values else {}
        self.extent = {}
        for k in self.values:
            s, a = k.rsplit("!", 1)
            r = rect(a)
            mr, mc = self.extent.get(s, (0, 0))
            self.extent[s] = (max(mr, r[0]), max(mc, r[1]))

    def clip(self, s: str, r):
        mr, mc = self.extent.get(s, (0, 0))
        return r[0], r[1], min(r[2], max(mr, r[0])), min(r[3], max(mc, r[1]))

    def name(self, here: str, n: str) -> str | None:
        return self.names.get((here, n), self.names.get((None, n)))

    def refs(self, ref: str, here: str, seen=()) -> list[str]:
        """Keys of one written reference (see the module text)."""
        s, a = split_ref(ref, here)
        m = re.match(r"\[(\d+)\](.*)$", s)
        if m:
            r = rect(a)
            return [f"[{self.ext.get(m.group(1), m.group(1))}]{key(m.group(2), r)}"] if r else []
        r = rect(a)
        if r is None:  # a defined name ('Sheet!Name': the sheet's own name)
            target = self.name(s, a)
            if target is None or a in seen:
                return [f"#name:{a}"]
            got = [k for x in operands(target) for k in self.refs(x, s, (*seen, a))]
            return got or [f"#name:{a}"]
        if ":" in s:
            a1, a2 = s.split(":", 1)
            if a1 in self.sheets and a2 in self.sheets:
                i, j = sorted((self.sheets.index(a1), self.sheets.index(a2)))
                return [key(x, r) for x in self.sheets[i:j + 1]]
        return [key(s, r)]

    def cells(self, k: str) -> list[str]:
        """Cells of a key on a sheet of this workbook (a whole column is cut to the used rows)."""
        if k.startswith(("#", "[")):
            return []
        s, a = k.rsplit("!", 1)
        r = self.clip(s, rect(a))
        return [f"{s}!{get_column_letter(c)}{row}" for row in range(r[0], r[2] + 1) for c in range(r[1], r[3] + 1)]


def calls(text: str) -> list[str]:
    """Every INDIRECT(...) / OFFSET(...) call in a formula, as written (string literals respected)."""
    out = []
    for m in re.finditer(r"(?<![\w.])(INDIRECT|OFFSET)\(", text, re.I):
        depth, i, in_str = 1, m.end(), False
        while i < len(text) and depth:
            ch = text[i]
            if ch == '"':
                in_str = not in_str
            elif not in_str:
                depth += ch == "("
                depth -= ch == ")"
            i += 1
        if depth == 0:
            out.append(text[m.start():i])
    return out


def resolve_dynamic(wb: Workbook) -> dict[str, list[str]]:
    """{formula cell: keys of the cells its INDIRECT / OFFSET calls read}, computed by LibreOffice."""
    asks = []  # (formula cell, sheet, call)
    for t, f in wb.formulas.items():
        here = t.rsplit("!", 1)[0]
        texts = [f] + [wb.name(here, x) or "" for x in operands(f) if rect(split_ref(x, here)[1]) is None]
        for text in texts:
            for c in calls(text):
                asks.append((t, here, c))
    if not asks:
        return {}
    book = openpyxl.load_workbook(wb.path)
    with tempfile.TemporaryDirectory() as tmp:
        place = {}
        for i, (t, here, c) in enumerate(asks):
            ws = book[here]
            row = ws.max_row + 5 if i == 0 or asks[i - 1][1] != here else place[i - 1][1] + 1
            for j, fn in enumerate(("ROW", "COLUMN", "ROWS", "COLUMNS", "_xlfn.SHEET")):
                ws.cell(row=row, column=1 + j).value = f"={fn}({c})"
            place[i] = (here, row)
        book.save(Path(tmp) / "helper.xlsx")
        vals = recalculated(Path(tmp) / "helper.xlsx")
    out: dict[str, list[str]] = {}
    for i, (t, here, c) in enumerate(asks):
        s, row = place[i]
        got = [vals.get((s, f"{get_column_letter(1 + j)}{row}")) for j in range(5)]
        if not all(is_number(v) for v in got):
            continue  # LibreOffice could not compute the call: the cell stays flagged, nothing is guessed
        r, c1, n, m, sh = (int(v) for v in got)
        if 1 <= sh <= len(wb.sheets):
            out.setdefault(t, []).append(key(wb.sheets[sh - 1], (r, c1, r + n - 1, c1 + m - 1)))
    return out


def is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def block_of(blocks: list[tuple[str, tuple, str]], cell: str) -> str:
    s, a = cell.rsplit("!", 1)
    r = rect(a)
    for bs, (r1, c1, r2, c2), name in blocks:
        if bs == s and r1 <= r[0] <= r2 and c1 <= r[1] <= c2:
            return name
    return f"{s}!*"


def table_edges(wb: Workbook, refs: dict[str, list[str]], blocks: list[dict]) -> list[tuple[str, str]]:
    boxes = [(b["sheet"], rect(b["range"]), f"{b['sheet']}!{b['range']}") for b in blocks]
    boxes.sort(key=lambda b: (b[1][2] - b[1][0] + 1) * (b[1][3] - b[1][1] + 1))  # a cell goes to the smallest block
    out = set()
    for t, ks in refs.items():
        tb = block_of(boxes, t)
        for k in ks:
            if k.startswith("#"):
                continue
            if k.startswith("["):
                out.add((k[:k.index("]") + 1], tb))
                continue
            for c in wb.cells(k):
                sb = block_of(boxes, c)
                if sb != tb:
                    out.add((sb, tb))
    return sorted(out)


def analyse(path: str | Path, resolve: bool = False, blocks: bool | list = False) -> dict:
    """`blocks`: True runs ks-xlsx-parser; a list gives the blocks it already returned."""
    t0 = time.time()
    wb = Workbook(Path(path))
    dyn = resolve_dynamic(wb) if resolve else {}
    refs, cells = {}, {}
    for t, f in wb.formulas.items():
        here = t.rsplit("!", 1)[0]
        ks = [k for x in operands(f) for k in wb.refs(x, here)]
        ks += [k for k in dyn.get(t, []) if k not in ks]
        refs[t] = ks
        cells[t] = {"formula": f, "reads": ks, "resolved": dyn.get(t, []),
                    "indirect": bool(re.search(r"\b(INDIRECT|OFFSET)\(", f, re.I)),
                    "external": sorted({k[1:k.index("]")] for k in ks if k.startswith("[")})}
    sheet_edges = set()
    for t, ks in refs.items():
        ts = t.rsplit("!", 1)[0]
        for k in ks:
            if k.startswith("["):
                sheet_edges.add((k[:k.index("]") + 1], ts))
            elif not k.startswith("#") and k.rsplit("!", 1)[0] != ts:
                sheet_edges.add((k.rsplit("!", 1)[0], ts))
    # the tree of sums
    copies = {}
    for t, f in wb.formulas.items():
        c = copy_of(f)
        if c:
            ks = wb.refs(c, t.rsplit("!", 1)[0])
            if ks and not ks[0].startswith(("#", "[")):
                copies[t] = ks[0]

    def through(k: str) -> str:
        seen = set()
        while k in copies and k not in seen:
            seen.add(k)
            k = copies[k]
        return k

    sums, edges = set(), set()
    for t, f in wb.formulas.items():
        parts = sum_shape(f)
        if parts is None:
            continue
        sums.add(t)
        for x in parts:
            for k in wb.refs(x, t.rsplit("!", 1)[0]):
                for c in wb.cells(k):
                    if is_number(wb.values.get(c)):
                        child = through(c)
                        if child != t:
                            edges.add((t, child))
    taken = {c for _, c in edges if c in sums}
    roles = {}
    for p, c in edges:
        roles[p] = "subtotal" if p in taken else "total"
        if c not in sums:
            roles[c] = "line"
    out = {"file": Path(path).name, "sheets": wb.sheets, "cells": cells, "refs": refs,
           "sheet_edges": sorted(sheet_edges), "tree_edges": sorted(edges), "roles": roles}
    if blocks:
        out["blocks"] = blocks if isinstance(blocks, list) else ks_blocks(Path(path))
        out["table_edges"] = table_edges(wb, refs, out["blocks"])
    out["_seconds"] = round(time.time() - t0, 3)
    return out


# A stale or error value makes the cells computed from it stale or an error too: in such a cell the flag can come from
# the cell before. The other flags belong to the cell itself.
SPREADS = ("stale", "error")
OWN = ("override", "masked_error", "external", "external_changed", "recalc_failed")


def feeds_of(rel: dict):
    """A function: cell key -> the formula cells that read it, directly or through other formulas (reading order)."""
    reads = {}
    for t, ks in rel["refs"].items():
        reads[t] = [(s, q) for s, q in ((k.rsplit("!", 1)[0], rect(k.rsplit("!", 1)[1])) for k in ks
                                         if "!" in k and not k.startswith(("[", "#"))) if q]
    def readers(c: str) -> list[str]:
        s, a = c.rsplit("!", 1)
        r1, c1, _, _ = rect(a)
        return [t for t, qs in reads.items() if any(s2 == s and q[0] <= r1 <= q[2] and q[1] <= c1 <= q[3] for s2, q in qs)]
    def feeds(c: str) -> list[str]:
        seen, todo = [], readers(c)
        while todo:
            t = todo.pop(0)
            if t not in seen and t != c:
                seen.append(t)
                todo += readers(t)
        return seen
    return feeds


def annotate(layers: dict, rel: dict) -> dict:
    """The D5 graph put on the D4 output (fields in the module docstring); `layers` is changed and returned."""
    feeds = feeds_of(rel)
    key = lambda c: f"{c['sheet']}!{c['cell']}"  # noqa: E731
    cells = {key(c): c for c in layers["cells"]}
    parts = {}
    for p, ch in rel["tree_edges"]:
        parts.setdefault(p, []).append(ch)
    for k, c in cells.items():
        if k in rel["roles"]:
            c["role"] = rel["roles"][k]
            if k in parts:
                c["parts"] = parts[k]
        if rel["cells"].get(k, {}).get("resolved"):
            c["reads_resolved"] = rel["cells"][k]["resolved"]
    # flagged cells: formula cells, typed-over numbers, spilled cells
    flagged = {key(c): [f for f in c["flags"] if f in SPREADS + OWN] for c in layers["cells"]}
    for c in layers.get("overrides", []) + layers.get("spilled", []):
        flagged.setdefault(key(c), []).extend(f for f in c["flags"] if f in SPREADS + OWN)
    flagged = {k: f for k, f in flagged.items() if f}
    fed = {k: feeds(k) for k in flagged}
    later = {x for k, fs in fed.items() for x in fs}
    roots = [k for k, f in flagged.items() if any(x in OWN for x in f) or k not in later]
    for r in roots:
        for x in fed[r]:
            if x in cells:
                cells[x].setdefault("affected_by", []).append({"cell": r, "flags": flagged[r]})
    layers["review"] = [{"cell": r, "flags": flagged[r], "feeds": fed[r]} for r in roots]
    def value(c):
        return c["recalculated"] if c["recalculated"] is not None else c["saved"]
    layers["totals"] = [{"cell": k, "kind": "total" if c.get("role") == "total" else "end", "value": value(c),
                         "flags": [f for f in c["flags"] if f in SPREADS + OWN], "affected_by": c.get("affected_by", [])}
                        for k, c in cells.items()
                        if c.get("role") == "total" or (is_number(value(c)) and not feeds(k))]
    return layers


def workbook_all(path: str | Path, companions: list | None = None) -> dict:
    """D3 blocks, D4 layers and flags, D5 graph of one workbook; ks-xlsx-parser runs once for all three. `companions`:
    the other files handed in together, against which links to other workbooks are checked."""
    from ingest.formula_layers import _place, analyse as layers_of
    t0 = time.time()
    path = Path(path)
    blocks = ks_blocks(path)
    layers = layers_of(path, companions=companions)
    _place(layers, blocks)
    relations = analyse(path, resolve=True, blocks=blocks)
    annotate(layers, relations)
    return {"file": path.name, "blocks": blocks, "layers": layers, "relations": relations,
            "_seconds": round(time.time() - t0, 3)}


def main(args: list[str]) -> None:
    companions = args[args.index("--with") + 1:] if "--with" in args else None
    args = args[:args.index("--with")] if "--with" in args else args
    files = [a for a in args if not a.startswith("--")]
    out = workbook_all(files[0], companions) if "--all" in args else \
        analyse(files[0], resolve="--resolve" in args, blocks="--blocks" in args)
    text = json.dumps(out, ensure_ascii=False, indent=1, default=_json)
    if len(files) > 1:
        Path(files[1]).write_text(text, encoding="utf-8")
    else:
        print(text)


if __name__ == "__main__":
    main(sys.argv[1:])
