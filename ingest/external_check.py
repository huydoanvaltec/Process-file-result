"""Links to other workbooks, checked against those workbooks when they were handed in with the file.

A formula such as ='[1]単価'!$C3 reads cell C3 of sheet 単価 in another workbook. The file keeps the other workbook's
name (xl/externalLinks/_rels: Target) and a copy of the values it read (xl/externalLinks/externalLinkN.xml) at the
last save. Every reader (openpyxl, calamine, LibreOffice) gives that copy; none opens the other workbook. So a price
changed in the source after the last save is not seen.

Here the other workbook is looked for among the files handed in together (`companions`), by file name only (the path
in Target is the author's disk and means nothing here; the name is compared after NFKC and case folding). For each
cell the copy holds:

    same            the source holds the same value now
    changed         the source holds another value now (both values are given); the cell is not corrected
    sheet_missing   the source was found but has no sheet of that name
    source_missing  no file of that name was handed in: nothing is known about the source (the name is given, so a
                    person can ask for it)

Formula cells that read a `changed` cell get the flag `external_changed`, with the cells and both values.

Usage: .venv/bin/python -m ingest.external_check book.xlsx [other.xlsx ...]
"""

from __future__ import annotations

import json
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path
from urllib.parse import unquote

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

from ingest.formula_layers import _json, read_values, same

# '[n]Sheet'!A1, [n]Sheet!A1, with an optional range ':B9'; n is the link's place in the workbook (1-based)
XREF = re.compile(r"(?:'\[(\d+)\]((?:[^']|'')+)'|\[(\d+)\]([^\W\d][\w.]*))!"
                  r"\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?")


def file_name(target: str) -> str:
    """The workbook name of a link target: the last part of a Windows or URL path, %-escapes decoded."""
    return unquote(re.split(r"[\\/]", target.strip())[-1])


def _norm(name: str) -> str:
    return unicodedata.normalize("NFKC", name).casefold()


def _cached(cell) -> object:
    """A value of the copy as the file stores it: numbers as text, t='str' text, t='b' booleans, t='e' errors."""
    v, t = cell.v, cell.t
    if v is None:
        return None
    if t in ("str", "s", "e"):
        return v
    if t == "b":
        return v in ("1", "true", "TRUE")
    try:
        return Decimal(v)
    except InvalidOperation:
        return v


def _same(a, b) -> bool:
    """Numbers compared as decimals (the copy is text, the source a float from the reader), the rest as read."""
    num = lambda x: isinstance(x, (int, float, Decimal)) and not isinstance(x, bool)  # noqa: E731
    if num(a) and num(b):
        x, y = Decimal(str(a)), Decimal(str(b))
        return abs(x - y) <= Decimal("1e-9") * max(1, abs(y))
    return same(a, b)


def links(wb: openpyxl.Workbook) -> list[dict]:
    """Each link: its place n, target as written, workbook name, the sheet names and the copied values."""
    out = []
    for n, link in enumerate(wb._external_links, 1):
        target = link.file_link.Target if link.file_link is not None else ""
        book = link.externalBook
        names = list(book.sheetNames.sheetName) if book.sheetNames is not None else []
        cache = {}
        for data in (book.sheetDataSet.sheetData if book.sheetDataSet is not None else []):
            sheet = names[data.sheetId] if data.sheetId < len(names) else None
            for row in data.row:
                for c in row.cell:
                    cache[(sheet, c.r)] = _cached(c)
        out.append({"n": n, "target": target, "name": file_name(target), "sheets": names, "cache": cache})
    return out


def reads(formula: str) -> list[tuple[int, str, str]]:
    """The other-workbook cells a formula reads: (link place, sheet, cell), ranges listed cell by cell."""
    out = []
    for m in XREF.finditer(formula):
        n = int(m.group(1) or m.group(3))
        sheet = (m.group(2) or m.group(4)).replace("''", "'")
        c1, r1 = column_index_from_string(m.group(5)), int(m.group(6))
        c2, r2 = (column_index_from_string(m.group(7)), int(m.group(8))) if m.group(7) else (c1, r1)
        out += [(n, sheet, f"{get_column_letter(c)}{r}") for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
    return out


def check(path: str | Path, companions: list[str | Path] = ()) -> dict:
    """Every link of `path` with the state of each copied cell, and the formula cells reading a changed cell."""
    path = Path(path)
    wb = openpyxl.load_workbook(path)
    by_name = {}
    for p in map(Path, companions):
        if p.resolve() != path.resolve():
            by_name.setdefault(_norm(p.name), p)
    result = []
    state = {}  # (n, sheet, cell) -> cell entry
    for link in links(wb):
        src = by_name.get(_norm(link["name"]))
        entry = {"n": link["n"], "target": link["target"], "name": link["name"],
                 "source": src.name if src else None, "status": "found" if src else "source_missing", "cells": []}
        values, sheets = {}, []
        if src:
            values = read_values(src)
            sheets = openpyxl.load_workbook(src, read_only=True).sheetnames
        for (sheet, cell), cached in sorted(link["cache"].items(), key=lambda kv: (str(kv[0][0]), kv[0][1])):
            c = {"sheet": sheet, "cell": cell, "cached": cached}
            if not src:
                c["status"] = "source_missing"
            elif sheet not in sheets:
                c["status"] = "sheet_missing"
            else:
                now = values.get((sheet, cell))
                c["source"] = now
                c["status"] = "same" if _same(cached, now) else "changed"
            entry["cells"].append(c)
            state[(link["n"], sheet, cell)] = c
        result.append(entry)
    cells = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for x in row:
                v = x.value
                text = v.text if type(v).__name__ == "ArrayFormula" else v if isinstance(v, str) and v.startswith("=") else None
                if not text or "[" not in text:
                    continue
                read = reads(text)
                changed = [{"link": n, "sheet": s, "cell": a, "cached": state[(n, s, a)]["cached"],
                            "source": state[(n, s, a)].get("source")}
                           for n, s, a in read if state.get((n, s, a), {}).get("status") == "changed"]
                cells.append({"sheet": ws.title, "cell": x.coordinate, "formula": text,
                              "reads": [f"[{n}]{s}!{a}" for n, s, a in read],
                              "flags": ["external_changed"] if changed else [], "changed": changed})
    return {"file": path.name, "companions": [Path(p).name for p in companions], "links": result, "cells": cells}


if __name__ == "__main__":
    print(json.dumps(check(sys.argv[1], sys.argv[2:]), ensure_ascii=False, indent=1, default=_json))
