"""The Excel cell of every table cell of a PDF read from its text layer (ingest.pdf_pages), when the workbook the PDF
was printed from is at hand. Nothing in the PDF names a sheet or a cell, so the cells are found by their text:

  shown text  LibreOffice writes every cell of every sheet as it is shown (ingest.excel_pages.libreoffice): the
              text the PDF prints. Text is compared after NFKC with every whitespace removed
  sheet       of each page: the sheet holding the most texts of the page that are in one sheet only. None when
              no text is in one sheet only, or two sheets hold as many
  cell        a table cell whose text is in one cell of that sheet only takes that cell ("unique"). Then the
              Excel row of each table row and the Excel column of each table column are the ones most of its
              unique cells have; a cell whose text is in several cells of the sheet takes the one in that row
              and that column ("row_col"), when there is exactly one. Otherwise it has no Excel cell
  flags       a table cell with text that no cell of the sheet shows ("not_in_excel": text cut or joined
              differently from the workbook, or a sheet not chosen), and a cell whose text is in several cells
              of the sheet with none in its row and column ("ambiguous"). Nothing is corrected

Text blocks outside tables: a line whose text is in one cell of the sheet only takes that cell.

    .venv/bin/python -m ingest.pdf_excel <file.pdf> <workbook.xlsx>      -> JSON on stdout
"""

from __future__ import annotations

import json
import re
import sys
import tempfile
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl.utils import get_column_letter


def norm(s) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(s or "")))


def shown_cells(xlsx: Path) -> dict[str, dict[tuple[int, int], str]]:
    from ingest.excel_pages import libreoffice
    with tempfile.TemporaryDirectory() as t:
        shown, _ = libreoffice(xlsx, Path(t))
    return shown


def addr(sheet: str, r: int, c: int) -> str:
    return f"{sheet}!{get_column_letter(c)}{r}"


def page_sheet(texts: list[str], where: dict[str, list[tuple[str, int, int]]]) -> str | None:
    votes = Counter()
    for t in texts:
        sheets = {s for s, _, _ in where.get(t, [])}
        if len(sheets) == 1:
            votes[sheets.pop()] += 1
    top = votes.most_common(2)
    if not top or (len(top) == 2 and top[0][1] == top[1][1]):
        return None
    return top[0][0]


def map_table(rows: list[list[str]], sheet: str, where: dict) -> tuple[list[list[dict | None]], list[dict]]:
    """Each cell: {"excel", "how"} or None (empty cell); and the flags of the table."""
    out = [[None for _ in row] for row in rows]
    cand = {}
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            n = norm(v)
            if n:
                cand[(r, c)] = [(rr, cc) for s, rr, cc in where.get(n, []) if s == sheet]
    for (r, c), cs in cand.items():
        if len(cs) == 1:
            out[r][c] = {"excel": addr(sheet, *cs[0]), "how": "unique"}
    row_of, col_of = defaultdict(Counter), defaultdict(Counter)
    for (r, c), cs in cand.items():
        if len(cs) == 1:
            row_of[r][cs[0][0]] += 1
            col_of[c][cs[0][1]] += 1
    xr = {r: v.most_common(1)[0][0] for r, v in row_of.items()}
    xc = {c: v.most_common(1)[0][0] for c, v in col_of.items()}
    flags = []
    for (r, c), cs in cand.items():
        if len(cs) == 1:
            continue
        if not cs:
            out[r][c] = {"excel": None, "how": "not_in_excel"}
            flags.append({"kind": "not_in_excel", "row": r, "col": c, "text": rows[r][c]})
            continue
        hit = [x for x in cs if x == (xr.get(r), xc.get(c))]
        if len(hit) == 1:
            out[r][c] = {"excel": addr(sheet, *hit[0]), "how": "row_col"}
        else:
            out[r][c] = {"excel": None, "how": "ambiguous"}
            flags.append({"kind": "ambiguous", "row": r, "col": c, "text": rows[r][c], "candidates": len(cs)})
    return out, flags


def map_pages(pages: dict[int, list[dict]], shown: dict[str, dict[tuple[int, int], str]]) -> dict[int, dict]:
    """pages: page number -> blocks of ingest.pdf_pages.read_text_pages. Returns, per page, the sheet and, per block
    (same order), the Excel cell of every table cell (`excel`, a grid like `rows`) or of every text line."""
    where = defaultdict(list)
    for s, cells in shown.items():
        for (r, c), v in cells.items():
            n = norm(v)
            if n:
                where[n].append((s, r, c))
    out = {}
    for pno, blocks in pages.items():
        texts = [norm(v) for b in blocks if b["type"] == "table" for row in b["rows"] for v in row if norm(v)]
        texts += [norm(ln["text"]) for b in blocks if b["type"] == "text" for ln in b.get("lines") or []]
        sheet = page_sheet(texts, where)
        res = {"sheet": sheet, "blocks": [], "flags": []}
        for i, b in enumerate(blocks):
            if sheet is None:
                res["blocks"].append(None)
            elif b["type"] == "table":
                grid, flags = map_table(b["rows"], sheet, where)
                res["blocks"].append({"excel": grid})
                res["flags"] += [{"block": i, **f} for f in flags]
            else:
                lines = []
                for ln in b.get("lines") or []:
                    cs = [(r, c) for s, r, c in where.get(norm(ln["text"]), []) if s == sheet]
                    lines.append(addr(sheet, *cs[0]) if len(cs) == 1 else None)
                res["blocks"].append({"excel": lines})
        out[pno] = res
    return out


def main(args: list[str]) -> int:
    from ingest.pdf_classify import text_pages
    from ingest.pdf_pages import read_text_pages
    pdf, xlsx = Path(args[0]), Path(args[1])
    m = map_pages(read_text_pages(pdf, text_pages(pdf)), shown_cells(xlsx))
    print(json.dumps(m, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
