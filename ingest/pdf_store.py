"""PDF text layer → the normalized JSON of store.load (tables as columns and records, every value with its
source, status and flags), so later steps read a PDF the way they read a workbook.

The cell grid of each table comes from ingest.pdf_pages (Camelot, auto flavor). Each table becomes a sheet of
the workbook IR of ingest.excel, and the same code as for Excel shapes it (ingest.excel._blocks: captions,
header rows joined into one column name, row kinds data / total / section / note, vertical merges) and builds
the JSON (store.load.build, with the flags of ingest.flags). What a PDF cell gives that code:

  value      the printed text; a cell that is only a number (28,000 / ¥1,200 / -50 / 10%) or only a full date
             is that number or date, as a typed workbook cell would be; any other text stays text
  bold       a character in the cell is set in a bold font
  fill       a filled rectangle under the centre of the cell, not white
  merge      ruled tables only: neighbouring cells with no ruling line between them, when they form a rectangle
             (a header over two columns, a label over two rows). The text of the range sits in its top-left cell

Each value then gets `raw` = the printed text and `source` = page, box (PDF points, origin top left) and, when the
workbook is given, its Excel cell (ingest.pdf_excel). Flags beside those of ingest.flags: two_readers (pdfplumber
reads the cell otherwise, ingest.pdf_pages.cell_diffs), not_in_excel (no cell of the sheet shows this text) and
the arithmetic checks of ingest.page_checks. The first two make the value uncertain, and on a header cell they make
the column names of the whole table uncertain (header_status): Camelot may have put several header cells into one,
which shifts the names of the columns beside it. Nothing is corrected.

    .venv/bin/python -m ingest.pdf_store <file.pdf> [workbook.xlsx] [--domain sales]  ->  JSON on stdout
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl.utils import get_column_letter

from catalog import total_labels
from ingest.excel import NOTE_MARK, NUMBER_TEXT, Cell, Sheet, Workbook, _blocks, _notes, total_words
from ingest.page_checks import check_table
from ingest.quote_checks import _label_words
from store.load import _text_date, build

PERCENT = re.compile(r"^-?[0-9][0-9,]*(\.[0-9]+)?%$")
UNCERTAIN = {"two_readers", "not_in_excel"}  # the value itself may be misread


def _typed(text: str):
    """A cell's value as a workbook would hold it: Decimal, (Decimal, '0%'), bool, date, date and time, time of
    day, or the text. A negative number may be printed -1,000, ▲1,000, △1,000 or (1,000): the number formats
    spreadsheets offer for negatives."""
    t = unicodedata.normalize("NFKC", text).strip()
    t = re.sub(r"^-\s*¥", "¥-", t)  # the sign before the currency mark: -¥15,000
    t = re.sub(r"^(-?)\s*\$\s*", r"\1", t)  # $1,481.40: the currency is in the column name or on the page
    neg = re.fullmatch(r"[▲△]\s*(.+)|\((.+)\)", t)
    if neg and NUMBER_TEXT.match(neg.group(1) or neg.group(2)):
        t = "-" + (neg.group(1) or neg.group(2)).lstrip("¥")
    if PERCENT.match(t):
        return Decimal(t[:-1].replace(",", "")) / 100, "0%"
    if NUMBER_TEXT.match(t) and not t.endswith(("～", "~", "〜")):
        try:
            return Decimal(re.sub(r"[¥,円\s]", "", t)), None
        except InvalidOperation:
            pass
    if t.upper() in ("TRUE", "FALSE"):
        return t.upper() == "TRUE", None
    clock = re.fullmatch(r"(.*?)\s*([01]?[0-9]|2[0-3]):([0-5][0-9])(?::([0-5][0-9]))?", t)
    if clock:
        at = dt.time(int(clock.group(2)), int(clock.group(3)), int(clock.group(4) or 0))
        if not clock.group(1):
            return at, None
        iso = _text_date(clock.group(1))
        if iso:
            return dt.datetime.combine(dt.date.fromisoformat(iso), at), None
    iso = _text_date(t)
    if iso:
        return dt.date.fromisoformat(iso), None
    return text, None


def _merges(cells: list[list[dict]]) -> list[tuple[int, int, int, int]]:
    """Rectangles (r1, c1, r2, c2) of neighbouring cells with no ruling line between them."""
    n, m = len(cells), len(cells[0]) if cells else 0
    parent = {(r, c): (r, c) for r in range(n) for c in range(m)}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for r in range(n):
        for c in range(m):
            e = cells[r][c]["edges"]  # left, right, top, bottom
            if c + 1 < m and not e[1] and not cells[r][c + 1]["edges"][0]:
                parent[find((r, c))] = find((r, c + 1))
            if r + 1 < n and not e[3] and not cells[r + 1][c]["edges"][2]:
                parent[find((r, c))] = find((r + 1, c))
    groups: dict = {}
    for x in parent:
        groups.setdefault(find(x), []).append(x)
    out = []
    for g in groups.values():
        if len(g) < 2:
            continue
        r1, r2 = min(r for r, _ in g), max(r for r, _ in g)
        c1, c2 = min(c for _, c in g), max(c for _, c in g)
        if (r2 - r1 + 1) * (c2 - c1 + 1) == len(g):
            out.append((r1, c1, r2, c2))
    return out


def _fill(page, box) -> str | None:
    x, y = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
    for r in page.rects:
        col = r.get("non_stroking_color")
        if not r.get("fill") or col is None or r["x0"] > x or r["x1"] < x or r["top"] > y or r["bottom"] < y:
            continue
        comps = col if isinstance(col, (list, tuple)) else [col]
        if comps and all(isinstance(v, (int, float)) for v in comps) and min(comps) < 0.99:
            return "".join(f"{round(v * 255):02X}" for v in (comps * 3 if len(comps) == 1 else comps[:3]))
    return None


def _bold(chars, box) -> bool:
    return any("bold" in ch["fontname"].lower() for ch in chars
               if box[0] <= (ch["x0"] + ch["x1"]) / 2 <= box[2] and box[1] <= (ch["top"] + ch["bottom"]) / 2 <= box[3])


def table_sheet(name: str, block: dict, page) -> tuple[Sheet, dict[str, dict], dict[str, str], dict[str, str]]:
    """One Camelot table as a sheet of the workbook IR; per cell address, where the cell is on the page (grid
    row / col, box, printed text); and the merges as the Excel reader keeps them (anchor_of, span_of)."""
    rows, grid = block["rows"], block["cells"]
    ruled = block.get("source", "").endswith("lattice")
    anchor_of, span_of, where = {}, {}, {}
    texts = {(r, c): rows[r][c] for r in range(len(rows)) for c in range(len(rows[r])) if rows[r][c].strip()}
    boxes = {(r, c): grid[r][c]["bbox"] for r in range(len(grid)) for c in range(len(grid[r]))}
    for r1, c1, r2, c2 in (_merges(grid) if ruled else []):
        anchor = f"{get_column_letter(c1 + 1)}{r1 + 1}"
        span_of[anchor] = f"{anchor}:{get_column_letter(c2 + 1)}{r2 + 1}"
        inside = [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        for r, c in inside:
            anchor_of[f"{get_column_letter(c + 1)}{r + 1}"] = anchor
        joined = " ".join(texts.pop(x) for x in inside if x in texts)
        if joined:
            texts[(r1, c1)] = joined
        bs = [boxes[x] for x in inside]
        boxes[(r1, c1)] = [min(b[0] for b in bs), min(b[1] for b in bs), max(b[2] for b in bs), max(b[3] for b in bs)]
    chars = page.chars
    cells = {}
    for (r, c), text in texts.items():
        addr = f"{get_column_letter(c + 1)}{r + 1}"
        value, fmt = _typed(text)
        cell = Cell(addr=addr, row=r + 1, col=c + 1, value=value, number_format=fmt, bold=_bold(chars, boxes[(r, c)]),
                    fill_color=_fill(page, boxes[(r, c)]), merge_range=span_of.get(addr))
        if isinstance(value, str):
            cell.note_marks = sorted(set(NOTE_MARK.findall(unicodedata.normalize("NFKC", value))))
        cells[addr] = cell
        where[addr] = {"grid": [r, c], "bbox": boxes[(r, c)], "text": text}
    return Sheet(name=name, index=0, state="visible", used_range=None, merged=sorted(span_of.values()), cells=cells,
                 blocks=[], notes=[]), where, anchor_of, span_of


def build_pdf(pdf: Path, xlsx: Path | None = None, domain: str | None = "sales") -> dict:
    import pdfplumber

    from ingest.pdf_excel import map_pages, shown_cells
    from ingest.pdf_classify import text_pages
    from ingest.pdf_pages import read_text_pages

    pages = read_text_pages(pdf, text_pages(pdf))
    excel = map_pages(pages, shown_cells(xlsx)) if xlsx else {}
    totals = total_words(total_labels(domain) if domain else ())
    words = _label_words(domain)

    sheets, meta, extra, grids = [], {}, [], {}  # meta: sheet name -> (page, where, anchor_of); extra: PDF flags
    with pdfplumber.open(pdf) as doc:
        for pno, blocks in pages.items():
            page = doc.pages[pno - 1]
            ex = excel.get(pno) or {}
            for bi, b in enumerate(blocks):
                if b["type"] != "table":
                    continue
                name = f"p{pno}.t{bi + 1}"
                sheet, where, anchor_of, span_of = table_sheet(name, b, page)
                sheet.blocks = _blocks(sheet.cells, anchor_of, name, span_of, totals)
                sheet.notes = _notes(sheet.cells)
                grid_excel = ((ex.get("blocks") or [None] * (bi + 1))[bi] or {}).get("excel")
                for addr, w in where.items():
                    r, c = w["grid"]
                    if grid_excel and grid_excel[r][c] and grid_excel[r][c].get("excel"):
                        w["excel"] = grid_excel[r][c]["excel"]
                at = lambda r, c: anchor_of.get(f"{get_column_letter(c + 1)}{r + 1}", f"{get_column_letter(c + 1)}{r + 1}")
                for d in b.get("diffs") or []:
                    extra.append(("two_readers", name, [at(d["row"], d["col"])],
                                  f"pdfplumber reads {d['pdfplumber']!r}, Camelot {d['camelot']!r}",
                                  {"camelot": d["camelot"], "pdfplumber": d["pdfplumber"]}))
                for f in ex.get("flags") or []:
                    if f["block"] == bi and f["kind"] == "not_in_excel":
                        extra.append(("not_in_excel", name, [at(f["row"], f["col"])], "no cell of the sheet shows this text",
                                      {"text": f["text"]}))
                for f in check_table(b, bi, words):
                    cols = f.get("cols") or [f.get("col")]
                    extra.append((f["kind"], name, [at(f["row"], c) for c in cols if c is not None], "",
                                  {k: str(v) for k, v in f.items() if k not in ("kind", "block", "row", "col", "cols")}))
                sheets.append(sheet)
                meta[name] = (pno, where)
                grids.setdefault(pno, []).append({"table": name, "cells": {a: w["text"] for a, w in where.items()},
                                                  "merged": sorted(span_of.values())})
    wb = Workbook(source=pdf.name, kind="pdf", sheets=sheets)
    data = build(wb, hashlib.md5(pdf.read_bytes()).hexdigest())

    # the PDF's own flags, on the values they are about
    by_cell = {}
    for kind, sheet, cells, reason, detail in extra:
        fid = f"F{len(data['flags']) + 1}"
        data["flags"].append({"id": fid, "kind": kind, "level": "block" if kind in UNCERTAIN else "warn", "sheet": sheet,
                              "cells": cells, "reason": reason, "block": None, "detail": detail})
        for a in cells:
            by_cell.setdefault((sheet, a), []).append(data["flags"][-1])

    def place(sheet, v):
        pno, where = meta[sheet]
        w = where.get(v["cell"]) or {}
        v["raw"] = w.get("text", v["raw"])
        v["source"] = {"page": pno, "bbox": w.get("bbox"), **({"excel": w["excel"]} if w.get("excel") else {})}
        for f in by_cell.get((sheet, v["cell"]), []):
            v.setdefault("flags", []).append(f["id"])
            v["status"] = "uncertain" if f["kind"] in UNCERTAIN or v["status"] == "uncertain" else "inferred"

    out_pages = {}
    for s in data["sheets"]:
        pno = meta[s["name"]][0]
        pg = out_pages.setdefault(pno, {"page": pno, "sheet": (excel.get(pno) or {}).get("sheet"), "blocks": [], "texts": []})
        for b in s["blocks"]:
            for r in b["records"]:
                for v in r["values"].values():
                    place(s["name"], v)
            for col in b["columns"]:
                col["header_source"] = [{"page": pno, "bbox": meta[s["name"]][1][a]["bbox"],
                                         **({"excel": meta[s["name"]][1][a]["excel"]} if meta[s["name"]][1][a].get("excel") else {})}
                                        for a in col["header_cells"] if a in meta[s["name"]][1]]
            # a header cell read two ways, or not found in the workbook: every column name of the table may be wrong
            hdr = {fid for col in b["columns"] for a in col["header_cells"]
                   for fid in [f["id"] for f in by_cell.get((s["name"], a), []) if f["kind"] in UNCERTAIN]}
            if hdr:
                b["header_status"], b["header_flags"] = "uncertain", sorted(hdr)
            b["captions"] = [{"text": meta[s["name"]][1][x["cell"]]["text"], "cell": x["cell"]} for x in b["captions"]]
            b["table"] = s["name"]
            pg["blocks"].append(b)
        for t in s["texts"]:
            w = meta[s["name"]][1].get(t["cell"], {})
            pg["texts"].append({"text": w.get("text", t["text"]), "kind": t["block_kind"], "table": s["name"],
                                "source": {"page": pno, "bbox": w.get("bbox"), **({"excel": w["excel"]} if w.get("excel") else {})}})
    for pno, blocks in pages.items():
        pg = out_pages.setdefault(pno, {"page": pno, "sheet": (excel.get(pno) or {}).get("sheet"), "blocks": [], "texts": []})
        ex_blocks = (excel.get(pno) or {}).get("blocks") or []
        for bi, b in enumerate(blocks):
            if b["type"] != "table":
                lines = (ex_blocks[bi] or {}).get("excel") if bi < len(ex_blocks) and ex_blocks[bi] else None
                for li, ln in enumerate(b.get("lines") or []):
                    pg["texts"].append({"text": ln["text"], "kind": "text", "source": {
                        "page": pno, "bbox": ln["bbox"], **({"excel": lines[li]} if lines and lines[li] else {})}})
        pg["texts"].sort(key=lambda t: (t["source"]["bbox"] or [0, 0])[1])
        pg["grids"] = grids.get(pno, [])  # each table's cells as read (header cells too) and its merges
    return {"source": data["source"], "md5": data["md5"], "kind": "pdf",
            "pages": [out_pages[p] for p in sorted(out_pages)], "flags": data["flags"]}


def main(args: list[str]) -> int:
    domain = "sales"
    if "--domain" in args:
        i = args.index("--domain")
        domain = args[i + 1] or None
        args = args[:i] + args[i + 2:]
    out = build_pdf(Path(args[0]), Path(args[1]) if len(args) > 1 else None, domain)
    print(json.dumps(out, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
