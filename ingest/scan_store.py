"""Scanned page read by OCR (the text LocalAI keeps for a page, final.txt) → the normalized JSON of store.load, in the
shape of ingest.pdf_store, so a scan is read the way a workbook and a text-layer PDF are (D8).

The OCR text holds markdown tables, HTML tables (LocalAI leaves them as they are), and lines of text. Each table
becomes a sheet of the workbook IR of ingest.excel and the same code shapes it (ingest.excel._blocks: captions,
header rows joined into one column name, row kinds, merges). What the text gives that code:

  value      the read text; a cell that is only a number or only a full date is that number or date (pdf_store._typed)
  merge      HTML: rowspan / colspan. Markdown has no spans: LocalAI writes a spanned cell's text into every column
             it spans, so a run of one text side by side in a row (not a number) is taken as one cell over those
             columns, as bench/eval_d7_ocr does. A span down rows is not visible in markdown and is not guessed
  bold, fill not in the text: never set

Each value gets `raw` = the read text and `source` = {page}; OCR gives no boxes. Flags beside those of ingest.flags:
the arithmetic checks of ingest.page_checks. Nothing is corrected.

    .venv/bin/python -m ingest.scan_store <final.txt> [page] [--domain sales]  ->  JSON on stdout
"""

from __future__ import annotations

import hashlib
import json
import re
import sys
import unicodedata
from html.parser import HTMLParser
from pathlib import Path

from openpyxl.utils import get_column_letter

from catalog import total_labels
from ingest.excel import NOTE_MARK, Cell, Sheet, Workbook, _blocks, _notes, total_words
from ingest.page_checks import check_table
from ingest.pdf_store import _typed
from ingest.quote_checks import _label_words
from store.load import build

SEPARATOR = re.compile(r":?-{3,}:?")
NUMBERISH = re.compile(r"^[¥￥$€▲△+\-−]?\s*[0-9][0-9,.]*\s*%?$")


class _Spans(HTMLParser):
    """HTML tables → grids of (text, spans): a spanned cell's text in its top-left cell, the rest empty."""

    def __init__(self):
        super().__init__()
        self.tables, self.t, self.cell = [], None, None

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "table":
            self.t = {"rows": 0, "taken": {}, "spans": []}
        elif tag == "tr" and self.t is not None:
            self.t["rows"] += 1
        elif tag in ("td", "th") and self.t is not None and self.t["rows"]:
            self.cell = {"text": "", "rs": max(int(a.get("rowspan") or 1), 1), "cs": max(int(a.get("colspan") or 1), 1)}
        elif tag == "br" and self.cell is not None:
            self.cell["text"] += "\n"

    def handle_data(self, d):
        if self.cell is not None:
            self.cell["text"] += d

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.cell is not None:
            t, r, col = self.t, self.t["rows"] - 1, 0
            while (r, col) in t["taken"]:
                col += 1
            rs, cs = self.cell["rs"], self.cell["cs"]
            for dr in range(rs):
                for dc in range(cs):
                    t["taken"][(r + dr, col + dc)] = self.cell["text"].strip() if dr == dc == 0 else ""
            if rs > 1 or cs > 1:
                t["spans"].append((r, col, r + rs - 1, col + cs - 1))
            self.cell = None
        elif tag == "table" and self.t is not None:
            self.close_table()

    def close_table(self):
        keys = self.t["taken"]
        n, w = max([r for r, _ in keys] + [-1]) + 1, max([c for _, c in keys] + [-1]) + 1
        self.tables.append({"rows": [[keys.get((r, c), "") for c in range(w)] for r in range(n)],
                            "spans": [s for s in self.t["spans"] if s[2] < n and s[3] < w]})
        self.t = None


def _html_table(html: str) -> dict:
    p = _Spans()
    p.feed(html)
    if p.cell is not None:
        p.handle_endtag("td")
    if p.t is not None:  # markup cut off before its end keeps what was read
        p.close_table()
    return p.tables[0] if p.tables else {"rows": [], "spans": []}


def _md_table(lines: list[str]) -> dict:
    rows, spans = [], []
    for s in lines:
        cells = [c.strip() for c in s.strip()[1:-1].split("|")]
        if all(SEPARATOR.fullmatch(c) for c in cells if c):
            continue
        r, row = len(rows), []
        for c, text in enumerate(cells):
            # the same text again right beside: LocalAI's copy of a spanned cell
            if c and text and text == cells[c - 1] and not NUMBERISH.match(unicodedata.normalize("NFKC", text)):
                if spans and spans[-1][0] == r and spans[-1][3] == c - 1:
                    spans[-1] = (r, spans[-1][1], r, c)
                else:
                    spans.append((r, c - 1, r, c))
                row.append("")
            else:
                row.append(text)
        rows.append(row)
    w = max((len(r) for r in rows), default=0)
    return {"rows": [r + [""] * (w - len(r)) for r in rows], "spans": spans}


def parts(text: str) -> list[dict]:
    """The page's text in reading order: {"type": "table", "rows", "spans"} and {"type": "text", "text"}."""
    out, md = [], []
    pos = 0
    chunks = []
    for m in re.finditer(r"<table.*?(?:</table>|$)", text, flags=re.S | re.I):
        chunks.append(("text", text[pos:m.start()]))
        chunks.append(("html", m.group(0)))
        pos = m.end()
    chunks.append(("text", text[pos:]))

    def flush():
        if md:
            out.append({"type": "table", **_md_table(md)})
            md.clear()

    for kind, chunk in chunks:
        if kind == "html":
            flush()
            t = _html_table(chunk)
            if t["rows"]:
                out.append({"type": "table", **t})
            continue
        for line in chunk.splitlines():
            s = line.strip()
            if s.startswith("|") and s.endswith("|") and len(s) > 1:
                md.append(s)
                continue
            flush()
            s = re.sub(r"<img[^>]*>", "", re.sub(r"<!--.*?-->", "", s)).strip()
            if s:
                out.append({"type": "text", "text": s})
    flush()
    return out


def table_sheet(name: str, table: dict) -> tuple[Sheet, dict[str, dict], dict[str, str], dict[str, str]]:
    """One OCR table as a sheet of the workbook IR; per cell address its grid place and read text; the merges as the
    Excel reader keeps them (anchor_of, span_of)."""
    rows = table["rows"]
    anchor_of, span_of, where = {}, {}, {}
    texts = {(r, c): rows[r][c] for r in range(len(rows)) for c in range(len(rows[r])) if rows[r][c].strip()}
    for r1, c1, r2, c2 in table["spans"]:
        anchor = f"{get_column_letter(c1 + 1)}{r1 + 1}"
        span_of[anchor] = f"{anchor}:{get_column_letter(c2 + 1)}{r2 + 1}"
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                anchor_of[f"{get_column_letter(c + 1)}{r + 1}"] = anchor
    cells = {}
    for (r, c), text in texts.items():
        addr = f"{get_column_letter(c + 1)}{r + 1}"
        value, fmt = _typed(text)
        cell = Cell(addr=addr, row=r + 1, col=c + 1, value=value, number_format=fmt, merge_range=span_of.get(addr))
        if isinstance(value, str):
            cell.note_marks = sorted(set(NOTE_MARK.findall(unicodedata.normalize("NFKC", value))))
        cells[addr] = cell
        where[addr] = {"grid": [r, c], "text": text}
    return Sheet(name=name, index=0, state="visible", used_range=None, merged=sorted(span_of.values()), cells=cells,
                 blocks=[], notes=[]), where, anchor_of, span_of


def build_scan(pages: dict[int, str], source: str, domain: str | None = "sales") -> dict:
    """pages: page number → the OCR text of that page."""
    totals = total_words(total_labels(domain) if domain else ())
    words = _label_words(domain)
    sheets, meta, extra, order, grids = [], {}, [], {}, {}
    for pno, text in sorted(pages.items()):
        order[pno] = parts(text)
        for bi, b in enumerate(order[pno]):
            if b["type"] != "table":
                continue
            name = f"p{pno}.t{bi + 1}"
            sheet, where, anchor_of, span_of = table_sheet(name, b)
            sheet.blocks = _blocks(sheet.cells, anchor_of, name, span_of, totals)
            sheet.notes = _notes(sheet.cells)
            at = lambda r, c: anchor_of.get(f"{get_column_letter(c + 1)}{r + 1}", f"{get_column_letter(c + 1)}{r + 1}")
            for f in check_table(b, bi, words):
                cols = f.get("cols") or [f.get("col")]
                extra.append((f["kind"], name, [at(f["row"], c) for c in cols if c is not None], "",
                              {k: str(v) for k, v in f.items() if k not in ("kind", "block", "row", "col", "cols")}))
            sheets.append(sheet)
            meta[name] = (pno, where)
            grids.setdefault(pno, []).append({"table": name, "cells": {a: w["text"] for a, w in where.items()},
                                              "merged": sorted(span_of.values())})
    md5 = hashlib.md5("".join(pages[p] for p in sorted(pages)).encode("utf-8")).hexdigest()
    data = build(Workbook(source=source, kind="scan", sheets=sheets), md5)

    by_cell = {}
    for kind, sheet, cells, reason, detail in extra:
        fid = f"F{len(data['flags']) + 1}"
        data["flags"].append({"id": fid, "kind": kind, "level": "warn", "sheet": sheet, "cells": cells,
                              "reason": reason, "block": None, "detail": detail})
        for a in cells:
            by_cell.setdefault((sheet, a), []).append(data["flags"][-1])

    out_pages = {p: {"page": p, "sheet": None, "blocks": [], "texts": [], "grids": grids.get(p, [])} for p in sorted(pages)}
    for s in data["sheets"]:
        pno, where = meta[s["name"]]
        pg = out_pages[pno]
        for b in s["blocks"]:
            for r in b["records"]:
                for v in r["values"].values():
                    v["raw"] = (where.get(v["cell"]) or {}).get("text", v["raw"])
                    v["source"] = {"page": pno}
                    for f in by_cell.get((s["name"], v["cell"]), []):
                        v.setdefault("flags", []).append(f["id"])
                        v["status"] = "uncertain" if v["status"] == "uncertain" else "inferred"
            b["captions"] = [{"text": where[x["cell"]]["text"], "cell": x["cell"]} for x in b["captions"]]
            b["table"] = s["name"]
            pg["blocks"].append(b)
        for t in s["texts"]:
            pg["texts"].append({"text": (where.get(t["cell"]) or {}).get("text", t["text"]), "kind": t["block_kind"],
                                "table": s["name"], "source": {"page": pno}})
    for pno, ps in order.items():
        for b in ps:
            if b["type"] == "text":
                out_pages[pno]["texts"].append({"text": b["text"], "kind": "text", "source": {"page": pno}})
    return {"source": source, "md5": data["md5"], "kind": "scan", "pages": [out_pages[p] for p in sorted(out_pages)],
            "flags": data["flags"]}


def main(args: list[str]) -> int:
    domain = "sales"
    if "--domain" in args:
        i = args.index("--domain")
        domain = args[i + 1] or None
        args = args[:i] + args[i + 2:]
    if not args:
        print(__doc__)
        return 2
    src = Path(args[0])
    page = int(args[1]) if len(args) > 1 else 1
    data = build_scan({page: src.read_text(encoding="utf-8")}, src.name, domain)
    print(json.dumps(data, ensure_ascii=False, indent=1, default=str))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
