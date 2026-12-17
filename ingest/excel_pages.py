"""Read an Excel file into the same page_blocks result as a PDF (ingest.pdf_pages), without OCR: the cells hold
the text already, so the blocks are built from them and the numbers are the file's own.

  text         the value the file saved (openpyxl), not formatted as Excel shows it; a bench may give the cells
               as shown (`shown`, bench.lo_tools). The reader runs no LibreOffice (decided 2026-12-17)
  layout       openpyxl: merged ranges, borders, print area, hidden rows and columns; text boxes from the drawings

Blocks of one sheet, in reading order (top to bottom, then left to right), as a person sees the printed sheet:
  table      a region of cells joined by their borders, with at least two rows and two columns of text. Its
             columns are where its cells start and end, so a value merged across several grid columns is one
             cell; leading rows holding a single cell are its title, the next rows holding only text its header
  key_value  cells outside tables of the form label, colon, value (the colon ending the label or in its own cell),
             or a bordered region whose middle column is only colons
  text       the other cells outside tables, joined by row: cells that touch (one starts where the merged range of
             the other ends) make one line, lines starting in the same column on the next rows one paragraph;
             each text box is one text block

A sheet is one page of the result. A sheet printed on several pages keeps its blocks on one page, next to
the first of its page images (said in the result). Nothing is corrected: the checks of ingest.vlm_pdf run on
the blocks as they are.

    .venv/bin/python -m ingest.excel_pages <file.xlsx> --out <folder> [--domain sales]
"""

from __future__ import annotations

import json
import re
import sys
import time
from pathlib import Path

import openpyxl
from openpyxl.utils import range_boundaries

from ingest.excel import _text_boxes
from ingest.vlm_pdf import FORMAT, check_reads

ROOT = Path(__file__).resolve().parent.parent
SOURCE = "Ô Excel (giá trị đã lưu)"
COLONS = (":", "：")
NUMBER = re.compile(r"^[¥￥\\$€]?\s*[-−△▲]?\s*[\d,]+(\.\d+)?\s*%?$")


def _rect_cells(r1, c1, r2, c2):
    return {(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}


def _components(cells: set[tuple[int, int]]) -> list[set[tuple[int, int]]]:
    seen, out = set(), []
    for p in sorted(cells):
        if p in seen:
            continue
        todo, comp = [p], {p}
        seen.add(p)
        while todo:
            r, c = todo.pop()
            for n in ((r + 1, c), (r - 1, c), (r, c + 1), (r, c - 1)):
                if n in cells and n not in seen:
                    seen.add(n)
                    comp.add(n)
                    todo.append(n)
        out.append(comp)
    return out


def _is_number(t: str) -> bool:
    return bool(NUMBER.match(t.strip()))


def _grid(items: list[dict]) -> tuple[list[list[str]], list[list[int]]]:
    """Items (r1, c1, r2, c2, text) -> rows of strings: columns and rows are cut where items start and end; a
    column or row where no item starts is dropped (it only held the inside of merged cells or nothing).
    Also, per cell, the last kept column its item covers."""
    cols = sorted({i["c1"] for i in items} | {i["c2"] + 1 for i in items})
    rows = sorted({i["r1"] for i in items} | {i["r2"] + 1 for i in items})
    ci, ri = {c: n for n, c in enumerate(cols)}, {r: n for n, r in enumerate(rows)}
    grid = [[""] * len(cols) for _ in rows]
    end = [[-1] * len(cols) for _ in rows]
    for i in items:
        grid[ri[i["r1"]]][ci[i["c1"]]] = i["text"]
        end[ri[i["r1"]]][ci[i["c1"]]] = ci[i["c2"] + 1] - 1
    keep_c = sorted({ci[i["c1"]] for i in items})
    keep_r = sorted({ri[i["r1"]] for i in items})
    last = lambda e: max((n for n, c in enumerate(keep_c) if c <= e), default=-1)
    return [[grid[r][c] for c in keep_c] for r in keep_r], [[last(end[r][c]) for c in keep_c] for r in keep_r]


def _split_repeat(header: list[str]) -> int | None:
    """Two tables printed side by side under one border: the header repeats a run of at least two column
    names. The second table starts right after the first run ends."""
    for j in range(1, len(header) - 1):
        for i in range(j):
            if header[i] and header[i] == header[j] and header[i + 1] and header[i + 1] == header[j + 1]:
                n = 2
                while j + n < len(header) and i + n < j and header[i + n] == header[j + n]:
                    n += 1
                return i + n
    return None


def _table_blocks(items: list[dict]) -> list[dict]:
    rows, ends = _grid(items)
    title = []
    while rows and sum(1 for x in rows[0] if x) == 1 and len(rows) > 1:
        title.append(next(x for x in rows[0] if x))
        rows, ends = rows[1:], ends[1:]
    head = next((r for r in rows if sum(1 for x in r if x) >= 2), None)
    cut = _split_repeat(head) if head else None
    if not cut:
        return [_table_block(rows, title)]
    left, right = [], []
    for r, e in zip(rows, ends):
        left.append(r[:cut])
        # a cell merged across both halves (a section bar) belongs to both
        carry = next((x for c, x in enumerate(r[:cut]) if x and e[c] >= cut), "")
        right.append(([carry] if carry and not r[cut] else [r[cut]]) + r[cut + 1:])
    keep = lambda rs: [r for r in rs if any(r)]
    return [_table_block(keep(left), title), _table_block(keep(right), [])]


def _table_block(rows: list[list[str]], title: list[str]) -> dict:
    # a form drawn as a table: label | colon | value on every row (a value may be typed over several cells)
    if rows and all(len([x for x in r if x]) >= 2 for r in rows):
        colon_cols = [c for c in range(len(rows[0])) if any(r[c] for r in rows) and all(r[c].strip() in COLONS for r in rows if r[c])]
        if colon_cols and all(r[colon_cols[0]] for r in rows):
            k = colon_cols[0]
            pairs = [{"label": " ".join(x for x in r[:k] if x), "value": "".join(x for x in r[k + 1:] if x)} for r in rows]
            return {"type": "key_value", "title": " ".join(title) or None, "pairs": pairs}
    header = []
    has_number = any(_is_number(x) for r in rows for x in r if x)
    while has_number and rows and sum(1 for x in rows[0] if x) >= 2 and not any(_is_number(x) for x in rows[0] if x):
        header.append(rows.pop(0))
    return {"type": "table", "title": " ".join(title) or None, "header": header, "rows": rows}


def _text_blocks(items: list[dict], right: dict) -> list[tuple[tuple[int, int], dict]]:
    """Cells outside tables -> (position, block): touching cells one line, aligned lines one paragraph."""
    by_row: dict[int, list[dict]] = {}
    for i in sorted(items, key=lambda i: (i["r1"], i["c1"])):
        by_row.setdefault(i["r1"], []).append(i)
    segs = []
    for r, its in by_row.items():
        cur = [its[0]]
        for i in its[1:]:
            if i["c1"] == cur[-1]["c2"] + 1:
                cur.append(i)
            else:
                segs.append(cur)
                cur = [i]
        segs.append(cur)
    out, open_blocks = [], {}  # start column -> (block, last row)
    for seg in sorted(segs, key=lambda s: (s[0]["r1"], s[0]["c1"])):
        first = seg[0]["text"].strip()
        pair = None
        if len(seg) >= 2 and (first.endswith(COLONS) or seg[1]["text"].strip() in COLONS):
            rest = seg[2:] if seg[1]["text"].strip() in COLONS else seg[1:]
            pair = {"label": first.rstrip("".join(COLONS)).strip(), "value": " ".join(i["text"] for i in rest).strip()}
        kind = "key_value" if pair else "text"
        c, r1, r2 = seg[0]["c1"], seg[0]["r1"], max(i["r2"] for i in seg)
        prev = open_blocks.get(c)
        if prev and prev[0]["type"] == kind and r1 <= prev[1] + 1:
            b = prev[0]
            if pair:
                b["pairs"].append(pair)
            else:
                b["text"] += "\n" + " ".join(i["text"] for i in seg)
        else:
            b = {"type": "key_value", "title": None, "pairs": [pair]} if pair else {"type": "text", "title": None, "text": " ".join(i["text"] for i in seg)}
            out.append(((r1, c), b))
        open_blocks[c] = (b, r2)
    return out


def sheet_blocks(ws, shown: dict[tuple[int, int], str] | None, boxes: list[dict]) -> list[dict]:
    area = ws.print_area[0] if isinstance(ws.print_area, list) else ws.print_area
    if area:
        c1, r1, c2, r2 = range_boundaries(area.split("!")[-1].replace("$", ""))
    else:
        r1, c1, r2, c2 = 1, 1, ws.max_row, ws.max_column
    hidden_r = {r for r, d in ws.row_dimensions.items() if d.hidden}
    hidden_c = {c for c in range(c1, c2 + 1) if ws.column_dimensions[openpyxl.utils.get_column_letter(c)].hidden}
    merged = {(m.min_row, m.min_col): (m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges}
    inside = {p for m in merged.values() for p in _rect_cells(*m)} - set(merged)

    def text_at(r, c):
        if shown is not None:
            return shown.get((r, c), "")
        v = ws.cell(r, c).value
        return "" if v is None else str(v)

    items = []
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for cell in row:
            p = (cell.row, cell.column)
            if p in inside or cell.row in hidden_r or cell.column in hidden_c:
                continue
            t = text_at(*p).strip()
            if t:
                m = merged.get(p, (p[0], p[1], p[0], p[1]))
                items.append({"r1": m[0], "c1": m[1], "r2": m[2], "c2": m[3], "text": t})

    bordered = set()
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for cell in row:
            b = cell.border
            if any(getattr(b, s) is not None and getattr(b, s).style for s in ("left", "right", "top", "bottom")):
                bordered.add((cell.row, cell.column))
    for m in merged.values():
        if _rect_cells(*m) & bordered:
            bordered |= _rect_cells(*m)

    placed, blocks = set(), []
    for comp in _components(bordered):
        inner = [i for n, i in enumerate(items) if (i["r1"], i["c1"]) in comp]
        if len({i["r1"] for i in inner}) < 2 or len({i["c1"] for i in inner}) < 2:
            continue  # one row or one column of text is not a table
        pos = (min(i["r1"] for i in inner), min(i["c1"] for i in inner))
        blocks += [((pos[0], pos[1] + k), b) for k, b in enumerate(_table_blocks(inner))]
        placed |= {id(i) for i in inner}
    blocks += _text_blocks([i for i in items if id(i) not in placed], {})
    for box in boxes:
        if box.get("anchor"):
            bc, br, _, _ = range_boundaries(box["anchor"])
            if not (r1 <= br <= r2 and c1 <= bc <= c2):
                continue  # drawn outside the printed area
            pos = (br, bc)
        else:
            pos = (r2 + 1, 0)
        blocks.append((pos, {"type": "text", "title": None, "text": box["text"]}))
    return [b for _, b in sorted(blocks, key=lambda x: x[0])]


def read_xlsx(xlsx: Path, out: Path, domain: str | None = "sales", shown: dict | None = None) -> dict:
    out.mkdir(parents=True, exist_ok=True)
    res = {"format": FORMAT, "reader": "excel_pages", "file": xlsx.name, "runs_asked": 1, "started": time.time(),
           "model": "không OCR: ô Excel (openpyxl)", "pages_images": 0}
    try:
        wb = openpyxl.load_workbook(xlsx, data_only=True)
        boxes = _text_boxes(xlsx)
        sheets = [ws for ws in wb.worksheets if ws.sheet_state == "visible"]
        reads = []
        for n, ws in enumerate(sheets, 1):
            t0 = time.time()
            blocks = sheet_blocks(ws, shown.get(ws.title) if shown else None, boxes.get(ws.title, []))
            pg = check_reads(n, [{"answer": json.dumps({"blocks": blocks}, ensure_ascii=False), "sec": round(time.time() - t0, 2)}], domain)
            pg["runs"][0]["source"] = SOURCE
            pg["sheet"] = ws.title
            reads.append(pg)
        res["pages"] = len(sheets)
        res["page_reads"] = reads
        res["flagged"] = any(pg["checks"] or pg["diffs"] for pg in reads)
        res["status"] = "done"
    except Exception as e:  # said as it is
        res.update(status="error", error=f"{type(e).__name__}: {e}"[:500])
    res["finished"] = time.time()
    (out / "result.json").write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    return res


def main(args: list[str]) -> int:
    src = Path(args[0])
    out = Path(args[args.index("--out") + 1]) if "--out" in args else Path("out/excel_pages") / src.stem
    domain = args[args.index("--domain") + 1] if "--domain" in args else "sales"
    res = read_xlsx(src, out, domain)
    print(out / "result.json", res["status"], res.get("error", ""))
    return 0 if res["status"] == "done" else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
