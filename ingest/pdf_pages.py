"""Read a PDF's own data. Each page's kind is found first (ingest.pdf_classify, from what the file stores), then
the page is read the one way its kind calls for:

  native  its text layer: Camelot finds the tables (cells from the ruling lines, or from the alignment when
          there are none) and pdfplumber the lines outside them
  scan    its image, by OvisOCR3 (0.8B, vLLM on this machine): text in reading order, tables as HTML
  mixed   a text layer hidden under a scanned picture: the image, by OvisOCR3, as a scan
  blank   nothing to read

The result is the page_blocks result of ingest.vlm_pdf, so the /pdf screen shows it and ingest/page_checks.py
checks it; each read names its source, and Camelot's cells that pdfplumber reads otherwise are flagged for a
person. Nothing is corrected here.

Output: <out>/result.json, <out>/pages/p<N>.png, and <out>/progress.json while it runs.

    .venv/bin/python -m ingest.pdf_pages <file.pdf> --out <folder> [--domain sales]
"""

from __future__ import annotations

import base64
import io
import json
import os
import re
import sys
import time
import urllib.request
from pathlib import Path

import pdfplumber
import pypdfium2 as pdfium

from ingest.pdf_classify import classify_page
from ingest.vlm_pdf import FORMAT, PdfError, check_reads

DPI = 200  # page images for the screen (the image reads render their own)
LINE_GAP = 0.9  # a gap between two lines above this share of the line height starts a new paragraph
# OvisOCR3 as D7 and D8 measured it: the page at 200 dpi (as LocalAI's ai.vision_toc renders it), the model's own
# document prompt, temperature 0, up to 16384 tokens, no thinking. The server: bash bench/d8_ocr_holdout.sh serve
OCR_URL = os.environ.get("OVIS_URL", "http://127.0.0.1:8032/v1")
OCR_MODEL = os.environ.get("OVIS_MODEL", "m")  # the name the server gives the model (LocalAI's vLLM: /workspace/OvisOCR3)
OCR_PROMPT = Path(os.environ.get("OVIS_PROMPT", Path.home() / "models/OvisOCR3/prompts/document_markdown.txt"))
OCR_DPI = 200
TEXT_SOURCE = "Lớp chữ (Camelot + pdfplumber)"
IMAGE_SOURCE = "Ảnh (OvisOCR3)"
BLANK_SOURCE = "Trang trống"


# ---------- text layer ----------
def _box(xs) -> list[float]:
    return [round(float(x), 2) for x in xs]


def _paragraphs(lines: list[dict]) -> list[tuple[float, dict]]:
    """Lines → text blocks; each keeps its box and the box of every line (PDF points, origin at the top left)."""
    out, para = [], []

    def close():
        out.append((para[0]["top"], {"type": "text", "title": None, "text": "\n".join(x["text"] for x in para),
                                     "bbox": _box([min(x["x0"] for x in para), para[0]["top"],
                                                   max(x["x1"] for x in para), para[-1]["bottom"]]),
                                     "lines": [{"text": x["text"], "bbox": _box([x["x0"], x["top"], x["x1"], x["bottom"]])}
                                               for x in para]}))

    for l in sorted(lines, key=lambda l: (round(l["top"]), l["x0"])):
        if para:
            prev = para[-1]
            if l["top"] - prev["bottom"] > (prev["bottom"] - prev["top"]) * LINE_GAP or l["x0"] < prev["x0"] - 3:
                close()
                para = []
        para.append(l)
    if para:
        close()
    return out


def cell_diffs(rows: list[list[str]], cells: list[list[dict]], page) -> list[dict]:
    """A second reading of a Camelot table: the cells pdfplumber cuts from the ruling lines of the page. Each
    pdfplumber cell with text is looked up in the Camelot cell under its centre; a different text there (two
    cells read as one, a cell left empty, text in the wrong cell) is a diff for a person to look at. Nothing is
    corrected and neither side is taken as right. A Camelot cell that is part of a merged range (hspan / vspan)
    holds its text in another cell of the range, so it is not compared. pdfplumber finds only ruled tables: a
    table without ruling lines has no second reading."""
    norm = lambda v: re.sub(r"\s+", "", v or "")
    out = []
    for t in page.find_tables():
        for prow, trow in zip(t.rows, t.extract()):
            for pc, ptext in zip(prow.cells, trow):
                if not pc or not norm(ptext):
                    continue
                x, y = (pc[0] + pc[2]) / 2, (pc[1] + pc[3]) / 2
                hit = next(((r, k) for r, row in enumerate(cells) for k, c in enumerate(row)
                            if c["bbox"][0] <= x <= c["bbox"][2] and c["bbox"][1] <= y <= c["bbox"][3]), None)
                if hit is None:
                    continue  # another table, or outside this one
                c = cells[hit[0]][hit[1]]
                if c["hspan"] or c["vspan"]:
                    continue
                if norm(rows[hit[0]][hit[1]]) != norm(ptext):
                    out.append({"row": hit[0], "col": hit[1], "camelot": rows[hit[0]][hit[1]],
                                "pdfplumber": ptext.replace("\n", " "), "bbox": _box(pc)})
    return out


def camelot_tables(pdf: Path, pages: list[int]) -> dict[int, list]:
    """Camelot's tables of the pages, set up by page kind. Camelot auto picks per page: lattice when the page has
    ruling lines, network when it has none. On a ruled page the text of each cell is cut at the cell's lines
    (split_text), so two texts printed close together across a line are not read as one cell; on a page without
    lines the default is kept, since there the columns are guessed from the text and cutting splits words.
    Measured on the dev text-layer files (bench.compare_d6_table_readers): ruled pages 1525/1546 table cells
    against 1450 with the default and 1525 with pdfplumber; pages without lines 192/222 against 189 cut and 20."""
    import camelot  # only needed here

    out: dict[int, list] = {}
    for t in camelot.read_pdf(str(pdf), pages=",".join(map(str, pages)), flavor="auto"):
        out.setdefault(int(t.page), []).append(t)
    ruled = sorted(p for p, ts in out.items() if any(t.flavor == "lattice" for t in ts))
    if ruled:
        for p in ruled:
            del out[p]
        for t in camelot.read_pdf(str(pdf), pages=",".join(map(str, ruled)), flavor="lattice", split_text=True):
            out.setdefault(int(t.page), []).append(t)
    return out


def read_text_pages(pdf: Path, pages: list[int]) -> dict[int, list[dict]]:
    """Blocks of each page from the text layer: Camelot's tables (camelot_tables), pdfplumber's lines outside them. Every block keeps
    where it is on the page (bbox, PDF points, origin at the top left): a table its box and the box of every cell
    (`cells`, the grid of `rows`, with Camelot's own hspan / vspan: part of a cell merged across columns / rows, and
    edges: which of its left / right / top / bottom sides is a ruling line on the page), a text
    block its box and the box of every line (`lines`). `diffs` of a table: where pdfplumber's reading of the same
    ruled table gives another cell text (cell_diffs), for a person to check."""
    tables = camelot_tables(pdf, pages)
    out = {}
    with pdfplumber.open(pdf) as doc:
        for pno in pages:
            page = doc.pages[pno - 1]
            h = page.height
            boxes = []
            for t in tables.get(pno, []):
                x1, y1, x2, y2 = t._bbox  # PDF coordinates, origin at the bottom left
                rows = [[str(c).replace("\n", " ").strip() for c in r] for r in t.df.values.tolist()]
                cells = [[{"bbox": _box([c.x1, h - c.y2, c.x2, h - c.y1]), "hspan": c.hspan, "vspan": c.vspan,
                           "edges": [c.left, c.right, c.top, c.bottom]} for c in row] for row in t.cells]
                boxes.append((h - y2, h - y1, x1, x2, rows, cells, t.flavor))
            # a line wholly in a table's box is the table's (its cells hold that text). Measured on the dev text-layer
            # files: "most of the line in the box" dropped the text of cells Camelot leaves empty (10 numbers lost),
            # and checking the line's words against the cells changed nothing; numbers read twice come from tables
            # Camelot returns one inside another, not from these lines
            inside = lambda l: any(b[2] - 3 <= l["x0"] and l["x1"] <= b[3] + 3 and b[0] - 3 <= l["top"] and l["bottom"] <= b[1] + 3 for b in boxes)
            lines = [l for l in page.extract_text_lines() if l["text"].strip() and not inside(l)]
            items = _paragraphs(lines)
            items += [(b[0], {"type": "table", "title": None, "header": [], "rows": b[4], "bbox": _box([b[2], b[0], b[3], b[1]]),
                              "cells": b[5], "source": f"camelot {b[6]}", "diffs": cell_diffs(b[4], b[5], page)}) for b in boxes]
            out[pno] = [b for _, b in sorted(items, key=lambda x: x[0])]
    return out


# ---------- page image ----------
def ocr_blocks(text: str) -> list[dict]:
    """OvisOCR3's markdown as blocks: its HTML and markdown tables as tables, every other line as a text."""
    from ingest.scan_store import parts  # the same reading of OCR text as the scan store (D8)

    return [{"type": "table", "title": None, "header": [], "rows": p["rows"]} if p["type"] == "table"
            else {"type": "text", "title": None, "text": p["text"]} for p in parts(text)]


def ocr_image(image) -> str:
    """OvisOCR3's text of one page image (PIL), as D7 and D8 measured it."""
    buf = io.BytesIO()
    image.save(buf, "PNG")
    img = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
    body = {"model": OCR_MODEL, "max_tokens": 16384, "temperature": 0.0, "chat_template_kwargs": {"enable_thinking": False},
            "messages": [{"role": "user", "content": [{"type": "image_url", "image_url": {"url": img}},
                                                      {"type": "text", "text": OCR_PROMPT.read_text(encoding="utf-8")}]}]}
    req = urllib.request.Request(f"{OCR_URL}/chat/completions", json.dumps(body).encode(),
                                 {"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=3600) as r:
            return json.load(r)["choices"][0]["message"]["content"] or ""
    except OSError as e:
        raise RuntimeError(f"OvisOCR3 ({OCR_URL}) không trả lời: {e}") from e


def read_image_pages(pdf: Path, pages: list[int], tick=None) -> dict[int, list[dict]]:
    """Blocks of each page from its image, by OvisOCR3 on this machine; tick(n) after the n-th page."""
    doc = pdfium.PdfDocument(str(pdf))
    out = {}
    for pno in pages:
        out[pno] = ocr_blocks(ocr_image(doc[pno - 1].render(scale=OCR_DPI / 72).to_pil()))
        if tick:
            tick(len(out))
    return out


# ---------- one file ----------
def render(pdf: Path, out: Path) -> int:
    try:
        doc = pdfium.PdfDocument(str(pdf))
    except pdfium.PdfiumError as e:
        if "password" in str(e).lower():
            raise PdfError("File PDF có mật khẩu. Mở khoá file rồi tải lên lại.") from e
        raise PdfError(f"Không mở được file PDF ({str(e)[:200]}).") from e
    out.mkdir(parents=True, exist_ok=True)
    for i in range(len(doc)):
        doc[i].render(scale=DPI / 72).to_pil().save(out / f"p{i + 1}.png")
    return len(doc)


def read_pdf(pdf: Path, out: Path, domain: str | None = "sales") -> dict:
    out.mkdir(parents=True, exist_ok=True)
    prog = out / "progress.json"
    step = lambda stage, done=0, total=0: prog.write_text(json.dumps({"stage": stage, "done": done, "total": total}), encoding="utf-8")
    res = {"format": FORMAT, "reader": "pages", "file": pdf.name, "dpi": DPI, "runs_asked": 1, "started": time.time(),
           "model": "lớp chữ: Camelot + pdfplumber; ảnh: OvisOCR3 (trên máy này)"}
    try:
        step("probe")
        res["pages"] = render(pdf, out / "pages")
        fdoc = pdfium.PdfDocument(str(pdf))
        with pdfplumber.open(pdf) as doc:
            routes = [classify_page(p, fdoc[i]) for i, p in enumerate(doc.pages)]
        res["routes"] = [{"page": i + 1, **r} for i, r in enumerate(routes)]
        step("read", 0, res["pages"])
        text_pages = [i + 1 for i, r in enumerate(routes) if r["kind"] == "native"]
        image_pages = [i + 1 for i, r in enumerate(routes) if r["kind"] in ("scan", "mixed")]
        t0 = time.time()
        text = read_text_pages(pdf, text_pages) if text_pages else {}
        t_text = (time.time() - t0) / max(1, len(text_pages))
        t0 = time.time()
        image = read_image_pages(pdf, image_pages, lambda n: step("ocr", n, len(image_pages))) if image_pages else {}
        t_image = (time.time() - t0) / max(1, len(image_pages))
        step("check")
        reads = []
        for pno in range(1, res["pages"] + 1):
            srcs = [(TEXT_SOURCE, text[pno], t_text)] if pno in text else []
            srcs += [(IMAGE_SOURCE, image[pno], t_image)] if pno in image else []
            srcs = srcs or [(BLANK_SOURCE, [], 0.0)]
            pg = check_reads(pno, [{"answer": json.dumps({"blocks": b}, ensure_ascii=False), "sec": round(s, 1)} for _, b, s in srcs], domain)
            for run, (name, _, _) in zip(pg["runs"], srcs):
                run["source"] = name
            if pg["runs"][pg["chosen"]].get("source") == TEXT_SOURCE:  # the cells pdfplumber reads otherwise than Camelot
                pg["diffs"] += [{"kind": "diff", "block": bi, "part": "rows", "row": d["row"], "col": d["col"],
                                 "a": d["camelot"], "b": d["pdfplumber"], "by": "Camelot và pdfplumber"}
                                for bi, bl in enumerate(text[pno]) for d in bl.get("diffs") or []]
            reads.append(pg)
        res["runs_asked"] = max(len(pg["runs"]) for pg in reads)
        res["page_reads"] = reads
        res["flagged"] = any(pg["checks"] or pg["diffs"] for pg in reads)
        res["status"] = "done"
    except PdfError as e:
        res.update(status="error", error=str(e))
    except Exception as e:  # a reader failed; said as it is
        res.update(status="error", error=f"{type(e).__name__}: {e}"[:500])
    res["finished"] = time.time()
    (out / "result.json").write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    prog.unlink(missing_ok=True)
    return res


def main(args: list[str]) -> int:
    pdf = Path(args[0])
    out = Path(args[args.index("--out") + 1]) if "--out" in args else Path("out/pdf_pages") / pdf.stem
    domain = args[args.index("--domain") + 1] if "--domain" in args else "sales"
    r = read_pdf(pdf, out, domain)
    print(json.dumps({k: r.get(k) for k in ("status", "error", "pages", "flagged")}, ensure_ascii=False))
    return 0 if r["status"] == "done" else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
