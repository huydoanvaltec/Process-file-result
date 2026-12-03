"""What kind of page each PDF page is, from what the file itself stores (no model, no OCR):

  native  a text layer that is shown on the page  → read the text layer
  scan    no text layer (or one whose characters do not map to text): what the page shows is drawn, not
          written, mostly a scanned picture  → OCR
  mixed   a text layer hidden by the way it is drawn: most of its characters are drawn invisible or lie under a
          picture drawn after them, and drawing the page without them changes no pixel there, as a scanner's OCR
          leaves it with the scanned picture  → OCR
          (the layer need not say what the picture shows, so the picture is read)
  blank   no text layer and nothing printed when the page is drawn  → skipped

The size of the pictures plays no part: a manual's screenshots or a form's background picture can cover most
of a page whose text is still on top of them, and a picture with see-through parts can lie over text that
shows. Text cut off at a cell's edge does not show either, but no picture hides it: the page stays native.

Pages with a shown text layer also get table_share: the share of their characters inside ruled tables, and
table_heavy when that share is a clear majority. A scanned page's tables are only known once it is read.

    .venv/bin/python -m ingest.pdf_classify <file.pdf> [...]
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import numpy as np
import pdfplumber
import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_c

# A share of a page's characters that do not map to text ((cid:N), private-use or replacement characters) past
# which the layer is not read as text: a few odd symbols are normal, a tenth of all characters is not a text.
BROKEN_SHARE = 0.1
# A scanner's OCR layer hides all of its text; on a native page a stamp or picture may hide a few characters.
HIDDEN_SHARE = 0.5
SCALE = 1.5  # 108 dpi: a 6 pt character still covers several pixels, so drawing it changes some
INVISIBLE = (3, 7)  # PDF text render modes that paint nothing (3: invisible, 7: clip only)
INK = 250  # a drawn pixel darker than this (of 255) is something printed; lighter is paper
TABLE_HEAVY = 2 / 3  # a clear majority of the page's characters in tables; the same 2/3 as the labels' "majority"
ROUTE = {"native": "text", "scan": "ocr", "mixed": "ocr", "blank": "skip"}


def _broken(ch: str) -> bool:
    return "(cid:" in ch or ch == "�" or any(0xE000 <= ord(c) <= 0xF8FF for c in ch)


def _page_box(o) -> tuple[float, float, float, float]:
    """An object's box in page space (an object inside a form has its box in the form's space)."""
    x0, y0, x1, y1 = o.get_bounds()
    pts = [(x0, y0), (x0, y1), (x1, y0), (x1, y1)]
    p = o.container
    while p is not None:
        m = p.get_matrix()
        pts = [m.on_point(x, y) for x, y in pts]
        p = p.container
    xs, ys = zip(*pts)
    return min(xs), min(ys), max(xs), max(ys)


def _gray(page) -> np.ndarray:
    return np.asarray(page.render(scale=SCALE, grayscale=True).to_pil())


def _hidden(page) -> tuple[int, int]:
    """Characters of the page's text objects, and how many of them are hidden: drawn invisible or under a
    picture drawn later (objects are listed in drawing order), and not seen: the page is drawn with and without
    its text and no pixel of the text object's box differs. The page is changed in memory: use it last."""
    tp = page.get_textpage()
    objs = [o for o in page.get_objects(max_depth=15) if o.type in (pdfium_c.FPDF_PAGEOBJ_TEXT, pdfium_c.FPDF_PAGEOBJ_IMAGE)]
    images = [(i, _page_box(o)) for i, o in enumerate(objs) if o.type == pdfium_c.FPDF_PAGEOBJ_IMAGE]
    texts = []
    for i, o in enumerate(objs):
        if o.type != pdfium_c.FPDF_PAGEOBJ_TEXT:
            continue
        box = _page_box(o)
        x, y = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
        under = any(j > i and b[0] <= x <= b[2] and b[1] <= y <= b[3] for j, b in images)
        texts.append((max(0, pdfium_c.FPDFTextObj_GetText(o.raw, tp.raw, None, 0) // 2 - 1), box,
                      under or pdfium_c.FPDFTextObj_GetTextRenderMode(o.raw) in INVISIBLE))
    objs = [o for o in objs if o.type == pdfium_c.FPDF_PAGEOBJ_TEXT]
    page.set_rotation(0)  # boxes are in the unrotated page
    shown = _gray(page)
    for o in objs:
        pdfium_c.FPDFTextObj_SetTextRenderMode(o.raw, pdfium_c.FPDF_TEXTRENDERMODE_INVISIBLE)
    bare = _gray(page)
    h = page.get_height()
    total = hidden = 0
    for n, (x0, y0, x1, y1), drawn_hidden in texts:
        r0, r1, c0, c1 = max(0, int((h - y1) * SCALE)), int((h - y0) * SCALE) + 1, max(0, int(x0 * SCALE)), int(x1 * SCALE) + 1
        total += n
        hidden += n if drawn_hidden and not (shown[r0:r1, c0:c1] != bare[r0:r1, c0:c1]).any() else 0
    return total, hidden


def _blank(page) -> bool:
    return int(_gray(page).min()) >= INK


def _table_share(page, chars: list[dict]) -> float:
    boxes = [t.bbox for t in page.find_tables()]
    inside = sum(any(x0 <= (c["x0"] + c["x1"]) / 2 <= x1 and top <= (c["top"] + c["bottom"]) / 2 <= bottom
                     for x0, top, x1, bottom in boxes) for c in chars)
    return inside / len(chars) if chars else 0.0


def classify_page(page, fpage) -> dict:
    """page: the pdfplumber page, fpage: the same page in pypdfium2."""
    chars = [c for c in page.chars if c["text"].strip()]
    m = {"chars": len(chars)}
    if not chars:
        if _blank(fpage):
            return {"kind": "blank", **m, "why": "không có chữ, vẽ ra không có gì"}
        return {"kind": "scan", **m, "why": "không có lớp chữ"}
    broken = sum(_broken(c["text"]) for c in chars) / len(chars)
    m["broken"] = round(broken, 3)
    if broken > BROKEN_SHARE:
        return {"kind": "scan", **m, "why": f"lớp chữ có {broken:.0%} ký tự không đổi được thành chữ"}
    total, hidden = _hidden(fpage)
    m["hidden"] = round(hidden / total, 3) if total else 0.0
    if m["hidden"] > HIDDEN_SHARE:
        return {"kind": "mixed", **m, "why": f"{m['hidden']:.0%} chữ của lớp chữ bị ẩn hoặc nằm dưới ảnh, không hiện ra"}
    share = _table_share(page, chars)
    m.update(table_share=round(share, 3), table_heavy=share >= TABLE_HEAVY)
    return {"kind": "native", **m, "why": "có lớp chữ hiện trên trang"}


def classify(pdf: Path) -> dict:
    fdoc = pdfium.PdfDocument(str(pdf))
    with pdfplumber.open(pdf) as doc:
        pages = [{"page": i + 1, **classify_page(p, fdoc[i])} for i, p in enumerate(doc.pages)]
    for p in pages:
        p["route"] = ROUTE[p["kind"]]
    kinds = sorted({p["kind"] for p in pages} - {"blank"})
    return {"file": pdf.name, "kind": "+".join(kinds) or "blank", "pages": pages}


def text_pages(pdf: Path) -> list[int]:
    """The pages read from their text layer."""
    return [p["page"] for p in classify(pdf)["pages"] if p["route"] == "text"]


def main(args: list[str]) -> int:
    for a in args:
        print(json.dumps(classify(Path(a)), ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
