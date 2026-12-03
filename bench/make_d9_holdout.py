"""D9 holdout: PDFs assembled from pages of the unopened workbook set (data/holdout_excel/pdf and scan) that D7 and
D8 did not read, with each page's kind known from how it is built. Pages are picked by a fixed seed from file
names and page counts only; nothing on a page is looked at.

Kinds, fixed before any page is picked (same constructions as the dev set d9_classify):
  native            the native PDF page                                     → native
  native_rot90      the native page with /Rotate 90                          → native
  native_big_image  the native page with a large picture over its lower half → native
  scan              the scanned page (picture only)                          → scan
  scan_rot90        the scanned page with /Rotate 90                         → scan
  sandwich          the native page with its scanned picture drawn over it   → mixed
  ocr_layer         the scanned picture with the native text drawn invisible over it, as OCR software leaves
                    it (text render mode 3; only the text of the native page, no lines or pictures)  → mixed
  blank             an empty page                                            → blank
  blank_scan        a scanned sheet of white paper                           → scan

Output: out/d9h/set/<name>.pdf + <name>.labels.json (page_labels[].kind / construction, as bench.eval_d9 reads),
out/d9h/set/picks.json.

    .venv/bin/python -m bench.make_d9_holdout
"""

from __future__ import annotations

import io
import json
import random
import sys
from pathlib import Path

import numpy as np
from PIL import Image
from pypdf import PdfReader, PdfWriter, Transformation
from pypdf.generic import ContentStream, NameObject, NumberObject

from bench.make_excel_fake_pdf import SEVERITIES, big_image, degrade, image_pdf_page

SEED = 20261209
SRC = Path("data/holdout_excel")
OUT = Path("out/d9h/set")
USED = [Path("bench/d7_holdout_pages.txt"), Path("bench/d8_holdout_pages.txt")]
COUNTS = {"native": 14, "native_rot90": 3, "native_big_image": 3, "scan": 12, "scan_rot90": 2, "sandwich": 5,
          "ocr_layer": 5, "blank": 2, "blank_scan": 2}
KIND = {"native": "native", "native_rot90": "native", "native_big_image": "native", "scan": "scanned",
        "scan_rot90": "scanned", "sandwich": "scanned_with_text_layer", "ocr_layer": "scanned_with_text_layer",
        "blank": "blank", "blank_scan": "blank_scanned"}
FILES = 10
PER_FILE_NATIVE = 3  # one 143-page workbook must not fill the native picks; 9 workbooks have unread pages


def used_pages() -> set[tuple[str, int]]:
    out = set()
    for f in USED:
        for line in f.read_text(encoding="utf-8").splitlines():
            if line.strip() and not line.startswith("#"):
                stem, *pages = line.split()
                out |= {(stem.removesuffix("_scan"), int(p)) for p in pages}
    return out


def text_only_invisible(page) -> None:
    """Keep only the text of a page's content (BT … ET plus the state around it), drawn invisible."""
    cs = ContentStream(page.get_contents(), page.pdf)
    ops, in_text = [], False
    for operands, op in cs.operations:
        if op == b"BT":
            in_text = True
            ops += [(operands, op), ([NumberObject(3)], b"Tr")]
            continue
        if op == b"ET":
            in_text = False
        if in_text and op == b"Tr":
            continue
        if in_text or op in (b"BT", b"ET", b"q", b"Q", b"cm"):
            ops.append((operands, op))
    cs.operations = ops
    page[NameObject("/Contents")] = cs


def main() -> int:
    rng = random.Random(SEED)
    native = {p.stem: p for p in sorted((SRC / "pdf").glob("*.pdf"))}
    scan = {p.stem.removesuffix("_scan"): p for p in sorted((SRC / "scan").glob("*.pdf"))}
    n_native = {s: len(PdfReader(p).pages) for s, p in native.items()}
    n_scan = {s: len(PdfReader(p).pages) for s, p in scan.items()}
    used = used_pages()
    native_pool = [(s, i) for s in sorted(native) for i in range(1, n_native[s] + 1) if (s, i) not in used]
    rng.shuffle(native_pool)
    picks = []
    per_file: dict[str, int] = {}
    for k in ("native", "native_rot90", "native_big_image"):
        for _ in range(COUNTS[k]):
            while per_file.get(native_pool[-1][0], 0) >= PER_FILE_NATIVE:
                native_pool.pop()
            s, i = native_pool.pop()
            per_file[s] = per_file.get(s, 0) + 1
            picks.append((k, s, i))
    taken = {(s, i) for _, s, i in picks}
    # pages with a scan, not read before: for the kinds that need the scanned picture
    scan_pool = [(s, i) for s in sorted(scan) for i in range(1, n_scan[s] + 1) if (s, i) not in used | taken]
    rng.shuffle(scan_pool)
    for k in ("scan", "scan_rot90", "sandwich", "ocr_layer"):
        picks += [(k, *scan_pool.pop()) for _ in range(COUNTS[k])]
    picks += [(k, None, None) for k in ("blank", "blank_scan") for _ in range(COUNTS[k])]
    rng.shuffle(picks)
    cuts = sorted(rng.sample(range(1, len(picks)), FILES - 1))
    groups = [picks[a:b] for a, b in zip([0] + cuts, cuts + [len(picks)])]

    OUT.mkdir(parents=True, exist_ok=True)
    for f in OUT.glob("*"):
        f.unlink()
    for n, group in enumerate(groups, 1):
        name = f"d9h_{n:02d}"
        w = PdfWriter()
        labels = []
        for k, s, i in group:
            if k in ("native", "native_rot90", "native_big_image", "sandwich"):
                pg = PdfReader(native[s]).pages[i - 1]
                if k == "native_rot90":
                    pg.rotate(90)
                elif k == "native_big_image":
                    pw = float(pg.mediabox.width)
                    top = image_pdf_page(big_image(), 150)
                    sc = (pw - 72) / float(top.mediabox.width)
                    pg.merge_transformed_page(top, Transformation().scale(sc, sc).translate(36, 36))
                elif k == "sandwich":
                    top = PdfReader(scan[s]).pages[i - 1]
                    pg.merge_transformed_page(top, Transformation().scale(
                        float(pg.mediabox.width) / float(top.mediabox.width),
                        float(pg.mediabox.height) / float(top.mediabox.height)))
                w.add_page(pg)
            elif k in ("scan", "scan_rot90", "ocr_layer"):
                pg = PdfReader(scan[s]).pages[i - 1]
                if k == "scan_rot90":
                    pg.rotate(90)
                elif k == "ocr_layer":
                    txt = PdfReader(native[s]).pages[i - 1]
                    text_only_invisible(txt)
                    pg.merge_transformed_page(txt, Transformation().scale(
                        float(pg.mediabox.width) / float(txt.mediabox.width),
                        float(pg.mediabox.height) / float(txt.mediabox.height)))
                w.add_page(pg)
            elif k == "blank":
                w.add_blank_page(595.28, 841.89)
            elif k == "blank_scan":
                p = SEVERITIES["medium"]
                wpx, hpx = round(595.28 / 72 * p["dpi"]), round(841.89 / 72 * p["dpi"])
                im, _ = degrade(Image.new("RGB", (wpx, hpx), "white"), p,
                                np.random.default_rng([SEED, n, len(labels)]))
                w.add_page(image_pdf_page(im, p["dpi"], p["jpeg_q"]))
            labels.append({"page": len(labels) + 1, "construction": k, "kind": KIND[k],
                           "source": f"{s} p{i}" if s else None})
        buf = io.BytesIO()
        w.write(buf)
        (OUT / f"{name}.pdf").write_bytes(buf.getvalue())
        (OUT / f"{name}.labels.json").write_text(json.dumps({"file": f"{name}.pdf", "pages": len(labels), "page_labels": labels},
                                                            ensure_ascii=False, indent=1), encoding="utf-8")
    (OUT / "picks.json").write_text(json.dumps({"seed": SEED, "counts": COUNTS, "files": [
        [f"{k} {s} p{i}" if s else k for k, s, i in g] for g in groups]}, ensure_ascii=False, indent=1), encoding="utf-8")
    print(len(picks), "trang,", FILES, "file →", OUT)
    return 0


if __name__ == "__main__":
    sys.exit(main())
