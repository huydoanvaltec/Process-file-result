"""Native PDF export (LibreOffice, recalculating profile), simulated scans, expected PDF text lists, and a
pdftotext check of the native PDFs."""
import glob
import io
import json
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile

import numpy as np
from PIL import Image, ImageFilter
from xlsxwriter.utility import xl_cell_to_rowcol

from verify_lo import lo_run

ROOT = "/home/valtec/Ai agent build/data"
SRC = os.path.join(ROOT, "holdout_excel")
PDF_DIR = os.path.join(SRC, "pdf")
SCAN_DIR = os.path.join(SRC, "scan")
EXP = os.path.join(ROOT, "_answer_key", "excel_holdout", "expected")
EXP_PDF = os.path.join(ROOT, "_answer_key", "excel_holdout", "expected_pdf")
RES = os.path.join(ROOT, "_answer_key", "excel_holdout", "verify")
MAX_SCAN_PAGES = 12


def export_pdf(src, dst):
    work = tempfile.mkdtemp(prefix="xhp_", dir="/tmp")
    ext = os.path.splitext(src)[1]
    inp = os.path.join(work, "in" + ext)
    shutil.copy(src, inp)
    out = os.path.join(work, "out")
    os.makedirs(out)
    lo_run(["--convert-to", "pdf:calc_pdf_Export", "--outdir", out, inp], 0, work)
    shutil.copy(os.path.join(out, "in.pdf"), dst)
    shutil.rmtree(work, ignore_errors=True)


def npages(pdf):
    out = subprocess.run(["pdfinfo", pdf], capture_output=True, text=True).stdout
    return int(re.search(r"Pages:\s+(\d+)", out).group(1))


def make_scan(pdf, dst, seed):
    rnd = random.Random(seed)
    nrng = np.random.default_rng(seed)
    work = tempfile.mkdtemp(prefix="xhs_", dir="/tmp")
    n = npages(pdf)
    last = min(n, MAX_SCAN_PAGES)
    subprocess.run(["pdftoppm", "-r", "200", "-gray", "-png", "-f", "1", "-l", str(last), pdf,
                    os.path.join(work, "p")], check=True)
    pages = []
    for p in sorted(glob.glob(os.path.join(work, "p*.png"))):
        im = Image.open(p).convert("L")
        ang = rnd.choice([-1, 1]) * rnd.uniform(0.6, 1.3)
        im = im.rotate(ang, resample=Image.BICUBIC, expand=False, fillcolor=255)
        a = np.asarray(im).astype(np.float32)
        a = a * rnd.uniform(0.9, 0.97) + rnd.uniform(8, 18)          # grey paper, lower contrast
        a += nrng.normal(0, 9, a.shape)                                 # sensor noise
        speck = nrng.random(a.shape) < 0.0008                           # dust
        a[speck] = nrng.uniform(0, 120, speck.sum())
        im = Image.fromarray(np.clip(a, 0, 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(0.5))
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=60)
        buf.seek(0)
        pages.append(Image.open(buf).convert("L"))
    pages[0].save(dst, "PDF", save_all=True, append_images=pages[1:], resolution=200.0)
    shutil.rmtree(work, ignore_errors=True)
    return n, last


def in_range(addr, rng):
    r, c = xl_cell_to_rowcol(addr)
    a, b = rng.split(":")
    r1, c1 = xl_cell_to_rowcol(a)
    r2, c2 = xl_cell_to_rowcol(b)
    return r1 <= r <= r2 and c1 <= c <= c2


def expected_pdf(exp, pages, scanned):
    must, absent = [], []
    for sh in exp["sheets"]:
        name = sh["name"]
        for c in sh["cells"]:
            text = c.get("display_if_recalculated", c["display"])
            raw = c.get("value_text") or text
            r, _ = xl_cell_to_rowcol(c["addr"])
            col = re.match(r"[A-Z]+", c["addr"]).group(0)
            reason = None
            if sh["state"] != "visible":
                reason = f"sheet is {sh['state']}"
            elif c.get("covered"):
                reason = "value in a covered cell of a merged range (not rendered)"
            elif (r + 1) in sh["hidden_rows"]:
                reason = "hidden row"
            elif col in sh["hidden_cols"]:
                reason = "hidden column"
            elif sh["print_area"] and not in_range(c["addr"], sh["print_area"]):
                reason = "outside print area"
            item = {"sheet": name, "addr": c["addr"], "text": text if not c.get("covered") else raw}
            if reason:
                if item["text"]:
                    item["reason"] = reason
                    absent.append(item)
            elif text:
                if c.get("cached") == "stale":
                    item["note"] = "stale cell: PDF rendered by LibreOffice after recalculation shows the recalculated value; cached value differs"
                if c.get("cached") == "none":
                    item["note"] = "formula had no cached value; rendered after recalculation"
                if c.get("note"):
                    item["note"] = c["note"]
                must.append(item)
        for tb in sh["textboxes"]:
            (must if sh["state"] == "visible" else absent).append(
                {"sheet": name, "textbox_at": tb["anchor"], "text": tb["text"],
                 **({} if sh["state"] == "visible" else {"reason": "sheet not visible"})})
        for im in sh["images"]:
            absent.append({"sheet": name, "image_at": im["anchor"], "text": im["text"],
                           "reason": "text exists only inside an image: visible on the page, absent from the PDF text layer (needs OCR)"})
        for cm in sh["comments"]:
            absent.append({"sheet": name, "comment_at": cm["addr"], "text": cm["text"], "reason": "cell comment (not printed)"})
        for c in sh["cells"]:
            if c.get("formula"):
                absent.append({"sheet": name, "addr": c["addr"], "text": c["formula"], "reason": "formula text is not printed (only its result)"})
        if sh["header"] or sh["footer"]:
            must.append({"sheet": name, "header_footer": True, "header": sh["header"], "footer": sh["footer"],
                         "note": "Excel header/footer codes (&P, &N, &D ...) render as page number / count / date"})
    return {
        "file": exp["file"], "pdf": os.path.splitext(exp["file"])[0] + ".pdf",
        "renderer": "LibreOffice 26.2 headless, recalculate-always profile, ja-JP locale",
        "pages": pages, "scan_pages": scanned,
        "printed_sheets": [s["name"] for s in exp["sheets"] if s["state"] == "visible"],
        "not_printed_sheets": [{"name": s["name"], "state": s["state"]} for s in exp["sheets"] if s["state"] != "visible"],
        "notes": ["Every visible sheet is printed in order; sheets without a print area print their used range.",
                  "Text in merged cells may wrap over several lines; match ignoring whitespace.",
                  "Built-in date format 58 is rendered by LibreOffice with zero-padded month/day (Excel ja-JP does not pad).",
                  "Scan PDF is image-only (200 dpi, grey, ~1 degree skew, noise, JPEG q60)"
                  + (f"; only the first {scanned} of {pages} pages were scanned." if scanned < pages else ".")],
        "must_appear": must,
        "absent": absent,
    }


def norm(s):
    return re.sub(r"\s+", "", s)


ERA = re.compile(r"(令和|平成|昭和)(\d+)年(\d+)月(\d+)日")


def text_check(pdf, spec):
    layouts = []
    for opt in (["-layout"], ["-raw"], []):
        layouts.append(norm(subprocess.run(["pdftotext"] + opt + [pdf, "-"], capture_output=True, text=True).stdout))
    def found(t):
        t = norm(t)
        if any(t in L for L in layouts):
            return True
        m = ERA.fullmatch(t)
        if m:
            g, y, mo, d = m.group(1), int(m.group(2)), int(m.group(3)), int(m.group(4))
            for z in (f"{g}{y}年{mo:02d}月{d:02d}日", f"{g}{y:02d}年{mo:02d}月{d:02d}日"):
                if any(z in L for L in layouts):
                    return True
        return False
    must_norm = [norm(it["text"]) for it in spec["must_appear"] if it.get("text")]
    ok, miss, accepted = 0, [], []
    for it in spec["must_appear"]:
        if it.get("header_footer"):
            continue
        t = it["text"]
        parts = t.split("\n")
        if all(found(p) for p in parts if p.strip()):
            ok += 1
        elif "LibreOffice imports" in (it.get("note") or ""):
            accepted.append(it)
        else:
            miss.append(it)
    leaked = []
    for it in spec["absent"]:
        if "comment_at" in it or "image_at" in it or (it.get("reason") or "").startswith(("hidden", "outside", "value in a covered", "sheet is")):
            t = norm(it["text"])
            if len(t) >= 6 and found(t) and not it.get("text", "").startswith("="):
                if any(t in m for m in must_norm):
                    continue   # same text is also printed from a visible cell: coincidental duplicate
                leaked.append(it)
    return ok, miss, leaked, accepted


def main(sel):
    os.makedirs(PDF_DIR, exist_ok=True)
    os.makedirs(SCAN_DIR, exist_ok=True)
    os.makedirs(EXP_PDF, exist_ok=True)
    summary = {}
    for i, jf in enumerate(sorted(glob.glob(os.path.join(EXP, "*.json")))):
        exp = json.load(open(jf, encoding="utf-8"))
        if sel and not any(exp["file"].startswith(s) for s in sel):
            continue
        base = os.path.splitext(exp["file"])[0]
        src = os.path.join(SRC, exp["file"])
        pdf = os.path.join(PDF_DIR, base + ".pdf")
        export_pdf(src, pdf)
        n, last = make_scan(pdf, os.path.join(SCAN_DIR, base + "_scan.pdf"), 1000 + i)
        spec = expected_pdf(exp, n, last)
        json.dump(spec, open(os.path.join(EXP_PDF, base + ".pdf.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        ok, miss, leaked, acc = text_check(pdf, spec)
        summary[exp["file"]] = {"pages": n, "scan_pages": last, "must_found": ok, "must_missing": len(miss),
                                "accepted": len(acc), "absent_leaked": len(leaked), "missing": miss, "leaked": leaked,
                                "accepted_list": acc}
        print(f"{base}: pages={n} scan={last} found={ok} missing={len(miss)} accepted={len(acc)} leaked={len(leaked)}")
        for m in miss[:6]:
            print("   MISS", m)
        for m in leaked[:4]:
            print("   LEAK", m)
    os.makedirs(RES, exist_ok=True)
    name = "pdf_text_check.json" if not sel else "pdf_text_check_partial.json"
    json.dump(summary, open(os.path.join(RES, name), "w", encoding="utf-8"), ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main(sys.argv[1:])
