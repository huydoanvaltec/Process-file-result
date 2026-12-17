"""D16 cases for the /days page: what the tools give about the regions of a real workbook set (sample261006: 60 quote
requests and their quotes, one company). Each case is one workbook chosen for the situation it shows, in the shape of
bench.build_d3_view (out/d3_view), so /days draws the output the way D3 does: the blocks of the method D3 chose
(ks-xlsx-parser blocks, python-calamine values, openpyxl formulas / merges / fills), comments and text boxes apart. The
file itself is shown as a picture of each sheet, printed by LibreOffice (only looked at, never read). Per sheet also: print area, ks blocks against it, data validation lists and the other sheet of the
workbook whose text cells sit at the same addresses (the form and its 記入例). The totals over the 121 files come from
the same code. Nothing here decides a region: it shows what the tools return.

    .venv/bin/python -m bench.build_d16_view  ->  out/d16_view/{summary.json, <case>.json, img/<case>_s<N>.png}
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import tempfile
import warnings
import zipfile
from collections import Counter
from pathlib import Path

import numpy as np
import openpyxl
import pypdfium2 as pdfium
from openpyxl.utils import get_column_letter, range_boundaries
from PIL import Image

from bench import xlsx_drawing_text
from bench.build_d4_view import sheet_of
from bench.eval_d3_complex import KS, norm, run_child
from bench.lo_tools import soffice
from ingest.excel import _text_boxes
from ingest.formula_layers import CalamineWorkbook, ks_blocks

ROOT = Path(__file__).resolve().parent.parent
SRC = Path.home() / "Downloads" / "261006_mitsumori_sample4"
OUT = ROOT / "out" / "d16_view"
SAME = 0.8  # share of text cells at the same address for two sheets to count as one form (set before the first run)
# LibreOffice's one-page-per-sheet export draws some forms with everything above their last rows left white: a picture
# whose drawing starts below this share of its height (or is empty) is taken from the print-area export instead. Only
# for the pictures; set on the first file where it happened (the drawing started at 82%, the others at 0–6%)
BLANK_TOP = 0.3
GROUP = {"TEST-PBX (MOTTEL)": "MOTTEL", "TEST-IPPBX (MOTPBX)": "MOTPBX", "TEST-PBX( MOTTEL) 多拠点用": "多拠点用", "other": "other"}
# (group folder, case prefix, file kind, sheet shown first, situation, what the file shows)
CASES = [
    ("TEST-PBX (MOTTEL)", "2-02", "見積書", None, "Báo giá: bảng giá trong text box, ngoài vùng in",
     "Phần in cho khách nằm trong vùng in. Bên phải vùng in là 3 text box bảng giá và 2 bảng giá vốn nội bộ."),
    ("TEST-IPPBX (MOTPBX)", "6-04", "見積書", None, "Báo giá: 6 sheet cùng mẫu theo công ty lease, 12 sheet ẩn",
     "Sáu sheet hiện cùng vùng in A1:AP69, khác nhau ở công ty lease; 12 sheet ẩn theo nơi phát hành."),
    ("TEST-PBX (MOTTEL)", "2-07", "依頼", "TEST-PBX", "Yêu cầu MOTTEL: ks cắt form thành từng ô",
     "Vùng in là cả form. ks trả mỗi nhãn, mỗi ô nhập thành một khối riêng."),
    ("TEST-PBX (MOTTEL)", "5-06", "依頼", "TEST-PBX", "Yêu cầu MOTTEL bản cũ nhất (230524版), không có 記入例",
     "Vùng in A1:J59, nhỏ hơn các bản sau. Hai sheet bản cũ bị ẩn, không có sheet 記入例."),
    ("TEST-IPPBX (MOTPBX)", "6-01", "依頼", "TEST-IPPBX", "Yêu cầu MOTPBX: khối ks cắt ngang vùng in",
     "ks gộp dòng mã bản (230523版) nằm ngay dưới vùng in vào khối 連絡事項."),
    ("TEST-PBX( MOTTEL) 多拠点用", "5-11", "依頼", "TEST-PBX", "Yêu cầu 多拠点用: không vùng in, 16 拠点 trải 74 cột",
     "Không có vùng in. Khối 拠点 lặp theo chiều ngang; ks trả các mảnh nhỏ."),
    ("TEST-PBX( MOTTEL) 多拠点用", "6-14", "依頼", "TEST-PBX", "Yêu cầu 多拠点用: form lệch 記入例 một dòng",
     "Form có thêm dòng 「※既契約がある場合は…」, mọi nhãn bên dưới lệch một dòng so với 記入例."),
    ("other", "", "依頼", "その他", "Yêu cầu loại khác: 記入例 khác kích thước form",
     "Vùng in của form khác vùng in của sheet 記入例."),
]


def box(r: str) -> tuple[int, int, int, int]:
    c1, r1, c2, r2 = range_boundaries(r)
    return r1, c1, r2, c2


def where(b, areas) -> str:
    if not areas:
        return "không có vùng in"
    r1, c1, r2, c2 = b
    if any(R1 <= r1 and C1 <= c1 and r2 <= R2 and c2 <= C2 for R1, C1, R2, C2 in areas):
        return "trong"
    if any(not (r2 < R1 or r1 > R2 or c2 < C1 or c1 > C2) for R1, C1, R2, C2 in areas):
        return "cắt ngang"
    return "ngoài"


def labels(ws) -> set:
    return {(c.coordinate, c.value.strip()) for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.strip() and not c.value.startswith("=")}


def sheet_facts(path: Path, wb, values, ws, blocks, boxes) -> dict:
    """What the tools return about one sheet (the same facts for the cases and the totals)."""
    pa = ws.print_area
    parts = (pa if isinstance(pa, list) else str(pa).split(",")) if pa else []
    areas = [box(x.split("!")[-1].replace("$", "")) for x in parts]
    own = labels(ws)
    best = max(((len(own & labels(o)) / max(1, min(len(own), len(labels(o)))), o.title)
                for o in wb.worksheets if o is not ws), default=(0.0, None))
    vs = values[ws.title]
    bl = []
    for b in blocks:
        if b["sheet"] != ws.title:
            continue
        r1, c1, r2, c2 = box(b["range"])
        text = [str(vs.cell(r, c).value) for r in range(r1, min(r2, r1 + 2) + 1) for c in range(c1, c2 + 1)
                if vs.cell(r, c).value not in (None, "")]
        bl.append({"range": b["range"], "kind": b["kind"], "vs_print_area": where((r1, c1, r2, c2), areas),
                   "first_text": " | ".join(t[:20] for t in text[:3])})
    dv = [{"cells": str(d.sqref), "type": d.type, "list": d.formula1} for d in ws.data_validations.dataValidation]
    tb = [{"anchor": t.get("anchor"), "vs_print_area": where(box(t["anchor"]), areas) if t.get("anchor") else None,
           "text": t["text"]} for t in boxes.get(ws.title, [])]
    notes = [{"cell": c.coordinate, "text": c.comment.text.strip()} for row in ws.iter_rows() for c in row if c.comment]
    return {"sheet": ws.title, "state": ws.sheet_state,
            "print_area": ",".join(x.split("!")[-1].replace("$", "") for x in parts) or None,
            "size": f"{ws.max_row} dòng × {ws.max_column} cột",
            "ks_blocks": bl, "ks_vs_print_area": dict(Counter(b["vs_print_area"] for b in bl)),
            "validations": dv, "validation_cells": sum(sum((r.max_row - r.min_row + 1) * (r.max_col - r.min_col + 1)
                                                          for r in d.sqref.ranges) for d in ws.data_validations.dataValidation if d.type == "list"),
            "comments": notes, "text_boxes": tb,
            "same_labels": {"sheet": best[1], "share": round(best[0], 2), "same_form": best[0] >= SAME}}


def workbook(path: Path) -> tuple:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")  # openpyxl: "DrawingML support is incomplete" (text boxes are read by ingest.excel)
        return openpyxl.load_workbook(path), openpyxl.load_workbook(path, data_only=True)


def d3_shape(path: Path, wb, values) -> dict:
    """The workbook as bench.build_d3_view writes it, with only the tools of the method D3 chose: sheets (openpyxl),
    ks blocks, calamine rows, comments / text boxes / pictures, what ks alone misses, and the raw outputs."""
    sheets = [sheet_of(values[ws.title], ws) for ws in wb.worksheets]
    ks = json.loads(run_child("ks_xlsx_parser", KS, str(path)))
    cal = CalamineWorkbook.from_path(str(path))
    calamine = [{"sheet": n, "rows": cal.get_sheet_by_name(n).to_python(skip_empty_area=False),
                 "merged": [str(m) for m in wb[n].merged_cells.ranges]} for n in cal.sheet_names]
    comments = [{"sheet": ws.title, "addr": c.coordinate, "text": c.comment.text.strip()}
                for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.comment]
    dr = xlsx_drawing_text.read(str(path))
    with zipfile.ZipFile(path) as z:
        media = sorted(n for n in z.namelist() if n.startswith("xl/media/"))
    extras = {"comments": comments, "shapes": dr["shapes"], "pictures": dr["pictures"],
              "images": [{"name": n.split("/")[-1], "ocr": None} for n in media]}
    t_ks = norm("".join(c["text"] or "" for c in ks))
    shown = lambda v: int(v) if isinstance(v, float) and v.is_integer() else v  # noqa: E731 - as a reader prints it
    miss = [{"sheet": ws.title, "addr": c.coordinate, "text": str(shown(c.value))} for ws in values.worksheets
            for row in ws.iter_rows() for c in row if c.value not in (None, "") and norm(str(shown(c.value))) not in t_ks]
    blocks = [{"sheet": c["sheet"], "range": c["range"], "kind": "bảng" if "TABLE" in c["type"] or "MIXED" in c["type"] else "chữ"}
              for c in ks if c["range"]]
    rows = {q["sheet"]: q["rows"] for q in calamine}
    three = []
    for b in blocks:  # each ks block with the calamine value and the openpyxl formula of every cell in it, as D3
        c1, r1, c2, r2 = range_boundaries(b["range"])
        sh = next(x for x in sheets if x["name"] == b["sheet"])
        fml = {(r, c): f for r, c, f in sh["formulas"]}
        cells = []
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                q = rows.get(b["sheet"], [])
                v = q[r - 1][c - 1] if r - 1 < len(q) and c - 1 < len(q[r - 1]) else None
                if v in (None, "") and (r, c) not in fml:
                    continue
                cells.append({"addr": f"{get_column_letter(c)}{r}", "value": v, **({"formula": fml[(r, c)]} if (r, c) in fml else {})})
        three.append({**b, "cells": cells})
    js = lambda o: json.dumps(o, ensure_ascii=False, indent=1, default=str)  # noqa: E731
    return {"file": path.stem, "sheets": sheets, "tools": {"ks": blocks, "calamine": calamine}, "extras": extras,
            "combo": {"cells_ks_missed": miss, "shapes_ks_missed": [t for t in dr["shapes"] if norm(t) not in t_ks],
                      "comments_ks_missed": [c for c in comments if norm(c["text"]) not in t_ks]},
            "raw": {"three": js({"file": path.name, "blocks": three, "comments": comments}), "ks": js(ks), "extra": js(extras)}}


def _pdf(path: Path, one_page: bool, tmp: Path) -> pdfium.PdfDocument:
    d = tmp / ("one" if one_page else "print")
    d.mkdir()
    shutil.copy(path, d / "book.xlsx")  # LibreOffice does not open some paths with spaces / Japanese
    fmt = 'pdf:calc_pdf_Export:{"SinglePageSheets":{"type":"boolean","value":"true"}}' if one_page else "pdf"
    env = {**os.environ, "LANG": "C.UTF-8", "LC_ALL": "C.UTF-8"}
    subprocess.run([soffice(), "--headless", f"-env:UserInstallation=file://{tmp / 'profile'}", "--convert-to", fmt,
                    "--outdir", str(d), str(d / "book.xlsx")], env=env, capture_output=True, timeout=300, check=True)
    return pdfium.PdfDocument(str(d / "book.pdf"))


def _img(page) -> Image.Image:
    w, h = page.get_size()
    return page.render(scale=min(2.0, 2400 / max(w, h))).to_pil().convert("RGB")


def _top(im: Image.Image) -> float | None:
    """Where the drawing starts, as a share of the picture's height (None: nothing drawn)."""
    ink = np.asarray(im.convert("L")) < 200
    rows = np.where(ink.any(1))[0]
    return rows[0] / ink.shape[0] if len(rows) else None


def sheet_pictures(path: Path, wb, dst: Path, stem: str) -> list[dict]:
    """A picture of every sheet: LibreOffice's one-page-per-sheet export (page N = sheet N, hidden sheets too), or the
    pages of the print-area export whose text holds most of that sheet's text cells when the first is drawn white."""
    out = []
    with tempfile.TemporaryDirectory() as t:
        one, printed = _pdf(path, True, Path(t)), None
        for i, ws in enumerate(wb.worksheets):
            im, how = (_img(one[i]), "cả sheet") if i < len(one) else (None, None)
            top = _top(im) if im else None
            if im is None or top is None or top > BLANK_TOP:
                if printed is None:
                    printed = _pdf(path, False, Path(t))
                    texts = [p.get_textpage().get_text_range() for p in printed]
                    owner = [max(range(len(wb.worksheets)), key=lambda k: sum(v in tx for _, v in labels(wb.worksheets[k])))
                             for tx in texts]
                pages = [_img(printed[k]) for k, o in enumerate(owner) if o == i]
                if pages:
                    im = Image.new("RGB", (max(p.width for p in pages), sum(p.height for p in pages)), "white")
                    y = 0
                    for p in pages:
                        im.paste(p, (0, y))
                        y += p.height
                    how = "vùng in (LibreOffice vẽ trắng khi xuất cả sheet)"
                elif top is None:
                    im = None
            if im is None:
                out.append(None)
                continue
            name = f"img/{stem}_s{i + 1}.png"
            im.save(dst / name)
            out.append({"img": name, "drawn": how})
    return out


def totals() -> list[dict]:
    """The same facts over every sheet of the 121 files, by file kind and group (visible sheets)."""
    acc = {}
    for f in sorted(SRC.rglob("*.xlsx")):
        g = GROUP.get(f.relative_to(SRC).parts[0], "danh sách") if len(f.relative_to(SRC).parts) > 1 else "danh sách"
        kind = "Yêu cầu" if "依頼" in f.name else "Báo giá" if g != "danh sách" else "Danh sách"
        wb, values = workbook(f)
        blocks, boxes = ks_blocks(f), _text_boxes(f)
        a = acc.setdefault((kind, g), Counter())
        a["file"] += 1
        for ws in wb.worksheets:
            if ws.sheet_state != "visible":
                a["hidden"] += 1
                continue
            x = sheet_facts(f, wb, values, ws, blocks, boxes)
            a["sheets"] += 1
            a["print_area"] += bool(x["print_area"])
            a["validation_sheets"] += bool(x["validation_cells"])
            a["validation_cells"] += x["validation_cells"]
            a["comments"] += len(x["comments"])
            a["text_boxes"] += len(x["text_boxes"])
            a["text_boxes_out"] += sum(1 for t in x["text_boxes"] if t["vs_print_area"] == "ngoài")
            a["ks"] += len(x["ks_blocks"])
            for k, n in x["ks_vs_print_area"].items():
                a[f"ks_{k}"] += n
            a["same_form"] += x["same_labels"]["same_form"]
    return [{"kind": k, "group": g, **c} for (k, g), c in sorted(acc.items())]


def main() -> int:
    if OUT.exists():
        shutil.rmtree(OUT)
    (OUT / "img").mkdir(parents=True)
    cases = []
    for i, (group, prefix, kind, sheet, label, note) in enumerate(CASES, 1):
        folder = next(p for p in (SRC / group).iterdir() if p.is_dir() and p.name.startswith(prefix))
        path = next(p for p in sorted(folder.glob("*.xlsx")) if kind in p.name)
        wb, values = workbook(path)
        blocks, boxes = ks_blocks(path), _text_boxes(path)
        facts = [sheet_facts(path, wb, values, ws, blocks, boxes) for ws in wb.worksheets]
        first = next(k for k, ws in enumerate(wb.worksheets) if (ws.title == sheet if sheet else ws.sheet_state == "visible"))
        data = d3_shape(path, wb, values)
        data["d16"] = {"label": label, "note": note, "first_sheet": first, "facts": facts,
                       "pictures": sheet_pictures(path, wb, OUT, f"c{i}")}
        (OUT / f"c{i}.json").write_text(json.dumps(data, ensure_ascii=False, default=str), encoding="utf-8")
        cases.append({"name": f"c{i}", "label": label, "note": note, "group": GROUP[group], "case": folder.name,
                      "file": path.name, "sheet": wb.worksheets[first].title})
        print(i, label, len(data["tools"]["ks"]), "khối ks")
    (OUT / "summary.json").write_text(json.dumps({"set": "261006 見積書サンプル_4 (ẩn danh), 121 file", "cases": cases,
                                                  "totals": totals()}, ensure_ascii=False, indent=1), encoding="utf-8")
    print(OUT / "summary.json")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
