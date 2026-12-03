"""D9 pages for the /days page: one page of each kind of the 48-page set (and the pages where Table-heavy went wrong),
as an image beside what ingest.pdf_classify said of it (out/d9h/result.json from the locked run), plus the totals of
the separate grader (out/d9h/score.md is the grader's own text; the counts here are recomputed from result.json).

    .venv/bin/python -m bench.build_d9_view  ->  out/d9_view/{summary.json, pages/<file>_p<N>.png}
"""

from __future__ import annotations

import json
import shutil
from collections import Counter
from pathlib import Path

import pypdfium2 as pdfium

ROOT = Path(__file__).resolve().parent.parent
SET = ROOT / "out" / "d9h" / "set"
OUT = ROOT / "out" / "d9_view"
DPI = 80  # page images only for looking at
NAME = {"native": "Native", "native_rot90": "Native, trang xoay 90°", "native_big_image": "Native có ảnh lớn đè lên",
        "scan": "Scan", "scan_rot90": "Scan, giấy đặt ngang", "sandwich": "Mixed: ảnh scan vẽ đè lên lớp chữ",
        "ocr_layer": "Mixed: lớp chữ ẩn kiểu phần mềm OCR", "blank": "Trang trống", "blank_scan": "Scan tờ giấy trắng"}
# one page of each kind, chosen by kind before looking at the result, then the Table-heavy disagreements
# (pages whose picture shows little, a blank, a sheet of white paper, a turned or cut-off scrap of a table, are left out)
CASES = [("d9h_04.pdf", 1, None), ("d9h_08.pdf", 1, None),
         ("d9h_01.pdf", 7, None), ("d9h_02.pdf", 2, None), ("d9h_09.pdf", 1, "Table-heavy: bảng không kẻ khung, đo 0%"),
         ("d9h_07.pdf", 5, "Table-heavy: một nửa chữ ngoài bảng"), ("d9h_01.pdf", 15, "Table-heavy: báo nhầm")]


def main() -> int:
    rows = json.loads((ROOT / "out" / "d9h" / "result.json").read_text(encoding="utf-8"))
    by = {(r["file"], r["page"]): r for r in rows}
    if OUT.exists():
        shutil.rmtree(OUT)
    (OUT / "pages").mkdir(parents=True)
    per = Counter((r["construction"], r["expected"] == r["kind"]) for r in rows)
    tab = [r for r in rows if "table_expected" in r]
    pages = []
    for f, p, note in CASES:
        r = by[(f, p)]
        img = f"pages/{f[:-4]}_p{p}.png"
        pdfium.PdfDocument(str(SET / f))[p - 1].render(scale=DPI / 72).to_pil().save(OUT / img)
        out = {k: r[k] for k in ("kind", "route", "why", "chars", "hidden", "table_share", "table_heavy") if k in r}
        pages.append({"name": f"{f[:-4]}_p{p}", "file": f, "page": p, "label": note or NAME[r["construction"]],
                      "construction": r["construction"], "expected": r["expected"], "kind": r["kind"],
                      "table_expected": r.get("table_expected"), "img": img, "output": out})
    summary = {
        "pages": pages,
        "total": {"pages": len(rows), "ok": sum(r["expected"] == r["kind"] for r in rows),
                  "files": len({r["file"] for r in rows}),
                  "files_ok": len({r["file"] for r in rows}) - len({r["file"] for r in rows if r["expected"] != r["kind"]}),
                  "ms_page": None},
        "by_kind": [{"construction": k, "label": NAME[k], "ok": per[(k, True)], "n": per[(k, True)] + per[(k, False)]} for k in NAME],
        "table": {"n": len(tab), "ok": sum(r["table_expected"] == r["table_heavy"] for r in tab),
                  "hit": sum(r["table_expected"] and r["table_heavy"] for r in tab),
                  "miss": sum(r["table_expected"] and not r["table_heavy"] for r in tab),
                  "false": sum(r["table_heavy"] and not r["table_expected"] for r in tab)},
    }
    run = (ROOT / "out" / "d9h" / "run.txt").read_text(encoding="utf-8")
    summary["total"]["ms_page"] = int(run.split("Thời gian: ")[1].split(" ms")[0])
    (OUT / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=1), encoding="utf-8")
    print(len(pages), "trang →", OUT)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
