"""D6: the Excel cell of every table cell (ingest/pdf_excel.py) on the reading of ingest/pdf_pages (its raw output,
out/d6_tools/pdf_pages/<sub>/<file>.raw.json), for the files bench.eval_d6_tools scores, against the answer.

    .venv/bin/python -m bench.eval_d6_excel_map      -> out/d6_tools/excel_map/<sub>/<file>.json, scores.json

Criteria (fixed before the mapping was run):
    sheet      a page's sheet is right when it is the sheet of most of the answer's cells on that page
    cells      table cells with text: mapped (an Excel cell given) and right (the answer has a cell of the same
               text on that page at that address; a text printed in several cells counts as right at any of them)
    flags      not_in_excel: right when the cell's text is not the text of any answer cell on the page (the reading
               cut or joined it); ambiguous: counted
"""

from __future__ import annotations

import json
from collections import Counter, defaultdict
from pathlib import Path

from bench.eval_d6_tools import cells, cut_by_columns
from bench.lo_tools import shown_cells
from ingest.pdf_excel import map_pages, norm

ROOT = Path(__file__).resolve().parent.parent
PDF = ROOT / "data" / "excel_fake" / "pdf"
D6 = ROOT / "out" / "d6_tools"
OUT = D6 / "excel_map"


def main() -> None:
    triplets = json.loads((PDF / "index.json").read_text(encoding="utf-8"))["triplets"]
    tot = Counter()
    for t in triplets:
        answer = json.loads((ROOT / t["native_expected"]).read_text(encoding="utf-8"))
        if cut_by_columns(answer):
            continue
        stem = Path(t["native_pdf"]).stem
        raw = json.loads((D6 / "pdf_pages" / t["sub"] / f"{stem}.raw.json").read_text(encoding="utf-8"))
        pages = {p["page"]: p["blocks"] for p in raw["pages"]}
        m = map_pages(pages, shown_cells(ROOT / t["xlsx"]))
        (OUT / t["sub"]).mkdir(parents=True, exist_ok=True)
        (OUT / t["sub"] / f"{stem}.json").write_text(json.dumps(m, ensure_ascii=False, indent=1), encoding="utf-8")
        by_page = defaultdict(lambda: defaultdict(set))  # page -> text -> addresses
        sheets = defaultdict(Counter)
        for c in cells(answer):
            for pg in c["pages"]:
                by_page[pg][c["n"]].add(f"{c['sheet']}!{c['addr']}")
            if len(c["pages"]) == 1:
                sheets[c["pages"][0]][c["sheet"]] += 1
        s = Counter()
        for pg, r in m.items():
            if sheets[pg]:
                s["pages"] += 1
                s["sheet_ok"] += r["sheet"] == sheets[pg].most_common(1)[0][0]
            for b, mb in zip(pages[pg], r["blocks"]):
                if b["type"] != "table":
                    continue
                for row, mrow in zip(b["rows"], mb["excel"] if mb else [[None] * len(x) for x in b["rows"]]):
                    for v, x in zip(row, mrow):
                        if not norm(v):
                            continue
                        s["cells"] += 1
                        if x and x["excel"]:
                            s["mapped"] += 1
                            s["right"] += x["excel"] in by_page[pg].get(norm(v), set())
                            s[f"how_{x['how']}"] += 1
            for f in r["flags"]:
                s[f"flag_{f['kind']}"] += 1
                if f["kind"] == "not_in_excel":
                    s["flag_not_in_excel_right"] += norm(f["text"]) not in by_page[pg]
        tot.update(s)
        tot["files"] += 1
        print(t["id"], dict(s), flush=True)
    (OUT / "scores.json").write_text(json.dumps(tot, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps(tot, ensure_ascii=False))


if __name__ == "__main__":
    main()
