"""D9: page kinds from ingest.pdf_classify against the construction labels (<name>.labels.json next to each PDF).

Expected kind, fixed before the first run: native → native, scanned → scan, scanned_with_text_layer → mixed,
blank → blank, blank_scanned → scan (a scanned sheet of paper is a scan; OCR finds nothing on it).
Table-heavy is scored on native pages only: expected when the label's content is "table", or, with --table, when
that file says so ({"<name>.pdf": {"<page>": true|false}}, pages a person or another agent labelled).

    .venv/bin/python -m bench.eval_d9 <folder with PDFs and labels> [--table labels.json] [--out result.json]
"""

from __future__ import annotations

import json
import sys
import time
from collections import Counter
from pathlib import Path

from ingest.pdf_classify import classify

EXPECTED = {"native": "native", "scanned": "scan", "scanned_with_text_layer": "mixed", "blank": "blank",
            "blank_scanned": "scan"}


def main(args: list[str]) -> int:
    src = Path(args[0])
    tables = json.loads(Path(args[args.index("--table") + 1]).read_text(encoding="utf-8")) if "--table" in args else None
    rows, conf, tconf, secs = [], Counter(), Counter(), []
    for lf in sorted(src.glob("*.labels.json")):
        lab = json.loads(lf.read_text(encoding="utf-8"))
        pdf = lf.with_name(lf.name.removesuffix(".labels.json") + ".pdf")
        t0 = time.time()
        got = classify(pdf)
        secs.append((time.time() - t0, len(got["pages"])))
        for pl, pg in zip(lab["page_labels"], got["pages"], strict=True):
            exp = EXPECTED[pl["kind"]]
            conf[(exp, pg["kind"])] += 1
            row = {"file": pdf.name, "page": pg["page"], "construction": pl["construction"], "expected": exp, **pg}
            if pg["kind"] == "native" and pl["kind"] == "native":
                row["table_expected"] = tables[pdf.name][str(pg["page"])] if tables else pl["content"] == "table"
                tconf[(row["table_expected"], pg["table_heavy"])] += 1
            rows.append(row)
    ok = sum(n for (e, g), n in conf.items() if e == g)
    files_ok = len({r["file"] for r in rows}) - len({r["file"] for r in rows if r["expected"] != r["kind"]})
    print(f"Loại trang đúng: {ok}/{sum(conf.values())}; file đúng mọi trang: {files_ok}/{len({r['file'] for r in rows})}")
    for (e, g), n in sorted(conf.items()):
        print(f"  {e:6} → {g:6} {n}{'' if e == g else '   SAI'}")
    for r in rows:
        if r["expected"] != r["kind"]:
            print(f"  SAI {r['file']} p{r['page']} ({r['construction']}): {r['kind']} — {r['why']}")
    tok = tconf[(True, True)] + tconf[(False, False)]
    print(f"Table-heavy đúng (trang native): {tok}/{sum(tconf.values())}  "
          f"(đúng có bảng {tconf[(True, True)]}, sót {tconf[(True, False)]}, nhận nhầm {tconf[(False, True)]})")
    for r in rows:
        if "table_expected" in r and r["table_expected"] != r["table_heavy"]:
            print(f"  {r['file']} p{r['page']}: nhãn {'bảng' if r['table_expected'] else 'không'}, "
                  f"đo {r['table_share']:.0%} chữ trong bảng")
    tot, pages = sum(s for s, _ in secs), sum(n for _, n in secs)
    print(f"Thời gian: {tot / pages * 1000:.0f} ms/trang ({pages} trang)")
    if "--out" in args:
        Path(args[args.index("--out") + 1]).write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
