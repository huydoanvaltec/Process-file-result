"""D8: the three ways of reading one content, each as one process so that its time and memory can be measured
(bench/run_d8.py runs them under /usr/bin/time). Nothing here is new reading code: each arm calls the pipeline its
day chose.

    excel <book.xlsx> <out.json>               D2–D5: python-calamine values, openpyxl formulas / merges / headers
                                                (ingest.excel → store.load), ks-xlsx-parser blocks (ingest.relations
                                                --all); nothing is recalculated. An .xls is not read
    pdf <file.pdf> <out.json>                  D6: ingest.pdf_store (Camelot + pdfplumber), without the workbook
    scan <out.json> <page>=<final.txt> ...     D7: the text LocalAI keeps for each OCR'd page, shaped by
                                                ingest.scan_store
"""

from __future__ import annotations

import hashlib
import json
import sys
from pathlib import Path

DOMAIN = "sales"  # the pipelines' default domain, the same for the three arms


def _json(o):
    return str(o)


def excel(src: Path, dst: Path) -> None:
    from catalog import total_labels
    from ingest.excel import parse_xlsx
    from ingest.formula_layers import read_values
    from ingest.relations import workbook_all
    from store.load import build

    if src.suffix.lower() == ".xls":
        raise ValueError(f"{src.name}: .xls is not read (save it as .xlsx)")
    allr = workbook_all(src)
    wb = parse_xlsx(src, total_labels(DOMAIN))
    store = build(wb, hashlib.md5(src.read_bytes()).hexdigest())
    values = read_values(src)
    out = {"source": src.name, "kind": "excel",
           "values": {f"{s}!{a}": v for (s, a), v in values.items()},
           "merged": {s.name: s.merged for s in wb.sheets},
           "store": store, "blocks": allr["blocks"], "layers": allr["layers"], "relations": allr["relations"]}
    dst.write_text(json.dumps(out, ensure_ascii=False, default=_json), encoding="utf-8")


def pdf(src: Path, dst: Path) -> None:
    from ingest.pdf_store import build_pdf
    dst.write_text(json.dumps(build_pdf(src, None, DOMAIN), ensure_ascii=False, default=_json), encoding="utf-8")


def scan(dst: Path, pages: list[str]) -> None:
    from ingest.scan_store import build_scan
    texts = {int(p.split("=", 1)[0]): Path(p.split("=", 1)[1]).read_text(encoding="utf-8") for p in pages}
    dst.write_text(json.dumps(build_scan(texts, dst.stem, DOMAIN), ensure_ascii=False, default=_json), encoding="utf-8")


if __name__ == "__main__":
    arm, *rest = sys.argv[1:]
    if arm == "excel":
        excel(Path(rest[0]), Path(rest[1]))
    elif arm == "pdf":
        pdf(Path(rest[0]), Path(rest[1]))
    elif arm == "scan":
        scan(Path(rest[0]), rest[1:])
    else:
        sys.exit(__doc__)
