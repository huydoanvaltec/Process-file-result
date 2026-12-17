"""D6: the structured output of a PDF (ingest.pdf_store) against the same output of the workbook it was printed
from (store.load on the .xlsx), cell by cell through the Excel address ingest.pdf_excel gives each PDF cell.

    .venv/bin/python -m bench.eval_d6_store      -> out/d6_tools/store/<sub>/<stem>.json, out/d6_tools/store/scores.json

Both sides go through the same table shaping (ingest.excel), so what differs is what the PDF loses (types,
merges, column breaks Camelot gets wrong). Counted, over PDF cells that have an Excel address:

  value cells   the Excel output has the cell as a value of a table record. The PDF output has it as a value too
                (role), under a column whose name is the Excel column's name (column, after NFKC and without
                spaces; both without a name counts apart), in a row of the same kind (data / total / ...), and with
                the same normalized value (norm: numbers compared as Decimal)
  header cells  the Excel output has the cell as a column header; the PDF output too
  status        how many values the PDF output marks certain / inferred / uncertain, how many of the values
                whose column or norm is wrong are marked uncertain, and how many in the wrong column sit in a table
                whose column names are marked uncertain (header_status) or in a two-column box without header
                (label / value lines, a totals box printed apart from its table)
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import sys
import time
import unicodedata
from collections import Counter
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

from bench.eval_d6_tools import cut_by_columns
from bench.lo_tools import shown_cells

ROOT = Path(__file__).resolve().parent.parent
PDF = ROOT / "data" / "excel_fake" / "pdf"
OUT = ROOT / "out" / "d6_tools" / "store"


def norm(s) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(s or "")))


def same_number(pdf, excel) -> bool:
    """The PDF prints a number as its cell format shows it (3333.33… as 3,333, 84.32…% as 84.3%): equal when the
    workbook's value rounded to the printed digits is the printed value."""
    try:
        p, x = Decimal(pdf), Decimal(excel)
    except (InvalidOperation, TypeError):
        return norm(pdf) == norm(excel)
    return p == x or (p.as_tuple().exponent > x.as_tuple().exponent
                      and x.quantize(Decimal(1).scaleb(p.as_tuple().exponent), ROUND_HALF_UP) == p)


def excel_index(data: dict) -> tuple[dict, dict]:
    values, headers = {}, {}
    for s in data["sheets"]:
        for b in s["blocks"]:
            names = {c["letter"]: c["header"] for c in b["columns"]}
            for c in b["columns"]:
                for a in c["header_cells"]:
                    headers[f"{s['name']}!{a}"] = c["header"]
            for r in b["records"]:
                for letter, v in r["values"].items():
                    if not v.get("via_merge"):
                        values[f"{s['name']}!{v['cell']}"] = {"header": names.get(letter), "kind": r["kind"],
                                                             "norm": v.get("norm"), "type": v["norm_type"]}
    return values, headers


def pdf_index(data: dict, s: Counter | None = None) -> tuple[dict, set]:
    values, headers = {}, set()
    for pg in data["pages"]:
        for b in pg["blocks"]:
            names = {c["letter"]: c["header"] for c in b["columns"]}
            label_value = not b["header_rows"] and len(b["columns"]) == 2
            for c in b["columns"]:
                headers.update(x["excel"] for x in c.get("header_source", []) if x.get("excel"))
            for r in b["records"]:
                for letter, v in r["values"].items():
                    if s is not None and not v.get("via_merge") and not v["source"].get("excel"):
                        s["no_excel"] += 1  # text no cell of the sheet shows: read wrong, or printed otherwise
                        s["no_excel_uncertain"] += v["status"] == "uncertain"
                    if not v.get("via_merge") and v["source"].get("excel"):
                        values[v["source"]["excel"]] = {"header": names.get(letter), "kind": r["kind"],
                                                        "norm": v.get("norm"), "status": v["status"],
                                                        "header_status": b.get("header_status", "certain"),
                                                        "label_value": label_value}
    return values, headers


def score(pdf_data: dict, xl_data: dict, s: Counter) -> list[dict]:
    xv, xh = excel_index(xl_data)
    pv, ph = pdf_index(pdf_data, s)
    wrong = []
    for addr, x in xv.items():
        p = pv.get(addr)
        if p is None:
            s["value_not_value"] += addr in ph  # read as a header instead
            continue
        s["value"] += 1
        col_ok = norm(p["header"]) == norm(x["header"])
        s["value_named"] += x["header"] is not None
        s["column_ok"] += col_ok and x["header"] is not None
        s["column_ok_unnamed"] += col_ok and x["header"] is None
        s["kind_ok"] += p["kind"] == x["kind"]
        num = x["type"] in ("decimal", "percent")
        s["numbers"] += num
        n_ok = same_number(p["norm"], x["norm"]) if num else norm(p["norm"]) == norm(x["norm"])
        s["number_ok"] += num and n_ok
        s["norm_ok"] += n_ok
        s[f"status_{p['status']}"] += 1
        if not col_ok and x["header"] is not None:
            s["column_wrong"] += 1
            s["column_wrong_flagged"] += p["header_status"] == "uncertain"
            s["column_wrong_label_value"] += p["label_value"] and p["header"] is None
        if not col_ok or not n_ok or p["kind"] != x["kind"]:
            s["wrong"] += 1
            s["wrong_uncertain"] += p["status"] == "uncertain"
            wrong.append({"cell": addr, "excel": x, "pdf": p})
    mapped_pdf = {a for a in pv} | ph
    for addr in xh:
        if addr in mapped_pdf:
            s["header"] += 1
            s["header_ok"] += addr in ph
    return wrong


def main() -> None:
    from catalog import total_labels
    from ingest.excel import parse_xlsx
    from ingest.pdf_store import build_pdf
    from store.load import build

    triplets = json.loads((PDF / "index.json").read_text(encoding="utf-8"))["triplets"]
    groups = {"37": Counter(), "19": Counter()}
    per = {}
    for t in triplets:
        cut = bool(cut_by_columns(json.loads((ROOT / t["native_expected"]).read_text(encoding="utf-8"))))
        pdf, xlsx = ROOT / t["native_pdf"], ROOT / t["xlsx"]
        t0 = time.time()
        pd = build_pdf(pdf, shown_cells(xlsx))
        sec = time.time() - t0
        xl = build(parse_xlsx(xlsx, total_labels("sales")), hashlib.md5(xlsx.read_bytes()).hexdigest())
        s = Counter()
        wrong = score(pd, xl, s)
        s["files"], s["seconds"] = 1, sec
        g = groups["19" if cut else "37"]
        g.update(s)
        per[t["id"]] = {"wide_sheet": cut, **s}
        f = OUT / t["sub"] / f"{pdf.stem}.json"
        f.parent.mkdir(parents=True, exist_ok=True)
        f.write_text(json.dumps(pd, ensure_ascii=False, indent=1), encoding="utf-8")
        f.with_suffix(".wrong.json").write_text(json.dumps(wrong, ensure_ascii=False, indent=1), encoding="utf-8")
        print(t["id"], dict(s), file=sys.stderr)
    (OUT / "scores.json").write_text(json.dumps({"groups": groups, "files": per}, ensure_ascii=False, indent=1), encoding="utf-8")
    for name, g in groups.items():
        print(f"{name} PDF: values {g['value']} | column {g['column_ok']}/{g['value_named']} (unnamed same {g['column_ok_unnamed']}) | "
              f"row kind {g['kind_ok']}/{g['value']} | number {g['number_ok']}/{g['numbers']} | norm {g['norm_ok']}/{g['value']} | "
              f"header {g['header_ok']}/{g['header']} | value read as header {g['value_not_value']} | wrong {g['wrong']}, "
              f"uncertain {g['wrong_uncertain']} | status c/i/u {g['status_certain']}/{g['status_inferred']}/{g['status_uncertain']} | "
              f"column wrong {g['column_wrong']}: header flagged {g['column_wrong_flagged']}, in a label/value box {g['column_wrong_label_value']} | "
              f"values with no Excel cell {g['no_excel']}, uncertain {g['no_excel_uncertain']} | "
              f"{g['seconds'] / max(g['files'], 1):.2f} s/file")


if __name__ == "__main__":
    main()
