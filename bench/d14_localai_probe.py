"""D14: runs LocalAI Business Agent's own file readers, unchanged, inside its container (python /tmp/d14/probe.py <in dir> <out dir>).
Excel: documents.read_xlsx_table, master_source.read_upload, master_source.workbook_sheets, documents.xlsx_text.
PDF: documents.pdf_page_texts. .xls is not an accepted extension of the upload, so it is recorded, not read."""
import json
import sys
import time
from pathlib import Path

from business_agent.util import documents, master_source

ACCEPTED = (".xlsx", ".csv", ".pdf", ".txt")


def attempt(fn):
    t0 = time.time()
    try:
        return {"ok": True, "result": fn(), "seconds": round(time.time() - t0, 3)}
    except Exception as exc:
        return {"ok": False, "error": f"{type(exc).__name__}: {str(exc)[:200]}", "seconds": round(time.time() - t0, 3)}


def table(columns, rows):
    return {"columns": columns, "rows": rows, "rows_count": len(rows)}


def excel(path: Path) -> dict:
    if path.suffix.lower() not in ACCEPTED:
        return {"accepted": False, "reason": f"extension {path.suffix.lower()} is not accepted by the upload"}
    data = path.read_bytes()
    return {
        "accepted": True,
        "read_xlsx_table": attempt(lambda: table(*documents.read_xlsx_table(str(path)))),
        "master_read_upload": attempt(lambda: table(*master_source.read_upload(".xlsx", data, str(path)))),
        "master_workbook_sheets": attempt(lambda: dict(zip(("used", "ignored"), master_source.workbook_sheets(str(path))))),
        "xlsx_text": attempt(lambda: documents.xlsx_text(str(path))),
    }


def pdf(path: Path) -> dict:
    res = attempt(lambda: documents.pdf_page_texts(path.read_bytes()))
    if res["ok"]:
        pages = res["result"]
        res["blank_pages"] = [i + 1 for i, t in enumerate(pages) if not t.strip()]
    return res


def main(src: Path, dst: Path):
    (dst / "excel").mkdir(parents=True, exist_ok=True)
    (dst / "pdf").mkdir(parents=True, exist_ok=True)
    for p in sorted(src.iterdir()):
        if p.suffix.lower() in (".xlsx", ".xls"):
            out = excel(p)
            (dst / "excel" / f"{p.stem}.json").write_text(json.dumps(out, ensure_ascii=False, default=str), encoding="utf-8")
            print("excel", p.name, out.get("accepted"), flush=True)
    for p in sorted((src / "pdf").glob("*.pdf")):
        (dst / "pdf" / f"{p.stem}.json").write_text(json.dumps(pdf(p), ensure_ascii=False, default=str), encoding="utf-8")
        print("pdf", p.name, flush=True)


if __name__ == "__main__":
    main(Path(sys.argv[1]), Path(sys.argv[2]))
