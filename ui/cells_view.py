"""What the /cells screen reads: a cell store (store.cells) as it is kept, file by file: the regions laid out as on
the sheet, the units search returns, the flags; and the two things a person tries on it: search, and a question
answered by agent.answer with the cells it cites. Read only."""

from __future__ import annotations

import io
import json
import sqlite3
import threading
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
# Stores the screen can show, with the folder holding the files they were read from (<name>.xlsx, pdf/<stem>.pdf,
# scan/<stem>_scan.pdf); out/est_src/pdf holds the PDFs the company printed from the two Estimate workbooks (links to
# ~/Downloads/estimate10_src, whose numbering differs: Estimate_03.xlsx is Estimate_04.pdf, Estimate_05.xlsx is
# Estimate_07.pdf)
STORES = {"d10": (ROOT / "out" / "d10_c" / "mix" / "cells.sqlite", ROOT / "data" / "holdout_excel"),
          "d11": (ROOT / "out" / "d11_c" / "mix" / "cells.sqlite", ROOT / "out" / "d11" / "src"),
          "d12": (ROOT / "out" / "d12_c" / "mix" / "cells.sqlite", ROOT / "out" / "d12" / "src"),
          "est03": (ROOT / "out" / "est03_c" / "cells.sqlite", ROOT / "out" / "est_src"),
          "est05": (ROOT / "out" / "est05_c" / "cells.sqlite", ROOT / "out" / "est_src")}
GUIDE = Path(__file__).with_name("chat_guide.json")  # the /chat screen's document sets, file notes, suggested questions
PAGE_DPI = 110
PDFIUM = threading.Lock()  # pdfium is not thread-safe


def _db(store: str) -> sqlite3.Connection:
    db = sqlite3.connect(f"file:{STORES[store][0]}?mode=ro", uri=True, check_same_thread=False)
    db.row_factory = sqlite3.Row
    return db


def stores() -> list[dict]:
    return [{"id": k, "ready": p.exists()} for k, (p, _) in STORES.items()]


def guide() -> dict:
    """The document sets of the /chat screen, each file with its id in its store and its page count."""
    g = json.loads(GUIDE.read_text(encoding="utf-8"))
    ids = {s: {f["name"]: f for f in files(s)} for s in {f["store"] for d in g["sets"] for f in d["files"]}}
    for d in g["sets"]:
        for f in d["files"]:
            row = ids[f["store"]].get(f["name"])
            f.update(id=row and row["id"], kind=row and row["kind"], pages=pages(f["store"], f["name"]))
    return g


def files(store: str) -> list[dict]:
    db = _db(store)
    return [dict(r) for r in db.execute(
        "select f.id, f.name, f.kind, (select count(*) from cell where file_id = f.id) n_cells, "
        "(select count(*) from region where file_id = f.id) n_regions, "
        "(select count(*) from unit where file_id = f.id) n_units, "
        "(select count(*) from flag where file_id = f.id) n_flags from file f order by f.name")]


def file(store: str, fid: int) -> dict:
    """A file's regions, each as its rows (every cell with its column number), its units and its flags."""
    db = _db(store)
    f = dict(db.execute("select id, name, kind from file where id = ?", (fid,)).fetchone())
    regions = []
    for r in db.execute("select id, sheet, page, ref, range, kind, tool from region where file_id = ? order by id",
                        (fid,)):
        rows = {}
        for c in db.execute("select id, row, col, addr, raw, norm_type, norm, formula, comment, alt, bbox, flags "
                            "from cell where region_id = ? order by row, col", (r["id"],)):
            rows.setdefault(c["row"], []).append({k: c[k] for k in c.keys()})
        if rows:
            regions.append({**dict(r), "rows": [{"row": k, "cells": v} for k, v in sorted(rows.items())]})
    units = [dict(u) for u in db.execute(
        "select id, region_id, kind, row, text, (select count(*) from unit_cell where unit_id = unit.id) n_cells "
        "from unit where file_id = ? order by region_id, row", (fid,))]
    flags = [dict(x) for x in db.execute("select kind, level, sheet, cells, reason from flag where file_id = ?", (fid,))]
    return {**f, "pages": pages(store, f["name"]), "regions": regions, "units": units, "flags": flags}


def search(store: str, q: str, k: int = 5) -> list[dict]:
    from store import cells
    db = sqlite3.connect(f"file:{STORES[store][0]}?mode=ro", uri=True)
    out = []
    for r in cells.search(db, q, k, group=True, head=True):
        fid = db.execute("select file_id from region where id = ?", (r["region"],)).fetchone()[0]
        out.append({"file_id": fid, "region": r["region"], "file": r["file"], "text": r["text"],
                    "cells": [c["id"] for c in r["cells"]]})
    return out


def trace(store: str, q: str, top: int = 8) -> dict:
    """Each step of the search behind a question, as agent.answer runs it: the query's words, the units found by
    words, by vector, the merged order, the reranker's order (top units of each, with their file and text), the
    regions kept and the evidence text the model is given."""
    import time
    from agent import answer
    from store import cells
    db = sqlite3.connect(f"file:{STORES[store][0]}?mode=ro", uri=True)
    t0 = time.time()
    t: dict = {}
    res = cells.search(db, q, answer.REGIONS, group=True, head=True, trace=t)
    took = round(time.time() - t0, 2)

    def unit(u: int, score: float | None = None) -> dict:
        r = db.execute("select u.id, u.region_id, u.row, u.text, f.id, f.name, g.ref from unit u join region g on "
                       "g.id = u.region_id join file f on f.id = u.file_id where u.id = ?", (u,)).fetchone()
        return {"unit": r[0], "region": r[1], "row": r[2], "text": r[3].split("\n", 1)[-1], "file_id": r[4],
                "file": r[5], "ref": r[6], **({} if score is None else {"score": round(score, 4)})}
    regions = []
    for r in res:
        fid, ref = db.execute("select file_id, ref from region where id = ?", (r["region"],)).fetchone()
        regions.append({"region": r["region"], "file_id": fid, "file": r["file"], "ref": ref,
                        "units": r["units"], "cells": [c["id"] for c in r["cells"]]})
    return {"key": t.get("key"), "words": t.get("words", []), "short": t.get("short", []),
            "n_units": db.execute("select count(*) from unit").fetchone()[0],
            "fts_n": len(t.get("fts", [])), "fts": [unit(u) for u in t.get("fts", [])[:top]],
            "like_n": len(t.get("like", [])), "like": [unit(u) for u in t.get("like", [])[:3]],
            "vector": [unit(u, s) for u, s in t.get("vector", [])[:top]],
            "merged": [unit(u, s) for u, s in t.get("merged", [])[:top]],
            "rerank": [unit(u, s) for u, s in t.get("rerank", [])[:top]],
            "regions": regions, "seconds": took, "evidence": answer.Session(db).search(q)}


def ask(store: str, q: str) -> dict:
    from agent import answer
    db = sqlite3.connect(f"file:{STORES[store][0]}?mode=ro", uri=True)
    a = answer.answer(db, q)
    for c in a["cites"]:  # where each cited cell is, for the screen to open it
        row = db.execute("select c.id, c.file_id, c.region_id, r.page, c.bbox from cell c join file f on "
                         "f.id = c.file_id join region r on r.id = c.region_id where f.name = ? and c.addr = ?",
                         (c["file"], c["addr"])).fetchone()
        c["cell_id"], c["file_id"], c["region"], c["page"], c["bbox"] = row if row else (None,) * 5
    return a


TRANSLATE = {"type": "object", "properties": {"vi": {"type": "string"}}, "required": ["vi"]}


def translate(text: str) -> str:
    """A Japanese answer put into Vietnamese for a reader who does not read Japanese (same model as the answers)."""
    from agent import answer
    out, _ = answer.chat([{"role": "system", "content": "Translate the user's text into Vietnamese. Keep every "
                                                        "number, code, name and cell id exactly as written. Reply "
                                                        "with JSON {\"vi\": ...}."},
                          {"role": "user", "content": text}], "low", TRANSLATE)
    return out["vi"]


def _original(store: str, name: str) -> Path | None:
    """The file a page is drawn from: a scan itself, a PDF itself, a workbook by its printed PDF."""
    src = STORES[store][1]
    stem = name.rsplit(".", 1)[0]
    if name.endswith("_scan.pdf"):
        return src / "scan" / name
    return src / "pdf" / f"{stem}.pdf"


def pages(store: str, name: str) -> int:
    import pypdfium2 as pdfium
    path = _original(store, name)
    if not path or not path.exists():
        return 0
    with PDFIUM:
        return len(pdfium.PdfDocument(str(path)))


def page_png(store: str, fid: int, page: int) -> bytes | None:
    """The original page drawn at PAGE_DPI (bbox are in PDF points)."""
    import pypdfium2 as pdfium
    name = _db(store).execute("select name from file where id = ?", (fid,)).fetchone()[0]
    path = _original(store, name)
    if not path or not path.exists():
        return None
    with PDFIUM:
        doc = pdfium.PdfDocument(str(path))
        if not 1 <= page <= len(doc):
            return None
        img = doc[page - 1].render(scale=PAGE_DPI / 72).to_pil()
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def to_json(obj) -> bytes:
    return json.dumps(obj, ensure_ascii=False, default=str).encode("utf-8")
