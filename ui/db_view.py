"""What the /db screen reads: the D10 store (store.db, store.rag) as it sits in SQLite, row by row, so a person sees
exactly what is kept for each file, where each value came from, and what goes to RAG and to rules. Read only."""

from __future__ import annotations

import io
import json
import sqlite3
import threading
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DB = ROOT / "out" / "d10" / "db" / "d10.sqlite"
SRC = ROOT / "data" / "holdout_excel"  # the files the D10 run read: <family>.xlsx, pdf/<family>.pdf, scan/<family>_scan.pdf
TABLES = ["run", "file", "sheet", "block", "col", "record", "value", "text", "field", "flag", "value_flag", "relation",
          "rule_candidate", "decision", "chunk", "chunk_source"]
PAGE_DPI = 110
PDFIUM = threading.Lock()  # pdfium is not thread-safe; the server answers page images on several threads at once


def _db() -> sqlite3.Connection:
    db = sqlite3.connect(f"file:{DB}?mode=ro", uri=True, check_same_thread=False)
    db.row_factory = sqlite3.Row
    return db


def _rows(cur) -> list[dict]:
    return [dict(r) for r in cur]


def summary() -> dict:
    db = _db()
    files = _rows(db.execute(
        "select f.id, f.name, f.kind, f.family, f.reader, "
        "(select count(*) from sheet where file_id = f.id) sheets, "
        "(select count(*) from value where file_id = f.id) n_values, "
        "(select count(*) from text where file_id = f.id) n_texts, "
        "(select count(*) from chunk where file_id = f.id) n_chunks, "
        "(select count(*) from rule_candidate where file_id = f.id) n_rules, "
        "(select count(*) from flag where file_id = f.id) n_flags from file f order by f.family, f.id"))
    counts = {t: db.execute(f"select count(*) from {t}").fetchone()[0] for t in TABLES}
    run = dict(db.execute("select * from run").fetchone())
    checks = {}
    for name in ("d10.check.json", "d10.rag_check.json"):
        p = DB.parent / name
        if p.exists():
            checks[name.split(".")[1]] = json.loads(p.read_text(encoding="utf-8"))
    schema = {t: [c[1] for c in db.execute(f"pragma table_info({t})")] for t in TABLES}
    return {"run": run, "counts": counts, "files": files, "checks": checks, "schema": schema}


def file(fid: int) -> dict:
    db = _db()
    f = dict(db.execute("select * from file where id = ?", (fid,)).fetchone())
    sheets = _rows(db.execute(
        "select s.*, (select count(*) from block where sheet_id = s.id) n_blocks, "
        "(select count(*) from value where sheet_id = s.id) n_values, "
        "(select count(*) from text where sheet_id = s.id) n_texts from sheet s where file_id = ? order by id", (fid,)))
    chunks = _rows(db.execute("select id, kind, text from chunk where file_id = ? order by id", (fid,)))
    for c in chunks:
        c["sources"] = sources(db, c["id"])
    return {"file": f, "sheets": sheets, "pages": pages(fid), "chunks": chunks, "has_pages": f["kind"] in ("pdf", "scan"),
            "texts": _rows(db.execute("select t.*, s.name sheet from text t left join sheet s on s.id = t.sheet_id "
                                      "where t.file_id = ? order by t.id", (fid,))),
            "rules": _rows(db.execute("select * from rule_candidate where file_id = ? order by id", (fid,))),
            "merges": _rows(db.execute("select m.grid, m.range, s.name sheet, s.page from merge m join sheet s "
                                       "on s.id = m.sheet_id where m.file_id = ? order by m.id", (fid,))),
            "flags": _rows(db.execute("select * from flag where file_id = ? order by id", (fid,)))}


def sources(db: sqlite3.Connection, chunk_id: int | None, values: list[int] = ()) -> list[dict]:
    """Where a chunk's sources are, or a table row's values (a search hit read from the DB, not from a chunk)."""
    out = []
    srcs = _rows(db.execute("select target, target_id from chunk_source where chunk_id = ?", (chunk_id,))) \
        if chunk_id is not None else [{"target": "value", "target_id": v} for v in values]
    for s in srcs:
        if s["target"] == "value":
            r = db.execute("select v.cell, v.page, v.bbox, v.raw, s.name sheet, v.sheet_id from value v "
                           "join sheet s on s.id = v.sheet_id where v.id = ?", (s["target_id"],)).fetchone()
        elif s["target"] == "text":
            r = db.execute("select t.cell, t.page, t.bbox, t.text raw, s.name sheet, t.sheet_id from text t "
                           "left join sheet s on s.id = t.sheet_id where t.id = ?", (s["target_id"],)).fetchone()
        else:
            r = db.execute("select b.range cell, null page, null bbox, b.ref raw, s.name sheet, b.sheet_id from block b "
                           "join sheet s on s.id = b.sheet_id where b.id = ?", (s["target_id"],)).fetchone()
        out.append(dict(s, **dict(r)) if r else s)
    return out


def sheet(sid: int, limit: int = 200) -> dict:
    db = _db()
    s = dict(db.execute("select * from sheet where id = ?", (sid,)).fetchone())
    blocks = _rows(db.execute("select * from block where sheet_id = ? order by id", (sid,)))
    for b in blocks:
        b.update(block(db, b["id"], 0, limit))
    texts = _rows(db.execute("select * from text where sheet_id = ? order by id", (sid,)))
    return {"sheet": s, "blocks": blocks, "texts": texts}


def block(db: sqlite3.Connection | None, bid: int, offset: int = 0, limit: int = 200) -> dict:
    db = db or _db()
    cols = _rows(db.execute("select c.*, h.header header_prev_page from col c left join col h on h.id = c.header_from "
                            "where c.block_id = ? order by c.id", (bid,)))
    n = db.execute("select count(*) from record where block_id = ?", (bid,)).fetchone()[0]
    recs = _rows(db.execute("select * from record where block_id = ? order by row_no, id limit ? offset ?",
                            (bid, limit, offset)))
    for r in recs:
        r["values"] = _rows(db.execute("select * from value where record_id = ? order by id", (r["id"],)))
    fields = _rows(db.execute("select label, cell, raw, norm, norm_to from v_field where block_id = ? order by id",
                              (bid,)))
    return {"cols": cols, "records": recs, "n_records": n, "offset": offset, "fields": fields}


def tables(fid: int, limit: int = 30) -> list[dict]:
    """Every table of a file with its first rows, in file order (the /db screen shows them one under another)."""
    db = _db()
    out = []
    for b in _rows(db.execute("select b.*, s.name sheet, s.page from block b join sheet s on s.id = b.sheet_id "
                              "where b.file_id = ? order by b.id", (fid,))):
        b.update(block(db, b["id"], 0, limit))
        out.append(b)
    return out


def pages(fid: int) -> int:
    """How many pages the original has (an Excel file is shown by its printed PDF)."""
    import pypdfium2 as pdfium
    path = _original(fid)
    if not path or not path.exists():
        return 0
    with PDFIUM:
        return len(pdfium.PdfDocument(str(path)))


def _original(fid: int) -> Path | None:
    kind, family = _db().execute("select kind, family from file where id = ?", (fid,)).fetchone()
    return SRC / "scan" / f"{family}_scan.pdf" if kind == "scan" else SRC / "pdf" / f"{family}.pdf"


def table(name: str, fid: int | None, offset: int = 0, limit: int = 50) -> dict:
    if name not in TABLES:
        raise ValueError(name)
    db = _db()
    cols = [c[1] for c in db.execute(f"pragma table_info({name})")]
    where, args = "", []
    if fid is not None and "file_id" in cols:
        where, args = "where file_id = ?", [fid]
    elif fid is not None and name == "file":
        where, args = "where id = ?", [fid]
    n = db.execute(f"select count(*) from {name} {where}", args).fetchone()[0]
    rows = []
    for r in db.execute(f"select * from {name} {where} order by 1 limit ? offset ?", args + [limit, offset]):
        d = dict(r)
        if d.get("vec") is not None:
            d["vec"] = f"<{len(d['vec']) // 4} số float32 (embedding bge-m3)>"
        rows.append(d)
    return {"table": name, "columns": cols, "rows": rows, "n": n, "offset": offset}


def search(q: str, k: int = 8) -> list[dict]:
    from store import rag
    db = _db()
    out = []
    ro = sqlite3.connect(f"file:{DB}?mode=ro", uri=True)
    for hit in rag.search(ro, q, k):
        if "chunk" in hit:
            fid, name, kind = db.execute("select f.id, f.name, f.kind from chunk c join file f on f.id = c.file_id "
                                         "where c.id = ?", (hit["chunk"],)).fetchone()
            out.append(dict(hit, file_id=fid, file=name, file_kind=kind, sources=sources(db, hit["chunk"])))
        else:
            fid, name, kind = db.execute("select f.id, f.name, f.kind from value v join file f on f.id = v.file_id "
                                         "where v.record_id = ? limit 1", (hit["record"],)).fetchone()
            vals = [v for (v,) in db.execute("select id from value where record_id = ? order by id",
                                             (hit["record"],))]
            out.append(dict(hit, chunk=None, file_id=fid, file=name, file_kind=kind, sources=sources(db, None, vals)))
    return out


def page_png(fid: int, page: int) -> bytes | None:
    """The original page drawn at PAGE_DPI (bbox are in PDF points); for an Excel file, its printed PDF."""
    import pypdfium2 as pdfium
    path = _original(fid)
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


# --- Region view: a region drawn on the original (a table or a line of text) and where its data goes ---------------
GRID_ROWS = 300  # rows of an Excel sheet drawn on the screen; a longer table is drawn up to there and said to go on
KIND_CHUNK = {"card": "thẻ bảng", "row": "hàng thành đoạn chữ", "note": "ghi chú", "text": "đoạn chữ ngoài bảng"}


def _source_book(family: str) -> Path | None:
    for ext in (".xlsx", ".xls"):
        if (SRC / f"{family}{ext}").exists():
            return SRC / f"{family}{ext}"
    return None


_BOOKS: dict = {}


def _book(family: str):
    """The original workbook with its saved results (what Excel shows), opened once."""
    import openpyxl
    if family not in _BOOKS:
        path = _source_book(family)
        if path.suffix == ".xls":
            import tempfile
            from bench.d8_arms import as_xlsx
            path = as_xlsx(path, Path(tempfile.mkdtemp()))
        _BOOKS[family] = openpyxl.load_workbook(path, data_only=True)
    return _BOOKS[family]


def _shown_value(v) -> str:
    import datetime
    if v is None:
        return ""
    if isinstance(v, datetime.datetime):
        return v.date().isoformat() if v.time() == datetime.time() else v.isoformat(sep=" ")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def grid(fid: int, sheet_name: str) -> dict:
    """An Excel sheet of the original file as a grid of shown values, merged cells spanning, up to GRID_ROWS rows."""
    from openpyxl.utils import get_column_letter
    family = _db().execute("select family from file where id = ?", (fid,)).fetchone()[0]
    ws = _book(family)[sheet_name]
    n_rows, n_cols = ws.max_row, min(ws.max_column, 52)
    shown = min(n_rows, GRID_ROWS)
    span, covered = {}, set()
    for m in ws.merged_cells.ranges:
        span[(m.min_row, m.min_col)] = (m.max_row - m.min_row + 1, m.max_col - m.min_col + 1)
        covered |= {(r, c) for r in range(m.min_row, m.max_row + 1) for c in range(m.min_col, m.max_col + 1)} - \
            {(m.min_row, m.min_col)}
    rows = []
    for r, cells in enumerate(ws.iter_rows(min_row=1, max_row=shown, max_col=n_cols, values_only=True), 1):
        rows.append([None if (r, c) in covered else [_shown_value(v), *span.get((r, c), (1, 1))]
                     for c, v in enumerate(cells, 1)])
    return {"sheet": sheet_name, "cols": [get_column_letter(c) for c in range(1, n_cols + 1)], "rows": rows,
            "n_rows": n_rows, "shown": shown}


def regions(fid: int) -> dict:
    """The regions to draw on the original: every table (block) and every line of text outside tables, by sheet or
    page. PDF regions carry a box in PDF points (a table's box is the union of its cells'); an Excel region its cell
    range; a scan page has no positions (the OCR reader gives none), so its regions are listed, not drawn."""
    import pypdfium2 as pdfium
    db = _db()
    f = dict(db.execute("select id, name, kind, family from file where id = ?", (fid,)).fetchone())
    sizes = []
    if f["kind"] in ("pdf", "scan") and (path := _original(fid)) and path.exists():
        with PDFIUM:
            doc = pdfium.PdfDocument(str(path))
            sizes = [list(doc[i].get_size()) for i in range(len(doc))]
    boxes = {}
    if f["kind"] == "pdf":
        for bid, bbox in db.execute("select r.block_id, v.bbox from value v join record r on r.id = v.record_id "
                                    "where v.file_id = ? and v.bbox is not null", (fid,)):
            x0, y0, x1, y1 = json.loads(bbox)
            b = boxes.setdefault(bid, [x0, y0, x1, y1])
            b[:] = [min(b[0], x0), min(b[1], y0), max(b[2], x1), max(b[3], y1)]
    sheets = []
    for s in _rows(db.execute("select id, name, page from sheet where file_id = ? order by id", (fid,))):
        s["blocks"] = _rows(db.execute(
            "select b.id, b.ref, b.range, b.kind, (select count(*) from record where block_id = b.id) n_records, "
            "(select count(*) from col where block_id = b.id) n_cols, (select group_concat(header, ' | ') from "
            "(select header from col where block_id = b.id and header is not null limit 4)) heads "
            "from block b where b.sheet_id = ? order by b.id", (s["id"],)))
        for b in s["blocks"]:
            b["bbox"] = boxes.get(b["id"])
        s["texts"] = _rows(db.execute("select id, kind, cell, bbox, substr(text, 1, 60) text from text "
                                      "where sheet_id = ? order by id", (s["id"],)))
        for t in s["texts"]:
            t["bbox"] = json.loads(t["bbox"]) if t["bbox"] else None
        sheets.append(s)
    return {"file": f, "sizes": sizes, "sheets": sheets}


def _chunks_for(db: sqlite3.Connection, where: str, args: tuple) -> list[dict]:
    out = []
    for c in _rows(db.execute(
            f"select c.id, c.kind, c.text, count(*) n_here, (select count(*) from chunk_source x where "
            f"x.chunk_id = c.id) n_all from chunk_source cs join chunk c on c.id = cs.chunk_id where {where} "
            f"group by c.id order by c.id", args)):
        c["kind_label"] = KIND_CHUNK.get(c["kind"], c["kind"])
        out.append(c)
    return out


def _rules_for(db: sqlite3.Connection, fid: int, refs: set) -> list[dict]:
    return [r for r in _rows(db.execute("select id, kind, text, formula, cells, label, status from rule_candidate "
                                        "where file_id = ?", (fid,))) if set(json.loads(r["cells"] or "[]")) & refs]


def region_block(bid: int) -> dict:
    """Where a table's data is kept: the DB rows from file down to each cell, the RAG chunks built from it, the
    keyword index of its cells, and what a person reviews (flags, rule candidates, relations)."""
    from store.db import FTS_VALUES
    db = _db()
    b = dict(db.execute("select * from block where id = ?", (bid,)).fetchone())
    f = dict(db.execute("select id, name, kind from file where id = ?", (b["file_id"],)).fetchone())
    s = dict(db.execute("select id, name, page from sheet where id = ?", (b["sheet_id"],)).fetchone())
    cols = _rows(db.execute("select c.id, c.letter, coalesce(c.header, h.header) header, c.header_from is not null "
                            "inherited, c.value_type, c.n_values from col c left join col h on h.id = c.header_from "
                            "where c.block_id = ? order by c.id", (bid,)))
    rec_kinds = _rows(db.execute("select kind, count(*) n from record where block_id = ? group by kind", (bid,)))
    vals = "select v.id from value v join record r on r.id = v.record_id where r.block_id = ?"
    n_values, n_formula = db.execute(f"select count(*), count(formula) from value where id in ({vals})",
                                     (bid,)).fetchone()
    status = _rows(db.execute(f"select status, count(*) n from value where id in ({vals}) group by status", (bid,)))
    records = _rows(db.execute("select id, row_no, kind, label from record where block_id = ? order by row_no, id "
                               "limit 6", (bid,)))
    sample = _rows(db.execute(
        "select r.id record_id, r.row_no, r.kind row_kind, v.id, v.col_id, v.cell, v.raw, v.norm_type, v.norm, "
        "v.formula, v.status, v.placement from value v join record r on r.id = v.record_id where r.id in "
        "(select value from json_each(?)) order by r.row_no, r.id, v.id", (json.dumps([r["id"] for r in records]),)))
    fields = _rows(db.execute("select id, label, cell, raw from v_field where block_id = ? order by id limit 8", (bid,)))
    n_fields = db.execute("select count(*) from field where block_id = ?", (bid,)).fetchone()[0]
    n_fts = db.execute(f"select count(*) from value where id in ({vals}) and {FTS_VALUES}", (bid,)).fetchone()[0]
    chunks = _chunks_for(db, f"(cs.target = 'block' and cs.target_id = ?) or (cs.target = 'value' and cs.target_id "
                             f"in ({vals}))", (bid, bid))
    flags = _rows(db.execute(
        f"select fl.id, fl.kind, fl.level, fl.reason, fl.status, count(vf.value_id) n_values from flag fl "
        f"left join value_flag vf on vf.flag_id = fl.id where fl.block_id = ? or fl.id in (select flag_id from "
        f"value_flag where value_id in ({vals})) group by fl.id", (bid, bid)))
    cells = {f"{s['name']}!{c}" for (c,) in db.execute(f"select cell from value where id in ({vals})", (bid,))}
    refs = {b["ref"], f"{s['name']}!{b['range']}"}
    rel = _rows(db.execute(
        "select kind, count(*) n from relation where file_id = ? and (from_ref in (select value from json_each(?)) "
        "or to_ref in (select value from json_each(?))) group by kind",
        (f["id"], json.dumps(sorted(refs | cells)), json.dumps(sorted(refs | cells)))))
    marks = db.execute(f"select count(*) from relation where kind = 'mark' and to_ref in "
                       f"(select 'value:' || id from value where id in ({vals}))", (bid,)).fetchone()[0]
    if marks:
        rel.append({"kind": "mark", "n": marks})
    for c in chunks:  # which of the shown cells each chunk was written from
        c["value_ids"] = [v for (v,) in db.execute(
            "select target_id from chunk_source where chunk_id = ? and target = 'value' and target_id in "
            "(select value from json_each(?))", (c["id"], json.dumps([v["id"] for v in sample])))]
    return {"type": "block", "file": f, "sheet": s, "block": b, "cols": cols, "records": records,
            "record_kinds": rec_kinds,
            "n_records": sum(r["n"] for r in rec_kinds), "n_values": n_values, "n_formula": n_formula,
            "status": status, "sample": sample, "fields": fields, "n_fields": n_fields, "n_fts": n_fts,
            "chunks": chunks, "flags": flags, "rules": _rules_for(db, f["id"], cells), "relations": rel}


def region_text(tid: int) -> dict:
    """Where a line of text outside tables is kept: the text row, the chunks holding it, rule candidates and marks."""
    db = _db()
    t = dict(db.execute("select * from text where id = ?", (tid,)).fetchone())
    f = dict(db.execute("select id, name, kind from file where id = ?", (t["file_id"],)).fetchone())
    s = dict(db.execute("select id, name, page from sheet where id = ?", (t["sheet_id"],)).fetchone())
    refs = {f"{s['name']}!{t['cell']}"} if t["cell"] else set()
    marks = db.execute("select count(*) from relation where kind = 'mark' and from_ref = ?", (f"text:{tid}",)).fetchone()[0]
    return {"type": "text", "file": f, "sheet": s, "text": t,
            "chunks": _chunks_for(db, "cs.target = 'text' and cs.target_id = ?", (tid,)),
            "rules": _rules_for(db, f["id"], refs), "relations": [{"kind": "mark", "n": marks}] if marks else []}
