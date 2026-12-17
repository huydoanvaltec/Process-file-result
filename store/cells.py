"""Cell store: what the readers saw, kept as it is, and what search finds it by. Nothing is decided about the file
here: no header rows, no column names, no row kinds. A wrong guess about a table can then never drop a row.

    file    one per workbook, PDF or scan
    cell    every cell the readers gave: its text as shown, its number (Decimal, as text), formula, comment, place
            (Excel sheet!A1, a PDF / scan page and the table's grid address, a PDF bbox) and the flags on it; a
            formula the workbook holds no result for keeps its formula with no value, flagged uncached (nothing is
            recalculated: the values are the ones the file saved)
    region  the areas the tools found: Excel blocks (ks-xlsx-parser), PDF tables (Camelot), scan tables (OCR); the
            Excel cells outside every block are one more region per sheet, a page's text lines one per page
    unit    what search returns: one row of a table region, or the text of a text region cut at line ends; every
            cell is in exactly one unit (check)
    flag    what the readers flagged, for a person to look at

The unit text is the row's cells in order, with the comments on them and the flags that hold them back; a merged
cell's text is repeated on the rows it covers. The region's first rows are not added to it (read them with region()).

    .venv/bin/python -m store.cells build <out.sqlite> <run dir> <excel|pdf|scan|all> [<file name stems>...]
    .venv/bin/python -m store.cells search <db> "<query>" [k]
    .venv/bin/python -m store.cells views <db>      (the views of an older DB made again)
"""

from __future__ import annotations

import json
import re
import sqlite3
import sys
import unicodedata
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path

import numpy as np
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, get_column_letter, range_boundaries

from store.db import inputs
from store.rag import CHUNK_CHARS, POOL, _fts, _word, encode, key, key_terms, rerank

SCHEMA = """
create table file(id integer primary key, name text, kind text, md5 text);
create table region(id integer primary key, file_id int not null references file, sheet text, page int,
                    ref text, range text, kind text, tool text);
create table cell(id integer primary key, file_id int not null references file, region_id int references region,
                  sheet text, page int, addr text, row int, col int, raw text, norm_type text, norm text,
                  formula text, comment text, alt text, bbox text, via_merge text, flags text);
create table unit(id integer primary key, file_id int not null references file, region_id int not null references region,
                  kind text, row int, text text, vec blob);
create table unit_cell(unit_id int not null references unit, cell_id int not null references cell);
create table flag(id integer primary key, file_id int not null references file, sheet text, cells text, kind text,
                  level text, reason text);
create virtual table unit_fts using fts5(key, tokenize='trigram');
create index cell_file on cell(file_id, sheet, addr);
create index cell_region on cell(region_id, row);
create index unit_region on unit(region_id, row);
create index unit_cell_unit on unit_cell(unit_id);
create index unit_cell_cell on unit_cell(cell_id);
"""
# What a person reads in a DB viewer (DBeaver): names instead of ids, and each region laid out as on the sheet (one
# row per row, one column per sheet column A..AZ; quoted names, since AS is a keyword).
GRID = [get_column_letter(i) for i in range(1, 53)]
VIEWS = """
drop view if exists v_cell; drop view if exists v_unit; drop view if exists v_grid; drop view if exists v_flag;
create view v_cell as
select c.id, f.name file, f.kind file_kind, c.sheet, c.page, r.ref region, r.kind region_kind, r.tool, c.addr, c.row,
       c.col, c.raw, c.norm_type, c.norm, c.formula, c.comment, c.alt, c.flags, c.bbox, c.file_id, c.region_id
from cell c join file f on f.id = c.file_id join region r on r.id = c.region_id;
create view v_unit as
select u.id, f.name file, r.sheet, r.ref region, u.kind, u.row, u.text,
       (select count(*) from unit_cell x where x.unit_id = u.id) n_cells, u.file_id, u.region_id
from unit u join file f on f.id = u.file_id join region r on r.id = u.region_id;
create view v_grid as
select f.name file, r.sheet, r.ref region, c.row, """ + ", ".join(
    f"max(case when c.col = {i} then c.raw end) \"{g}\"" for i, g in enumerate(GRID, 1)) + """,
       c.region_id
from cell c join region r on r.id = c.region_id join file f on f.id = c.file_id
group by c.region_id, c.row;
create view v_flag as
select fl.id, f.name file, fl.sheet, fl.cells, fl.kind, fl.level, fl.reason from flag fl join file f on f.id = fl.file_id;
"""
RRF_K = 60  # the usual constant of reciprocal rank fusion (Cormack et al. 2009)
# Option head: the reranker reads a row with its region's first rows, up to this many characters (at least one row),
# so that a row of about 300 characters and its head stay within CHUNK_CHARS; set before measuring.
HEAD_CHARS = 200
NUMBER = re.compile(r"[¥￥]?\s*([+-]?[\d,]*\d(?:\.\d+)?)\s*円?")
MARK = {"struck": "取消線", "hidden": "非表示"}  # how a held-back cell reads in a unit (what the file shows, in words)
# Flags the readers draw from their own guess of a table's header and data rows (ingest.flags: no header row found,
# blocks touching, a text row in a column of numbers). This store makes no such guess, so they are not kept.
SHAPE_FLAGS = {"layout_ambiguous", "type_odd"}


def number(v) -> tuple[str, str | None]:
    """(norm_type, norm): a number as Decimal text, else text."""
    if isinstance(v, bool):
        return "text", None
    if isinstance(v, (int, float)):
        d = Decimal(repr(v))
        return "decimal", format(d.normalize(), "f") if d == d.to_integral_value() else str(d)
    m = NUMBER.fullmatch(str(v).strip())
    if m:
        try:
            return "decimal", str(Decimal(m[1].replace(",", "")))
        except InvalidOperation:
            pass
    return "text", None


def shown(v) -> str:
    t, n = number(v)
    return n if t == "decimal" and isinstance(v, (int, float)) and not isinstance(v, bool) else str(v).strip()


def _cells_of(rng: str) -> list[str]:
    c1, r1, c2, r2 = range_boundaries(rng if ":" in rng else f"{rng}:{rng}")
    return [f"{get_column_letter(c)}{r}" for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def _flags(fl: list[dict]) -> dict:
    """(sheet, address) -> flag kinds."""
    out = defaultdict(list)
    for f in fl:
        for rng in f.get("cells") or []:
            for a in _cells_of(rng):
                if f["kind"] not in out[(f["sheet"], a)]:
                    out[(f["sheet"], a)].append(f["kind"])
    return out


def read_excel(path: Path) -> dict:
    """{sheet: {regions: [(ref, range, kind, tool)], cells: {addr: {...}}}} from the reader's JSON."""
    o = json.loads(path.read_text(encoding="utf-8"))
    s = o["store"]
    formulas = {(c["sheet"], c["cell"]): c["formula"] for c in o["layers"]["cells"]}
    comments = {(sh["name"], n["cell"]): n["text"] for sh in s["sheets"] for n in sh["notes"] if n.get("mark") == "comment"}
    s["flags"] = [f for f in s["flags"] if f["kind"] not in SHAPE_FLAGS]
    flags = _flags(s["flags"])
    hidden_sheets = {sh["name"] for sh in s["sheets"] if sh["state"] != "visible"}
    sheets = {sh["name"]: {"regions": [], "cells": {}} for sh in s["sheets"]}
    for k, v in o["values"].items():
        sheet, addr = k.rsplit("!", 1)
        if str(v).strip() == "":
            continue
        fl = list(flags.get((sheet, addr), [])) + (["hidden"] if sheet in hidden_sheets else [])
        sheets.setdefault(sheet, {"regions": [], "cells": {}})["cells"][addr] = {
            "v": v, "formula": formulas.get((sheet, addr)), "comment": comments.get((sheet, addr)), "flags": fl}
    for c in o["layers"]["cells"]:
        # the flags of the formula cells (error, volatile, circular...) on the cells the file holds
        cell = sheets.get(c["sheet"], {}).get("cells", {}).get(c["cell"])
        if cell is not None:
            cell["flags"] = list(dict.fromkeys(cell["flags"] + c.get("flags", [])))
        # a formula the file holds no result for: the formula alone, flagged uncached
        else:
            fl = list(dict.fromkeys(flags.get((c["sheet"], c["cell"]), []) + c.get("flags", []) + ["uncached"]))
            sheets.setdefault(c["sheet"], {"regions": [], "cells": {}})["cells"][c["cell"]] = {
                "v": "", "formula": c["formula"], "comment": comments.get((c["sheet"], c["cell"])), "flags": fl}
    for (sheet, addr), text in comments.items():  # a comment on an empty cell is still what the file says there
        sheets[sheet]["cells"].setdefault(addr, {"v": "", "formula": None, "comment": text, "flags": []})
    for i, b in enumerate(o["blocks"]):
        sheets[b["sheet"]]["regions"].append((f"{b['sheet']}#{i + 1}", b["range"], "table" if b["kind"] == "bảng"
                                              else "text", "ks-xlsx-parser"))
    merged = {sh: o["merged"].get(sh, []) for sh in sheets}
    return {"name": o["source"], "md5": s["md5"], "sheets": sheets, "merged": merged, "flags": s["flags"]}


def read_pages(paths: list[Path]) -> dict:
    """PDF or scan: each page's grids (the tables' cells as the tools gave them) and text lines."""
    sheets, merged, flags, md5s = {}, {}, [], []
    for p in paths:
        o = json.loads(p.read_text(encoding="utf-8"))
        md5s.append(o["md5"])
        o["flags"] = [f for f in o["flags"] if f["kind"] not in SHAPE_FLAGS]
        fl = _flags(o["flags"])
        readers = {(f["sheet"], c): f["detail"] for f in o["flags"] if f["kind"] == "two_readers" for c in f["cells"]}
        for pg in o["pages"]:
            name = f"p{pg['page']}"
            sh = sheets.setdefault(name, {"regions": [], "cells": {}, "page": pg["page"], "texts": []})
            bbox = {}  # a cell's place on the page, from the table shape the reader built over the same grid
            for b in pg["blocks"]:
                t = b["id"].split("#")[0]
                for r in b.get("records", []):
                    for v in r["values"].values():
                        if (v.get("source") or {}).get("bbox"):
                            bbox[(t, v["cell"])] = v["source"]["bbox"]
                for c in b.get("columns", []):
                    for a, src in zip(c.get("header_cells", []), c.get("header_source", [])):
                        if src.get("bbox"):
                            bbox[(t, a)] = src["bbox"]
            for g in pg.get("grids", []):
                t = g["table"]
                sh["regions"].append((t, None, "table", "camelot" if o["kind"] == "pdf" else "ocr"))
                merged[(name, t)] = g.get("merged", [])
                addrs = set(g["cells"]) | {a for (s, a) in readers if s == t}
                for a in addrs:
                    text = str(g["cells"].get(a) or "").strip()
                    alt = readers.get((t, a))
                    alt = next((x for k, x in alt.items() if k != "camelot" and str(x).strip() != text), None) \
                        if alt else None
                    if not text and not alt:
                        continue
                    sh["cells"][f"{t}!{a}"] = {"v": text or alt, "alt": alt if text else None, "table": t,
                                               "addr": a, "bbox": bbox.get((t, a)), "flags": fl.get((t, a), []),
                                               "formula": None, "comment": None}
            sh["texts"] += [(x["text"], (x.get("source") or {}).get("bbox")) for x in pg["texts"] if x["text"].strip()]
        flags += o["flags"]
    name = paths[0].stem.rsplit("__p", 1)[0] + ".pdf"
    return {"name": name, "md5": ",".join(md5s), "sheets": sheets, "merged": merged, "flags": flags}


def _unit_text(cells: list[dict]) -> str:
    """The row's cells in order; a mark held by every cell of the row is written once at its end."""
    out, notes = [], []
    every = set.intersection(*[{k for k in c["flags"] if k in MARK} for c in cells]) if cells else set()
    for c in cells:
        t = c["raw"] + (f"（{c['alt']}）" if c.get("alt") else "")
        marks = [MARK[k] for k in c["flags"] if k in MARK and k not in every]
        out.append(t + (f"［{'・'.join(marks)}］" if marks else ""))
        if c.get("comment") and not c.get("copy"):
            notes.append(f"コメント {c['addr']}: {c['comment']}")
    row = " | ".join(out) + (f" ［{'・'.join(MARK[k] for k in sorted(every))}］" if every else "")
    return "\n".join([row] + notes)


def load(db: sqlite3.Connection, kind: str, doc: dict) -> None:
    fid = db.execute("insert into file(name, kind, md5) values (?,?,?)", (doc["name"], kind, doc["md5"])).lastrowid
    for f in doc["flags"]:
        db.execute("insert into flag(file_id, sheet, cells, kind, level, reason) values (?,?,?,?,?,?)",
                   (fid, f.get("sheet"), json.dumps(f.get("cells")), f["kind"], f.get("level"), f.get("reason")))
    for sheet, sh in doc["sheets"].items():
        page = sh.get("page")
        # cells by region: Excel by block range (a cell in two blocks goes to the first), PDF / scan by grid
        regions, placed = [], set()
        for ref, rng, rkind, tool in sh["regions"]:
            rid = db.execute("insert into region(file_id, sheet, page, ref, range, kind, tool) values (?,?,?,?,?,?,?)",
                             (fid, sheet, page, ref, rng, rkind, tool)).lastrowid
            if rng:
                c1, r1, c2, r2 = range_boundaries(rng)
                mine = [a for a in sh["cells"] if a not in placed and
                        (lambda col, row: c1 <= column_index_from_string(col) <= c2 and r1 <= row <= r2)(
                            *coordinate_from_string(a))]
            else:
                mine = [a for a in sh["cells"] if a not in placed and sh["cells"][a].get("table") == ref]
            placed.update(mine)
            regions.append((rid, ref, rkind, mine))
        rest = [a for a in sh["cells"] if a not in placed]
        if rest:  # Excel cells no block holds
            rid = db.execute("insert into region(file_id, sheet, page, ref, range, kind, tool) values (?,?,?,?,?,?,?)",
                             (fid, sheet, page, f"{sheet}#rest", None, "text", None)).lastrowid
            regions.append((rid, f"{sheet}#rest", "text", rest))
        for rid, ref, rkind, addrs in regions:
            rows = defaultdict(list)
            for a in addrs:
                c = sh["cells"][a]
                col, row = coordinate_from_string(c.get("addr", a))
                nt, norm = number(c["v"])
                cid = db.execute(
                    "insert into cell(file_id, region_id, sheet, page, addr, row, col, raw, norm_type, norm, formula, "
                    "comment, alt, bbox, flags) values (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (fid, rid, sheet, page, a, row, column_index_from_string(col), shown(c["v"]), nt, norm,
                     c.get("formula"), c.get("comment"), c.get("alt"), json.dumps(c.get("bbox")) if c.get("bbox")
                     else None, json.dumps(c["flags"]) if c["flags"] else None)).lastrowid
                # a formula with no saved result reads as its formula: the row says what the cell computes
                raw = shown(c["v"]) or (c["formula"] if "uncached" in c["flags"] else "")
                rows[row].append({"id": cid, "col": column_index_from_string(col), "raw": raw,
                                  "addr": a, **{k: c.get(k) for k in ("comment", "alt", "flags")}})
            _merge_copies(doc["merged"].get(sheet if kind == "excel" else (sheet, ref), []), rows)
            _units(db, fid, rid, sheet, rkind, rows, doc["name"])
        if sh.get("texts"):  # a page's text lines outside its tables
            rid = db.execute("insert into region(file_id, sheet, page, ref, range, kind, tool) values (?,?,?,?,?,?,?)",
                             (fid, sheet, page, f"{sheet}#text", None, "text", "pdfplumber" if kind == "pdf" else "ocr")
                             ).lastrowid
            rows = {}
            for i, (text, bbox) in enumerate(sh["texts"], 1):
                cid = db.execute("insert into cell(file_id, region_id, sheet, page, addr, row, col, raw, norm_type, "
                                 "norm, bbox) values (?,?,?,?,?,?,?,?,?,?,?)",
                                 (fid, rid, sheet, page, f"{sheet}#text!{i}", i, 1, text, *number(text),
                                  json.dumps(bbox) if bbox else None)).lastrowid
                rows[i] = [{"id": cid, "col": 1, "raw": text, "addr": f"line {i}", "flags": []}]
            _units(db, fid, rid, sheet, "text", rows, doc["name"])


def _merge_copies(ranges: list[str], rows: dict) -> None:
    """A merged cell's text on each row it covers (the file shows it there), pointing at the merged cell."""
    for rng in ranges:
        c1, r1, c2, r2 = range_boundaries(rng)
        top = next((c for c in rows.get(r1, []) if c["col"] == c1), None)
        if top is None or r2 == r1:
            continue
        for r in range(r1 + 1, r2 + 1):
            if r in rows and not any(c["col"] == c1 for c in rows[r]):
                rows[r].append({**top, "copy": True})


def _units(db, fid, rid, sheet, rkind, rows, name) -> None:
    """A table region gives a unit per row; a text region its rows run together, cut at row ends at CHUNK_CHARS."""
    head = f"{name} / {sheet}"
    ordered = [(r, sorted(cs, key=lambda c: c["col"])) for r, cs in sorted(rows.items())]
    if rkind == "table":
        groups = [[x] for x in ordered]
    else:
        groups, cur = [], []
        for r, cs in ordered:
            if cur and sum(len(_unit_text(c)) + 1 for _, c in cur) + len(_unit_text(cs)) > CHUNK_CHARS:
                groups.append(cur)
                cur = []
            cur.append((r, cs))
        groups += [cur] if cur else []
    for g in groups:
        text = head + "\n" + "\n".join(_unit_text(cs) for _, cs in g)
        uid = db.execute("insert into unit(file_id, region_id, kind, row, text) values (?,?,?,?,?)",
                         (fid, rid, "row" if rkind == "table" else "text", g[0][0], text)).lastrowid
        db.executemany("insert into unit_cell(unit_id, cell_id) values (?,?)",
                       [(uid, c["id"]) for _, cs in g for c in cs if not c.get("copy")])
        db.execute("insert into unit_fts(rowid, key) values (?,?)", (uid, key(text)))


def _inputs(run_dir: Path, kinds: set[str], only: set[str] | None):
    return [(k, f, p) for k, f, p in inputs(run_dir) if k in kinds and (not only or f in only)]


def build(out: Path, run_dir: Path, kinds: set[str], only: set[str] | None = None) -> sqlite3.Connection:
    out.unlink(missing_ok=True)
    db = sqlite3.connect(out)
    db.executescript(SCHEMA + VIEWS)
    for kind, family, paths in _inputs(run_dir, kinds, only):
        load(db, kind, read_excel(paths[0]) if kind == "excel" else read_pages(paths))
    rows = db.execute("select id, text from unit order by id").fetchall()
    for i in range(0, len(rows), 16):
        part = rows[i:i + 16]
        for (uid, _), vec in zip(part, encode([t for _, t in part])):
            db.execute("update unit set vec = ? where id = ?", (vec.tobytes(), uid))
    db.commit()
    return db


def check(db: sqlite3.Connection, run_dir: Path, kinds: set[str], only: set[str] | None = None) -> dict:
    """Every cell the readers gave is in the DB, every stored cell is in exactly one unit."""
    given = 0
    for kind, family, paths in _inputs(run_dir, kinds, only):
        doc = read_excel(paths[0]) if kind == "excel" else read_pages(paths)
        given += sum(len(sh["cells"]) + len(sh.get("texts", [])) for sh in doc["sheets"].values())
    per = dict(db.execute("select n, count(*) from (select c.id, count(u.unit_id) n from cell c left join unit_cell u "
                          "on u.cell_id = c.id group by c.id) group by n").fetchall())
    return {"cells_given": given, "cells_stored": db.execute("select count(*) from cell").fetchone()[0],
            "cells_in_one_unit": per.get(1, 0), "cells_in_no_unit": per.get(0, 0),
            "cells_in_several_units": sum(v for k, v in per.items() if k > 1),
            "units": db.execute("select count(*) from unit").fetchone()[0],
            "regions": db.execute("select count(*) from region").fetchone()[0]}


# --- search ------------------------------------------------------------------------------------------------------------
def _head(db: sqlite3.Connection, uid: int) -> str:
    """A table row's region's first rows as stored (not the row itself), up to HEAD_CHARS: what the reranker reads
    above the row with option head. Nothing is said to be a header."""
    rid, kind, row = db.execute("select region_id, kind, row from unit where id = ?", (uid,)).fetchone()
    if kind != "row":
        return ""
    out = []
    for (text,) in db.execute("select text from unit where region_id = ? and row < ? order by row", (rid, row)):
        line = text.split("\n")[1]
        if out and sum(len(x) + 1 for x in out) + len(line) > HEAD_CHARS:
            break
        out.append(line)
    return "\n".join(out)


def search(db: sqlite3.Connection, query: str, k: int = 10, group: bool = False, head: bool = False,
           trace: dict | None = None) -> list[dict]:
    """Units by their words in key() form (trigram index) and by vector, merged by reciprocal rank, the first POOL
    ordered by the reranker. group: one result per region, carrying its matched rows while they fit in CHUNK_CHARS;
    head: the reranker reads each row under its region's first rows (_head). trace: a dict that receives each step's
    ranked units (words, fts, like, vector, merged, rerank) for a screen to show; the result is the same."""
    trace = {} if trace is None else trace
    q = unicodedata.normalize("NFKC", query)
    score = defaultdict(float)
    ids, mat = [], []
    for uid, vec in db.execute("select id, vec from unit where vec is not null"):
        ids.append(uid)
        mat.append(np.frombuffer(vec, dtype=np.float32))
    try:
        sims = np.vstack(mat) @ encode([q])[0]
        for rank, j in enumerate(np.argsort(-sims)[:POOL]):
            score[ids[j]] += 1 / (RRF_K + rank)
            trace.setdefault("vector", []).append((ids[j], float(sims[j])))
    except OSError as e:  # the embedding service is down: words still find units
        print("vector search skipped:", e, file=sys.stderr)
    words, short = key_terms(query)
    trace.update(key=key(query), words=words, short=short)
    if words:
        for rank, (uid,) in enumerate(db.execute("select rowid from unit_fts where unit_fts match ? order by rank "
                                                 f"limit {POOL}", (_fts(words),))):
            score[uid] += 1 / (RRF_K + rank)
            trace.setdefault("fts", []).append(uid)
    short = [w for w in short if _word(w)]
    if short:
        like = " or ".join(["key like ?"] * len(short))
        for rank, (uid,) in enumerate(db.execute(f"select rowid from unit_fts where {like} limit {POOL}",
                                                 [f"%{w}%" for w in short])):
            score[uid] += 1 / (RRF_K + rank)
            trace.setdefault("like", []).append(uid)
    order = sorted(score, key=score.get, reverse=True)
    pool = order[:POOL]
    trace["merged"] = [(u, score[u]) for u in pool]
    if pool:
        text = dict(db.execute(f"select id, text from unit where id in ({','.join('?' * len(pool))})", pool))
        try:
            if head:  # file / sheet, the region's first rows, then the row
                text = {u: t.split("\n", 1)[0] + "\n" + _head(db, u) + "\n" + t.split("\n", 1)[1] if _head(db, u)
                        else t for u, t in text.items()}
            got = rerank(q, [text[u][:2000] for u in pool])
            order = [u for _, u in sorted(zip(got, pool), key=lambda t: -t[0])] + order[POOL:]
            trace["rerank"] = sorted(((u, float(g)) for g, u in zip(got, pool)), key=lambda t: -t[1])
        except OSError as e:  # the reranker is down: the merged order stands
            print("rerank skipped:", e, file=sys.stderr)
    if not group:
        return [result(db, [u]) for u in order[:k]]
    groups, by_region = [], {}
    for u in order:
        r = db.execute("select region_id from unit where id = ?", (u,)).fetchone()[0]
        if r not in by_region:
            if len(groups) == k:
                continue
            by_region[r] = [u]
            groups.append(by_region[r])
        else:
            by_region[r].append(u)
    out = []
    for g in groups:
        shown = [g[0]]
        for u in g[1:]:
            if len(result(db, shown + [u])["text"]) > CHUNK_CHARS:
                break
            shown.append(u)
        out.append(result(db, shown))
    return out


def result(db: sqlite3.Connection, units: list[int]) -> dict:
    """Units of one region as one result: their text and the cells they cover."""
    ph = ",".join("?" * len(units))
    rows = db.execute(f"select u.id, u.text, u.region_id, f.name from unit u join file f on f.id = u.file_id "
                      f"where u.id in ({ph})", units).fetchall()
    rows.sort(key=lambda r: units.index(r[0]))
    head = rows[0][1].split("\n", 1)[0]
    text = "\n".join([head] + [r[1].split("\n", 1)[1] for r in rows])
    cells = [dict(zip(("id", "file", "sheet", "cell", "raw", "norm_type", "norm", "comment"), c)) for c in db.execute(
        f"select c.id, f.name, c.sheet, c.addr, c.raw, c.norm_type, c.norm, c.comment from unit_cell uc join cell c "
        f"on c.id = uc.cell_id join file f on f.id = c.file_id where uc.unit_id in ({ph})", units)]
    return {"units": units, "region": rows[0][2], "file": rows[0][3], "text": text, "cells": cells}


# --- what the answering step reads ---------------------------------------------------------------------------------------
def region(db: sqlite3.Connection, rid: int, start: int = 0, n: int = 200) -> list[dict]:
    """A region's rows as stored, from its first row, with every cell's address, number and flags."""
    out = defaultdict(list)
    for row, addr, raw, nt, norm, comment, flags in db.execute(
            "select row, addr, raw, norm_type, norm, comment, flags from cell where region_id = ? order by row, col",
            (rid,)):
        out[row].append({"addr": addr, "raw": raw, "norm": norm if nt == "decimal" else None, "comment": comment,
                         "flags": json.loads(flags) if flags else []})
    return [{"row": r, "cells": cs} for r, cs in sorted(out.items())][start:start + n]


def rows(db: sqlite3.Connection, rid: int, col: int, op: str, value: str) -> dict:
    """The rows of a region whose cell in column col compares to value (Decimal); the rows whose cell there is not a
    number are counted, not guessed."""
    ops = {"<": lambda a, b: a < b, "<=": lambda a, b: a <= b, ">": lambda a, b: a > b, ">=": lambda a, b: a >= b,
           "=": lambda a, b: a == b}
    hit, not_number = [], 0
    for row, nt, norm in db.execute("select row, norm_type, norm from cell where region_id = ? and col = ?", (rid, col)):
        if nt != "decimal":
            not_number += 1
        elif ops[op](Decimal(norm), Decimal(value)):
            hit.append(row)
    return {"rows": [r for r in region(db, rid) if r["row"] in hit], "not_number": not_number}


def main(args: list[str]) -> None:
    if args[0] == "build":
        kinds = {"excel", "pdf", "scan"} if args[3] == "all" else {args[3]}
        only = set(args[4:]) or None
        db = build(Path(args[1]), Path(args[2]), kinds, only)
        res = check(db, Path(args[2]), kinds, only)
        print(json.dumps(res, ensure_ascii=False, indent=1))
        Path(args[1]).with_suffix(".check.json").write_text(json.dumps(res, indent=1), encoding="utf-8")
    elif args[0] == "views":
        sqlite3.connect(args[1]).executescript(VIEWS)
    elif args[0] == "search":
        db = sqlite3.connect(args[1])
        for r in search(db, args[2], int(args[3]) if len(args) > 3 else 5, group=True):
            print(f"[{r['region']}] {r['file']}\n{r['text'][:400]}\n")
    else:
        sys.exit(__doc__)


if __name__ == "__main__":
    main(sys.argv[1:])
