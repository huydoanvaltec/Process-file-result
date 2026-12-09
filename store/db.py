"""D10 storage: the common table shape that the Excel, PDF and scan readers give (store.load, ingest.pdf_store,
ingest.scan_store) loaded into one SQLite database, laid out as docs/mo_hinh_du_lieu.md. No reading here and no
LLM: every row comes from a reader's output, with its source.

    file ─ sheet (an Excel sheet or a PDF / scan page) ─ block ─ col / record ─ value
    text      titles, lines, captions and notes outside the tables (with the formula of a formula cell)
    field     label -> value pairs of the tables without a header row (a quote's head, a settings sheet)
    flag      what the readers, the recalculation and the load flagged, for a person to look at;
              value_flag links each flag to the values it holds back
    relation  Excel cell → cells it reads, total trees, table → table, table continued on the next page, note → the
              cells carrying its mark (※)
    rule_candidate   what a person may turn into a rule (formulas with conditions or rounding, notes); never run
    decision  what a person decided on a flag or a rule candidate (kept in <db>.decisions.json, applied on rebuild)
    chunk     what goes to RAG (store.rag builds and embeds them); value_fts finds words and codes inside cells
    v_value, v_total, v_formula, v_field, v_flag   the same rows with names instead of ids, for a person or an agent
    (an agent reads them through store.doc: one document per file, find, read)

Two things a value says, kept apart:
    status     whether its text was read right: certain (Excel cell, PDF text layer), inferred (OCR: at most this),
               uncertain (a blocking flag: hidden, struck, uncached, a stale or error formula result), approved /
               rejected (a person decided)
    placement  whether its column is known: header (the table's own header), header_prev_page (the header of the
               table it continues on the previous page), no_header, no_column
A certain value with no_header is a number read right whose meaning the table does not say.

    .venv/bin/python -m store.db <out.sqlite> <run dir> [<source dir>]
        run dir as bench.run_d10 writes it (three/{excel,pdf,scan}); source dir: the original workbooks, read for
        their print areas only
    .venv/bin/python -m store.db add <db> <run dir> [<source dir>]      new files into a DB (new version: old kept)
    .venv/bin/python -m store.db remove <db> <file name or id>          a file and everything built from it
    .venv/bin/python -m store.db decide <db> flag <id> ok|wrong [note]
    .venv/bin/python -m store.db decide <db> rule <id> approve|reject [note]
"""

from __future__ import annotations

import datetime as dt
import json
import re
import sqlite3
import subprocess
import sys
import threading
import unicodedata
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from importlib import metadata
from pathlib import Path

from ingest.excel import NOTE_MARK, NOTE_START, formula_shape

ROOT = Path(__file__).resolve().parent.parent

SCHEMA = """
create table run(id integer primary key, at text, code text, tools text, embed_model text);
create table file(id integer primary key, run_id int references run, name text, md5 text, kind text, family text,
                  reader text, replaced_by int references file, rag_stale int default 0, extra text);
create table sheet(id integer primary key, file_id int not null references file, name text, page int, state text,
                   print_area text, extra text);
create table block(id integer primary key, file_id int not null references file, sheet_id int not null references sheet,
                   ref text, range text, kind text, header_rows text, extra text);
create table col(id integer primary key, block_id int not null references block, letter text, header text,
                 header_cells text, header_formulas text, value_type text, n_values int,
                 header_from int references col, extra text);
create table merge(id integer primary key, file_id int not null references file, sheet_id int references sheet,
                   grid text, range text);
create table record(id integer primary key, block_id int not null references block, row_no int, kind text,
                    label text, hidden int, struck int);
create table value(id integer primary key, file_id int not null references file, sheet_id int not null references sheet,
                   record_id int not null references record, col_id int references col, cell text, raw text,
                   norm_type text, norm text, unit text, qualifier text, formula text, recalculated text,
                   status text, read_status text, placement text, page int, bbox text, at text, via_merge int, flags text, comment text,
                   extra text);
create table text(id integer primary key, file_id int not null references file, sheet_id int references sheet,
                  kind text, cell text, page int, bbox text, text text, formula text, recalculated text, mark text,
                  block_ref text);
create table flag(id integer primary key, file_id int not null references file, code text,
                  sheet_id int references sheet, block_id int references block, ref text, kind text, level text,
                  cells text, reason text, detail text, status text default 'open');
create table value_flag(value_id int not null references value, flag_id int not null references flag,
                        primary key (value_id, flag_id)) without rowid;
create table relation(id integer primary key, file_id int not null references file, kind text, from_ref text,
                      to_ref text);
create table rule_candidate(id integer primary key, file_id int not null references file, kind text, text text,
                            formula text, cells text, label text, status text default 'chờ duyệt');
create table field(id integer primary key, file_id int not null references file, block_id int not null references block,
                   record_id int not null references record, label text, label_id int references value,
                   value_id int not null references value, value_to_id int references value);
create table decision(id integer primary key, md5 text, target text, locator text, action text, note text,
                      by text, at text, applied_to int);
create table chunk(id integer primary key, file_id int references file, kind text, text text, vec blob);
create table chunk_source(chunk_id int not null references chunk, target text, target_id int);
create virtual table chunk_fts using fts5(text, content='chunk', content_rowid='id', tokenize='trigram');
create virtual table value_fts using fts5(raw, content='value', content_rowid='id', tokenize='trigram');
create index sheet_file on sheet(file_id);
create index block_file on block(file_id);
create index block_sheet on block(sheet_id);
create index col_block on col(block_id);
create index record_block on record(block_id);
create index value_record on value(record_id);
create index value_file on value(file_id);
create index value_sheet_cell on value(sheet_id, cell);
create index value_col on value(col_id);
create index text_file on text(file_id);
create index text_sheet_cell on text(sheet_id, cell);
create index merge_sheet on merge(sheet_id);
create index flag_file on flag(file_id);
create index value_flag_flag on value_flag(flag_id);
create index relation_file on relation(file_id, kind);
create index relation_to on relation(to_ref, kind);
create index rule_candidate_file on rule_candidate(file_id);
create index chunk_file on chunk(file_id);
create index field_file on field(file_id, label);
create index chunk_source_chunk on chunk_source(chunk_id);
create index chunk_source_target on chunk_source(target, target_id);
""" + """
-- What a person or an agent reads: names instead of ids. `header` falls back to the header of the table this one
-- continues on the previous page (placement 'header_prev_page'); `flags` are the kinds of every flag on the value,
-- `block_flags` those on its whole table (no header row found, two tables touching), `mark_notes` the notes whose mark
-- (※, ※1) the value carries.
create view v_value as
select v.id, f.name file, f.kind file_kind, f.replaced_by is null file_current, s.name sheet, s.page, b.ref block, b.range block_range, r.row_no,
       r.kind row_kind, r.label row_label, c.letter col, coalesce(c.header, h.header) header, v.placement, v.cell,
       v.at, v.via_merge,
       v.raw, v.norm_type, v.norm, v.unit, v.qualifier, v.formula, v.recalculated, v.status, v.bbox, v.comment,
       (select group_concat(fl.kind, ',') from value_flag vf join flag fl on fl.id = vf.flag_id
        where vf.value_id = v.id) flags,
       (select group_concat(fl.kind, ',') from flag fl where fl.block_id = r.block_id
        and not exists (select 1 from value_flag x where x.flag_id = fl.id)) block_flags,
       (select group_concat(coalesce(t.text, nv.raw), ' / ') from relation m
        left join text t on t.id = case when m.from_ref like 'text:%' then cast(substr(m.from_ref, 6) as int) end
        left join value nv on nv.id = case when m.from_ref like 'value:%' then cast(substr(m.from_ref, 7) as int) end
        where m.kind = 'mark' and m.to_ref = 'value:' || v.id) mark_notes,
       v.file_id, v.sheet_id, r.block_id, v.record_id, v.col_id
from value v join file f on f.id = v.file_id join sheet s on s.id = v.sheet_id join record r on r.id = v.record_id
join block b on b.id = r.block_id left join col c on c.id = v.col_id left join col h on h.id = c.header_from;

-- Total and summary rows (小計, 合計, 消費税, 総合計...) with their numbers: what a quote or invoice adds up to.
create view v_total as
select * from v_value where row_kind in ('total', 'summary') and norm_type in ('decimal', 'percent');

-- Every formula of the workbooks, in a table or not, with the saved result and LibreOffice's recalculation.
create view v_formula as
select f.name file, s.name sheet, v.cell, v.formula, v.raw saved, v.recalculated, v.status, 'value' target, v.id
from value v join file f on f.id = v.file_id join sheet s on s.id = v.sheet_id where v.formula is not null
union all
select f.name, s.name, t.cell, t.formula, t.text, t.recalculated, null, 'text', t.id
from text t join file f on f.id = t.file_id join sheet s on s.id = t.sheet_id where t.formula is not null
union all
select f.name, s.name, h.key, h.value, null, null, null, 'header', c.id
from col c join block b on b.id = c.block_id join file f on f.id = b.file_id join sheet s on s.id = b.sheet_id,
json_each(c.header_formulas) h where c.header_formulas is not null;

-- Label -> value pairs of the tables that have no header row (a quote's or invoice's head: its number, customer and
-- date; a settings sheet: a tax rate; totals beside their label): what a header would name, read from the row itself.
create view v_field as
select fd.id, f.name file, f.kind file_kind, f.replaced_by is null file_current, s.name sheet, s.page, b.ref block,
       fd.label, v.cell, v.raw, v.norm_type, v.norm, v.unit, v.status, t.raw raw_to, t.norm norm_to,
       fd.file_id, fd.block_id, fd.record_id, fd.value_id
from field fd join file f on f.id = fd.file_id join block b on b.id = fd.block_id join sheet s on s.id = b.sheet_id
join value v on v.id = fd.value_id left join value t on t.id = fd.value_to_id;

-- Flags with where they are, how many values they hold back and how many of those are on total rows: a person
-- reviewing goes through blocking flags on totals first (order by level = 'block' desc, n_total desc).
create view v_flag as
select fl.id, f.name file, f.kind file_kind, s.name sheet, b.range block_range, fl.kind, fl.level, fl.status,
       fl.cells, fl.reason, (select count(*) from value_flag vf where vf.flag_id = fl.id) n_values,
       (select count(*) from value_flag vf join value v on v.id = vf.value_id join record r on r.id = v.record_id
        where vf.flag_id = fl.id and r.kind in ('total', 'summary')) n_total, fl.file_id
from flag fl join file f on f.id = fl.file_id left join sheet s on s.id = fl.sheet_id
left join block b on b.id = fl.block_id;
"""
# The tables laid out as on the sheet: one row per table row, one column per sheet column A..AZ, the header row first.
# Filter on file and sheet to see a sheet's tables. n_unsure counts cells not read for certain.
GRID = [chr(65 + i) for i in range(26)] + ["A" + chr(65 + i) for i in range(26)]
SCHEMA += """
create view v_table as
select file, sheet, block, row_no, row_kind, {cols}, n_unsure from (
  select f.name file, s.name sheet, b.range block, b.id block_id, -1 ord, null row_no, 'header' row_kind,
         {head}, null n_unsure
  from block b join sheet s on s.id = b.sheet_id join file f on f.id = b.file_id
  join col c on c.block_id = b.id left join col h on h.id = c.header_from
  group by b.id having count(coalesce(c.header, h.header)) > 0
  union all
  select f.name, s.name, b.range, b.id, r.row_no, r.row_no, r.kind, {cells},
         sum(v.status not in ('certain', 'approved'))
  from record r join block b on b.id = r.block_id join sheet s on s.id = b.sheet_id join file f on f.id = b.file_id
  join value v on v.record_id = r.id left join col c on c.id = v.col_id
  group by r.id)
order by block_id, ord;
""".format(cols=", ".join(f'"{x}"' for x in GRID),
           head=", ".join(f"max(case when c.letter = '{x}' then coalesce(c.header, h.header) end) \"{x}\"" for x in GRID),
           cells=", ".join(f"max(case when c.letter = '{x}' then case when v.norm_type = 'date' then v.norm "
                           f"else v.raw end end) \"{x}\"" for x in GRID))

READERS = {"excel": "python-calamine, openpyxl, ks-xlsx-parser, LibreOffice",
           "pdf": "pdf_classify, Camelot, pdfplumber",
           "scan": "pdf_classify, OvisOCR3 (LocalAI)"}
# Excel functions that decide or round: a formula using one holds a condition someone wrote (a discount from N days,
# rounding down the tax), the kind of thing a person writes as a rule. Excel's own vocabulary, the same in any trade.
RULE_FUNCS = {"IF", "IFS", "SWITCH", "CHOOSE", "ROUND", "ROUNDDOWN", "ROUNDUP", "INT", "TRUNC", "FLOOR", "CEILING",
              "MROUND", "MIN", "MAX"}
FUNC = re.compile(r"\b([A-Z][A-Z0-9.]*)\(")
SHEET_REF = re.compile(r"(?:'[^']+'|[^\s'!=(),+\-*/&<>:;^]+)!")  # 'No.001'! or 集計! before a cell


def tools() -> dict:
    from ingest.formula_layers import PKGS  # python-calamine and ks-xlsx-parser are unpacked there, not installed
    out = {}
    for p in ("python-calamine", "openpyxl", "ks-xlsx-parser", "camelot-py", "pdfplumber", "pypdfium2"):
        found = [d.version for d in metadata.distributions(path=[str(PKGS / "calamine"), str(PKGS / "ks_xlsx_parser")])
                 if d.metadata["Name"] == p]
        try:
            out[p] = found[0] if found else metadata.version(p)
        except metadata.PackageNotFoundError:
            out[p] = None
    out["ocr"] = "OvisOCR3 on vLLM, LocalAI image reading, 200 dpi"
    return out


def code_version() -> str:
    head = subprocess.run(["git", "rev-parse", "--short", "HEAD"], cwd=ROOT, capture_output=True, text=True).stdout
    dirty = subprocess.run(["git", "status", "--porcelain", "--untracked-files=no"], cwd=ROOT, capture_output=True,
                           text=True).stdout
    return head.strip() + ("+uncommitted" if dirty.strip() else "")


def inputs(run_dir: Path) -> list[tuple[str, str, list[Path]]]:
    """(kind, family, json files) per file: one per workbook, one per PDF, one per scan (its pages merged)."""
    three = run_dir / "three"
    out = []
    for p in sorted((three / "excel").glob("*.json")):
        out.append(("excel", p.stem, [p]))
    for p in sorted((three / "pdf").glob("*.json")):
        out.append(("pdf", p.stem, [p]))
    scans = defaultdict(list)
    for p in sorted((three / "scan").glob("*__p*.json")):
        scans[p.stem.rsplit("__p", 1)[0]].append(p)
    for stem, pages in sorted(scans.items()):
        out.append(("scan", stem.removesuffix("_scan"), sorted(pages, key=lambda p: int(p.stem.rsplit("__p", 1)[1]))))
    return out


def read_doc(kind: str, paths: list[Path]) -> dict:
    """One file as {name, md5, sheets: [{name, page, state, blocks, texts, notes}], flags, excel extras}."""
    if kind == "excel":
        o = json.loads(paths[0].read_text(encoding="utf-8"))
        s = o["store"]
        return {"name": o["source"], "md5": s["md5"],
                "sheets": [dict(sh, page=None, merged=o["merged"].get(sh["name"], []), scope=0) for sh in s["sheets"]],
                "flags": [dict(f, scope=0) for f in s["flags"]], "recalculated": o["recalculated"],
                "relations": o["relations"], "values": o["values"],
                # every formula cell, in a table or not, with what LibreOffice's recalculation found about it
                "formulas": {(c["sheet"], c["cell"]): c for c in o["layers"]["cells"]},
                "extra": {"defined_names": s.get("defined_names")}}
    sheets, flags, md5s = [], [], []
    # a scan's pages were read one by one: each page's JSON numbers its flags from F1, so a value's flag codes are
    # looked up in its own page's flags (scope)
    for scope, p in enumerate(paths):
        o = json.loads(p.read_text(encoding="utf-8"))
        md5s.append(o["md5"])
        for pg in o["pages"]:
            sheets.append({"name": f"p{pg['page']}", "page": pg["page"], "state": "visible", "blocks": pg["blocks"],
                           "texts": pg["texts"], "notes": [], "grids": pg.get("grids", []), "scope": scope,
                           "merged": [(g["table"], m) for g in pg.get("grids", []) for m in g.get("merged", [])]})
        flags += [dict(f, scope=scope) for f in o["flags"]]
    name = paths[0].stem.rsplit("__p", 1)[0] + ".pdf"
    # a scan's pages were read one by one (one PDF each); the file is kept by its pages' md5s
    return {"name": name, "md5": md5s[0] if len(md5s) == 1 else ",".join(md5s), "sheets": sheets, "flags": flags}


# What each object of the readers' JSON keeps in its own columns; any other key goes to `extra` as JSON, so the DB
# holds every field the readers wrote (check() rebuilds each value from the DB and compares it with the JSON).
OWN = {"value": {"cell", "raw", "norm_type", "norm", "unit", "qualifier", "formula", "status", "source", "at",
                 "via_merge", "flags", "comment"},
       "block": {"id", "range", "kind", "header_rows", "captions", "columns", "records"},
       "col": {"letter", "header", "header_cells", "value_type"},
       "sheet": {"name", "page", "state", "blocks", "texts", "notes", "grids", "scope"}}


def _extra(kind: str, o: dict) -> str | None:
    rest = {k: v for k, v in o.items() if k not in OWN[kind]}
    return json.dumps(rest, ensure_ascii=False, default=str) if rest else None


def _bbox(src: dict | None) -> str | None:
    return json.dumps(src["bbox"]) if src and src.get("bbox") else None


# What LibreOffice's recalculation says about a formula cell (ingest.formula_layers), kept as flags on the cell.
# stale and error hold the value back: the saved result is not what the formula gives now (the file was changed and
# not recalculated) or is an error, so a total read from it is not to be used until someone looks.
LAYER_FLAGS = {"stale": ("stale", "block", "the saved result differs from the recalculation: the file was not "
                                           "recalculated after a change"),
               "error": ("formula_error", "block", "the formula's result is an error"),
               "indirect": ("indirect", "warn", "the formula reads cells chosen when it runs (INDIRECT / OFFSET): "
                                                "the cells it reads are not known")}
HOLD = {"stale", "error"}


def db_status(kind: str, status: str | None, layer_flags: list) -> str | None:
    """The status a value gets in the DB: OCR values at most inferred, a formula whose result is stale or an error
    uncertain."""
    if kind == "scan" and status == "certain":
        status = "inferred"
    if HOLD & set(layer_flags):
        status = "uncertain"
    return status


def _label(values: dict) -> str | None:
    """A row's label: its leftmost non-empty text (小計, a discount line, a product name)."""
    texts = [(len(k), k, v["raw"]) for k, v in values.items()
             if v.get("norm_type") == "text" and str(v.get("raw") or "").strip()]
    return " ".join(str(min(texts)[2]).split()) if texts else None


def load_file(db: sqlite3.Connection, run_id: int, kind: str, family: str, doc: dict,
              print_areas: dict | None = None) -> int:
    fid = db.execute("insert into file(run_id, name, md5, kind, family, reader, extra) values (?,?,?,?,?,?,?)",
                     (run_id, doc["name"], doc["md5"], kind, family, READERS[kind],
                      json.dumps(doc.get("extra"), ensure_ascii=False) if doc.get("extra") else None)).lastrowid
    recalc = doc.get("recalculated", {})
    formulas = doc.get("formulas", {})
    print_areas = print_areas or {}
    by_code = {}  # (scope, flag code) -> value ids that carry it
    for sh in doc["sheets"]:
        sid = db.execute("insert into sheet(file_id, name, page, state, print_area, extra) values (?,?,?,?,?,?)",
                         (fid, sh["name"], sh["page"], sh.get("state"), print_areas.get(sh["name"]),
                          _extra("sheet", {k: v for k, v in sh.items() if k != "merged"}))).lastrowid
        for m in sh.get("merged", []):  # Excel: "A6:A13"; PDF / scan: (grid table, "A3:A10") of the reader's grid
            grid, rng = m if isinstance(m, (list, tuple)) else (None, m)
            db.execute("insert into merge(file_id, sheet_id, grid, range) values (?,?,?,?)", (fid, sid, grid, rng))
        for b in sh["blocks"]:
            bid = db.execute("insert into block(file_id, sheet_id, ref, range, kind, header_rows, extra) "
                             "values (?,?,?,?,?,?,?)", (fid, sid, b["id"], b["range"], b["kind"],
                                                        json.dumps(b.get("header_rows")), _extra("block", b))).lastrowid
            n_values = defaultdict(int)
            for r in b.get("records", []):
                for letter in r["values"]:
                    n_values[letter] += 1
            cols = {}
            for c in b.get("columns", []):
                # a header cell can hold a formula too (a date, a title built from another cell)
                hf = {h: formulas[(sh["name"], h)]["formula"] for h in c.get("header_cells", [])
                      if (sh["name"], h) in formulas}
                cols[c["letter"]] = db.execute(
                    "insert into col(block_id, letter, header, header_cells, header_formulas, value_type, n_values, "
                    "extra) values (?,?,?,?,?,?,?,?)",
                    (bid, c["letter"], c.get("header"), json.dumps(c.get("header_cells", []), ensure_ascii=False),
                     json.dumps(hf, ensure_ascii=False) if hf else None, c.get("value_type"), n_values[c["letter"]],
                     _extra("col", c))).lastrowid
            headed = {c["letter"] for c in b.get("columns", []) if c.get("header")}
            for cap in b.get("captions", []):
                db.execute("insert into text(file_id, sheet_id, kind, cell, page, bbox, text, block_ref) "
                           "values (?,?,?,?,?,?,?,?)", (fid, sid, "caption", cap.get("cell"), sh["page"],
                                                        _bbox(cap.get("source")), cap["text"], b["id"]))
            for r in b.get("records", []):
                rid = db.execute("insert into record(block_id, row_no, kind, label, hidden, struck) "
                                 "values (?,?,?,?,?,?)", (bid, r["row"], r["kind"], _label(r["values"]),
                                                          int(bool(r.get("hidden"))),
                                                          int(bool(r.get("struck"))))).lastrowid
                for letter, v in r["values"].items():
                    fx = formulas.get((sh["name"], v["cell"])) if v.get("formula") else None
                    src = v.get("source") or {}
                    # a value spread over a merged range is repeated on each row it covers: `cell` is the merged
                    # range's first cell, `at` the cell of this row
                    vid = db.execute(
                        "insert into value(file_id, sheet_id, record_id, col_id, cell, raw, norm_type, norm, unit, "
                        "qualifier, formula, recalculated, status, placement, page, bbox, at, via_merge, flags, "
                        "comment, extra) values (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                        (fid, sid, rid, cols.get(letter), v["cell"], _text(v.get("raw")), v["norm_type"],
                         v.get("norm"), v.get("unit"), v.get("qualifier"), v.get("formula"),
                         _num(recalc.get(f"{sh['name']}!{v['cell']}")) if v.get("formula") else None,
                         db_status(kind, v.get("status"), fx["flags"] if fx else []),
                         "header" if letter in headed else "no_header" if letter in cols else "no_column",
                         src.get("page", sh["page"]), _bbox(src), v.get("at", v["cell"]),
                         int(bool(v.get("via_merge"))),
                         json.dumps(v["flags"], ensure_ascii=False) if v.get("flags") else None,
                         v.get("comment"), _extra("value", v))).lastrowid
                    for code in v.get("flags") or []:
                        by_code.setdefault((sh["scope"], code), []).append(vid)
        notes = {n["cell"]: n for n in sh.get("notes", [])}
        for t in sh["texts"]:
            n = notes.get(t.get("cell"))
            kind_t = "note" if t.get("block_kind") == "note" or NOTE_START.match(t["text"]) else \
                t.get("block_kind") or t.get("kind") or "text"
            fx = formulas.get((sh["name"], t.get("cell")))
            db.execute("insert into text(file_id, sheet_id, kind, cell, page, bbox, text, formula, recalculated, mark, "
                       "block_ref) values (?,?,?,?,?,?,?,?,?,?,?)",
                       (fid, sid, kind_t, t.get("cell"), (t.get("source") or {}).get("page", sh["page"]),
                        _bbox(t.get("source")), t["text"], fx["formula"] if fx else None,
                        _num(fx["recalculated"]) if fx else None, n.get("mark") if n else None, t.get("block")))
        for n in sh.get("notes", []):
            if n.get("mark") == "comment":  # a cell comment is not in texts (the cell's own value is)
                db.execute("insert into text(file_id, sheet_id, kind, cell, page, text, mark) values (?,?,?,?,?,?,?)",
                           (fid, sid, "comment", n["cell"], None, n["text"], "comment"))
    sheets = dict(db.execute("select name, id from sheet where file_id = ?", (fid,)).fetchall())
    blocks = dict(db.execute("select ref, id from block where file_id = ?", (fid,)).fetchall())
    for f in doc["flags"]:
        ref = f.get("block") or f.get("sheet")
        flag_id = db.execute(
            "insert into flag(file_id, code, sheet_id, block_id, ref, kind, level, cells, reason, detail) "
            "values (?,?,?,?,?,?,?,?,?,?)",
            (fid, f.get("id"), sheets.get(_sheet_of(kind, f)), _block_of(blocks, f), ref, f["kind"],
             f.get("level"), json.dumps(f.get("cells", []), ensure_ascii=False), f.get("reason"),
             json.dumps(f.get("detail"), ensure_ascii=False))).lastrowid
        db.executemany("insert or ignore into value_flag(value_id, flag_id) values (?,?)",
                       [(vid, flag_id) for vid in by_code.get((f["scope"], f.get("id")), [])])
    rel = doc.get("relations")
    if rel:
        rows = [(fid, "reads", a, b) for a, bs in rel.get("refs", {}).items() for b in bs]
        rows += [(fid, "total_of", a, b) for a, b in rel.get("tree_edges", [])]
        rows += [(fid, "table_reads", b, a) for a, b in rel.get("table_edges", [])]
        rows += [(fid, "sheet_reads", b, a) for a, b in rel.get("sheet_edges", [])]
        db.executemany("insert into relation(file_id, kind, from_ref, to_ref) values (?,?,?,?)", rows)
    if kind == "excel":
        unplaced(db, fid, doc)
        layer_flags(db, fid, formulas)
        not_printed(db, fid)
    else:
        continuations(db, fid)
    fields(db, fid)
    marks(db, fid)
    rule_candidates(db, fid)
    db.execute("update value set read_status = status where file_id = ?", (fid,))  # before any person decides
    return fid


def _block_of(blocks: dict, f: dict) -> int | None:
    """The table a reader's flag is on: its block, or for a flag on a PDF grid ('p3.t2') the one block cut from it."""
    if f.get("block"):
        return blocks.get(f["block"])
    cut = [i for ref, i in blocks.items() if f.get("sheet") and ref.startswith(f["sheet"] + "#")]
    return cut[0] if len(cut) == 1 else None


def _sheet_of(kind: str, f: dict) -> str | None:
    """The sheet a reader's flag is on: an Excel sheet name, or the page ('p3') of a PDF / scan grid ('p3.t2')."""
    s = f.get("sheet") or (f.get("block") or "").split("#")[0]
    return s if kind == "excel" else s.split(".")[0] if s else None


def _num(v) -> str | None:
    """LibreOffice's recalculated result as the DB writes numbers: Decimal text (185.0 -> 185), other results as
    text."""
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        s = format(Decimal(repr(v)), "f")
        return s.rstrip("0").rstrip(".") if "." in s else s
    return str(v)


def _flag(db: sqlite3.Connection, fid: int, sheet_id: int | None, kind: str, level: str, cells: list[str],
          reason: str, detail=None, value_ids: list[int] | None = None) -> None:
    """A flag the DB load raises, linked to the values on its cells, or to the given values (on a PDF or scan page
    each table counts its cells from A1: a cell name does not say which table)."""
    flag_id = db.execute("insert into flag(file_id, sheet_id, ref, kind, level, cells, reason, detail) "
                         "values (?,?,(select name from sheet where id = ?),?,?,?,?,?)",
                         (fid, sheet_id, sheet_id, kind, level, json.dumps(cells, ensure_ascii=False), reason,
                          json.dumps(detail, ensure_ascii=False) if detail is not None else None)).lastrowid
    if value_ids is not None:
        db.executemany("insert or ignore into value_flag(value_id, flag_id) values (?,?)",
                       [(v, flag_id) for v in value_ids])
        return
    for c in cells:
        db.execute("insert or ignore into value_flag(value_id, flag_id) select id, ? from value "
                   "where sheet_id = ? and (cell = ? or at = ?)", (flag_id, sheet_id, c, c))


def layer_flags(db: sqlite3.Connection, fid: int, formulas: dict) -> None:
    """stale / formula_error / indirect from the recalculation, one flag per kind and sheet. (uncached is flagged by
    the reader already.)"""
    sheets = dict(db.execute("select name, id from sheet where file_id = ?", (fid,)).fetchall())
    cells = defaultdict(list)
    for (sheet, cell), c in formulas.items():
        for k in c["flags"]:
            if k in LAYER_FLAGS:
                cells[(sheet, k)].append((cell, c))
    for (sheet, k), cs in sorted(cells.items()):
        kind, level, reason = LAYER_FLAGS[k]
        _flag(db, fid, sheets.get(sheet), kind, level, [c for c, _ in cs], reason,
              {c: {"formula": x["formula"], "saved": _num(x["saved"]), "recalculated": _num(x["recalculated"])}
               for c, x in cs})


def print_areas(xlsx: Path) -> dict[str, str]:
    """{sheet: print area} of a workbook (openpyxl; an .xls is first saved as .xlsx by LibreOffice, as the reader
    does)."""
    import tempfile

    from openpyxl import load_workbook

    from bench.d8_arms import as_xlsx
    with tempfile.TemporaryDirectory() as tmp:
        wb = load_workbook(as_xlsx(xlsx, Path(tmp)))
        out = {}
        for ws in wb.worksheets:
            if ws.print_area:
                area = ws.print_area if isinstance(ws.print_area, str) else ",".join(ws.print_area)
                out[ws.title] = ",".join(p.rsplit("!", 1)[-1].replace("$", "") for p in area.split(","))
        return out


def not_printed(db: sqlite3.Connection, fid: int) -> None:
    """Cells outside the print area set on their sheet: a value someone keeps off the printed page (an internal cost,
    a memo, an old price) is still in the file. One flag per sheet; nothing is dropped."""
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string, range_boundaries

    for sid, area in db.execute("select id, print_area from sheet where file_id = ? and print_area is not null",
                                (fid,)).fetchall():
        # a print area of whole columns (A:G) or whole rows (1:40) has no bound on the other side
        boxes = [(x1 or 1, y1 or 1, x2 or 1 << 20, y2 or 1 << 20)
                 for x1, y1, x2, y2 in (range_boundaries(p) for p in area.split(","))]

        def inside(cell):
            col, row = coordinate_from_string(cell.split(":")[0])  # a range is placed by its first cell
            c = column_index_from_string(col)
            return any(x1 <= c <= x2 and y1 <= row <= y2 for x1, y1, x2, y2 in boxes)

        cells = {c for (c,) in db.execute("select at from value where sheet_id = ? union select cell from text "
                                          "where sheet_id = ? and cell is not null", (sid, sid)) if not inside(c)}
        if cells:
            _flag(db, fid, sid, "not_printed", "warn", sorted(cells, key=_cell_key),
                  f"outside the sheet's print area {area}: in the file but not on the printed page")


def _cell_key(cell: str) -> tuple:
    m = re.match(r"([A-Z]+)(\d+)", cell)
    return (int(m[2]), len(m[1]), m[1]) if m else (0, 0, cell)


def continuations(db: sqlite3.Connection, fid: int) -> None:
    """A table that runs on over a page break: the last table of page N and the first of page N+1 with the same number
    of columns, the second printing no header of its own or the same header, are one table (relation 'continues').
    A continuation without header takes the header of the table it continues (col.header_from, placement
    'header_prev_page': inferred from the layout, not read on its page). Values are not moved."""
    pages = defaultdict(list)
    for bid, page, ref in db.execute("select b.id, s.page, b.ref from block b join sheet s on s.id = b.sheet_id "
                                     "where b.file_id = ? and b.kind = 'table' order by s.page, b.id", (fid,)):
        pages[page].append((bid, ref))
    for page in sorted(pages):
        if page + 1 not in pages:
            continue
        (a, a_ref), (b, b_ref) = pages[page][-1], pages[page + 1][0]
        ca = db.execute("select id, header, header_from from col where block_id = ? order by id", (a,)).fetchall()
        cb = db.execute("select id, header from col where block_id = ? order by id", (b,)).fetchall()
        if len(ca) != len(cb) or not ca:
            continue
        own = [h for _, h in cb]
        if any(own) and own != [h for _, h, _ in ca]:
            continue  # a header of its own that differs: another table
        db.execute("insert into relation(file_id, kind, from_ref, to_ref) values (?,?,?,?)",
                   (fid, "continues", a_ref, b_ref))
        if any(own):
            continue
        for (ida, ha, from_a), (idb, _) in zip(ca, cb):
            origin = from_a or (ida if ha else None)
            if origin:
                db.execute("update col set header_from = ? where id = ?", (origin, idb))
                db.execute("update value set placement = 'header_prev_page' where col_id = ?", (idb,))


BARE_MARK = re.compile(r"※(?![\s0-9０-９①-⑳])")


def _marks(text: str) -> set[str]:
    """The note marks a text carries: ※1, ①... as the reader reads them (ingest.excel NOTE_MARK), and a bare ※."""
    t = unicodedata.normalize("NFKC", text)
    return {f"※{m}" for m in NOTE_MARK.findall(t)} | ({"※"} if BARE_MARK.search(t) else set())


def marks(db: sqlite3.Connection, fid: int) -> None:
    """A note that starts with a mark (※1 ..., or a bare ※ ...) explains the table cells carrying the same mark
    (鶏もも肉 2kg※ with "※印は..." under the table): relation 'mark' from the note to each such value of the file.
    Refs are row ids here ('text:12' / 'value:345'): a PDF or scan note has no cell.
    A mark is read on its own sheet or page only. When two notes there start with the same mark (a ※ legend and a
    general ※ line), which one a cell means is not known: no link, a flag mark_ambiguous instead."""
    notes = [(sid, f"text:{i}", t) for i, sid, t in db.execute(
        "select id, sheet_id, text from text where file_id = ? and kind = 'note'", (fid,))]
    notes += [(sid, f"value:{i}", t) for i, sid, t in db.execute(
        "select v.id, v.sheet_id, v.raw from value v join record r on r.id = v.record_id where v.file_id = ? "
        "and r.kind = 'note' and v.norm_type = 'text'", (fid,))]
    by_mark = defaultdict(list)  # (sheet, mark) -> notes
    for sid, ref, t in notes:
        m = NOTE_MARK.match(unicodedata.normalize("NFKC", t.strip()))
        mk = f"※{m[1]}" if m else "※" if t.strip().startswith("※") else None
        if mk:
            by_mark[(sid, mk)].append(ref)
    if not by_mark:
        return
    rows, ambiguous = [], defaultdict(list)
    note_refs = {r for refs in by_mark.values() for r in refs}
    for vid, sid, cell, raw in db.execute("select id, sheet_id, at, raw from value where file_id = ? "
                                          "and raw like '%※%'", (fid,)):
        if f"value:{vid}" in note_refs:
            continue
        for mk in _marks(raw):
            refs = by_mark.get((sid, mk), [])
            if len(refs) == 1:
                rows.append((fid, "mark", refs[0], f"value:{vid}"))
            elif refs:
                ambiguous[(sid, mk)].append((cell, vid))
    db.executemany("insert into relation(file_id, kind, from_ref, to_ref) values (?,?,?,?)", rows)
    for (sid, mk), hits in ambiguous.items():
        _flag(db, fid, sid, "mark_ambiguous", "warn", [c for c, _ in hits],
              f"{len(by_mark[(sid, mk)])} notes on this sheet start with {mk}: which one these cells mean is not known",
              value_ids=[v for _, v in hits])


WORD = re.compile(r"\w")


def _col_key(cell: str) -> tuple:
    m = re.match(r"([A-Z]+)", cell)
    return (len(m[1]), m[1]) if m else (0, cell)


def fields(db: sqlite3.Connection, fid: int) -> None:
    """Label -> value pairs in a table with no header row that is not part of a table running over pages (those are
    data without a printed header, not a form). Left to right along each row: a text cell is a label, the next cell its
    value; a cell of signs only (～, -, /) right after a value links it to the next (期間 4/1 ～ 4/30: value and
    value_to), right after a label it is the label's value (値引 -);
    a text left without a value (a note, an address) is no field. Values are not changed; a field only names them."""
    chained = {r for pair in db.execute("select from_ref, to_ref from relation where file_id = ? and kind = 'continues'",
                                        (fid,)) for r in pair}
    for bid, ref in db.execute("select b.id, b.ref from block b where b.file_id = ? and b.kind = 'table' and not exists "
                               "(select 1 from col c where c.block_id = b.id and c.header is not null)",
                               (fid,)).fetchall():
        if ref in chained:
            continue
        for (rid,) in db.execute("select id from record where block_id = ? order by row_no", (bid,)).fetchall():
            cells = sorted(db.execute("select id, cell, raw, norm_type from value where record_id = ? and raw is not "
                                      "null and trim(raw) != ''", (rid,)).fetchall(), key=lambda x: _col_key(x[1]))
            label, last, linked = None, None, False
            for vid, cell, raw, nt in cells:
                if not WORD.search(raw):
                    later = cells[cells.index((vid, cell, raw, nt)) + 1:]
                    if label is not None and later and later[0][3] != "text":
                        continue  # a sign before the value (御見積金額 | ¥ | 1234000): the value comes next
                    if label is not None:  # a sign as the value itself (値引 | -): the label's value is "-"
                        last = db.execute("insert into field(file_id, block_id, record_id, label, label_id, value_id) "
                                          "values (?,?,?,?,?,?)", (fid, bid, rid, " ".join(label[1].split()),
                                                                   label[0], vid)).lastrowid
                        label, linked = None, False
                    else:  # a sign between two values (4/1 ～ 4/30)
                        linked = last is not None
                    continue
                if label is None and nt != "text":
                    if linked and last is not None:  # the second value of a span
                        db.execute("update field set value_to_id = ? where id = ?", (vid, last))
                    label, linked = None, False
                    continue
                if label is None:
                    label, linked = (vid, raw), False
                    continue
                last = db.execute("insert into field(file_id, block_id, record_id, label, label_id, value_id) "
                                  "values (?,?,?,?,?,?)", (fid, bid, rid, " ".join(label[1].split()), label[0],
                                                           vid)).lastrowid
                label, linked = None, False


def unplaced(db: sqlite3.Connection, fid: int, doc: dict) -> None:
    """A non-empty cell python-calamine reads that the table shape left out (a value under a merged range, which
    Excel does not show) is kept as a text with a flag, so the DB still holds every cell of the file."""
    placed = {(s, c) for s, c in db.execute("select s.name, v.cell from value v join sheet s on s.id = v.sheet_id "
                                            "where v.file_id = ? union select s.name, t.cell from text t join sheet s "
                                            "on s.id = t.sheet_id where t.file_id = ?", (fid, fid))}
    for sh in doc["sheets"]:
        for b in sh["blocks"]:
            placed |= {(sh["name"], c) for col in b.get("columns", []) for c in col.get("header_cells", [])}
    sheets = dict(db.execute("select name, id from sheet where file_id = ?", (fid,)).fetchall())
    for key, v in doc["values"].items():
        sheet, cell = key.rsplit("!", 1)
        if v in (None, "") or (sheet, cell) in placed:
            continue
        db.execute("insert into text(file_id, sheet_id, kind, cell, text) values (?,?,?,?,?)",
                   (fid, sheets.get(sheet), "not_in_table_shape", cell, str(v)))
        db.execute("insert into flag(file_id, ref, kind, level, cells, reason) values (?,?,?,?,?,?)",
                   (fid, sheet, "not_in_table_shape", "warn", json.dumps([cell]),
                    "the cell holds a value that the table shape does not show (under a merged range or outside "
                    "the blocks)"))


def _text(v) -> str | None:
    return None if v is None else str(v)


def rule_candidates(db: sqlite3.Connection, fid: int) -> None:
    """Formulas that decide or round, one per shape and column header (a formula copied down a column, or the same
    formula on 12 quote sheets, is one candidate), and notes and comments, one per text. Code only collects them with their
    cells; a person writes the rule."""
    groups = defaultdict(list)
    q = ("select v.cell, v.formula, s.name, r.id, c.header from value v join sheet s on s.id = v.sheet_id "
         "join record r on r.id = v.record_id left join col c on c.id = v.col_id "
         "where v.file_id = ? and v.formula is not null")
    for cell, formula, sheet, rid, header in db.execute(q, (fid,)).fetchall():
        if not RULE_FUNCS & set(FUNC.findall(formula.upper())):
            continue
        row = int(re.sub(r"[A-Z]+", "", cell))
        groups[(formula_shape(SHEET_REF.sub("", formula), row), header)].append(
            (f"{sheet}!{cell}", formula, _row_label(db, rid, cell)))
    # formula cells outside the tables (a tax or total line written beside a label): labelled by the text to their
    # left on the same row
    for cell, formula, sheet, sid in db.execute("select t.cell, t.formula, s.name, s.id from text t join sheet s "
                                                "on s.id = t.sheet_id where t.file_id = ? and t.formula is not null",
                                                (fid,)).fetchall():
        if not RULE_FUNCS & set(FUNC.findall(formula.upper())):
            continue
        row = int(re.sub(r"[A-Z]+", "", cell))
        groups[(formula_shape(SHEET_REF.sub("", formula), row), None)].append(
            (f"{sheet}!{cell}", formula, _left_label(db, sid, cell)))
    for (shape, header), cells in groups.items():
        rows = {lab for _, _, lab in cells}
        # the row's label says what the formula is when it is the same everywhere (the same discount line on every quote sheet)
        label = " / ".join(x for x in (header, rows.pop() if len(rows) == 1 else None) if x)
        db.execute("insert into rule_candidate(file_id, kind, text, formula, cells, label) values (?,?,?,?,?,?)",
                   (fid, "formula", label or None, cells[0][1],
                    json.dumps([c for c, _, _ in cells], ensure_ascii=False), label or None))
    notes = defaultdict(list)  # the same note printed on 12 quote sheets or 24 pages is one candidate
    # notes outside the tables, comments, and note rows inside a table (a ※ line the table shape kept as a row)
    for kind, cell, page, text, sheet in db.execute(
            "select t.kind, t.cell, t.page, t.text, s.name from text t join sheet s on s.id = t.sheet_id "
            "where t.file_id = ? and t.kind in ('note', 'comment') union all "
            "select 'note', v.cell, v.page, v.raw, s.name from value v join record r on r.id = v.record_id "
            "join sheet s on s.id = v.sheet_id where v.file_id = ? and r.kind = 'note' and v.norm_type = 'text' "
            "and trim(v.raw) != ''", (fid, fid)).fetchall():
        notes[(kind, " ".join(text.split()))].append(f"{sheet}!{cell}" if cell else f"p{page}")
    for (kind, text), cells in notes.items():
        db.execute("insert into rule_candidate(file_id, kind, text, cells) values (?,?,?,?)",
                   (fid, kind, text, json.dumps(cells, ensure_ascii=False)))


def _left_label(db: sqlite3.Connection, sheet_id: int, cell: str) -> str:
    """The nearest text to the left of a cell outside the tables, on the same row."""
    m = re.fullmatch(r"([A-Z]+)(\d+)", cell or "")
    if not m:
        return ""
    col, row = m.groups()
    left = [(len(c), c, t) for c, t in db.execute("select cell, text from text where sheet_id = ? and formula is null "
                                                  "and cell glob ?", (sheet_id, f"[A-Z]*{row}"))
            if re.fullmatch(rf"[A-Z]+{row}", c) and (len(c), c) < (len(cell), cell)]
    return " ".join(max(left)[2].split()) if left else ""


def _row_label(db: sqlite3.Connection, record_id: int, besides: str) -> str:
    """The first text of the row the formula is on (小計, a discount line…), as store.formulas does."""
    for cell, raw in db.execute("select cell, raw from value where record_id = ? and norm_type = 'text' "
                                "order by length(cell), cell", (record_id,)):
        if cell != besides and (raw or "").strip():
            return " ".join(raw.split())
    return ""


# What a person decided on the screen, kept in a JSON file beside the DB and applied again whenever the DB is built:
# a decision names its file by md5 and its target by what it is (flag kind, sheet, cells; rule formula or text, cells),
# never by a row id, so it comes back for the same file under any name and is reported when nothing matches it.
#   flag  ok     the person looked and the value is right: the flag is closed
#   flag  wrong  the value is wrong: its values are rejected
#   rule  approve / reject   a rule candidate (the note says the rule as the person writes it)
# A value is `approved` once every blocking flag on it is closed ok, `rejected` when a flag on it was found wrong.
ACTIONS = {"flag": {"ok", "wrong"}, "rule": {"approve", "reject"}}
DECIDE = threading.Lock()
# What the cell word index holds: text, and numbers too (a product or JAN code is often stored as a number).
FTS_VALUES = "norm_type in ('text', 'decimal') and raw is not null and raw != ''"


def decisions_path(db_path: Path) -> Path:
    return db_path.with_suffix(".decisions.json")


def _locator(db: sqlite3.Connection, target: str, i: int) -> tuple[str, dict]:
    if target == "flag":
        # kind, sheet and cells are not enough: two tables of one page can each flag their own B2
        md5, kind, sheet, ref, cells, reason = db.execute(
            "select f.md5, fl.kind, s.name, fl.ref, fl.cells, fl.reason from flag fl join file f on f.id = fl.file_id "
            "left join sheet s on s.id = fl.sheet_id where fl.id = ?", (i,)).fetchone()
        return md5, {"kind": kind, "sheet": sheet, "ref": ref, "cells": json.loads(cells or "[]"), "reason": reason}
    md5, kind, formula, text, cells = db.execute("select f.md5, r.kind, r.formula, r.text, r.cells from rule_candidate r "
                                                 "join file f on f.id = r.file_id where r.id = ?", (i,)).fetchone()
    return md5, {"kind": kind, "formula": formula, "text": text, "cells": json.loads(cells or "[]")}


def _find(db: sqlite3.Connection, md5: str, target: str, loc: dict) -> list[int]:
    if target == "flag":
        return [i for i, sheet, ref, cells, reason in db.execute(
            "select fl.id, s.name, fl.ref, fl.cells, fl.reason from flag fl join file f on f.id = fl.file_id "
            "left join sheet s on s.id = fl.sheet_id where f.md5 = ? and fl.kind = ?", (md5, loc["kind"]))
            if (sheet, ref, json.loads(cells or "[]"), reason) ==
            (loc["sheet"], loc.get("ref"), loc["cells"], loc.get("reason"))]
    return [i for i, formula, text, cells in db.execute(
        "select r.id, r.formula, r.text, r.cells from rule_candidate r join file f on f.id = r.file_id "
        "where f.md5 = ? and r.kind = ?", (md5, loc["kind"]))
        if (formula, text, json.loads(cells or "[]")) == (loc["formula"], loc["text"], loc["cells"])]


def apply_decision(db: sqlite3.Connection, d: dict) -> int:
    """One decision onto the DB; how many rows it matched."""
    ids = _find(db, d["md5"], d["target"], d["locator"])
    for i in ids:
        if d["target"] == "flag":
            db.execute("update flag set status = ? where id = ?", (d["action"], i))
        else:
            db.execute("update rule_candidate set status = ? where id = ?",
                       ({"approve": "đã duyệt", "reject": "bỏ"}[d["action"]], i))
    db.execute("insert into decision(md5, target, locator, action, note, by, at, applied_to) values (?,?,?,?,?,?,?,?)",
               (d["md5"], d["target"], json.dumps(d["locator"], ensure_ascii=False), d["action"], d.get("note"),
                d.get("by"), d.get("at"), len(ids)))
    if d["target"] == "flag" and ids:
        _decided_status(db, ids)
    return len(ids)


def _decided_status(db: sqlite3.Connection, flag_ids: list[int]) -> None:
    """Each value of these flags again from the status it was read with (read_status) and every decision on its flags,
    so a decision changed (wrong, then ok) leaves no trace of the first."""
    ph = ",".join("?" * len(flag_ids))
    vids = [v for (v,) in db.execute(f"select distinct value_id from value_flag where flag_id in ({ph})", flag_ids)]
    for vid in vids:
        st = [(lvl, s) for lvl, s in db.execute("select fl.level, fl.status from value_flag vf join flag fl "
                                                "on fl.id = vf.flag_id where vf.value_id = ?", (vid,))]
        read = db.execute("select read_status from value where id = ?", (vid,)).fetchone()[0]
        if any(s == "wrong" for _, s in st):
            status = "rejected"
        elif read == "uncertain" and all(s == "ok" for lvl, s in st if lvl == "block"):
            status = "approved"
        else:
            status = read
        db.execute("update value set status = ? where id = ?", (status, vid))


def decide(db_path: Path, target: str, i: int, action: str, note: str | None = None) -> dict:
    """Record a person's decision in the DB and in the decisions file."""
    import getpass

    if action not in ACTIONS.get(target, ()):
        raise SystemExit(f"{target}: one of {sorted(ACTIONS.get(target, ()))}")
    with DECIDE:  # one decision at a time: the screen's server answers on several threads
        db = sqlite3.connect(db_path, timeout=60)
        md5, loc = _locator(db, target, i)
        d = {"md5": md5, "target": target, "locator": loc, "action": action, "note": note, "by": getpass.getuser(),
             "at": dt.datetime.now().isoformat(timespec="seconds")}
        # the DB first: the decisions file only gets what the DB took
        db.execute("delete from decision where md5 = ? and target = ? and locator = ?",
                   (md5, target, json.dumps(loc, ensure_ascii=False)))
        apply_decision(db, d)
        db.commit()
        path = decisions_path(db_path)
        items = json.loads(path.read_text(encoding="utf-8")) if path.exists() else []
        items = [x for x in items if (x["md5"], x["target"], x["locator"]) != (md5, target, loc)] + [d]
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(items, ensure_ascii=False, indent=1), encoding="utf-8")
        tmp.replace(path)
        if target == "flag" and db.execute("select 1 from chunk limit 1").fetchone():
            from store import rag  # a value's status shows in the chunks of its file: those are built again
            fid = db.execute("select file_id from flag where id = ?", (i,)).fetchone()[0]
            d["rag_refreshed"] = rag.refresh_file(db, fid)
            db.commit()
        return d


def build(out: Path, run_dir: Path, src: Path | None = None) -> sqlite3.Connection:
    """`src`: the folder of the original workbooks, for their print areas (not in the readers' JSON); without it no
    cell is flagged not_printed."""
    out.parent.mkdir(parents=True, exist_ok=True)
    out.unlink(missing_ok=True)
    db = sqlite3.connect(out)
    db.execute("pragma foreign_keys = on")
    db.executescript(SCHEMA)
    run_id = db.execute("insert into run(at, code, tools) values (?,?,?)",
                        (dt.datetime.now().isoformat(timespec="seconds"), code_version(),
                         json.dumps(tools()))).lastrowid
    for kind, family, paths in inputs(run_dir):
        doc = read_doc(kind, paths)
        areas = print_areas(src / doc["name"]) if kind == "excel" and src and (src / doc["name"]).exists() else None
        load_file(db, run_id, kind, family, doc, areas)
        print("loaded", kind, family, flush=True)
    # words and codes inside table cells (a product name, a code), searched exactly; RAG cards hold a table's first
    # rows only
    db.execute(f"insert into value_fts(rowid, raw) select id, raw from value where {FTS_VALUES}")
    _apply_decisions(db, out, None)
    db.commit()
    return db


def remove(path: Path, file: str) -> list[int]:
    """A file taken out of the DB (loaded by mistake, or its owner asks): every row of it, its chunks and its index
    entries; its decisions stay in the decisions file (they name it by md5) in case it comes back. A version it
    replaced becomes current again."""
    db = sqlite3.connect(path)
    db.execute("pragma foreign_keys = on")
    # by name: the current version only (the versions it replaced stay); an older version is removed by its id
    fids = [i for (i,) in db.execute("select id from file where (name = ? and replaced_by is null) "
                                     "or cast(id as text) = ?", (file, file))]
    for fid in fids:
        chunks = "select id from chunk where file_id = ?"
        db.execute(f"delete from chunk_source where chunk_id in ({chunks})", (fid,))
        db.execute("delete from chunk where file_id = ?", (fid,))
        db.execute("delete from value_flag where flag_id in (select id from flag where file_id = ?)", (fid,))
        db.execute("delete from value_flag where value_id in (select id from value where file_id = ?)", (fid,))
        db.execute("delete from decision where md5 = (select md5 from file where id = ?)", (fid,))
        for t in ("field", "flag", "relation", "rule_candidate", "text", "merge"):
            db.execute(f"delete from {t} where file_id = ?", (fid,))
        db.execute("delete from value where file_id = ?", (fid,))
        db.execute("update col set header_from = null where header_from in (select c.id from col c join block b "
                   "on b.id = c.block_id where b.file_id = ?)", (fid,))
        db.execute("delete from record where block_id in (select id from block where file_id = ?)", (fid,))
        db.execute("delete from col where block_id in (select id from block where file_id = ?)", (fid,))
        db.execute("delete from block where file_id = ?", (fid,))
        db.execute("delete from sheet where file_id = ?", (fid,))
        # the version it replaced now goes to the version that replaced it (or is current again)
        db.execute("update file set replaced_by = (select replaced_by from file where id = ?) where replaced_by = ?",
                   (fid, fid))
        db.execute("delete from file where id = ?", (fid,))
    if fids:  # the word indexes hold copies of the text: rebuilt from what is left
        db.execute("insert into value_fts(value_fts) values ('delete-all')")
        db.execute(f"insert into value_fts(rowid, raw) select id, raw from value where {FTS_VALUES}")
        db.execute("insert into chunk_fts(chunk_fts) values ('rebuild')")
    db.commit()
    return fids


def _apply_decisions(db: sqlite3.Connection, path: Path, md5s: set | None) -> None:
    dpath = decisions_path(path)
    for d in json.loads(dpath.read_text(encoding="utf-8")) if dpath.exists() else []:
        if md5s is not None and d["md5"] not in md5s:
            continue
        if not apply_decision(db, d):
            print("decision matches nothing (the file or the flag changed):", d["target"], d["locator"], flush=True)


def add(path: Path, run_dir: Path, src: Path | None = None) -> list[int]:
    """Files of a new run added to a DB that already holds others, nothing rebuilt or deleted: a file whose content
    (md5) is already there is skipped; a file with the name of one already there but new content is a new version,
    and the old one stays, marked replaced_by the new one. Returns the new files' ids (store.rag add embeds them)."""
    db = sqlite3.connect(path)
    db.execute("pragma foreign_keys = on")
    run_id = db.execute("insert into run(at, code, tools) values (?,?,?)",
                        (dt.datetime.now().isoformat(timespec="seconds"), code_version(),
                         json.dumps(tools()))).lastrowid
    new = []
    for kind, family, paths in inputs(run_dir):
        doc = read_doc(kind, paths)
        if db.execute("select 1 from file where kind = ? and md5 = ?", (kind, doc["md5"])).fetchone():
            print("already in", kind, doc["name"], flush=True)
            continue
        areas = print_areas(src / doc["name"]) if kind == "excel" and src and (src / doc["name"]).exists() else None
        fid = load_file(db, run_id, kind, family, doc, areas)
        db.execute("update file set replaced_by = ? where kind = ? and name = ? and id != ? and replaced_by is null",
                   (fid, kind, doc["name"], fid))
        new.append(fid)
        print("added", kind, doc["name"], flush=True)
    if new:
        ph = ",".join("?" * len(new))
        db.execute(f"insert into value_fts(rowid, raw) select id, raw from value where {FTS_VALUES} "
                   f"and file_id in ({ph})", new)
        _apply_decisions(db, path, {m for (m,) in db.execute(f"select md5 from file where id in ({ph})", new)})
    db.commit()
    return new


def check(db: sqlite3.Connection, run_dir: Path) -> dict:
    """Deterministic checks of the load: JSON → DB loses nothing, every value has the source its file kind can give,
    every non-empty Excel cell has a place in the DB."""
    res = {"values_missing": 0, "values_changed": 0, "values_in": 0, "no_source": 0, "excel_cells": 0,
           "excel_cells_unplaced": [], "values_duplicated": 0, "merges_in": 0, "merges_missing": 0,
           "formulas_in": 0, "formulas_missing": [], "flags_in": 0, "values_decided": 0, "norm_unparsable": 0, "flag_codes_unlinked": 0, "by_kind": {}}
    for kind, family, paths in inputs(run_dir):
        doc = read_doc(kind, paths)
        fid = db.execute("select id from file where kind = ? and family = ?", (kind, family)).fetchone()[0]
        got = {}
        n_rows = 0
        for sheet, block, row, v in _values(db, fid):
            n_rows += 1
            got[(sheet, block, row, v.get("at", v["cell"]))] = v
            cell, page, bbox = v["cell"], (v.get("source") or {}).get("page"), (v.get("source") or {}).get("bbox")
            ok = (cell and sheet) if kind == "excel" else (page and bbox) if kind == "pdf" else page
            res["no_source"] += not ok
        for sh in doc["sheets"]:
            for b in sh["blocks"]:
                for r in b.get("records", []):
                    for v in r["values"].values():
                        res["values_in"] += 1
                        want = dict(v, raw=_text(v.get("raw")))
                        # OCR values capped at inferred, stale / error formula results held back, on purpose
                        fx = doc.get("formulas", {}).get((sh["name"], v["cell"])) if v.get("formula") else None
                        want["status"] = db_status(kind, v.get("status"), fx["flags"] if fx else [])
                        have = got.get((sh["name"], b["id"], r["row"], v.get("at", v["cell"])))
                        if have is not None and have["status"] in ("approved", "rejected"):  # a person decided
                            res["values_decided"] += 1
                            want["status"] = have["status"]
                        res["values_missing"] += have is None
                        res["values_changed"] += have is not None and have != want
        if kind == "excel":
            placed = {(s, v["cell"]) for (s, _, _, _), v in got.items()} | {(s, c) for s, _, _, c in got}
            for sh in doc["sheets"]:
                for b in sh["blocks"]:
                    placed |= {(sh["name"], c) for col in b.get("columns", []) for c in col.get("header_cells", [])}
            placed |= {(s, c) for s, c in db.execute("select s.name, t.cell from text t join sheet s "
                                                     "on s.id = t.sheet_id where t.file_id = ?", (fid,))}
            for key, v in doc["values"].items():
                if v in (None, ""):
                    continue
                res["excel_cells"] += 1
                sheet, cell = key.rsplit("!", 1)
                if (sheet, cell) not in placed:
                    res["excel_cells_unplaced"].append(f"{family}: {key}")
            # every formula of the workbook is in the DB with its cell, in a table or outside one
            have_f = {(s, c): f for s, c, f in db.execute(
                "select s.name, v.cell, v.formula from value v join sheet s on s.id = v.sheet_id where v.file_id = ? "
                "and v.formula is not null union select s.name, t.cell, t.formula from text t join sheet s "
                "on s.id = t.sheet_id where t.file_id = ? and t.formula is not null", (fid, fid))}
            for sheet, hf in db.execute("select s.name, c.header_formulas from col c join block b on b.id = c.block_id "
                                        "join sheet s on s.id = b.sheet_id where b.file_id = ? "
                                        "and c.header_formulas is not null", (fid,)):
                have_f |= {(sheet, c): f for c, f in json.loads(hf).items()}
            for (sheet, cell), c in doc["formulas"].items():
                res["formulas_in"] += 1
                if have_f.get((sheet, cell)) != c["formula"]:
                    res["formulas_missing"].append(f"{family}: {sheet}!{cell}")
        # every number is Decimal text and every date ISO, as code computes with them
        for nt, norm in db.execute("select norm_type, norm from value where file_id = ? and norm is not null and "
                                   "norm_type in ('decimal', 'percent', 'date')", (fid,)):
            try:
                Decimal(norm) if nt != "date" else dt.date.fromisoformat(norm[:10])
            except (InvalidOperation, ValueError):
                res["norm_unparsable"] += 1
        # every flag code a value carries points to a flag row of its file
        res["flags_in"] += len(doc["flags"])
        res["flag_codes_unlinked"] += db.execute(
            "select count(*) from value v where v.file_id = ? and v.flags is not null and not exists "
            "(select 1 from value_flag vf join flag fl on fl.id = vf.flag_id where vf.value_id = v.id "
            "and fl.code is not null)", (fid,)).fetchone()[0]
        want_m = sorted(str(m) for sh in doc["sheets"] for m in sh.get("merged", []))
        res["merges_in"] += len(want_m)
        have_m = [str((g, r)) if g else r for g, r in db.execute("select grid, range from merge where file_id = ?",
                                                                  (fid,))]
        res["merges_missing"] += len(want_m) - sum(min(want_m.count(m), have_m.count(m)) for m in set(want_m))
        n = res["by_kind"].setdefault(kind, {"files": 0, "values": 0})
        n["files"] += 1
        n["values"] += n_rows
        res["values_duplicated"] += n_rows - len(got)
    return res


def _values(db: sqlite3.Connection, fid: int):
    """Each value of a file rebuilt from its DB row in the readers' JSON shape: (sheet, block, row, value dict)."""
    q = ("select s.name, b.ref, r.row_no, v.cell, v.raw, v.norm_type, v.norm, v.unit, v.qualifier, v.formula, "
         "v.status, v.page, v.bbox, v.at, v.via_merge, v.flags, v.comment, v.extra, f.kind, s.page "
         "from value v join sheet s on s.id = v.sheet_id join record r on r.id = v.record_id "
         "join block b on b.id = r.block_id join file f on f.id = v.file_id where v.file_id = ?")
    for (sheet, block, row, cell, raw, nt, norm, unit, qual, formula, status, page, bbox, at, via, flags, comment,
         extra, kind, sheet_page) in db.execute(q, (fid,)):
        v = {"cell": cell, "raw": raw, "norm_type": nt, "norm": norm, "status": status}
        for k, x in (("unit", unit), ("qualifier", qual), ("formula", formula), ("comment", comment)):
            if x is not None:
                v[k] = x
        if via:
            v["at"], v["via_merge"] = at, True
        if flags:
            v["flags"] = json.loads(flags)
        if kind != "excel":
            v["source"] = {"page": page, **({"bbox": json.loads(bbox)} if bbox else {})}
        v.update(json.loads(extra) if extra else {})
        yield sheet, block, row, v


def main(args: list[str]) -> None:
    if args and args[0] == "decide":  # decide <db> flag|rule <id> <action> [note]
        print(json.dumps(decide(Path(args[1]), args[2], int(args[3]), args[4], args[5] if len(args) > 5 else None),
                         ensure_ascii=False))
        return
    if args and args[0] == "remove":  # remove <db> <file name or id>
        print("removed files:", remove(Path(args[1]), args[2]))
        return
    if args and args[0] == "add":  # add <db> <run dir> [<source dir>]
        print("new files:", add(Path(args[1]), Path(args[2]), Path(args[3]) if len(args) > 3 else None))
        return
    out, run_dir = Path(args[0]), Path(args[1])
    db = build(out, run_dir, Path(args[2]) if len(args) > 2 else None)
    res = check(db, run_dir)
    res["foreign_key_errors"] = len(db.execute("pragma foreign_key_check").fetchall())
    unplaced = res.pop("excel_cells_unplaced")
    res["excel_cells_unplaced"] = len(unplaced)
    missing_f = res.pop("formulas_missing")
    res["formulas_missing"] = len(missing_f)
    for m in missing_f[:30]:
        print("  formula missing", m)
    res["excel_cells_flagged_not_in_table_shape"] = db.execute(
        "select count(*) from flag where kind = 'not_in_table_shape'").fetchone()[0]
    print(json.dumps(res, ensure_ascii=False, indent=1))
    for u in unplaced[:30]:
        print("  unplaced", u)
    out.with_suffix(".check.json").write_text(json.dumps(dict(res, unplaced=unplaced), ensure_ascii=False, indent=1),
                                              encoding="utf-8")


if __name__ == "__main__":
    main(sys.argv[1:])
