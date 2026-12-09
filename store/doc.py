"""What an agent reads from the store (store.db) to answer a question: one document per file, and fixed functions to
look further. No free SQL: the agent calls these, code reads the DB (the direction the Q&A tests chose: a document
per file plus fixed functions, not text-to-SQL).

    document(db, file)       the file as text: per sheet / page its label -> value pairs, tables (header, rows, total
                             rows), notes with the cells their mark points to, formulas outside tables, and every value
                             that is not to be used as it is, with why
    find(db, text)           table rows holding a word or code in a cell, from every current file
    read(db, file, sheet, cells)   the values of a cell or range, with status, formula and source

Each value carries its status the way the agent must treat it (docs/mo_hinh_du_lieu.md):
    certain / approved   use it
    inferred             use it, say it needs confirming (read by OCR)
    uncertain / rejected not to compute with; say why (its flags)

    .venv/bin/python -m store.doc <db> doc <file name or id>
    .venv/bin/python -m store.doc <db> find "<text>"
    .venv/bin/python -m store.doc <db> read <file name or id> <sheet or pN> <A1 | A1:C9>
"""

from __future__ import annotations

import json
import re
import sqlite3
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, range_boundaries

# How many characters of rows one table shows in a document; the rest is reached with find / read. The size of the
# context an LLM reads well at once is the limit, not anything in the data: 4000 characters is about 2000 tokens of
# Japanese, so a file of a few tables stays a few thousand tokens.
TABLE_CHARS = 4000
PAGE_NO = re.compile(r"\W*\d+\W*(?:/\W*\d+\W*)?")  # "3", "- 3 -", "3 / 143": not "143,000" (digits on both sides)
MARK = {"inferred": " [cần xác nhận]", "uncertain": " [không dùng]", "rejected": " [sai, không dùng]"}


def file_id(db: sqlite3.Connection, file: str | int) -> int:
    if str(file).isdigit():
        return int(file)
    row = db.execute("select id from file where name = ? and replaced_by is null order by id desc",
                     (file,)).fetchone()
    if not row:
        raise SystemExit(f"no current file named {file}")
    return row[0]


def _shown(raw, norm_type, norm, status, flags=None, recalculated=None) -> str:
    """A value with what the agent must know about it: its status, a stale result's recalculation (the file was not
    recalculated: neither number is to be used without asking), outside the print area."""
    flags = flags or ""
    return (norm if norm_type == "date" and norm else raw or "") + MARK.get(status, "") + \
        (f" [kết quả cũ; tính lại ra {recalculated}]" if "stale" in flags and recalculated else "") + \
        (" [ngoài vùng in]" if "not_printed" in flags else "")


def document(db: sqlite3.Connection, file: str | int) -> str:
    fid = file_id(db, file)
    name, kind = db.execute("select name, kind from file where id = ?", (fid,)).fetchone()
    out = [f"# {name} ({kind})"]
    if kind == "scan":  # every value of a scan is read by OCR: said once here, not on each value
        out.append("Mọi giá trị đọc bằng OCR: cần xác nhận trước khi dùng.")
    nxt = dict(db.execute("select from_ref, to_ref from relation where file_id = ? and kind = 'continues'", (fid,)))
    ids = dict(db.execute("select ref, id from block where file_id = ?", (fid,)).fetchall())
    # what is printed on (nearly) every page (a header or footer, a page number "3 / 143") is shown once. Any other line
    # stays, even when it differs from another only in its numbers (an amount, a quote number).
    sheets = db.execute("select id, name, state from sheet where file_id = ? order by id", (fid,)).fetchall()
    on_sheets = defaultdict(set)
    page_no = set()  # (sheet, text) of the lines that are that page's number ("3 / 143" on page 3)
    for sid, page, text in db.execute("select t.sheet_id, s.page, t.text from text t join sheet s on s.id = t.sheet_id "
                                      "where t.file_id = ?", (fid,)):
        on_sheets[text].add(sid)
        if page and PAGE_NO.fullmatch(text) and str(page) in re.findall(r"\d+", text):
            on_sheets[re.sub(r"\d+", "#", text)].add(sid)
            page_no.add((sid, text))
    # "every page" is more than half of them: a cover or a last page often leaves the header or footer out
    every = {t for t, ss in on_sheets.items() if len(sheets) > 1 and len(ss) * 2 > len(sheets)}
    seen_lines = set()
    for sid, sheet, state in sheets:
        part = []
        for (text,) in db.execute("select text from text where sheet_id = ? and kind in ('title', 'text') "
                                  "and formula is null order by id", (sid,)):
            key = re.sub(r"\d+", "#", text) if (sid, text) in page_no else text
            if key in every and key in seen_lines:
                continue
            seen_lines.add(key)
            part.append(text)
        for bid, ref, rng in db.execute("select id, ref, range from block where sheet_id = ? and kind = 'table' "
                                        "order by id", (sid,)).fetchall():
            if ref in nxt.values():
                continue  # shown with the table it continues
            chain, r = [bid], ref
            while r in nxt:
                r = nxt[r]
                chain.append(ids[r])
            caps = [t for (t,) in db.execute("select text from text where file_id = ? and kind = 'caption' and "
                                             "block_ref = ? order by id", (fid, ref))]
            part += _table(db, chain, rng if len(chain) == 1 else f"{len(chain)} trang", kind, caps)
        for (cell, formula, recalc, text) in db.execute(
                "select cell, formula, recalculated, text from text where sheet_id = ? and formula is not null",
                (sid,)):
            part.append(f"{cell} = {formula} → {text}" + (f" (tính lại: {recalc})" if recalc != text else ""))
        for (cell, kind_t, text) in db.execute("select cell, kind, text from text where sheet_id = ? and kind in "
                                               "('note', 'comment') order by id", (sid,)):
            if kind_t == "comment":  # a cell comment belongs to its cell
                part.append(f"Comment ô {cell}: {text}")
            elif text not in seen_lines:
                seen_lines.add(text)
                part.append(f"Ghi chú: {text}")
        if part:
            out += [f"\n## {sheet}" + (f" ({state})" if state and state != "visible" else "")] + part
    # rules a person approved (the note is the rule as they wrote it); candidates not yet reviewed are not shown
    rules = db.execute("select r.formula, r.text, r.cells, d.note from rule_candidate r join file f on f.id = r.file_id "
                       "left join decision d on d.md5 = f.md5 and d.target = 'rule' and d.action = 'approve' and "
                       "json_extract(d.locator, '$.cells') = json(r.cells) and json_extract(d.locator, '$.kind') = "
                       "r.kind and json_extract(d.locator, '$.text') is r.text and json_extract(d.locator, '$.formula') "
                       "is r.formula where r.file_id = ? and r.status = 'đã duyệt'",
                       (fid,)).fetchall()
    if rules:
        out.append("\n## Rule đã duyệt")
        out += [f"- {note or text or formula} ({', '.join(json.loads(cells)[:3])})" for formula, text, cells, note in rules]
    held = db.execute("select cell, sheet, raw, status, flags from v_value where file_id = ? and status in "
                      "('uncertain', 'rejected') order by id", (fid,)).fetchall()
    if held:
        out.append(f"\n## Không dùng để tính ({len(held)} ô)")
        out += [f"{s}!{c} {r}: {st} ({f or 'cờ của bảng'})" for c, s, r, st, f in held[:50]]
        if len(held) > 50:
            out.append(f"… còn {len(held) - 50} ô: dùng read")
    return "\n".join(out)


def _table(db: sqlite3.Connection, chain: list[int], where: str, kind: str, captions: list[str] = ()) -> list[str]:
    """A table (its blocks over several pages) as a header line and its rows, total rows always, the other rows as
    long as TABLE_CHARS lasts. A row of label -> value pairs (store.db field) reads as its pairs."""
    ph = ",".join("?" * len(chain))
    heads = dict(db.execute(f"select c.id, coalesce(c.header, h.header) from col c left join col h "
                            f"on h.id = c.header_from where c.block_id in ({ph}) order by c.id", chain).fetchall())
    # a merged header repeats on each column it covers: each header text once (an empty column's header too: it can
    # be the quote number or date printed in the header row)
    named = list(dict.fromkeys(h for h in heads.values() if h))
    recs = db.execute(f"select id, kind from record where block_id in ({ph}) order by block_id, row_no",
                      chain).fetchall()
    lines = [f"\n[bảng {where}, {len(recs)} dòng]" + (" " + " / ".join(captions) if captions else "") +
             ("\n" + " | ".join(named) if named else "")]
    total = ("total", "summary")
    used, shown = 0, 0
    for rid, rk in [r for r in recs if r[1] not in total] + [r for r in recs if r[1] in total]:
        line = ("TỔNG " if rk in total else "") + _row(db, rid, heads, kind)
        if not line.strip() or (used + len(line) > TABLE_CHARS and rk not in total):
            continue
        used += len(line)
        shown += 1
        lines.append(line)
    if shown < len(recs):
        lines.append(f"… còn {len(recs) - shown} dòng: dùng find / read")
    return lines


def _row(db: sqlite3.Connection, rid: int, heads: dict, kind: str) -> str:
    # a merged cell's value is repeated on every row it covers: shown once, on its first row
    vals = db.execute("select id, col_id, raw, norm_type, norm, status, recalculated, flags, comment from v_value "
                      "where record_id = ? and raw is not null and raw != '' and not (via_merge and at != cell) "
                      "order by id", (rid,)).fetchall()
    # a value carrying a note's mark keeps it as printed (2kg※); the note itself is under Ghi chú
    shown = {i: _shown(raw, nt, norm, None if kind == "scan" and st == "inferred" else st, fl, rc) +
             (f" (comment: {cm})" if cm else "") for i, _, raw, nt, norm, st, rc, fl, cm in vals}
    pairs = {lab: (v, to) for lab, v, to in db.execute("select label_id, value_id, value_to_id from field "
                                                       "where record_id = ?", (rid,))}
    used = {x for lab, (v, to) in pairs.items() for x in (lab, v, to)}
    parts = []
    for i, cid, raw, *_ in vals:
        if i in pairs:
            v, to = pairs[i]
            parts.append(f"{raw}: {shown.get(v, '')}" + (f" ～ {shown[to]}" if to in shown else ""))
        elif i not in used and not (pairs and not re.search(r"\w", raw)):
            parts.append(f"{heads[cid]}: {shown[i]}" if heads.get(cid) else shown[i])
    return " | ".join(parts)


def find(db: sqlite3.Connection, text: str, k: int = 20) -> list[dict]:
    """Table rows holding a word of the text in a cell, and table headers holding it (a quote number or date printed
    in a header row is a header, not a value)."""
    from store.rag import _fts, _like_rows, row_text, short_terms, terms

    words = terms(text)
    cur = " and file_id in (select id from file where replaced_by is null)"
    rids = [r for (r,) in db.execute("select v.record_id from value_fts join value v on v.id = value_fts.rowid "
                                     "where value_fts match ?" + cur.replace("file_id", "v.file_id") +
                                     " order by rank limit 500", (_fts(words),))] if words else []
    rids += _like_rows(db, short_terms(text), cur, 500)  # words of one or two characters (税込, 単価)
    out, seen = [], set()
    for rid in rids:
        if len(out) >= k:
            break
        if rid not in seen:
            seen.add(rid)
            body, _ = row_text(db, rid)
            out.append({"record": rid, "text": body})
    # then the headers holding a word that names something itself (a quote number printed in a header row): a common
    # column name (単価, 金額) is in nearly every table and would push the rows out, so headers come after the rows
    # and only when the rows left room
    heads = []
    for w in words + short_terms(text):
        heads += db.execute(
            "select f.name, s.name, b.range, c.header, c.header_cells from col c join block b on b.id = c.block_id "
            "join sheet s on s.id = b.sheet_id join file f on f.id = b.file_id where c.header like ? "
            "and f.replaced_by is null group by b.id, c.header limit ?", (f"%{w}%", k)).fetchall()
    for f, sheet, rng, header, cells in heads[:max(0, k - len(out))]:
        out.append({"header": header, "text": f"{f} / {sheet} {rng} tiêu đề cột ({', '.join(json.loads(cells))}): "
                                              f"{header}"})
    return out


def read(db: sqlite3.Connection, file: str | int, sheet: str, cells: str) -> list[dict]:
    """The values, texts and header cells of a cell or range (A1, A1:C9, a whole column F:F or row 3:3). A merged
    cell is read on each row it covers. On a PDF or scan page each table counts its cells from A1: the `block` of
    each value says which table it is in."""
    fid = file_id(db, file)
    big = 1 << 20
    if ":" in cells:
        c1, r1, c2, r2 = range_boundaries(cells)
        c1, r1, c2, r2 = c1 or 1, r1 or 1, c2 or big, r2 or big
    else:
        col, r1 = coordinate_from_string(cells)
        c1 = c2 = column_index_from_string(col)
        r2 = r1

    def inside(cell):
        m = re.fullmatch(r"([A-Z]+)(\d+)", cell or "")
        return bool(m) and c1 <= column_index_from_string(m[1]) <= c2 and r1 <= int(m[2]) <= r2

    out = []
    for at, block, raw, nt, norm, st, formula, recalc, header, flags, notes, comment, page, bbox in db.execute(
            "select at, block, raw, norm_type, norm, status, formula, recalculated, header, flags, mark_notes, "
            "comment, page, bbox from v_value where file_id = ? and sheet = ?", (fid, sheet)):
        if inside(at):
            out.append({k: v for k, v in dict(cell=at, block=block, header=header, raw=raw, norm=norm, status=st,
                                              formula=formula, recalculated=recalc, flags=flags, notes=notes,
                                              comment=comment, page=page, bbox=bbox).items() if v is not None})
    for cell, text, formula, recalc in db.execute("select t.cell, t.text, t.formula, t.recalculated from text t "
                                                  "join sheet s on s.id = t.sheet_id where t.file_id = ? and "
                                                  "s.name = ? and t.cell is not null and t.kind != 'comment'",
                                                  (fid, sheet)):
        if inside(cell):
            out.append({k: v for k, v in dict(cell=cell, raw=text, formula=formula, recalculated=recalc,
                                              status="text").items() if v is not None})
    for block, header, hcells, hf in db.execute(
            "select b.ref, c.header, c.header_cells, c.header_formulas from col c join block b on b.id = c.block_id "
            "join sheet s on s.id = b.sheet_id where b.file_id = ? and s.name = ?", (fid, sheet)):
        formulas = json.loads(hf) if hf else {}
        for cell in json.loads(hcells or "[]"):
            if inside(cell):
                # the column's whole header (several header rows joined), not this cell's own text
                out.append({k: v for k, v in dict(cell=cell, block=block, column_header=header, status="header",
                                                  formula=formulas.get(cell)).items() if v is not None})
    return sorted(out, key=lambda x: (int(re.sub(r"\D", "", x["cell"])), len(x["cell"]), x["cell"],
                                      x.get("block", "")))


def main(args: list[str]) -> None:
    db = sqlite3.connect(f"file:{Path(args[0])}?mode=ro", uri=True)
    cmd = args[1]
    if cmd == "doc":
        print(document(db, args[2]))
    elif cmd == "find":
        for r in find(db, args[2]):
            print(r["text"], "\n")
    elif cmd == "read":
        for v in read(db, args[2], args[3], args[4]):
            print(v)
    else:
        sys.exit(__doc__)


if __name__ == "__main__":
    main(sys.argv[1:])
