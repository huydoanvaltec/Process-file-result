"""D10 RAG side of the store (store.db): what is searched by words goes into `chunk`, each chunk pointing back to the
DB rows it was built from (chunk_source), so an answer found by search opens the right cell, page or box. Numbers are
never taken from a chunk to compute; they are read from `value`.

    text   lines and paragraphs outside the tables, per Excel text block or per page, cut at line ends
    row    one row of a table that holds prose (FAQ, steps, rules written in cells), "header: value" per line;
           with the option "rows", every row of every table
    window two pages' text together (option "pagewin", PDF and scan): what a page break splits stays in one chunk

Options (sets of words, for measuring one change at a time; build has none by default, search has rerank: the one
change that improved retrieval on the D10 questions, 2026-12-07):
    build  rows, context (each chunk starts with its sheet's or page's title), pagewin
    search fold (a row chunk and the same row found by its words are one result), rerank (bge-reranker-v2-m3 orders
           the candidates), group (one result per table, carrying its matched rows), sudachi (query words cut by a
           Japanese tokenizer instead of by script), norm (cells and query words compared in one written form, see
           key(); needs `store.rag keys`), pack (a table row comes with its table's captions, its cells' comments,
           the notes whose mark it carries and the flags holding its values back)
    card   one per table: where it is, captions, column headers, number of rows, its first rows and total rows
    note   a cell comment, or a value the table shape left out

Embeddings: bge-m3 through LocalAI's embedding service (/milvus/encode), the model LocalAI's own RAG uses; plus an
FTS5 trigram index for exact words and codes.

    .venv/bin/python -m store.rag build <db.sqlite>
    .venv/bin/python -m store.rag add <db.sqlite>     (only the files store.db add put in)
    .venv/bin/python -m store.rag search <db.sqlite> "<query>" [k] [options]
    .venv/bin/python -m store.rag keys <db.sqlite>    (the index of cells in one written form, for option norm)
"""

from __future__ import annotations

import json
import re
import sqlite3
import sys
import unicodedata
import urllib.request
from collections import defaultdict
from pathlib import Path

import numpy as np

ENCODE = "http://localhost:8002/milvus/encode"
EMBED_MODEL = "bge-m3 (LocalAI /milvus/encode)"
# Size LocalAI's RAG cuts text at (OPENSEARCH_CHUNK_SIZE default), so the chunks are the size it already searches.
CHUNK_CHARS = 500
# A cell this long reads as a sentence, not a name, code, address or product line, in any language; set before
# looking at the counts it gives.
PROSE_CHARS = 40
SENTENCE_END = re.compile(r"[。．！？!?]\s*$|[a-z]\.\s*$")
RERANK = "http://localhost:8002/rerank"  # LocalAI's bge-reranker-v2-m3, the reranker its own RAG uses
# Candidates the reranker orders: the depth each search source already gives (top 50 by vector, by words).
POOL = 50


def _prose(raw: str) -> bool:
    return len(raw) >= PROSE_CHARS or bool(SENTENCE_END.search(raw))
def _cut(lines: list[tuple[str, tuple]], size: int = CHUNK_CHARS) -> list[tuple[str, list[tuple]]]:
    """Lines (text, source) into pieces of at most size characters, cut only at line ends (one long line stays
    whole)."""
    out, cur, srcs = [], [], []
    for text, src in lines:
        if cur and sum(len(t) + 1 for t in cur) + len(text) > size:
            out.append(("\n".join(cur), srcs))
            cur, srcs = [], []
        cur.append(text)
        srcs.append(src)
    if cur:
        out.append(("\n".join(cur), srcs))
    return out


def _titles(db: sqlite3.Connection, fid: int) -> dict:
    """Each sheet's or page's title: its title text, else its first line of text (a PDF page has no title kind)."""
    out = {}
    for sheet, tkind, text in db.execute("select s.name, t.kind, t.text from text t join sheet s on s.id = t.sheet_id "
                                         "where t.file_id = ? and t.kind in ('title', 'text') order by t.kind = "
                                         "'title' desc, t.id", (fid,)):
        out.setdefault(sheet, text.strip().split("\n")[0])
    return out


def chunks(db: sqlite3.Connection, fid: int, opts: frozenset = frozenset()) -> list[tuple[str, str, list[tuple]]]:
    """(kind, text, [(target, id)]) for one file. The same text printed on several sheets or pages (a note on every
    quote sheet, a footer) is one chunk naming all of them."""
    name, kind = db.execute("select name, kind from file where id = ?", (fid,)).fetchone()
    out = []
    groups = defaultdict(list)
    for tid, sheet, page, tkind, text, block in db.execute(
            "select t.id, s.name, t.page, t.kind, t.text, t.block_ref from text t join sheet s on s.id = t.sheet_id "
            "where t.file_id = ? and t.kind not in ('caption', 'comment', 'not_in_table_shape') order by t.id", (fid,)):
        groups[(sheet, block if kind == "excel" else None)].append((text, ("text", tid)))
    same = defaultdict(lambda: ([], []))  # body -> (sheets, sources)
    for (sheet, _), lines in groups.items():
        for text, srcs in _cut(lines):
            sheets, all_srcs = same[text]
            if sheet not in sheets:
                sheets.append(sheet)
            all_srcs += srcs
    for text, (sheets, srcs) in same.items():
        out.append(("text", f"{name} / {_sheets(sheets)}\n{text}", srcs))
    for tid, sheet, cell, tkind, text in db.execute(
            "select t.id, s.name, t.cell, t.kind, t.text from text t left join sheet s on s.id = t.sheet_id "
            "where t.file_id = ? and t.kind in ('comment', 'not_in_table_shape')", (fid,)):
        out.append(("note", f"{name} / {sheet} {cell}\n{text}", [("text", tid)]))
    # a note row inside a table (※ ...) is a note of its own, not only a line of the table's card
    for vid, sheet, cell, raw in db.execute(
            "select v.id, s.name, v.cell, v.raw from value v join record r on r.id = v.record_id join sheet s "
            "on s.id = v.sheet_id where v.file_id = ? and r.kind = 'note' and v.norm_type = 'text' "
            "and trim(v.raw) != ''", (fid,)):
        out.append(("note", f"{name} / {sheet} {cell}\n{raw}", [("value", vid)]))

    # a table running on over page breaks (relation 'continues') is one card, from its first page
    nxt = dict(db.execute("select from_ref, to_ref from relation where file_id = ? and kind = 'continues'", (fid,)))
    ids = dict(db.execute("select ref, id from block where file_id = ?", (fid,)).fetchall())
    for bid, sheet, ref, rng in db.execute("select b.id, s.name, b.ref, b.range from block b join sheet s "
                                           "on s.id = b.sheet_id where b.file_id = ? and b.kind = 'table'", (fid,)):
        if ref in nxt.values():
            continue
        chain, r = [bid], ref
        while r in nxt:
            r = nxt[r]
            chain.append(ids[r])
        last_sheet = db.execute("select s.name from block b join sheet s on s.id = b.sheet_id where b.id = ?",
                                (chain[-1],)).fetchone()[0]
        where = f"{sheet}–{last_sheet}" if len(chain) > 1 else f"{sheet} {rng}"
        out += _table_chunks(db, fid, name, where, chain, "rows" in opts)
    if "pagewin" in opts and kind != "excel":  # each page's text with the next page's
        pages = defaultdict(list)
        for tid, page, text in db.execute("select id, page, text from text where file_id = ? and kind not in "
                                          "('caption', 'comment', 'not_in_table_shape') order by page, id", (fid,)):
            pages[page].append((text, ("text", tid)))
        for p in sorted(pages):
            if p + 1 in pages:
                both = pages[p] + pages[p + 1]
                for text, srcs in _cut(both, 2 * CHUNK_CHARS):
                    out.append(("window", f"{name} / p{p}–p{p + 1}\n{text}", srcs))
    if "context" in opts:  # the sheet's or page's title under the file name, so a chunk says what document it is in
        titles = _titles(db, fid)
        ctx = []
        for ck, text, srcs in out:
            head, _, body = text.partition("\n")
            sheet = head.split(" / ", 1)[1].split(" ")[0].split("–")[0] if " / " in head else ""
            t = titles.get(sheet)
            ctx.append((ck, f"{head}\n【{t}】\n{body}" if t and t not in body.split("\n")[0] else text, srcs))
        out = ctx
    return out



def _sheets(names: list[str]) -> str:
    return names[0] if len(names) == 1 else f"{names[0]} (+{len(names) - 1}: {', '.join(names[1:6])}" + \
        (", ..." if len(names) > 6 else "") + ")"


# A value held back (a stale or error formula result, hidden, struck; a person found it wrong) still shows in a chunk,
# so that it can be found, with this mark: an answer is never to take it from the chunk.
HELD = " [không dùng]"


def _shown(raw: str, norm_type: str, norm: str | None, status: str | None = None) -> str:
    """A cell as a chunk shows it: a date as its date (2025-04-01, not 2025-04-01T00:00:00), anything else as read;
    a held-back value marked."""
    return (norm if norm_type == "date" and norm else raw) + (HELD if status in ("uncertain", "rejected") else "")


def _table_chunks(db: sqlite3.Connection, fid: int, name: str, where: str,
                  chain: list[int], all_rows: bool = False) -> list[tuple[str, str, list[tuple]]]:
    """A card for the table (blocks of one table over several pages), and a row chunk per row when it holds prose
    (or always, all_rows).
    Columns are named by their header, or the header of the table they continue; a column with neither is not named
    (its letter says nothing)."""
    out = []
    ph = ",".join("?" * len(chain))
    head = {cid: h for cid, h in db.execute(
        f"select c.id, coalesce(c.header, p.header) from col c left join col p on p.id = c.header_from "
        f"where c.block_id in ({ph}) and c.n_values > 0 order by c.id", chain)}  # not the empty columns of a merge
    recs = db.execute(f"select id, row_no, kind from record where block_id in ({ph}) order by block_id, row_no",
                      chain).fetchall()
    vals = defaultdict(list)
    plain = defaultdict(list)
    for rid, vid, cid, raw, nt, norm, st in db.execute(
            f"select v.record_id, v.id, v.col_id, v.raw, v.norm_type, v.norm, v.status from value v join record r "
            f"on r.id = v.record_id where r.block_id in ({ph}) and v.raw is not null and v.raw != '' "
            f"and not (v.via_merge and v.at != v.cell) order by v.id",  # a merged cell's value once, on its first row
            chain):
        vals[rid].append((vid, cid, _shown(raw, nt, norm, st)))
        plain[rid].append((vid, cid, _shown(raw, nt, norm)))
    by_col = defaultdict(list)
    for row in plain.values():
        for _, cid, raw in row:
            if not re.fullmatch(r"[\d,.\s¥￥%▲△()\-+/:]*", raw):
                by_col[cid].append(raw)
    prose = all_rows or any(len(rs) and sum(map(_prose, rs)) * 2 > len(rs) for rs in by_col.values())
    refs = [r for (r,) in db.execute(f"select ref from block where id in ({ph})", chain)]
    caps = [(t, tid) for tid, t in db.execute(
        f"select id, text from text where file_id = ? and kind = 'caption' and block_ref in "
        f"({','.join('?' * len(refs))})", (fid, *refs))]

    # a row of label -> value pairs (store.db field) reads as its pairs; the cells no pair holds stay as they are
    pairs = defaultdict(dict)
    for rid, lab, vid, to in db.execute(f"select record_id, label_id, value_id, value_to_id from field "
                                        f"where block_id in ({ph})", chain):
        pairs[rid][lab] = (vid, to)

    def line(rid, sep):
        shown = {vid: raw for vid, _, raw in vals[rid]}
        used = {x for lab, (vid, to) in pairs[rid].items() for x in (lab, vid, to)}
        out = []
        for vid, cid, raw in vals[rid]:
            if vid in pairs[rid]:
                v, to = pairs[rid][vid]
                out.append(f"{raw}: {shown.get(v, '')}" + (f" ～ {shown[to]}" if to in shown else ""))
            elif vid not in used and not (pairs[rid] and not re.search(r"\w", raw)):  # ～ between a span's values
                out.append(f"{head[cid]}: {raw}" if head.get(cid) else raw)
        return sep.join(out)

    if prose:
        for rid, _, _ in recs:
            if vals[rid]:
                out.append(("row", f"{name} / {where}\n{line(rid, chr(10))}", [("value", v) for v, _, _ in vals[rid]]))
    card = [f"{name} / {where}"] + [t for t, _ in caps]
    named = list(dict.fromkeys(h for h in head.values() if h))
    if named:
        card.append("列: " + " | ".join(named))
    card.append(f"{len(recs)}行")
    srcs = [("block", b) for b in chain] + [("text", tid) for _, tid in caps]
    totals = [r for r in recs if r[2] in ("total", "summary")]  # 小計 / 合計 and the tax or grand total under them
    for rid, _, _ in totals + [r for r in recs if r[2] not in ("total", "summary")]:
        ln = line(rid, " | ")
        if not ln or sum(len(c) + 1 for c in card) + len(ln) > CHUNK_CHARS:
            if rid in {r[0] for r in totals}:
                continue
            break
        card.append(ln)
        srcs += [("value", v) for v, _, _ in vals[rid]]
    out.append(("card", "\n".join(card), srcs))
    return out


def encode(texts: list[str]) -> list[np.ndarray]:
    req = urllib.request.Request(ENCODE, data=json.dumps({"texts": texts}).encode(),
                                 headers={"content-type": "application/json"})
    with urllib.request.urlopen(req, timeout=300) as r:
        return [np.asarray(v, dtype=np.float32) for v in json.load(r)["dense_vecs"]]


def build(db: sqlite3.Connection, only_new: bool = False, opts: frozenset = frozenset()) -> None:
    """Chunks and vectors for every file, or (only_new) for the files that have none yet (store.db add) or whose
    chunks a decision left out of date (rag_stale)."""
    if not only_new:
        db.execute("delete from chunk_source")
        db.execute("delete from chunk")
    for (fid,) in db.execute("select id from file where rag_stale = 1").fetchall():
        db.execute("delete from chunk_source where chunk_id in (select id from chunk where file_id = ?)", (fid,))
        db.execute("delete from chunk where file_id = ?", (fid,))
    db.execute("update file set rag_stale = 0")
    done = {f for (f,) in db.execute("select distinct file_id from chunk")}
    for (fid,) in db.execute("select id from file order by id").fetchall():
        if fid in done:
            continue
        for kind, text, srcs in chunks(db, fid, opts):
            cid = db.execute("insert into chunk(file_id, kind, text) values (?,?,?)", (fid, kind, text)).lastrowid
            db.executemany("insert into chunk_source(chunk_id, target, target_id) values (?,?,?)",
                           [(cid, t, i) for t, i in srcs])
    rows = db.execute("select id, text from chunk where vec is null order by id").fetchall()
    for i in range(0, len(rows), 16):
        part = rows[i:i + 16]
        for (cid, _), vec in zip(part, encode([t for _, t in part])):
            db.execute("update chunk set vec = ? where id = ?", (vec.tobytes(), cid))
        print("embedded", i + len(part), "/", len(rows), flush=True)
    db.execute("insert into chunk_fts(chunk_fts) values ('rebuild')")
    db.execute("update run set embed_model = ? where embed_model is null",
               (f"{EMBED_MODEL}, {len(vec)} dims" if rows else EMBED_MODEL,))
    db.commit()


def refresh_file(db: sqlite3.Connection, fid: int) -> bool:
    """A file's chunks built again after its values changed status (a person's decision): the new chunks and vectors
    are made first and replace the old only when the embedding service answered, so RAG never loses the file."""
    new = chunks(db, fid)
    try:
        vecs = [v for i in range(0, len(new), 16) for v in encode([t for _, t, _ in new[i:i + 16]])]
    except OSError as e:  # kept as it was, marked so that `store.rag add` builds it again
        print("RAG not refreshed (embedding service):", e, file=sys.stderr)
        db.execute("update file set rag_stale = 1 where id = ?", (fid,))
        return False
    db.execute("delete from chunk_source where chunk_id in (select id from chunk where file_id = ?)", (fid,))
    db.execute("delete from chunk where file_id = ?", (fid,))
    for (kind, text, srcs), vec in zip(new, vecs):
        cid = db.execute("insert into chunk(file_id, kind, text, vec) values (?,?,?,?)",
                         (fid, kind, text, vec.tobytes())).lastrowid
        db.executemany("insert into chunk_source(chunk_id, target, target_id) values (?,?,?)",
                       [(cid, t, i) for t, i in srcs])
    db.execute("insert into chunk_fts(chunk_fts) values ('rebuild')")
    db.execute("update file set rag_stale = 0 where id = ?", (fid,))
    return True


def check(db: sqlite3.Connection) -> dict:
    """Every chunk has sources, every source is a row of the DB, and the chunk shows what its sources hold."""
    res = {"chunks": 0, "by_kind": {}, "no_source": 0, "source_missing": 0, "source_text_not_in_chunk": 0,
           "no_vector": 0, "texts_not_in_any_chunk": 0}
    table = {"value": "select raw, norm_type, norm, status from value where id = ?",
             "text": "select text, null, null, null from text where id = ?",
             "block": "select ref, null, null, null from block where id = ?"}
    for cid, kind, text, vec in db.execute("select id, kind, text, vec from chunk").fetchall():
        res["chunks"] += 1
        res["by_kind"][kind] = res["by_kind"].get(kind, 0) + 1
        res["no_vector"] += vec is None
        srcs = db.execute("select target, target_id from chunk_source where chunk_id = ?", (cid,)).fetchall()
        res["no_source"] += not srcs
        for t, i in srcs:
            got = db.execute(table[t], (i,)).fetchone()
            if got is None:
                res["source_missing"] += 1
            elif t != "block" and _shown(*got) not in text:
                res["source_text_not_in_chunk"] += 1
    # files whose chunks a decision left out of date (the embedding service did not answer): `store.rag add` fixes them
    res["files_rag_stale"] = db.execute("select count(*) from file where rag_stale = 1").fetchone()[0]
    res["texts_not_in_any_chunk"] = db.execute(
        "select count(*) from text t where not exists (select 1 from chunk_source s where s.target = 'text' "
        "and s.target_id = t.id)").fetchone()[0]
    return res


def where(db: sqlite3.Connection, target: str, i: int) -> str:
    """The place in the original file a source points to."""
    if target == "value":
        f, kind, sheet, cell, page, bbox = db.execute(
            "select f.name, f.kind, s.name, v.cell, v.page, v.bbox from value v join file f on f.id = v.file_id "
            "join sheet s on s.id = v.sheet_id where v.id = ?", (i,)).fetchone()
    elif target == "text":
        f, kind, sheet, cell, page, bbox = db.execute(
            "select f.name, f.kind, s.name, t.cell, t.page, t.bbox from text t join file f on f.id = t.file_id "
            "left join sheet s on s.id = t.sheet_id where t.id = ?", (i,)).fetchone()
    else:
        f, kind, sheet, cell = db.execute("select f.name, f.kind, s.name, b.range from block b join file f "
                                          "on f.id = b.file_id join sheet s on s.id = b.sheet_id where b.id = ?",
                                          (i,)).fetchone()
        return f"{f} {sheet}!{cell}" if kind == "excel" else f"{f} {sheet}"
    if kind == "excel":
        return f"{f} {sheet}!{cell}"
    return f"{f} p{page}" + (f" {bbox}" if bbox else "")


# Where a query is cut into words for exact search: spaces, punctuation and hiragana (in Japanese the particles and
# endings between the words: "ボルトの単価は" -> ボルト, 単価). Script classes, not words of any trade.
WORD_BREAK = re.compile(r"[\s\u3040-\u309f\u3000-\u303f\uff01-\uff0f\uff1a-\uff20!-,:-@\[-^`{-~]+")


KANA_RUN = re.compile(r"[\u3041-\u309f]{3,}")


def terms(query: str) -> list[str]:
    """The words of a query the trigram index can look for (3 characters or more)."""
    words = [w.strip("-_./") for w in WORD_BREAK.split(query)]  # a code keeps its - _ . / (AB-1200, 3.5/10)
    # a name written in hiragana (やまびこ) is cut away with the particles: each run of 3+ hiragana is a word too,
    # with and without its last character (やまびこの -> やまびこの, やまびこ)
    for run in KANA_RUN.findall(query):
        words += [run, run[:-1]]
    return list(dict.fromkeys(w for w in words if len(w) >= 3))


def short_terms(query: str) -> list[str]:
    """The words too short for the trigram index (one or two characters: 税込, 単価, a code like A1), looked up by
    LIKE instead."""
    words = [w.strip("-_./") for w in WORD_BREAK.split(query)]
    if not any(words):  # hiragana only
        words = [query.strip()]
    return list(dict.fromkeys(w for w in words if 0 < len(w) < 3))


# --- option norm: a name or code found however it is written ---------------------------------------------------------
# What joins the parts of a code or of a name and its size (GB-1251, GB 1251, シールド 3m). A '.' is kept: 12.5 is not 125.
KEY_SEP = re.compile(r"(?<=[A-Z0-9])[\s\-_/・‐‑–—]+|[\s\-_/・‐‑–—]+(?=[A-Z0-9])")
# Where a query is cut once it is in NFKC form: hiragana and punctuation as in WORD_BREAK, not the spaces and marks a
# code is written with (they are taken out by key()).
NORM_BREAK = re.compile(r"[぀-ゟ　-〿!-,:-@\[-^`{-~]+")
LATIN_RUN = re.compile(r"[A-Z0-9](?:[A-Z0-9.\s\-_/・‐‑–—]*[A-Z0-9])?|[^A-Z0-9\s]+")


def key(s: str) -> str:
    """Text in one written form: NFKC (full-width letters and digits, half-width kana), upper case, hiragana as
    katakana, no spaces or joining marks next to a Latin letter or a digit (ＧＢ－１２５１, GB 1251 -> GB1251;
    ｴﾚｷﾍﾞｰｽ -> エレキベース). Rules of the script, not of any trade."""
    s = unicodedata.normalize("NFKC", s).upper()
    s = "".join(chr(ord(c) + 0x60) if "ぁ" <= c <= "ゖ" else c for c in s)
    return KEY_SEP.sub("", s)


def keys(db: sqlite3.Connection) -> int:
    """value_key: every searchable cell in key() form, rowid = value id, trigram index."""
    db.execute("drop table if exists value_key")
    db.execute("create virtual table value_key using fts5(key, tokenize='trigram')")
    from store.db import FTS_VALUES  # the cells value_fts holds
    rows = [(i, key(raw)) for i, raw in db.execute(f"select id, raw from value where {FTS_VALUES}")]
    db.executemany("insert into value_key(rowid, key) values (?, ?)", rows)
    db.commit()
    return len(rows)


def _word(w: str) -> bool:
    """A query piece that is a word: not marks alone (a lone ー matches nearly every cell)."""
    return bool(re.search(r"[^\W_ー・]", w))


def key_terms(query: str) -> tuple[list[str], list[str]]:
    """The query's words in key() form: each piece between hiragana and punctuation whole, its Latin / digit run and
    its other runs apart (エレキベースPB-400 -> エレキベースPB400, エレキベース, PB400), and runs of hiragana as with
    terms(). Words of 3 characters or more for the trigram index, shorter ones for LIKE."""
    q = unicodedata.normalize("NFKC", query).upper()
    words = []
    for part in NORM_BREAK.split(q):
        words.append(key(part))
        words += [key(p) for p in LATIN_RUN.findall(part)]
        words += [key(p) for p in part.split()]
    for run in re.findall(r"[\u3041-\u309fー]{3,}", unicodedata.normalize("NFKC", query)):  # ー inside a kana word
        words += [key(run), key(run[:-1])]
    words = [w for w in dict.fromkeys(words) if w and _word(w)]
    return [w for w in words if len(w) >= 3], [w for w in words if len(w) < 3]


def _like_keys(db: sqlite3.Connection, words: list[str], cur: str, limit: int) -> list[int]:
    """_like_rows on the cells in key() form."""
    if not words:
        return []
    hits = " + ".join("(k.key like ?)" for _ in words)
    q = (f"select v.record_id, max({hits}) n from value_key k join value v on v.id = k.rowid where "
         f"({' or '.join(['k.key like ?'] * len(words))})" + cur + f" group by v.record_id order by n desc limit {limit}")
    pats = [f"%{w}%" for w in words]
    return [rid for rid, _ in db.execute(q, pats + pats)]


def _like_rows(db: sqlite3.Connection, words: list[str], cur: str, limit: int = 200) -> list[int]:
    """Table rows with a cell holding one of the short words, the rows holding more of them first."""
    if not words:
        return []
    hits = " + ".join("(raw like ?)" for _ in words)
    q = (f"select record_id, max({hits}) n from value where norm_type in ('text', 'decimal') and "
         f"({' or '.join(['raw like ?'] * len(words))})"
         + cur + f" group by record_id order by n desc limit {limit}")
    pats = [f"%{w}%" for w in words]
    return [rid for rid, _ in db.execute(q, pats + pats)]


def _fts(words: list[str]) -> str:
    return " OR ".join('"' + w.replace('"', '""') + '"' for w in words)


def row_text(db: sqlite3.Connection, record_id: int) -> tuple[str, list[int]]:
    """A table row as "file / sheet row N" and "header: value" pairs, with its value ids."""
    rows = db.execute("select id, file, sheet, row_no, header, raw, norm_type, norm, status from v_value "
                      "where record_id = ? and raw is not null and raw != '' order by id", (record_id,)).fetchall()
    if not rows:
        return "", []
    _, f, sheet, row = rows[0][:4]
    shown = {i: _shown(raw, nt, norm, st) for i, _, _, _, _, raw, nt, norm, st in rows}
    pairs = {lab: (v, to) for lab, v, to in db.execute("select label_id, value_id, value_to_id from field "
                                                       "where record_id = ?", (record_id,))}
    used = {x for lab, (v, to) in pairs.items() for x in (lab, v, to)}
    parts = []
    for i, _, _, _, h, raw, *_ in rows:
        if i in pairs:  # a label -> value pair of a table without header (store.db field)
            v, to = pairs[i]
            parts.append(f"{raw}: {shown.get(v, '')}" + (f" ～ {shown[to]}" if to in shown else ""))
        elif i not in used and not (pairs and not re.search(r"\w", raw)):
            parts.append(f"{h}: {shown[i]}" if h else shown[i])
    return f"{f} / {sheet} row {row}\n{' | '.join(parts)}", [r[0] for r in rows]


_SUDACHI = None


def sudachi_terms(query: str) -> tuple[list[str], list[str]]:
    """The query's content words cut by a Japanese tokenizer (SudachiPy, split mode C: a compound stays one word):
    nouns, verbs, adjectives and symbols that are codes, without particles or auxiliaries. Words of 3 characters or
    more for the trigram index, shorter ones for LIKE."""
    global _SUDACHI
    from sudachipy import dictionary, tokenizer
    if _SUDACHI is None:
        _SUDACHI = dictionary.Dictionary().create(tokenizer.Tokenizer.SplitMode.C)
    words = [m.surface().strip("-_./") for m in _SUDACHI.tokenize(query)
             if m.part_of_speech()[0] in ("名詞", "動詞", "形容詞", "形状詞", "接頭辞", "記号") or
             re.search(r"[A-Za-z0-9]", m.surface())]
    words = list(dict.fromkeys(w for w in words if w))
    return [w for w in words if len(w) >= 3], [w for w in words if len(w) < 3]


def row_pack(db: sqlite3.Connection, record_id: int) -> tuple[list[str], list[int]]:
    """What a table row is read with (option pack): the captions of its table (of the table's first page when it runs
    over page breaks), the comments on its cells, the notes whose mark (※) its cells carry and the flags that hold
    its values back, with the text ids shown."""
    lines, tids = [], []
    bid = _block_of(db, ("row", record_id))
    for tid, text in db.execute("select t.id, t.text from text t join block b on b.file_id = t.file_id and "
                                "b.ref = t.block_ref where b.id in (?, (select block_id from record where id = ?)) "
                                "and t.kind = 'caption' order by t.id", (bid, record_id)):
        if tid not in tids:
            lines.append(f"表: {text}")
            tids.append(tid)
    for tid, cell, text in db.execute("select distinct t.id, t.cell, t.text from value v join text t on t.sheet_id = "
                                      "v.sheet_id and t.cell = v.cell and t.kind = 'comment' where v.record_id = ? "
                                      "order by t.id", (record_id,)):
        lines.append(f"コメント {cell}: {text}")
        tids.append(tid)
    for ref, in db.execute("select distinct m.from_ref from value v join relation m on m.kind = 'mark' and "
                           "m.file_id = v.file_id and m.to_ref = 'value:' || v.id where v.record_id = ?", (record_id,)):
        target, i = ref.split(":")
        if target == "text":
            lines.append("注: " + db.execute("select text from text where id = ?", (int(i),)).fetchone()[0])
            tids.append(int(i))
        else:
            lines.append("注: " + db.execute("select raw from value where id = ?", (int(i),)).fetchone()[0])
    for kind, reason, cells in db.execute("select distinct f.kind, f.reason, f.cells from value v join value_flag vf "
                                          "on vf.value_id = v.id join flag f on f.id = vf.flag_id "
                                          "where v.record_id = ?", (record_id,)):
        lines.append(f"[{kind}] {reason}")
    return lines, tids


def _text_of(db: sqlite3.Connection, key: tuple, opts: frozenset = frozenset()) -> str:
    if key[0] == "chunk":
        return db.execute("select text from chunk where id = ?", (key[1],)).fetchone()[0]
    text = row_text(db, key[1])[0]
    return "\n".join([text] + row_pack(db, key[1])[0]) if "pack" in opts else text


def rerank(query: str, texts: list[str]) -> list[float]:
    req = urllib.request.Request(RERANK, data=json.dumps({"query": query, "texts": texts}).encode(),
                                 headers={"content-type": "application/json"})
    with urllib.request.urlopen(req, timeout=300) as r:
        got = {x["index"]: x["score"] for x in json.load(r)["results"]}
    return [got.get(i, 0.0) for i in range(len(texts))]


def _block_of(db: sqlite3.Connection, key: tuple) -> int | None:
    """The table a result belongs to: the first block of a table running over page breaks (relation 'continues'),
    for a card or a row; None for text."""
    if key[0] == "row":
        b = db.execute("select block_id from record where id = ?", (key[1],)).fetchone()[0]
    else:
        kind = db.execute("select kind from chunk where id = ?", (key[1],)).fetchone()[0]
        if kind == "card":
            b = db.execute("select min(target_id) from chunk_source where chunk_id = ? and target = 'block'",
                           (key[1],)).fetchone()[0]
        elif kind == "row":
            b = db.execute("select min(r.block_id) from chunk_source s join value v on v.id = s.target_id join record "
                           "r on r.id = v.record_id where s.chunk_id = ? and s.target = 'value'", (key[1],)).fetchone()[0]
        else:
            return None
    while b is not None:  # back to the table's first page
        prev = db.execute("select p.id from block b join relation r on r.file_id = b.file_id and r.kind = 'continues' "
                          "and r.to_ref = b.ref join block p on p.file_id = b.file_id and p.ref = r.from_ref "
                          "where b.id = ?", (b,)).fetchone()
        if prev is None:
            return b
        b = prev[0]
    return b


def search(db: sqlite3.Connection, query: str, k: int = 5, old_versions: bool = False,
           opts: frozenset = frozenset({"rerank"})) -> list[dict]:
    """Chunks by vector and by exact words, and table rows holding a word of the query in a cell (a product name or a
    code: a card shows a table's first rows only), merged by reciprocal rank (60 is the usual constant of that
    method). A row hit is read from the DB, not from a chunk. Files replaced by a newer version (store.db add) are
    left out unless old_versions. opts: see the module docstring."""
    cur = "" if old_versions else " and file_id in (select id from file where replaced_by is null)"
    ids, mat = [], []
    for cid, vec in db.execute("select id, vec from chunk where vec is not null" + cur):
        ids.append(cid)
        mat.append(np.frombuffer(vec, dtype=np.float32))
    score = defaultdict(float)
    try:
        q = encode([query])[0] if ids else None
    except OSError as e:  # the embedding service is down: exact words still find chunks and rows
        print("vector search skipped:", e, file=sys.stderr)
        q = None
    if q is not None:
        sims = np.vstack(mat) @ q
        for rank, j in enumerate(np.argsort(-sims)[:50]):
            score[("chunk", ids[j])] += 1 / (60 + rank)
    if "sudachi" in opts:
        words, short = sudachi_terms(query)
    elif "norm" in opts:  # chunks by the query in NFKC form, cells by key()
        nq = unicodedata.normalize("NFKC", query)
        words, short = terms(nq), [w for w in short_terms(nq) if _word(w)]
        kwords, kshort = key_terms(query)
    else:
        words, short = terms(query), short_terms(query)
    if "norm" not in opts:
        kwords, kshort = words, short
    cells = "value_key" if "norm" in opts else "value_fts"
    if words:
        for rank, (cid,) in enumerate(db.execute("select rowid from chunk_fts where chunk_fts match ? and rowid in "
                                                 "(select id from chunk where 1" + cur + ") order by rank limit 50",
                                                 (_fts(words),))):
            score[("chunk", cid)] += 1 / (60 + rank)
    if kwords:
        seen = set()
        for (rid,) in db.execute(f"select v.record_id from {cells} join value v on v.id = {cells}.rowid "
                                 f"where {cells} match ?" + cur.replace("file_id", "v.file_id") +
                                 " order by rank limit 200", (_fts(kwords),)):
            if rid not in seen:
                seen.add(rid)
                score[("row", rid)] += 1 / (60 + len(seen) - 1)
            if len(seen) == 50:
                break
    if short:  # words of one or two characters: chunks and rows holding them, by LIKE
        like = " or ".join(["text like ?"] * len(short))
        for rank, (cid,) in enumerate(db.execute(f"select id from chunk where ({like})" + cur + " limit 50",
                                                 [f"%{w}%" for w in short])):
            score[("chunk", cid)] += 1 / (60 + rank)
    if kshort:
        rows = (_like_keys(db, kshort, cur.replace("file_id", "v.file_id"), 50) if "norm" in opts else
                _like_rows(db, kshort, cur.replace("file_id", "value.file_id"), 50))
        for rank, rid in enumerate(rows):
            score[("row", rid)] += 1 / (60 + rank)
    if "fold" in opts:
        for key in [x for x in score if x[0] == "chunk"]:  # a row chunk is its table row: one result, scores added
            rec = db.execute("select min(v.record_id), count(distinct v.record_id) from chunk c join chunk_source s "
                             "on s.chunk_id = c.id join value v on v.id = s.target_id where c.id = ? and "
                             "c.kind = 'row' and s.target = 'value'", (key[1],)).fetchone()
            if rec[1] == 1:
                score[("row", rec[0])] += score.pop(key)
    order = sorted(score, key=score.get, reverse=True)
    if "rerank" in opts and order:
        pool = order[:POOL]
        try:
            got = rerank(query, [_text_of(db, x, opts)[:2000] for x in pool])
            order = [x for _, x in sorted(zip(got, pool), key=lambda t: -t[0])] + order[POOL:]
        except OSError as e:  # the reranker is down: the merged order stands
            print("rerank skipped:", e, file=sys.stderr)
    if "group" in opts:  # one result per table, in the order of its best member; text chunks stay alone
        groups, seen_b = [], {}
        for key in order:
            b = _block_of(db, key)
            if b is None:
                groups.append([key])
            elif b in seen_b:
                seen_b[b].append(key)
            else:
                seen_b[b] = [key]
                groups.append(seen_b[b])
        out = []
        for g in groups[:k]:
            # a table result holds its best matches while they fit in one chunk's size, the reading budget of any
            # other result; the first always
            shown = [_result(db, g[0], opts)]
            for x in g[1:]:
                r = _result(db, x, opts)
                if sum(len(m["text"]) + 1 for m in shown) + len(r["text"]) > CHUNK_CHARS:
                    break
                shown.append(r)
            out.append(shown[0] if len(shown) == 1 else
                       {"kind": "table", "members": shown, "text": "\n".join(m["text"] for m in shown),
                        "sources": shown[0]["sources"]})
        return out
    return [_result(db, x, opts) for x in order[:k]]


def _result(db: sqlite3.Connection, key: tuple, opts: frozenset = frozenset()) -> dict:
    kind, i = key
    if kind == "chunk":
        ckind, text = db.execute("select kind, text from chunk where id = ?", (i,)).fetchone()
        srcs = db.execute("select target, target_id from chunk_source where chunk_id = ? limit 3", (i,)).fetchall()
        return {"chunk": i, "kind": ckind, "text": text, "sources": [where(db, t, x) for t, x in srcs]}
    text, vids = row_text(db, i)
    hit = {"record": i, "kind": "table_row", "text": text, "sources": [where(db, "value", v) for v in vids[:3]]}
    if "pack" in opts:
        lines, hit["texts"] = row_pack(db, i)
        hit["text"] = "\n".join([text] + lines)
    return hit


def main(args: list[str]) -> None:
    cmd, path = args[0], Path(args[1])
    db = sqlite3.connect(path)
    if cmd in ("build", "add"):
        build(db, only_new=cmd == "add")
        res = check(db)
        print(json.dumps(res, ensure_ascii=False, indent=1))
        path.with_suffix(".rag_check.json").write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    elif cmd == "keys":
        print(keys(db), "cells in value_key")
    elif cmd == "search":
        opts = frozenset(args[4].split(",")) if len(args) > 4 else frozenset({"rerank"})
        for hit in search(db, args[2], int(args[3]) if len(args) > 3 else 5, opts=opts):
            print(f"[{hit.get('chunk', hit.get('record'))} {hit['kind']}] {hit['sources']}\n{hit['text'][:300]}\n")
    else:
        sys.exit(__doc__)


if __name__ == "__main__":
    main(sys.argv[1:])
