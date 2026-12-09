"""Retrieval test of the D10 store: does store.rag.search bring back the cell holding the answer?

  slots  <out_dir>                       which workbook and format each of the 30 questions is about (fixed seed)
  run    <db> <questions.jsonl> <out_dir> search every question once, keep the top K results and the cells they cover
  score  <db> <gold.jsonl> <out_dir>     Hit rate, Recall, Precision, MRR, nDCG at k = 1, 3, 5, 10; a result is
                                         relevant when it covers a cell of the gold file and sheet holding an answer

The questions file holds {id, q} only; the gold file (another agent writes it) {id, file, sheet, answer, type}, or
{id, answers: [{file, sheet, answer}...], type} for a question with several answers; an answer may list `alt`
places ({file?, sheet, answer}) where the same fact is also stated, a summary sheet for instance. A
result covers the cells it was built from: a chunk its chunk_source values and texts (a table card lists its first
rows only, so the rest of the table is not covered), a table row all of its cells. Criteria: reports/d10_retrieval_rubric.md.
"""
import json
import math
import random
import re
import sqlite3
import sys
import unicodedata
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

K = 10
KS = (1, 3, 5, 10)
SEED = 20261207
N = 30
FORMATS = ["xlsx"] * 18 + ["pdf"] * 6 + ["scan"] * 6


def slots(out: Path) -> None:
    db = sqlite3.connect(f"file:{ROOT / 'out/d10/db/d10.sqlite'}?mode=ro", uri=True)
    books = sorted({re.sub(r"(_scan)?\.(pdf|xlsx?)$", "", n) for (n,) in db.execute("select name from file")})
    rnd = random.Random(SEED)
    picks = books[:] + rnd.sample(books, N - len(books))
    rnd.shuffle(picks)
    fmts = FORMATS[:]
    rnd.shuffle(fmts)
    rows = [{"id": f"q{i + 1:02d}", "workbook": b, "format": f} for i, (b, f) in enumerate(zip(picks, fmts))]
    out.mkdir(parents=True, exist_ok=True)
    (out / "slots.json").write_text(json.dumps({"seed": SEED, "slots": rows}, ensure_ascii=False, indent=1))
    print(len(rows), "slots ->", out / "slots.json")


def covered(db: sqlite3.Connection, hit: dict) -> list[dict]:
    """The cells a search result was built from, with their file, sheet and content; a result grouping a table's
    matches (search option group) covers what its members cover. A table result also shows its column headers."""
    if "members" in hit:
        return [c for m in hit["members"] for c in covered(db, m)]
    return _covered(db, hit) + [h for h in _headers(db, hit) if h["raw"] in hit.get("text", "")]  # printed ones only


def _headers(db: sqlite3.Connection, hit: dict) -> list[dict]:
    """The column headers a result shows: a card those of its table, a row (as "header: value") those of its cells."""
    if "record" in hit:
        q, arg = "c.id in (select col_id from value where record_id = ?)", hit["record"]
    else:
        q, arg = ("(c.block_id in (select target_id from chunk_source where chunk_id = ? and target = 'block') or c.id in "
                  "(select v.col_id from chunk_source s join value v on v.id = s.target_id where s.chunk_id = ? and "
                  "s.target = 'value'))"), hit["chunk"]
    return [dict(zip(("target", "id", "file", "sheet", "cell", "raw", "norm_type", "norm"), r)) for r in db.execute(
        "select 'col', c.id, f.name, s.name, null, c.header, 'text', c.header from col c join block b on b.id = "
        f"c.block_id join file f on f.id = b.file_id join sheet s on s.id = b.sheet_id where c.header is not null and {q}",
        (arg,) if "record" in hit else (arg, arg))]


def _covered(db: sqlite3.Connection, hit: dict) -> list[dict]:
    keys = ("target", "id", "file", "sheet", "cell", "raw", "norm_type", "norm")
    q = ("select 'value', v.id, f.name, s.name, v.cell, v.raw, v.norm_type, v.norm from value v "
         "join file f on f.id = v.file_id join sheet s on s.id = v.sheet_id where ")
    tq = ("select 'text', t.id, f.name, s.name, t.cell, t.text, 'text', t.text from text t "
          "join file f on f.id = t.file_id join sheet s on s.id = t.sheet_id where t.id = ?")
    if "record" in hit:  # with the captions, comments and notes it shows (search option pack)
        return ([dict(zip(keys, r)) for r in db.execute(q + "v.record_id = ?", (hit["record"],))] +
                [dict(zip(keys, db.execute(tq, (t,)).fetchone())) for t in hit.get("texts", [])])
    out = []
    for target, tid in db.execute("select target, target_id from chunk_source where chunk_id = ?", (hit["chunk"],)):
        if target == "value":
            out.append(dict(zip(keys, db.execute(q + "v.id = ?", (tid,)).fetchone())))
        elif target == "text":
            out.append(dict(zip(keys, db.execute(
                "select 'text', t.id, f.name, s.name, t.cell, t.text, 'text', t.text from text t "
                "join file f on f.id = t.file_id join sheet s on s.id = t.sheet_id where t.id = ?", (tid,)).fetchone())))
    return out


def run(dbp: Path, questions: Path, out: Path, opts: str = "") -> None:
    from store import rag
    db = sqlite3.connect(f"file:{dbp}?mode=ro", uri=True)
    opts = frozenset(o for o in str(opts).split(",") if o)
    res = []
    for line in questions.read_text(encoding="utf-8").splitlines():
        if not line.strip():
            continue
        qq = json.loads(line)
        hits = rag.search(db, qq["q"], K, opts=opts)
        res.append({"id": qq["id"], "q": qq["q"], "results": [
            {"rank": i + 1, "kind": h["kind"], "ref": h.get("chunk", h.get("record")), "text": h["text"][:400],
             "members": [m.get("chunk", m.get("record")) for m in h.get("members", [])],
             "cells": covered(db, h)} for i, h in enumerate(hits)]})
    out.mkdir(parents=True, exist_ok=True)
    (out / "results.json").write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    (out / "run.json").write_text(json.dumps({"db": str(dbp), "questions": str(questions), "opts": sorted(opts)}))
    print(len(res), "questions ->", out / "results.json")


# --- scoring -------------------------------------------------------------------------------------------------------
DATE = re.compile(r"^(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})日?$")


def norm(s) -> str:
    s = unicodedata.normalize("NFKC", str(s or ""))
    return re.sub(r"[\s,¥$]", "", s)


def as_number(s: str):
    t = re.sub(r"円$", "", norm(s))
    try:
        return Decimal(t)
    except InvalidOperation:
        return None


def as_date(s: str):
    m = DATE.match(norm(s))
    return f"{int(m[1]):04d}-{int(m[2]):02d}-{int(m[3]):02d}" if m else None


def _iso_dates(text: str) -> str:
    """A text with its dates written as 2025-07-26, whatever way it printed them (2025/7/26, 2025年7月26日)."""
    return re.sub(r"(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})日?",
                  lambda m: f"{int(m[1]):04d}-{int(m[2]):02d}-{int(m[3]):02d}", text)


def matches(answer: str, cell: dict) -> bool:
    """A number equals the cell's number (or stands alone in its text), a date its date, a text is part of its text."""
    num, day, text = as_number(answer), as_date(answer), norm(cell["raw"])
    if num is not None:
        if cell["norm_type"] in ("decimal", "percent"):
            try:
                return Decimal(cell["norm"]) == num
            except (InvalidOperation, TypeError):
                return False
        return re.search(rf"(?<![\d.]){re.escape(str(num))}(?![\d.])", re.sub(r"円", "", text)) is not None
    if day is not None:
        return cell["norm_type"] == "date" and cell["norm"] == day or day in _iso_dates(text)
    return norm(answer) != "" and norm(answer) in text


def family(name: str) -> str:
    return re.sub(r"(_scan)?\.(pdf|xlsx?)$", "", name)


def same_place(gold: dict, cell: dict, strict: bool) -> bool:
    if strict:
        if cell["file"] != gold["file"]:
            return False
        sheet = str(gold.get("sheet") or "")
        if sheet and not gold["file"].endswith((".xlsx", ".xls")) and not sheet.startswith("p"):
            sheet = f"p{sheet}"
        return not sheet or cell["sheet"] == sheet
    return family(cell["file"]) == family(gold["file"])


CELLS = ("select 'value', v.id, v.record_id, f.name, s.name, v.cell, v.raw, v.norm_type, v.norm from value v "
         "join file f on f.id = v.file_id join sheet s on s.id = v.sheet_id where f.name in ({q}) union all "
         "select 'text', t.id, null, f.name, s.name, t.cell, t.text, 'text', t.text from text t "
         "join file f on f.id = t.file_id join sheet s on s.id = t.sheet_id where f.name in ({q}) union all "
         "select 'col', c.id, null, f.name, s.name, null, c.header, 'text', c.header from col c join block b "
         "on b.id = c.block_id join file f on f.id = b.file_id join sheet s on s.id = b.sheet_id "
         "where c.header is not null and f.name in ({q})")


def relevant_units(db: sqlite3.Connection, items: list[dict], strict: bool) -> tuple[list[set], set]:
    """For each gold item, the DB cells that hold it; and every unit search can return (a table row, a chunk) that
    covers one of them: the relevant set of the query."""
    places = [[g] + [{**g, **a} for a in g.get("alt", [])] for g in items]  # the same fact stated elsewhere too
    flat = [p for ps in places for p in ps]
    names = sorted({n for (n,) in db.execute("select name from file")
                    if any(n == g["file"] if strict else family(n) == family(g["file"]) for g in flat)})
    q = ",".join("?" * len(names))
    cells = [dict(zip(("target", "id", "record", "file", "sheet", "cell", "raw", "norm_type", "norm"), c))
             for c in db.execute(CELLS.format(q=q), names * 3)] if names else []
    per_item = [{(c["target"], c["id"]) for c in cells
                 if any(same_place(g, c, strict) and matches(g["answer"], c) for g in ps)} for ps in places]
    units = set()
    for c in cells:
        key = (c["target"], c["id"])
        if any(key in s for s in per_item):
            if c["record"] is not None:
                units.add(("row", c["record"]))
            if c["target"] == "col":  # a header shows on its table's card and on each row ("header: value")
                units.update(("chunk", cid) for (cid,) in db.execute(
                    "select chunk_id from chunk_source where target = 'block' and target_id = (select block_id from "
                    "col where id = ?) union select s.chunk_id from chunk_source s join value v on v.id = s.target_id "
                    "where s.target = 'value' and v.col_id = ?", (c["id"], c["id"])))
                units.update(("row", r) for (r,) in db.execute(
                    "select distinct record_id from value where col_id = ?", (c["id"],)))
            for (cid,) in db.execute("select chunk_id from chunk_source where target = ? and target_id = ?", key):
                units.add(("chunk", cid))
    return per_item, units


def metrics(results: list[dict], per_item: list[set], n_rel: int, k: int) -> dict:
    """Standard retrieval measures at cut-off k, binary relevance: a result is relevant when it covers a cell holding
    a gold answer. Recall counts gold answers (a question may have several) covered by the top k."""
    top = results[:k]
    rel = [any((c["target"], c["id"]) in s for s in per_item for c in r["cells"]) for r in top]
    found = [any((c["target"], c["id"]) in s for r in top for c in r["cells"]) for s in per_item]
    first = next((i + 1 for i, x in enumerate(rel) if x), None)
    dcg = sum(1 / math.log2(i + 2) for i, x in enumerate(rel) if x)
    idcg = sum(1 / math.log2(i + 2) for i in range(min(k, n_rel)))
    return {"hit": int(first is not None), "recall": sum(found) / len(per_item), "precision": sum(rel) / k,
            "rr": 1 / first if first else 0.0, "ndcg": dcg / idcg if idcg else 0.0}


def score(dbp: Path, goldp: Path, out: Path) -> None:
    db = sqlite3.connect(f"file:{dbp}?mode=ro", uri=True)
    gold = {g["id"]: g for g in map(json.loads, filter(str.strip, goldp.read_text(encoding="utf-8").splitlines()))}
    res = {r["id"]: r for r in json.loads((out / "results.json").read_text(encoding="utf-8"))}
    rows = []
    for qid, g in sorted(gold.items()):
        if qid not in res:  # a question left out of this run (its document is not in the store)
            continue
        items = g.get("answers") or [{"file": g["file"], "sheet": g.get("sheet"), "answer": g["answer"],
                                      "alt": g.get("alt", [])}]
        results = res.get(qid, {}).get("results", [])
        row = {"id": qid, "type": g.get("type"), "n_answers": len(items)}
        f0 = items[0]["file"]
        row["format"] = "scan" if f0.endswith("_scan.pdf") else "pdf" if f0.endswith(".pdf") else "xlsx"
        for mode in ("strict", "family"):
            per_item, units = relevant_units(db, items, mode == "strict")
            row[mode] = {"in_db": sum(bool(s) for s in per_item), "n_relevant_units": len(units),
                         **{f"@{k}": metrics(results, per_item, len(units), k) for k in KS}}
        rows.append(row)

    def mean(sel, mode, k, m):
        return round(sum(r[mode][f"@{k}"][m] for r in sel) / len(sel), 3) if sel else None

    def table(sel):
        return {"n": len(sel), "all_answers_in_db": sum(r["strict"]["in_db"] == r["n_answers"] for r in sel),
                **{mode: {f"@{k}": {m: mean(sel, mode, k, m) for m in ("hit", "recall", "precision", "rr", "ndcg")}
                          for k in KS} for mode in ("strict", "family")}}
    groups = defaultdict(list)
    for r in rows:
        groups["type:" + str(r["type"])].append(r)
        groups["format:" + r["format"]].append(r)
    summary = {"all": table(rows),
               "answer_in_db": table([r for r in rows if r["strict"]["in_db"] == r["n_answers"]]),
               "by": {g: table(s) for g, s in sorted(groups.items())}}
    (out / "scores.json").write_text(json.dumps({"summary": summary, "rows": rows}, ensure_ascii=False, indent=1),
                                     encoding="utf-8")
    print(json.dumps(summary["all"], ensure_ascii=False, indent=1))


if __name__ == "__main__":
    cmd, a = sys.argv[1], [Path(x) for x in sys.argv[2:]]
    {"slots": lambda: slots(*a), "run": lambda: run(*a), "score": lambda: score(*a)}[cmd]()
