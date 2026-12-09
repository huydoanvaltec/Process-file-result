"""Table-level view of a retrieval run (bench/retrieval_eval.py run): a result is relevant when it covers any cell of
the table (block) that holds a gold answer, or the very text line when the answer is a line of text outside tables.
Same gold, same results.json; no nDCG (several results of one table would all count, the ideal list is not defined at this level); the cell-level numbers stay the main ones. Hit rate, Recall and MRR at k = 1, 3, 5, 10.

  .venv/bin/python bench/retrieval_eval_block.py <db> <gold.jsonl> <out_dir>   (writes <out_dir>/scores_block.json)
"""
import json
import sqlite3
import sys
from collections import defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from retrieval_eval import KS, relevant_units  # noqa: E402


def unit(db, cache, target, tid):
    """The table a cell belongs to, or the text line itself."""
    if (target, tid) not in cache:
        if target == "value":
            cache[(target, tid)] = ("block", db.execute("select r.block_id from value v join record r on r.id = "
                                                        "v.record_id where v.id = ?", (tid,)).fetchone()[0])
        elif target == "col":  # a column header belongs to its table
            cache[(target, tid)] = ("block", db.execute("select block_id from col where id = ?", (tid,)).fetchone()[0])
        else:
            cache[(target, tid)] = ("text", tid)
    return cache[(target, tid)]


def main(dbp: Path, goldp: Path, out: Path) -> None:
    db = sqlite3.connect(f"file:{dbp}?mode=ro", uri=True)
    gold = [json.loads(x) for x in goldp.read_text(encoding="utf-8").splitlines() if x.strip()]
    res = {r["id"]: r for r in json.loads((out / "results.json").read_text(encoding="utf-8"))}
    cache, rows = {}, []
    for g in gold:
        if g["id"] not in res:  # a question left out of this run (its document is not in the store)
            continue
        items = g.get("answers") or [{"file": g["file"], "sheet": g.get("sheet"), "answer": g["answer"],
                                      "alt": g.get("alt", [])}]
        per_item, _ = relevant_units(db, items, True)
        want = [{unit(db, cache, t, i) for t, i in s} for s in per_item]
        everything = set().union(*want) if want else set()
        covers = [{unit(db, cache, c["target"], c["id"]) for c in r["cells"]} for r in res[g["id"]]["results"]]
        row = {"id": g["id"], "type": g.get("type"), "n_answers": len(items), "in_db": sum(bool(w) for w in want)}
        for k in KS:
            rel = [bool(c & everything) for c in covers[:k]]
            found = [any(c & w for c in covers[:k]) for w in want]
            first = next((i + 1 for i, x in enumerate(rel) if x), None)
            row[f"@{k}"] = {"hit": int(first is not None), "recall": sum(found) / len(want),
                            "rr": 1 / first if first else 0.0, "first": first}
        rows.append(row)
    mean = lambda sel, k, m: round(sum(r[f"@{k}"][m] for r in sel) / len(sel), 3) if sel else None
    table = lambda sel: {"n": len(sel), **{f"@{k}": {m: mean(sel, k, m) for m in ("hit", "recall", "rr")}
                                           for k in KS}}
    by = defaultdict(list)
    for r in rows:
        by["type:" + str(r["type"])].append(r)
    summary = {"all": table(rows), "by": {k: table(v) for k, v in sorted(by.items())}}
    (out / "scores_block.json").write_text(json.dumps({"summary": summary, "rows": rows}, ensure_ascii=False, indent=1))
    print(json.dumps(summary, ensure_ascii=False, indent=1))
    cell = {r["id"]: r for r in json.loads((out / "scores.json").read_text())["rows"]}
    print("cell-level hit@10 -> table-level hit@10 (only the questions that differ):")
    for r in rows:
        c = cell[r["id"]]["strict"]["@10"]["hit"]
        if c != r["@10"]["hit"]:
            print(" ", r["id"], r["type"], "cell", c, "-> table", r["@10"]["hit"], "first rank", r["@10"]["first"])


if __name__ == "__main__":
    main(*[Path(a) for a in sys.argv[1:4]])
