"""Retrieval test of the cell store (store.cells), and one scoring for it and for the D10 store's runs
(bench/retrieval_eval.py run): a result is relevant when one of the cells it shows holds a gold answer, in the gold
file and sheet (retrieval_eval.matches and same_place, unchanged). Only Hit rate, Recall and MRR: they need no list of
every relevant unit, which differs between the two stores.

  run    <cells.sqlite> <questions.jsonl> <out_dir> [group,head]   results.json in the format retrieval_eval writes
  score  <gold dir with gold_xlsx|pdf|scan.jsonl> <runs folder>  every <config>_<format>/results.json under the folder;
                                                                 prints numbers and question ids only
"""
import json
import sqlite3
import sys
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "bench"))
from retrieval_eval import K, KS, matches, same_place  # noqa: E402

FORMATS = ("xlsx", "pdf", "scan")


def run(dbp: Path, questions: Path, out: Path, opts: str = "") -> None:
    from store import cells
    db = sqlite3.connect(f"file:{dbp}?mode=ro", uri=True)
    res = []
    for line in filter(str.strip, questions.read_text(encoding="utf-8").splitlines()):
        q = json.loads(line)
        hits = cells.search(db, q["q"], K, group="group" in opts, head="head" in opts)
        res.append({"id": q["id"], "q": q["q"], "results": [
            {"rank": i + 1, "kind": "region" if "group" in opts else "unit", "ref": h["units"], "text": h["text"][:400],
             "cells": [{"target": "cell", "id": c["id"], "file": c["file"], "sheet": c["sheet"], "cell": c["cell"],
                        "raw": c["raw"], "norm_type": c["norm_type"], "norm": c["norm"]} for c in h["cells"]] +
                      [{"target": "comment", "id": c["id"], "file": c["file"], "sheet": c["sheet"], "cell": c["cell"],
                        "raw": c["comment"], "norm_type": "text", "norm": c["comment"]} for c in h["cells"]
                       if c["comment"]]} for i, h in enumerate(hits)]})
    out.mkdir(parents=True, exist_ok=True)
    (out / "results.json").write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    (out / "run.json").write_text(json.dumps({"db": str(dbp), "questions": str(questions), "opts": opts}))
    print(len(res), "questions ->", out / "results.json")


def _items(g: dict) -> list[list[dict]]:
    items = g.get("answers") or [{"file": g["file"], "sheet": g.get("sheet"), "answer": g["answer"],
                                  "alt": g.get("alt", [])}]
    return [[i] + [{**i, **a} for a in i.get("alt", [])] for i in items]


def question(g: dict, results: list[dict]) -> dict:
    places = _items(g)
    found_at = []  # per gold item, the first rank showing it
    rel = [any(any(same_place(p, c, True) and matches(p["answer"], c) for ps in places for p in ps)
               for c in r["cells"]) for r in results]
    for ps in places:
        found_at.append(next((r["rank"] for r in results if any(same_place(p, c, True) and matches(p["answer"], c)
                                                                for p in ps for c in r["cells"])), None))
    first = next((i + 1 for i, x in enumerate(rel) if x), None)
    return {f"@{k}": {"hit": int(first is not None and first <= k),
                      "recall": sum(f is not None and f <= k for f in found_at) / len(found_at),
                      "rr": 1 / first if first and first <= k else 0.0} for k in KS}


def score(gold_dir: Path, runs: Path) -> None:
    table = defaultdict(lambda: defaultdict(list))  # config -> format -> rows
    for d in sorted(p for p in runs.iterdir() if (p / "results.json").exists()):
        config, fmt = d.name.rsplit("_", 1)
        gold = {g["id"]: g for g in map(json.loads, filter(str.strip, (gold_dir / f"gold_{fmt}.jsonl").read_text(
            encoding="utf-8").splitlines()))}
        res = {r["id"]: r for r in json.loads((d / "results.json").read_text(encoding="utf-8"))}
        for qid, g in sorted(gold.items()):
            if qid in res:
                table[config][fmt].append({"id": qid, **question(g, res[qid]["results"])})

    def mean(rows, k, m):
        return round(sum(r[f"@{k}"][m] for r in rows) / len(rows), 2) if rows else None
    print("config | format | n | Hit@1 | Hit@10 | Recall@10 | MRR@10")
    for config in sorted(table):
        for fmt in FORMATS + ("all",):
            rows = [r for f in FORMATS for r in table[config][f]] if fmt == "all" else table[config][fmt]
            if rows:
                print(f"{config} | {fmt} | {len(rows)} | {mean(rows, 1, 'hit')} | {mean(rows, 10, 'hit')} | "
                      f"{mean(rows, 10, 'recall')} | {mean(rows, 10, 'rr')}")
    configs = sorted(table)
    print("\nper question, rank of the first relevant result (- = not in top 10):")
    for fmt in FORMATS:
        ids = sorted({r["id"] for c in configs for r in table[c][fmt]})
        for qid in ids:
            ranks = []
            for c in configs:
                r = next((x for x in table[c][fmt] if x["id"] == qid), None)
                rr = r["@10"]["rr"] if r else None
                ranks.append("n/a" if r is None else "-" if not rr else str(round(1 / rr)))
            print(fmt, qid, " ".join(f"{c}={x}" for c, x in zip(configs, ranks)))
    (runs / "scores_cells.json").write_text(json.dumps(table, indent=1), encoding="utf-8")


if __name__ == "__main__":
    cmd, a = sys.argv[1], sys.argv[2:]
    if cmd == "run":
        run(Path(a[0]), Path(a[1]), Path(a[2]), *(a[3:]))
    else:
        score(Path(a[0]), Path(a[1]))
