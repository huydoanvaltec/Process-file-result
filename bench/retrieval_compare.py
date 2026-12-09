"""Scores every run under a folder (<config>_<format>/, made by bench/retrieval_eval.py run) against the per-format
gold, cell and table level, and prints one table: configs by format, plus all formats pooled. Only numbers and question
ids are printed, no question or answer text.

  .venv/bin/python bench/retrieval_compare.py <gold dir with gold_xlsx|pdf|scan.jsonl> <runs folder>
"""
import contextlib
import io
import json
import sys
from collections import defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import retrieval_eval  # noqa: E402
import retrieval_eval_block  # noqa: E402

FORMATS = ("xlsx", "pdf", "scan")


def main(gold_dir: Path, runs: Path) -> None:
    per = defaultdict(dict)  # config -> format -> rows
    for d in sorted(p for p in runs.iterdir() if (p / "results.json").exists()):
        config, fmt = d.name.rsplit("_", 1)
        db = Path(json.loads((d / "run.json").read_text())["db"])
        gold = gold_dir / f"gold_{fmt}.jsonl"
        with contextlib.redirect_stdout(io.StringIO()):
            retrieval_eval.score(db, gold, d)
            retrieval_eval_block.main(db, gold, d)
        cell = {r["id"]: r for r in json.loads((d / "scores.json").read_text())["rows"]}
        block = {r["id"]: r for r in json.loads((d / "scores_block.json").read_text())["rows"]}
        per[config][fmt] = [{"id": i, "type": c["type"], "c": c["strict"], "b": block[i]} for i, c in cell.items()]

    def line(rows):
        n = len(rows)
        m = lambda f: sum(f(r) for r in rows) / n if n else 0
        return (f"{n:>3} | {m(lambda r: r['c']['@1']['hit']):.2f} | {m(lambda r: r['c']['@5']['hit']):.2f} | "
                f"{m(lambda r: r['c']['@10']['hit']):.2f} | {m(lambda r: r['c']['@10']['recall']):.2f} | "
                f"{m(lambda r: r['c']['@10']['rr']):.2f} | {m(lambda r: r['b']['@10']['hit']):.2f}")
    print("config | format | n | Hit@1 | Hit@5 | Hit@10 | Recall@10 | MRR@10 | table Hit@10")
    for config in per:
        for fmt in FORMATS:
            if fmt in per[config]:
                print(f"{config} | {fmt} | {line(per[config][fmt])}")
        print(f"{config} | all | {line([r for f in per[config].values() for r in f])}")
    print("\nfirst rank of the answer cell per question (strict, '-' = not in top 10):")
    for fmt in FORMATS:
        ids = sorted({r["id"] for c in per.values() for r in c.get(fmt, [])})
        print(f"[{fmt}] " + " ".join(ids))
        for config in per:
            got = {r["id"]: r["c"]["@10"]["rr"] for r in per[config].get(fmt, [])}
            print(f"  {config:<11} " + " ".join(f"{round(1 / got[i]) if got.get(i) else '-':>3}" for i in ids))


if __name__ == "__main__":
    main(Path(sys.argv[1]), Path(sys.argv[2]))
