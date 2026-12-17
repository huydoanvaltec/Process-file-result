"""The evidence each answer of a run was given, rebuilt for RAGAS (bench/ragas_eval.py): the steps an answer's trace
records (the first search with the question, then each search, read or filter the model asked for) are made again
through the same Session of agent.answer on the same store. Search is deterministic (the same index, vectors and
reranker), so the texts are those the model read. The run's own answer.py is used when given (the code the run was
made with), else the current one.

    .venv/bin/python bench/ragas_contexts.py <cells.sqlite> <answers.json> <out contexts.json> [<answer.py of the run>]
"""
import importlib.util
import json
import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))


def load_answer(path: Path | None):
    if path is None:
        from agent import answer
        return answer
    spec = importlib.util.spec_from_file_location("run_answer", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def contexts(answer, db: sqlite3.Connection, row: dict) -> list[str]:
    s = answer.Session(db)
    trace = row.get("trace") or []
    out = [s.search(row["question"])]
    for act in trace[1:]:
        kind = act.get("action")
        if kind == "search":
            out.append(s.search(act.get("query", "")))
        elif kind == "read":
            out.append(s.read(act.get("region"), act.get("start") or 0))
        elif kind == "filter":
            out.append(s.filter(act.get("region"), act.get("col", ""), act.get("op", ""), act.get("value", "")))
    return out


def main(dbp: str, answers: str, out: str, run_code: str | None = None) -> None:
    answer = load_answer(Path(run_code) if run_code else None)
    db = sqlite3.connect(f"file:{dbp}?mode=ro", uri=True)
    rows = json.loads(Path(answers).read_text(encoding="utf-8"))
    got = {r["id"]: contexts(answer, db, r) for r in rows if not r.get("error")}
    Path(out).write_text(json.dumps(got, ensure_ascii=False, indent=1), encoding="utf-8")
    print(len(got), "contexts ->", out)


if __name__ == "__main__":
    main(*sys.argv[1:])
