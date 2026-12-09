"""Runs the answering step (agent.answer) on a question set, once, and keeps every answer with its cited cells, its
check flags, the actions the model took, its time and tokens. Scoring is another agent's work (it reads the gold).

    .venv/bin/python bench/answer_eval.py <cells.sqlite> <questions.jsonl> <out_dir>
"""
import json
import sqlite3
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from agent import answer  # noqa: E402


def main(dbp: Path, questions: Path, out: Path) -> None:
    answer.model_ready()
    db = sqlite3.connect(f"file:{dbp}?mode=ro", uri=True)
    out.mkdir(parents=True, exist_ok=True)
    res = []
    for line in filter(str.strip, questions.read_text(encoding="utf-8").splitlines()):
        q = json.loads(line)
        try:
            a = answer.answer(db, q["q"])
        except Exception as e:  # a failed call is kept as such, not retried until it passes
            a = {"question": q["q"], "answer": None, "error": f"{type(e).__name__}: {e}"[:300]}
        res.append({"id": q["id"], **a})
        print(q["id"], a.get("seconds"), "s", len(a.get("flags") or []), "flags", flush=True)
    (out / "answers.json").write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    (out / "run.json").write_text(json.dumps({"db": str(dbp), "questions": str(questions), "model": answer.MODEL,
                                              "url": answer.URL, "at": time.strftime("%Y-%m-%dT%H:%M:%S")}))


if __name__ == "__main__":
    main(*map(Path, sys.argv[1:4]))
