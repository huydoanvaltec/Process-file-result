"""RAGAS scores of an answer run (agent.answer via bench/answer_eval.py), the judge an OpenAI-compatible server:
    faithfulness        share of the answer's statements the evidence it was given supports (hallucination)
    context_recall      share of the reference answer's statements the evidence supports (did search bring it)
    factual_correctness the answer's statements against the reference answer's (F1)
An answer that is empty or failed gets no score and is counted apart. The reference is the gold `expected` text; this
script reads the gold, so another agent than the developers runs it (CLAUDE.md 6).

Runs in its own environment (RAGAS 0.4, Apache-2.0; scikit-network, which only its test set generator needs, left out).

    <ragas venv>/bin/python bench/ragas_eval.py <answers.json> <contexts.json> <gold.jsonl> <out.json>
        [--url http://10.0.0.44:8000/v1] [--model openai/gpt-oss-20b] [--no-reference] [--only faithfulness,...]
"""
import argparse
import asyncio
import json
from pathlib import Path

import instructor
from openai import AsyncOpenAI
from ragas.llms.base import llm_factory
from ragas.metrics.collections import ContextRecall, FactualCorrectness, Faithfulness

PARALLEL = 16  # questions judged at once: vLLM batches requests, a few at a time leaves the GPU idle


async def judge(row, ctx, ref, metrics, sem):
    async with sem:
        out = {"id": row["id"]}
        if row.get("error") or not (row.get("answer") or "").strip():
            out["no_answer"] = True
            return out
        for name, m in metrics.items():
            try:
                if name == "faithfulness":
                    r = await m.ascore(user_input=row["question"], response=row["answer"], retrieved_contexts=ctx)
                elif name == "context_recall":
                    r = await m.ascore(user_input=row["question"], retrieved_contexts=ctx, reference=ref)
                else:
                    r = await m.ascore(response=row["answer"], reference=ref)
                out[name] = r.value
            except Exception as e:  # a judge reply it cannot read is kept as such, not retried until it passes
                out[name] = None
                out.setdefault("judge_errors", {})[name] = f"{type(e).__name__}: {e}"[:200]
        return out


async def main(a) -> None:
    rows = json.loads(Path(a.answers).read_text(encoding="utf-8"))
    ctxs = json.loads(Path(a.contexts).read_text(encoding="utf-8"))
    gold = {} if a.no_reference else {g["id"]: g.get("expected") for g in map(
        json.loads, filter(str.strip, Path(a.gold).read_text(encoding="utf-8").splitlines()))}
    client = AsyncOpenAI(base_url=a.url, api_key="none", timeout=600)
    llm = llm_factory(a.model, client=client, mode=instructor.Mode.JSON, max_tokens=4000)
    metrics = {"faithfulness": Faithfulness(llm=llm)}
    if not a.no_reference:
        metrics |= {"context_recall": ContextRecall(llm=llm), "factual_correctness": FactualCorrectness(llm=llm)}
    if a.only:
        metrics = {k: v for k, v in metrics.items() if k in a.only.split(",")}
    sem = asyncio.Semaphore(PARALLEL)
    rows = [r for r in rows if a.no_reference or r["id"] in gold]
    res = await asyncio.gather(*[judge(r, ctxs.get(r["id"], []), gold.get(r["id"]), metrics, sem) for r in rows])

    def mean(k):
        v = [x[k] for x in res if x.get(k) is not None]
        return round(sum(v) / len(v), 3) if v else None
    summary = {"n": len(res), "no_answer": sum(1 for x in res if x.get("no_answer")),
               "judge_errors": sum(1 for x in res if x.get("judge_errors")),
               **{k: mean(k) for k in metrics},
               "unfaithful_answers": sum(1 for x in res if x.get("faithfulness") is not None and x["faithfulness"] < 1)}
    Path(a.out).write_text(json.dumps({"summary": summary, "rows": res}, ensure_ascii=False, indent=1),
                           encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False))


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    for k in ("answers", "contexts", "gold", "out"):
        p.add_argument(k)
    p.add_argument("--url", default="http://10.0.0.44:8000/v1")
    p.add_argument("--model", default="openai/gpt-oss-20b")
    p.add_argument("--no-reference", action="store_true")
    p.add_argument("--only", default="")
    asyncio.run(main(p.parse_args()))
