"""Scores ingest.external_check on a set made by bench.make_external_pairs (criteria: reports/external_check_rubric.md).

Three levels, exact match with _expected.json: the source found or not for each link; the state of each copied cell
(and the source value now when it changed); the set of formula cells flagged `external_changed`.

Usage: .venv/bin/python -m bench.eval_external_check [data/excel_fake/external_pairs]
"""

from __future__ import annotations

import json
import sys
from decimal import Decimal
from pathlib import Path

from ingest.external_check import check

SET = Path(__file__).resolve().parent.parent / "data" / "excel_fake" / "external_pairs"


def num_or_text(v):
    try:
        return Decimal(str(v))
    except Exception:
        return v


def main(folder: Path) -> None:
    exp = json.loads((folder / "_expected.json").read_text(encoding="utf-8"))
    score = {"links": [0, 0], "cells": [0, 0], "flags": [0, 0]}
    wrong = []
    for name, e in exp.items():
        got = check(folder / name, [folder / c for c in e["companions"]])
        by_name = {l["name"]: l for l in got["links"]}
        for le in e["links"]:
            lg = by_name.get(le["name"])
            score["links"][1] += 1
            if lg and lg["status"] == le["status"]:
                score["links"][0] += 1
            else:
                wrong.append((name, "link", le["name"], le["status"], lg and lg["status"]))
            cells = {f'{c["sheet"]}!{c["cell"]}': c for c in (lg["cells"] if lg else [])}
            for k, ce in le["cells"].items():
                score["cells"][1] += 1
                cg = cells.get(k)
                ok = cg is not None and cg["status"] == ce["status"]
                if ok and ce["status"] == "changed":
                    ok = num_or_text(cg.get("source")) == num_or_text(ce["source"])
                if ok:
                    score["cells"][0] += 1
                else:
                    wrong.append((name, "cell", k, ce, cg and {x: cg.get(x) for x in ("status", "source")}))
        flagged = sorted(f'{c["sheet"]}!{c["cell"]}' for c in got["cells"] if "external_changed" in c["flags"])
        score["flags"][1] += 1
        if flagged == e["flagged"]:
            score["flags"][0] += 1
        else:
            wrong.append((name, "flags", e["flagged"], flagged))
    for k, (a, n) in score.items():
        print(f"{k}: {a}/{n}")
    for w in wrong:
        print("WRONG", *w)


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else SET)
