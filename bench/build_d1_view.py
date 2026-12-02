"""D1 page on /days: the test sets (what each folder holds, per file group / level / features) and the raw index of each.

    .venv/bin/python -m bench.build_d1_view      -> out/d1_view/summary.json

Only the sets in data/excel_fake (dev). The unopened holdout is not read here; its files are not listed.
"""

from __future__ import annotations

import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SETS = ROOT / "data" / "excel_fake"
OUT = ROOT / "out" / "d1_view"


def main() -> None:
    sets = []
    for p in sorted(SETS.glob("*/index.json")):
        raw = json.loads(p.read_text(encoding="utf-8"))
        if p.parent.name == "pdf":
            t = raw["totals"]
            sets.append({"id": "pdf", "folder": "pdf", "kind": "pdf", "n": len(raw["triplets"]), "totals": t,
                         "files": [{"file": x["id"], "group": x["group"], "level": x["level"], "pages": x["pages"],
                                    "scans": sorted(x["scans"])} for x in raw["triplets"]],
                         "raw": {k: v for k, v in raw.items() if k != "triplets"}})
            continue
        files = raw["files"]
        sets.append({"id": p.parent.name, "folder": p.parent.name, "kind": "xlsx", "n": len(files),
                     "plan_days": sorted({d for f in files for d in f.get("plan_days", [])}),
                     "files": [{k: f.get(k) for k in ("file", "group", "level", "route", "sheets", "cells", "formulas", "tables", "plan_days", "features")}
                               for f in files],
                     "raw": raw})
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / "summary.json").write_text(json.dumps({"sets": sets}, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"{len(sets)} sets, {sum(s['n'] for s in sets)} entries -> {OUT / 'summary.json'}")


if __name__ == "__main__":
    main()
