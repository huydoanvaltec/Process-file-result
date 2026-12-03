"""D8: pick the 30 pages of the unopened workbook set (data/holdout_excel) read in all three forms (xlsx, native PDF,
scan). Only file names and page counts are used; no page, cell or answer is looked at.

    .venv/bin/python -m bench.d8_pick_pages   -> bench/d8_holdout_pages.txt

Rules, fixed before any output was seen:
- only pages not read in D7 (bench/d7_holdout_pages.txt);
- at most 3 pages per file, so that no file carries the set;
- 15 pages from groups C and D (invoices, quotes, orders, price lists: the financial fields and the arithmetic checks
  apply there) and 15 from groups A and B (text, lists);
- seed 20261202 (the day of the pick).
"""

from __future__ import annotations

import random
import subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCAN = ROOT / "data" / "holdout_excel" / "scan"
D7 = ROOT / "bench" / "d7_holdout_pages.txt"
OUT = ROOT / "bench" / "d8_holdout_pages.txt"
SEED = 20261202
PER_FILE = 3
QUOTA = {"CD": 15, "AB": 15}


def page_count(pdf: Path) -> int:
    info = subprocess.run(["pdfinfo", str(pdf)], capture_output=True, text=True, check=True).stdout
    return int(next(l.split()[1] for l in info.splitlines() if l.startswith("Pages:")))


def main() -> None:
    used: dict[str, set[int]] = {}
    for line in D7.read_text(encoding="utf-8").splitlines():
        if line.strip() and not line.startswith("#"):
            stem, *pages = line.split()
            used[stem] = {int(p) for p in pages}
    rng = random.Random(SEED)
    pools: dict[str, list[tuple[str, int]]] = {"CD": [], "AB": []}
    for pdf in sorted(SCAN.glob("*_scan.pdf")):
        stem = pdf.stem
        free = [p for p in range(1, page_count(pdf) + 1) if p not in used.get(stem, set())]
        pages = sorted(rng.sample(free, min(PER_FILE, len(free))))
        pools["CD" if stem[0] in "CD" else "AB"] += [(stem, p) for p in pages]
    picks: dict[str, list[int]] = {}
    for group, n in QUOTA.items():
        pool = pools[group]
        for stem, p in (pool if len(pool) <= n else rng.sample(pool, n)):
            picks.setdefault(stem, []).append(p)
    lines = [
        "# D8 on the unopened workbook set: the pages read as xlsx, native PDF and scan (bench/d8_pick_pages.py,",
        f"# seed {SEED}; picked from file names and page counts only, before any output was seen). Pages not read in D7,",
        f"# at most {PER_FILE} per file, {QUOTA['CD']} from groups C/D and {QUOTA['AB']} from groups A/B.",
    ]
    lines += [f"{stem} {' '.join(map(str, sorted(ps)))}" for stem, ps in sorted(picks.items())]
    OUT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n".join(lines), f"\n{sum(map(len, picks.values()))} pages", sep="\n")


if __name__ == "__main__":
    main()
