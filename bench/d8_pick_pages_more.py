"""D8, second set: more pages of the unopened workbook set for the criteria the first 30 pages hardly held (merged
cells, total rows, data regions: 3 merges and 4 total rows on those pages). Only file names and page counts are
used; no page, cell or answer is looked at.

    .venv/bin/python -m bench.d8_pick_pages_more   -> bench/d8_holdout_pages_more.txt

Rules, fixed before any output was seen:
- only pages read neither in D7 (bench/d7_holdout_pages.txt) nor in D8 (bench/d8_holdout_pages.txt);
- groups C and D (invoices, quotes, orders, price lists) and A (forms, manuals, rules laid out on a grid), whose
  layouts carry merged cells and totals; group B (master lists) is left out;
- at most 3 pages per file; a file with more free pages gets 3 drawn with seed 20261203.
"""

from __future__ import annotations

import random
from pathlib import Path

from bench.d8_pick_pages import SCAN, page_count

ROOT = Path(__file__).resolve().parent.parent
USED = [ROOT / "bench" / "d7_holdout_pages.txt", ROOT / "bench" / "d8_holdout_pages.txt"]
OUT = ROOT / "bench" / "d8_holdout_pages_more.txt"
SEED = 20261203
PER_FILE = 3
GROUPS = "ACD"


def main() -> None:
    used: dict[str, set[int]] = {}
    for f in USED:
        for line in f.read_text(encoding="utf-8").splitlines():
            if line.strip() and not line.startswith("#"):
                stem, *pages = line.split()
                used.setdefault(stem, set()).update(int(p) for p in pages)
    rng = random.Random(SEED)
    picks = {}
    for pdf in sorted(SCAN.glob("*_scan.pdf")):
        if pdf.stem[0] not in GROUPS:
            continue
        free = [p for p in range(1, page_count(pdf) + 1) if p not in used.get(pdf.stem, set())]
        if free:
            picks[pdf.stem] = sorted(free if len(free) <= PER_FILE else rng.sample(free, PER_FILE))
    lines = [
        "# D8 second set (bench/d8_pick_pages_more.py, seed 20261203; file names and page counts only): pages read in",
        f"# neither D7 nor D8, groups {', '.join(GROUPS)}, at most {PER_FILE} per file.",
    ]
    lines += [f"{stem} {' '.join(map(str, ps))}" for stem, ps in picks.items()]
    OUT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n".join(lines), f"{sum(map(len, picks.values()))} pages", sep="\n")


if __name__ == "__main__":
    main()
