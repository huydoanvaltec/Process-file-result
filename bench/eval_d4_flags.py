"""D4: the reviewer flags of ingest.formula_layers against the answers.

    .venv/bin/python -m bench.eval_d4_flags      -> out/d4_flags/<set>/<file>.json, out/d4_flags/result.json

Sets
    d4_formula   14 workbooks with formulas; the answer marks every planted case (see EXPECT below)
    d2_traps     10 workbooks; one holds the seven Excel errors (answer type "error"): checks the `error` flag
    d3_complex   13 workbooks with formulas and nothing planted for D4: any stale / override / masked_error /
                 circular / recalc_failed flag there is an extra flag

For each flag: cells expected, cells flagged, hits, misses and extra flags (all listed by address, not only counted).
Each workbook is analysed once (one LibreOffice run per workbook).

Regression check (after upgrading openpyxl, python-calamine, ks-xlsx-parser or LibreOffice, see requirements-excel.txt):
    .venv/bin/python -m bench.eval_d4_flags --check          compare with bench/baselines/d4_flags.json; exit 1 on change
    .venv/bin/python -m bench.eval_d4_flags --save-baseline  write the current hits / misses / extra flags as the baseline
"""

import json
import re
import subprocess
import sys
import time
from pathlib import Path

from bench.lo_tools import recalculated
from ingest.formula_layers import _json, analyse

ROOT = Path(__file__).resolve().parent.parent
SETS = {"d4_formula": ROOT / "data/excel_fake/d4_formula", "d2_traps": ROOT / "data/excel_fake/d2_traps",
        "d3_complex": ROOT / "data/excel_fake/d3_complex"}
OUT = ROOT / "out" / "d4_flags"
BASELINE = ROOT / "bench" / "baselines" / "d4_flags.json"
FLAGS = ["stale", "volatile", "external", "circular", "indirect", "recalc_failed", "error", "masked_error", "override", "uncached"]
# masked errors written in the answers as text rather than as a per-cell field: the notes of A1 C14 and C3 D19
# ("... che ..."), and B2 row 12 (E099 is not in 社員マスタ: the README and the file's description in its answer).
# An IFERROR / IFNA whose first argument is a single cell the answer gives as an Excel error is masked too (d2_traps B7).
MASKED_FROM_DESCRIPTION = {("B2_給与計算一覧_2026年6月", "給与計算", "B12"), ("B2_給与計算一覧_2026年6月", "給与計算", "C12"),
                           ("B2_給与計算一覧_2026年6月", "給与計算", "D12")}


def expected(stem: str, ans: dict) -> dict[str, set]:
    """Cells the answer says should carry each flag (D4 workbooks), or the Excel errors (any workbook)."""
    e = {f: set() for f in FLAGS}
    errors = {(s["name"], c["addr"]) for s in ans["sheets"] for c in s["cells"] if c.get("type") == "error"}
    for s in ans["sheets"]:
        for c in s["cells"]:
            k = (s["name"], c["addr"])
            f, note = c.get("formula", ""), c.get("note", "")
            if c.get("type") == "error" and f:
                e["error"].add(k)
            if not f and "formula_inconsistency" in c:
                e["override"].add(k)
            if not f and c.get("stale"):
                e["stale"].add(k)  # a cell of a spill range whose saved value is old
            if not f:
                continue
            if c.get("stale") and not c.get("volatile"):
                e["stale"].add(k)
            if c.get("volatile"):
                e["volatile"].add(k)
            if re.search(r"\[\d+\]", f):
                e["external"].add(k)
            if "vòng" in note:
                e["circular"].add(k)
            if "libreoffice_recalc_display" in c:
                e["recalc_failed"].add(k)
            if re.search(r"\bche\b", note) and "IFERROR" in f:
                e["masked_error"].add(k)
            m = re.fullmatch(r"=(?:_xlfn\.)?IF(?:ERROR|NA)\(\$?([A-Z]{1,3})\$?(\d+),.*\)", f)
            if m and (s["name"], m.group(1) + m.group(2)) in errors:
                e["masked_error"].add(k)
            # INDIRECT / OFFSET, written in the cell or in a defined name it uses; CHOOSE lists all its cells in the
            # formula, so it is not counted here although the answer resolves it (resolved_refs)
            if re.search(r"\b(INDIRECT|OFFSET)\(", f) or (c.get("resolved_refs") and "CHOOSE(" not in f):
                e["indirect"].add(k)
    e["masked_error"] |= {(sh, a) for st, sh, a in MASKED_FROM_DESCRIPTION if st == stem}
    return e


def main() -> None:
    result = {}
    for name, d in SETS.items():
        (OUT / name).mkdir(parents=True, exist_ok=True)
        per = {f: {"expected": 0, "flagged": 0, "hit": 0, "miss": [], "extra": []} for f in FLAGS}
        secs, wb_flags = [], []
        for x in sorted(d.glob("*.xlsx")):
            ans = json.loads(x.with_suffix(".json").read_text(encoding="utf-8"))
            t0 = time.time()
            try:
                recalc, error = recalculated(x), None
            except (RuntimeError, subprocess.TimeoutExpired) as e:
                recalc, error = None, str(e)  # no recalculation: the checks against it are skipped
            r = analyse(x, recalc=recalc, blocks=name == "d4_formula")  # D4 workbooks with the blocks of ks-xlsx-parser (the full output)
            r["recalc_error"] = error
            secs.append(round(time.time() - t0, 2))
            (OUT / name / f"{x.stem}.json").write_text(json.dumps(r, ensure_ascii=False, indent=1, default=_json), encoding="utf-8")
            got = {f: set() for f in FLAGS}
            for c in r["cells"] + r.get("spilled", []) + r["overrides"]:
                for f in c["flags"]:
                    got[f].add((c["sheet"], c["cell"]))
            exp = expected(x.stem, ans)
            planted = name == "d4_formula"
            for f in FLAGS:
                if not planted and f not in ("error", "stale", "override", "masked_error", "circular", "recalc_failed"):
                    continue  # nothing planted and nothing wrong in raising them (TODAY, links, INDIRECT are facts)
                per[f]["expected"] += len(exp[f])
                per[f]["flagged"] += len(got[f])
                per[f]["hit"] += len(exp[f] & got[f])
                per[f]["miss"] += [f"{x.stem[:24]} {s}!{a}" for s, a in sorted(exp[f] - got[f])]
                per[f]["extra"] += [f"{x.stem[:24]} {s}!{a}" for s, a in sorted(got[f] - exp[f])]
            w = r["workbook"]
            if w["calc_manual"] or w["iterate"] or w["external_links"] or r["recalc_error"]:
                wb_flags.append({"file": x.name, "calc_manual": w["calc_manual"], "iterate": w["iterate"],
                                 "external_links": w["external_links"], "recalc_error": r["recalc_error"]})
        result[name] = {"flags": per, "workbook_flags": wb_flags, "seconds": secs}
        print(f"== {name} ({len(secs)} file, {sum(secs):.1f} s)")
        for f, v in per.items():
            if v["expected"] or v["flagged"]:
                print(f"   {f:14s} đáp án {v['expected']:3d}  gắn cờ {v['flagged']:3d}  trúng {v['hit']:3d}  sót {len(v['miss'])}  thừa {len(v['extra'])}"
                      + (f"   sót: {v['miss'][:4]}" if v["miss"] else "") + (f"   thừa: {v['extra'][:4]}" if v["extra"] else ""))
        for w in wb_flags:
            print("   file:", w)
    (OUT / "result.json").write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
    # what must stay the same: per set and flag, the expected / flagged counts and the cells missed or flagged extra
    now = {st: {f: {k: v[k] for k in ("expected", "flagged", "hit", "miss", "extra")} for f, v in r["flags"].items()} for st, r in result.items()}
    if "--save-baseline" in sys.argv:
        BASELINE.parent.mkdir(parents=True, exist_ok=True)
        BASELINE.write_text(json.dumps(now, ensure_ascii=False, indent=1), encoding="utf-8")
        print("baseline saved:", BASELINE.relative_to(ROOT))
    if "--check" in sys.argv:
        base = json.loads(BASELINE.read_text(encoding="utf-8"))
        changed = [f"{st} {f}: {base[st][f]} -> {now[st][f]}" for st in base for f in base[st] if now.get(st, {}).get(f) != base[st][f]]
        print("REGRESSION CHECK:", "same as baseline" if not changed else f"{len(changed)} change(s)")
        for c in changed:
            print("  ", c)
        sys.exit(1 if changed else 0)


if __name__ == "__main__":
    main()
