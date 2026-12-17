"""D4+5: check the cells the graph says a flagged cell feeds against what LibreOffice actually changes.

For every cell of `review` (ingest.relations.annotate on the D4 workbooks, as out/d4_view holds it), a copy of the
workbook is saved with only that cell changed, both copies are recalculated by LibreOffice, and the cells whose value
differs are compared with the cell's `feeds`. Two sources that share no code: the graph is read from the formula
text, the change is computed.

The change: a number gets + 12345.678 (not round, so rounding to units or thousands does not absorb it; large enough
to cross any threshold a quote uses), a text gets a suffix, a date one day, TRUE / FALSE the other. Both copies go
through openpyxl, so what openpyxl drops on saving is dropped from both. Cells flagged volatile (TODAY / NOW and the
cells computed from them) are left out: NOW changes between any two runs. A cell the graph lists but LibreOffice does
not change can be a formula that ignores the change (IF on another branch, a comparison that stays true): those are
listed.

    .venv/bin/python -m bench.check_d4_spread      -> out/d4_spread/result.json and a table
"""

import datetime as dt
import json
import tempfile
from pathlib import Path

import openpyxl

from bench.lo_tools import recalculated
from ingest.formula_layers import same

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "data" / "excel_fake" / "d4_formula"
VIEW = ROOT / "out" / "d4_view"
OUT = ROOT / "out" / "d4_spread"
DELTA = 12345.678


def changed(v):
    if isinstance(v, bool):
        return not v
    if isinstance(v, (int, float)):
        return v + DELTA
    if isinstance(v, dt.datetime):
        return v + dt.timedelta(days=1)
    if isinstance(v, str):
        return v + "_x"
    return DELTA


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    rows, tot = [], {"roots": 0, "listed": 0, "agree": 0, "listed_not_changed": 0, "changed_not_listed": 0}
    for vp in sorted(VIEW.glob("*.json")):
        if vp.name == "summary.json":
            continue
        view = json.loads(vp.read_text(encoding="utf-8"))
        review = (view.get("flags") or {}).get("review") or []
        if not review:
            continue
        x = SRC / view["file"]
        values = {f"{c['sheet']}!{c['cell']}": (c["recalculated"] if c.get("recalculated") is not None else c.get("saved"))
                  for c in view["flags"]["cells"]}
        values.update({f"{c['sheet']}!{c['cell']}": c.get("value", c.get("saved")) for k in ("overrides", "spilled")
                       for c in view["flags"].get(k, [])})
        volatile = {f"{c['sheet']}!{c['cell']}" for c in view["flags"]["cells"] if "volatile" in c["flags"]}
        with tempfile.TemporaryDirectory() as t:
            base = Path(t) / "base.xlsx"
            openpyxl.load_workbook(x).save(base)
            before = recalculated(base)
            for r in review:
                s, a = r["cell"].rsplit("!", 1)
                wb = openpyxl.load_workbook(x)
                wb[s][a].value = changed(values.get(r["cell"]))
                mod = Path(t) / "mod.xlsx"
                wb.save(mod)
                after = recalculated(mod)
                diff = {f"{k[0]}!{k[1]}" for k in set(before) | set(after) if not same(before.get(k), after.get(k))} - {r["cell"]} - volatile
                listed = set(r["feeds"])
                row = {"file": view["file"], "cell": r["cell"], "flags": r["flags"], "listed": len(listed),
                       "agree": len(listed & diff), "listed_not_changed": sorted(listed - diff),
                       "changed_not_listed": sorted(diff - listed)}
                rows.append(row)
                tot["roots"] += 1
                tot["listed"] += len(listed)
                tot["agree"] += len(listed & diff)
                tot["listed_not_changed"] += len(listed - diff)
                tot["changed_not_listed"] += len(diff - listed)
                print(f"{view['file'][:26]:26} {r['cell']:22} {','.join(r['flags']):14} listed {len(listed):3}  changed too {len(listed & diff):3}"
                      f"  listed only {len(listed - diff):2}  changed only {len(diff - listed):2}", flush=True)
    (OUT / "result.json").write_text(json.dumps({"total": tot, "rows": rows}, ensure_ascii=False, indent=1), encoding="utf-8")
    print("total", tot)


if __name__ == "__main__":
    main()
