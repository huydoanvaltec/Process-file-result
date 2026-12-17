"""D5: run each tool that lists what a formula reads on the D5 workbooks (the 14 of D4 and the 5 of
data/excel_fake/d5_tables), and keep what it returns.

    .venv/bin/python -m bench.run_d5_tools [tool ...]      -> out/d5_probe/<tool>/<file>.json

Every output has the same shape, {"refs": {"Sheet!A1": [reference, ...]}, "_seconds": s}, where a reference is
written as the tool gives it, only with its sheet added when the tool leaves it implicit and the workbook prefix
some tools add ('[book.xlsx]Sheet'!A1) dropped. Nothing else is changed; bench.eval_d5_relations normalises and
scores.

Tools
    d4_ranges     `_ranges` of ingest/formula_layers.py (D4) on openpyxl's formula text: defined names replaced by
                  what they refer to, 3-D references split per sheet, other workbooks and INDIRECT targets left out
    tokenizer     openpyxl's formula Tokenizer: every operand of type RANGE (names stay names)
    xlcalculator  xlcalculator 0.5.0 (MIT): `Formula.terms` of every formula cell
    formulas      formulas 1.3.4 (EUPL 1.1+): the inputs of every cell of `ExcelModel`
    lo_uno        LibreOffice 26.2 through UNO: `queryPrecedents(False)` of every formula cell
                  (bench/d5_lo_precedents.py, run by LibreOffice's own Python)
    ks_deps       ks-xlsx-parser 0.2.1 (MIT): the `dependency_graph` it builds while parsing (every formula reference,
                  across sheets, to other workbooks and to defined names); run in its own package folder
    proposed      ingest/relations.py with ks-xlsx-parser blocks (--blocks); proposed_resolve adds --resolve

Each workbook runs in its own process with a 6 GB memory cap and a 300 s limit (xlcalculator ran out of memory on
one workbook in D4).
"""

from __future__ import annotations

import json
import re
import resource
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PKGS = ROOT / "out" / "xlsx_tools_pkgs"
sys.path[:0] = [str(PKGS / "d4" / "xlcalculator"), str(PKGS / "d4" / "xlcalculator_deps"), str(PKGS / "d4" / "formulas")]
import openpyxl  # noqa: E402
from openpyxl.formula.tokenizer import Tokenizer  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

SRCS = [ROOT / "data" / "excel_fake" / "day5"]
OUT = ROOT / "out" / "d5_probe"
BIG = 1_048_576


def formula_cells(path: Path) -> tuple[dict[str, str], list[str], dict[str, str]]:
    """{"Sheet!A1": formula text} from openpyxl (copied-down shared formulas translated), sheet names, names."""
    wf = openpyxl.load_workbook(path)
    out = {}
    for ws in wf.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                text = v.text if type(v).__name__ == "ArrayFormula" else v if isinstance(v, str) and v.startswith("=") else None
                if text:
                    out[f"{ws.title}!{c.coordinate}"] = text
    return out, wf.sheetnames, {k: d.attr_text for k, d in wf.defined_names.items()}


def t_d4_ranges(p: Path) -> dict:
    from ingest.formula_layers import _ranges
    fs, sheets, names = formula_cells(p)
    out = {}
    for t, f in fs.items():
        refs = []
        for s, c1, r1, c2, r2 in _ranges(f, t.rsplit("!", 1)[0], sheets, names):
            a = f"{get_column_letter(c1)}{r1}"
            if (c2, r2) != (c1, r1):
                a += f":{get_column_letter(c2)}{r2}" if r2 != BIG else ""
            if r2 == BIG:
                a = f"{get_column_letter(c1)}:{get_column_letter(c2)}"
            refs.append(f"'{s}'!{a}")
        out[t] = refs
    return {"refs": out}


def t_tokenizer(p: Path) -> dict:
    fs, _, _ = formula_cells(p)
    out = {}
    for t, f in fs.items():
        here = t.rsplit("!", 1)[0]
        toks = Tokenizer(f).items
        out[t] = [x.value if "!" in x.value or not re.fullmatch(r"\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}", x.value)
                  else f"'{here}'!{x.value}" for x in toks if x.type == "OPERAND" and x.subtype == "RANGE"]
    return {"refs": out}


def t_xlcalculator(p: Path) -> dict:
    from xlcalculator import ModelCompiler
    m = ModelCompiler().read_and_parse_archive(str(p))
    out = {}
    for a, cell in m.cells.items():
        if cell.formula and cell.formula.formula:
            out[a.replace("'", "")] = list(cell.formula.terms)
    return {"refs": out}


def t_formulas(p: Path) -> dict:
    import formulas
    xm = formulas.ExcelModel().loads(str(p)).finish()
    sheets = {s.upper(): s for s in openpyxl.load_workbook(p, read_only=True).sheetnames}

    def plain(ref: str) -> str:
        m = re.match(r"^'?\[([^\]]*)\](.*?)'?!(.*)$", ref)
        if not m:
            return ref
        book, sh, a = m.groups()
        if book != p.name:
            return f"'[{book}]{sh}'!{a}"
        return f"'{sheets.get(sh.upper(), sh)}'!{a}"

    out = {}
    for k, cell in xm.cells.items():
        ins = list(getattr(cell, "inputs", None) or [])
        if ins or str(getattr(cell, "value", "")).startswith("="):
            t = plain(str(cell.output)).replace("'", "")
            out[t] = [plain(str(x)) for x in ins]
    return {"refs": out}


def t_lo_uno(p: Path) -> dict:
    lo = sorted(PKGS.glob("libreoffice/opt/*/program/python"))[-1]
    import shutil
    import tempfile
    with tempfile.TemporaryDirectory() as t:
        shutil.copy(p, Path(t) / "book.xlsx")  # LibreOffice does not open some paths with spaces / Japanese
        r = subprocess.run([str(lo), str(ROOT / "bench" / "d5_lo_precedents.py"), str(Path(t) / "book.xlsx"),
                            str(Path(t) / "o.json")], capture_output=True, text=True, timeout=280)
        if not (Path(t) / "o.json").exists():
            return {"ERROR": (r.stderr or r.stdout)[-300:]}
        got = json.loads((Path(t) / "o.json").read_text(encoding="utf-8"))
    return {"refs": {k: [f"'{x.rsplit('!', 1)[0]}'!{x.rsplit('!', 1)[1]}" for x in v] for k, v in got["precedents"].items()}}


KS_DEPS = """
import sys, json, ks_xlsx_parser as k
w = k.parse_workbook(path=sys.argv[1]).workbook
out = {}
for e in w.dependency_graph.edges:
    t = e.target_coord.to_a1() if e.target_coord else e.target_range.to_a1() if e.target_range else None
    sh = e.target_sheet or e.source_sheet
    if e.external_workbook and t:
        ref = f"'[{e.external_workbook}]{sh}'!{t}"
    elif e.named_range_name:
        ref = e.named_range_name
    elif t:
        ref = f"'{sh}'!{t}"
    else:
        ref = e.target_ref_string
    out.setdefault(f"{e.source_sheet}!{e.source_coord.to_a1()}", []).append(ref)
print(json.dumps(out, ensure_ascii=False))
"""


def t_ks_deps(p: Path) -> dict:
    code = f"import sys; sys.path.insert(0, {str(PKGS / 'ks_xlsx_parser')!r})\n" + KS_DEPS
    r = subprocess.run([sys.executable, "-I", "-c", code, str(p)], capture_output=True, text=True, timeout=280)
    if r.returncode:
        return {"ERROR": (r.stderr or "")[-300:]}
    return {"refs": json.loads(r.stdout)}


def t_proposed(p: Path) -> dict:
    from ingest.relations import analyse
    return analyse(p, blocks=True)


def t_proposed_resolve(p: Path) -> dict:
    from bench.lo_tools import resolve_dynamic
    from ingest.relations import Workbook, analyse
    return analyse(p, resolved=resolve_dynamic(Workbook(p)), blocks=True)


TOOLS = {"d4_ranges": t_d4_ranges, "tokenizer": t_tokenizer, "xlcalculator": t_xlcalculator, "formulas": t_formulas,
         "lo_uno": t_lo_uno, "ks_deps": t_ks_deps, "proposed": t_proposed, "proposed_resolve": t_proposed_resolve}


def one(tool: str, path: Path) -> None:
    """Child process: one tool on one workbook."""
    resource.setrlimit(resource.RLIMIT_AS, (6 << 30, 6 << 30))
    t0 = time.time()
    try:
        res = TOOLS[tool](path)
    except Exception as e:  # noqa: BLE001 - the tool's own error is the result
        res = {"ERROR": f"{type(e).__name__}: {str(e)[:300]}"}
    res["_seconds"] = round(time.time() - t0, 3)
    (OUT / tool / f"{path.stem}.json").write_text(json.dumps(res, ensure_ascii=False, indent=1, default=str),
                                                  encoding="utf-8")


def main() -> None:
    if len(sys.argv) == 4 and sys.argv[1] == "--one":
        return one(sys.argv[2], Path(sys.argv[3]))
    for tool in sys.argv[1:] or list(TOOLS):
        (OUT / tool).mkdir(parents=True, exist_ok=True)
        for p in sorted(x for src in SRCS for x in src.glob("*.xlsx")):
            try:
                subprocess.run([sys.executable, "-m", "bench.run_d5_tools", "--one", tool, str(p)], cwd=ROOT,
                               timeout=300, capture_output=True)
            except subprocess.TimeoutExpired:
                (OUT / tool / f"{p.stem}.json").write_text(json.dumps({"ERROR": "timeout 300 s"}), encoding="utf-8")
            r = json.loads((OUT / tool / f"{p.stem}.json").read_text(encoding="utf-8")) \
                if (OUT / tool / f"{p.stem}.json").exists() else {"ERROR": "no output (killed)"}
            print(f"{tool:12s} {p.name}: {'ERROR ' + r['ERROR'][:80] if 'ERROR' in r else str(len(r['refs'])) + ' cells'}"
                  f" {r.get('_seconds', '')}s")


if __name__ == "__main__":
    main()
