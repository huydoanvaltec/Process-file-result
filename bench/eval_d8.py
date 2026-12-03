"""D8: score the three readings of the same pages (bench/run_d8.py: xlsx, native PDF, scan) against one answer, on
the six criteria of reports/d8_rubric.md, and put every miss in one of two classes:
    1  the format does not hold it (taken from the answer only: absent_in_pdf, a cut cell's unprinted part, a cell
       printed as ###, text only in a picture, a formula's expression, a number printed rounded)
    2  the tool got it wrong (everything else)

    .venv/bin/python -m bench.eval_d8 dev      -> out/d8/dev/scores.json, tables on stdout

The scoring functions take one page's answer in the shape page_answer() builds from the dev answer files
(<file>.pdf.json present / absent_in_pdf / verification, and the workbook answer <file>.json sheets / tables /
regions); the unopened set's answer is turned into the same shape by the separate scorer.

Text is compared after NFKC with whitespace removed (norm), as in D6 / D7, except the special-character criterion,
which compares with whitespace removed only. The Excel arm is read by cell address (it keeps them); the PDF and scan
arms by the D6 rule: an answer cell whose text is unique on its page and equals exactly one table cell of the arm
on that page is matched to that cell.

  1 text       text cells: Excel value = answer value; PDF / scan: the text is in what the arm gives for the page.
               special: text cells holding a character other than kana, kanji, ASCII letters / digits and spaces
               (▲ ¥ ㎡ ① ※ （ ）・ full-width forms...): kept exactly (no NFKC). Misses typed as in D7
               (analyze_d7_ocr.text_error); the PDF's own misses (verification: missing) are class 1
  2 numbers    money cells: the result and every part of an arithmetic formula on the page (only cell
               references, numeric constants, SUM, + - * /). Excel: value (or LibreOffice's recalculated value) =
               the stored value. PDF / scan: the printed value (Decimal) in an arm row holding another matched cell
               of the same Excel row and answer table; without such a row, numbers of 3
               digits or more are looked for on the page, shorter ones are left unplaced (counted). Sign errors
               apart. A stored value the page shows rounded is class 1 for PDF / scan. Also: rows of the arm's
               tables that hold quantity × price = amount (ingest.page_checks pattern), and pass / fail
  3 tables     answer tables of 4 cells or more on the page. PDF / scan: bench.eval_d6_tools.tables (found,
               split, merged, cells in the right row / column). Excel: the same rules on ks-xlsx-parser's blocks
  4 regions    (a) header → column: a data cell of an answer table (unique text) sits under its header: the
               header cells above it in the table's header rows (a merged header covers its columns), joined;
               compared after norm without "/". (b) merges: a merged range inside an answer table that groups
               columns (another row of the table has cells in 2 or more of its columns) or rows (another column has
               cells in 2 or more of its rows): kept when the arm's cell spans the arm columns / rows those cells
               are in (Excel: the same range). (c) regions: an arm block holding 3 or more cells of each of 2 answer
               segments (tables and regions) merges them; a row holding a sum of the cells above it in its column is
               a total row in the arm
  5 formulas   formula cells on the page: (a) expression read (Excel; PDF / scan: class 1); (b) arithmetic
               formulas whose parts are all on the page can be re-checked from the printed numbers; the rest
               cannot (class 1); a re-checkable one is re-checked by an arm when its result and parts are all read
               right (PDF / scan: in one table); Excel: it reads the same references; (c) value right
  6 speed      out/d8/<set>/perf.json
"""

from __future__ import annotations

import json
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl.utils.cell import get_column_letter, range_boundaries

from bench.analyze_d7_ocr import row_math_pattern, text_error
from bench.eval_d6_tools import cut_by_columns, norm, rc, tables as d6_tables
from ingest.quote_checks import _label_words

ROOT = Path(__file__).resolve().parent.parent
ARMS = ("excel", "pdf", "scan")
SPAN_SEP = re.compile(r"[/／]")


# ---------- helpers ----------

def raw(s) -> str:
    return re.sub(r"\s+", "", str(s if s is not None else ""))


def hnorm(s) -> str:
    return SPAN_SEP.sub("", norm(s))


def split_ref(ref: str, sheet: str) -> tuple[str, str]:
    if "!" in ref:
        s, a = ref.rsplit("!", 1)
        return s.strip("'"), a.replace("$", "")
    return sheet, ref.replace("$", "")


def cells_of(rng: str) -> list[str]:
    """The cells of a range; nothing for what is not a plain range (a name, a structured reference, a whole column)."""
    try:
        c1, r1, c2, r2 = range_boundaries(rng)
    except (ValueError, TypeError):
        return []
    if None in (c1, r1, c2, r2) or (c2 - c1 + 1) * (r2 - r1 + 1) > 100_000:
        return []
    return [f"{get_column_letter(c)}{r}" for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def num_of(text) -> Decimal | None:
    """A printed number as a value: ¥, commas, a unit of up to 3 letters after it dropped; ▲ / △ / (…) negative;
    % divided by 100."""
    s = raw(unicodedata.normalize("NFKC", str(text if text is not None else "")))
    if not s:
        return None
    neg = False
    if s[0] in "▲△" or (s.startswith("(") and s.endswith(")")):
        neg, s = True, s.lstrip("▲△").strip("()")
    s = s.replace("−", "-").lstrip("¥$€")
    pct = s.endswith("%")
    m = re.fullmatch(r"(-?)[¥$€]?([0-9][0-9,]*(?:\.[0-9]+)?)(%|[^\d%]{0,3})", s)
    if not m:
        return None
    try:
        v = Decimal(m.group(2).replace(",", ""))
    except InvalidOperation:
        return None
    if m.group(1):
        neg = not neg
    v = -v if neg else v
    return v / 100 if pct else v


def dec(v) -> Decimal | None:
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    return num_of(v)


def same(a: Decimal | None, b: Decimal | None) -> bool:
    return a is not None and b is not None and abs(a - b) <= Decimal("1e-9") * max(Decimal(1), abs(b))


def special(text: str) -> bool:
    return any(not (ch.isspace() or "぀" <= ch <= "ヿ" or "一" <= ch <= "鿿"
                    or (ch.isascii() and ch.isalnum())) for ch in text)


def norm_formula(f) -> str:
    """Spaces, $ and the braces of an array formula ({=...}) dropped."""
    return re.sub(r"[\s$]", "", str(f or "")).strip("{}").upper().lstrip("=")


def arithmetic(f: str) -> bool:
    s = norm_formula(f)
    s = re.sub(r"('[^']+'|[^\s!()+\-*/,:]+)!", "", s)
    s = re.sub(r"SUM\(", "(", s)
    t = re.sub(r"[A-Z]{1,3}\d+(?::[A-Z]{1,3}\d+)?", "X", s)
    t = re.sub(r"\d+(?:\.\d+)?%?", "X", t)
    return "X" in t and bool(re.fullmatch(r"[X()+\-*/,]*", t))


def is_sum(f: str) -> bool:
    s = norm_formula(f)
    return arithmetic(f) and ("SUM(" in s or (bool(re.fullmatch(r"[^*/]*", s)) and "+" in s))


# ---------- the page's answer (dev files) ----------

def page_answer(pdf_key: dict, xlsx_key: dict, page: int) -> dict:
    sheets = {s["name"]: s for s in xlsx_key["sheets"]}
    kcell = {(s["name"], c["addr"]): c for s in xlsx_key["sheets"] for c in s["cells"]}
    cells = []
    for x in pdf_key["present"]:
        if x.get("source") != "cell" or page not in x["pages"]:
            continue
        k = kcell.get((x["sheet"], x["addr"]), {})
        cells.append({"sheet": x["sheet"], "addr": x["addr"], "text": x["text"], "visible_text": x.get("visible_text"),
                      "type": x.get("type"), "table_id": x.get("table_id"), "found": x.get("found"),
                      "pages": x["pages"], "value": k.get("value"), "formula": k.get("formula"),
                      "refs": k.get("refs") or []})
    printed = {c["sheet"] for c in cells}
    on = {(c["sheet"], c["addr"]) for c in cells}

    def touches(sheet, rng):
        return sheet in printed and any((sheet, a) in on for a in cells_of(rng))

    return {
        "cells": cells,
        "key_cells": {f"{s}!{a}": {"text": c.get("display", c.get("value")), "value": c.get("value")}
                      for (s, a), c in kcell.items() if s in printed},
        "tables": [{"id": t["id"], "sheet": t["sheet"], "range": t["range"], "header_rows": t.get("header_rows") or 0}
                   for t in xlsx_key.get("tables") or [] if touches(t["sheet"], t["range"])],
        "regions": [{"sheet": r["sheet"], "range": r["range"], "kind": r["kind"]}
                    for r in xlsx_key.get("regions") or [] if touches(r["sheet"], r["range"])],
        "merged": {s: sheets[s].get("merged") or [] for s in printed if s in sheets},
        "images": [x for x in pdf_key.get("printed_as_image") or [] if page in (x.get("pages") or [page])],
        "wide": bool(set(cut_by_columns(pdf_key)) & printed),
    }


def book_absent(pdf_key: dict) -> dict[str, int]:
    """Workbook-level: what the workbook holds and the PDF (so the scan) does not, by reason."""
    return {r: len(v) for r, v in (pdf_key.get("absent_in_pdf") or {}).items() if v}


# ---------- the arms ----------

class ExcelArm:
    name = "excel"

    def __init__(self, d: dict):
        self.values, self.recalc = d["values"], d.get("recalculated") or {}
        self.blocks = [(b["sheet"], range_boundaries(b["range"])) for b in d["blocks"]]
        self.merged = {s: set(m) for s, m in d["merged"].items()}
        self.formula = {f"{c['sheet']}!{c['cell']}": c.get("formula") for c in d["layers"]["cells"]}
        self.refs = d["relations"].get("refs") or {}
        self.header, self.kind = {}, {}
        for s in d["store"]["sheets"]:
            for b in s["blocks"]:
                heads = {c["letter"]: c.get("header") for c in b["columns"]}
                for r in b["records"]:
                    for letter in r["values"]:
                        self.header[f"{s['name']}!{letter}{r['row']}"] = heads.get(letter)
                        self.kind[f"{s['name']}!{letter}{r['row']}"] = r["kind"]

    def value(self, key: str):
        v = self.values.get(key)
        return self.recalc.get(key) if v is None else v

    def block_of(self, sheet: str, addr: str) -> int | None:
        r, c = rc(addr)
        for i, (s, (c1, r1, c2, r2)) in enumerate(self.blocks):
            if s == sheet and r1 <= r <= r2 and c1 <= c <= c2:
                return i
        return None


class GridArm:
    """PDF / scan: one page of the store JSON (ingest.pdf_store / ingest.scan_store) with its grids."""

    def __init__(self, name: str, d: dict, page: int):
        self.name = name
        pg = next((p for p in d["pages"] if p["page"] == page), {"blocks": [], "texts": [], "grids": []})
        self.grids = pg.get("grids") or []
        self.tcells, texts = [], []
        for ti, g in enumerate(self.grids):
            for a, t in g["cells"].items():
                r, c = rc(a)
                self.tcells.append((ti, r, c, norm(t)))
                texts.append(t)
            texts += [x["text"] for x in pg["blocks"] for x in x.get("captions") or []]
        texts += [t["text"] for t in pg["texts"]]
        joined = "\n".join(map(str, texts))
        self.blob, self.raw, self.loose = norm(joined), raw(joined), unicodedata.normalize("NFKC", joined)
        self.where = defaultdict(list)
        for ti, r, c, v in self.tcells:
            self.where[v].append((ti, r, c))
        tindex = {g["table"]: i for i, g in enumerate(self.grids)}
        self.header, self.kind = {}, {}
        for b in pg["blocks"]:
            ti = tindex.get(b.get("table"))
            heads = {c["letter"]: c.get("header") for c in b["columns"]}
            for rec in b["records"]:
                for letter in rec["values"]:
                    self.header[(ti, rec["row"], letter)] = heads.get(letter)
                    self.kind[(ti, rec["row"])] = rec["kind"]
        self.span = {}
        for ti, g in enumerate(self.grids):
            for m in g.get("merged") or []:
                c1, r1, c2, r2 = range_boundaries(m)
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        self.span[(ti, r, c)] = (r1, c1, r2, c2)
        self.row_nums = defaultdict(list)
        for ti, g in enumerate(self.grids):
            for a, t in g["cells"].items():
                v = num_of(t)
                if v is not None:
                    self.row_nums[(ti, rc(a)[0])].append(v)
        self.flags = [f for f in d.get("flags") or [] if f["sheet"].startswith(f"p{page}.")]

    def rows_grid(self, ti: int) -> list[list[str]]:
        cells = {rc(a): t for a, t in self.grids[ti]["cells"].items()}
        if not cells:
            return []
        n, m = max(r for r, _ in cells), max(c for _, c in cells)
        return [[cells.get((r, c), "") for c in range(1, m + 1)] for r in range(1, n + 1)]


# ---------- scoring ----------

def match(ans: dict, arm: GridArm) -> dict[str, tuple[int, int, int]]:
    count = Counter(norm(c.get("visible_text") or c["text"]) for c in ans["cells"])
    out = {}
    for c in ans["cells"]:
        n = norm(c.get("visible_text") or c["text"])
        if n and count[n] == 1 and len(c["pages"]) == 1 and c.get("found") != "shown_as_hashes" and len(arm.where.get(n, [])) == 1:
            out[f"{c['sheet']}!{c['addr']}"] = arm.where[n][0]
    return out


def expected_header(ans: dict, table: dict, sheet: str, col: int) -> str:
    c1, r1, c2, r2 = range_boundaries(table["range"])
    cover = {}
    for m in ans["merged"].get(sheet, []):
        mc1, mr1, mc2, mr2 = range_boundaries(m)
        for r in range(mr1, mr2 + 1):
            for c in range(mc1, mc2 + 1):
                cover[(r, c)] = f"{get_column_letter(mc1)}{mr1}"
    parts = []
    for hr in range(r1, r1 + table["header_rows"]):
        a = cover.get((hr, col), f"{get_column_letter(col)}{hr}")
        t = (ans["key_cells"].get(f"{sheet}!{a}") or {}).get("text")
        if t not in (None, "") and str(t) not in parts:
            parts.append(str(t))
    return "/".join(parts)


def table_of(ans: dict, sheet: str, addr: str) -> dict | None:
    r, c = rc(addr)
    for t in ans["tables"]:
        c1, r1, c2, r2 = range_boundaries(t["range"])
        if t["sheet"] == sheet and r1 <= r <= r2 and c1 <= c <= c2:
            return t
    return None


def same_row(a: dict, b: dict) -> bool:
    """Two cells of one Excel row and of one answer table (tables side by side share their rows)."""
    return a["sheet"] == b["sheet"] and rc(a["addr"])[0] == rc(b["addr"])[0] and a.get("table_id") == b.get("table_id")


def vertical_sum(c: dict) -> bool:
    """A sum of cells above it in its own column: the cell of a total row (a sum across a row is not one)."""
    if not (c.get("formula") and is_sum(c["formula"])):
        return False
    r, col = rc(c["addr"])
    parts = [rc(x) for ref in c["refs"] for s, rng in [split_ref(ref, c["sheet"])] if s == c["sheet"] for x in cells_of(rng)]
    return bool(parts) and all(pc == col and pr < r for pr, pc in parts)


def score_page(ans: dict, arms: dict, words: list[str]) -> dict:
    """arms: {"excel": ExcelArm, "pdf": GridArm, "scan": GridArm}. Returns counts per arm and the misses."""
    S = {a: Counter() for a in arms}
    miss = []
    cells = ans["cells"]
    by_key = {f"{c['sheet']}!{c['addr']}": c for c in cells}
    matched = {a: match(ans, arm) for a, arm in arms.items() if a != "excel"}

    def fail(arm, crit, item, kind, cls=2, **kw):
        S[arm][f"{crit}_cls{cls}"] += 1
        miss.append({"arm": arm, "crit": crit, "item": item, "kind": kind, "cls": cls, **kw})

    # 1 text
    for c in cells:
        key = f"{c['sheet']}!{c['addr']}"
        if c.get("type") != "text" or c.get("found") == "shown_as_hashes":
            continue
        want = norm(c.get("visible_text") or c["text"])
        if not want:
            continue
        for a, arm in arms.items():
            S[a]["text"] += 1
            if a == "excel":
                ok = norm(arm.value(key)) == norm(c["value"] if c["value"] is not None else c["text"])
            else:
                ok = want in arm.blob
            if ok:
                S[a]["text_ok"] += 1
            elif a != "excel" and c.get("found") == "missing":
                fail(a, "text", key, "not_in_pdf", 1)
            else:
                fail(a, "text", key, text_error(want, arm.blob)[0] if a != "excel" else "value_differs")
            if c.get("found") == "truncated" and a != "excel":
                S[a]["text_cut_cls1"] += 1  # the unprinted part of a cut cell
        if special(c.get("visible_text") or c["text"]):
            want_raw = raw(c.get("visible_text") or c["text"])
            for a, arm in arms.items():
                S[a]["special"] += 1
                ok = raw(arm.value(key)) == raw(c["value"] if c["value"] is not None else c["text"]) if a == "excel" \
                    else want_raw in arm.raw
                if ok:
                    S[a]["special_ok"] += 1
                elif a != "excel" and want in arm.blob:
                    fail(a, "special", key, "char_form")  # read, but a character in another form (NFKC equal)
                else:
                    fail(a, "special", key, "not_read")
    for im in ans["images"]:
        t = norm(im.get("text") or "")
        if not t:
            continue
        for a, arm in arms.items():
            S[a]["image_text"] += 1
            if a == "scan" and t in arm.blob:
                S[a]["image_text_ok"] += 1
            else:
                fail(a, "image_text", im.get("name") or t[:20], "picture", 1 if a != "scan" else 2)

    # 2 numbers: money cells of arithmetic formulas on the page
    money = set()
    for c in cells:
        if c.get("formula") and arithmetic(c["formula"]):
            key = f"{c['sheet']}!{c['addr']}"
            money.add(key)
            for ref in c["refs"]:
                s, rng = split_ref(ref, c["sheet"])
                money.update(f"{s}!{a}" for a in cells_of(rng) if f"{s}!{a}" in by_key)
    num_ok = {a: set() for a in arms}
    for key in sorted(money):
        c = by_key[key]
        if c.get("type") != "number":
            continue
        stored, shown = dec(c["value"]), num_of(c.get("visible_text") or c["text"])
        for a, arm in arms.items():
            S[a]["money"] += 1
            if a == "excel":
                v = dec(arm.value(key))
                if same(v, stored if stored is not None else shown):
                    S[a]["money_ok"] += 1
                    num_ok[a].add(key)
                else:
                    fail(a, "money", key, "missing" if v is None else "wrong")
                continue
            if c.get("found") == "shown_as_hashes" or shown is None:
                fail(a, "money", key, "printed_as_hashes", 1)
                continue
            if stored is not None and not same(shown, stored):
                S[a]["money_rounded_cls1"] += 1  # the page shows it rounded: the stored value is not there
            row = Counter(matched[a][k][:2] for k, cc in by_key.items()
                          if k in matched[a] and same_row(cc, c))
            if row:  # any arm row holding a matched cell of this Excel row (two blocks side by side share rows)
                nums = [n for r in row for n in arm.row_nums.get(r, [])]
                if any(same(n, shown) for n in nums):
                    ok = True
                elif any(same(-n, shown) for n in nums):
                    fail(a, "money", key, "sign")
                    continue
                else:
                    fail(a, "money", key, "wrong" if nums else "missing")
                    continue
            elif sum(ch.isdigit() for ch in norm(c["text"])) >= 3:
                n = norm(c.get("visible_text") or c["text"])
                ok = bool(re.search(r"(?<![\d.,])" + re.escape(n) + r"(?![\d.,])", arm.loose))
                if not ok:
                    fail(a, "money", key, "missing")
                    continue
            else:
                S[a]["money_unplaced"] += 1
                S[a]["money"] -= 1
                continue
            S[a]["money_ok"] += 1
            num_ok[a].add(key)
    for a, arm in arms.items():
        if a == "excel":
            continue
        for ti in range(len(arm.grids)):
            rows = arm.rows_grid(ti)
            pat, nums, total = row_math_pattern(rows, words)
            if not pat:
                continue
            i, j, k = pat
            for ri, ns in enumerate(nums):
                vals = [ns[x] if x < len(ns) else None for x in (i, j, k)]
                if total[ri] or None in vals:
                    continue
                S[a]["rowmath_rows"] += 1
                S[a]["rowmath_ok"] += same(vals[0] * vals[1], vals[2])

    # 3 tables
    single = [{**c, "n": norm(c.get("visible_text") or c["text"]), "rc": rc(c["addr"])}
              for c in cells if len(c["pages"]) == 1 and c.get("found") != "shown_as_hashes"]
    for a, arm in arms.items():
        s = Counter()
        if a == "excel":
            by_t = defaultdict(list)
            for c in single:
                if c.get("table_id"):
                    by_t[(c["sheet"], c["table_id"])].append(c)
            holds = defaultdict(Counter)
            for key_t, tc in by_t.items():
                if len(tc) < 4:
                    continue
                per = Counter(arm.block_of(c["sheet"], c["addr"]) for c in tc)
                per.pop(None, None)
                for b, v in per.items():
                    holds[b][key_t] += v
                s["tb_tables"] += 1
                s["tb_cells"] += len(tc)
                s["tb_cells_ok"] += sum(per.values())
                s["tb_found"] += bool(per) and max(per.values()) >= 0.9 * len(tc)
                s["tb_split"] += sum(v >= 2 for v in per.values()) >= 2
                pairs_r = sum(1 for i, x in enumerate(tc) for y in tc[i + 1:] if x["rc"][0] == y["rc"][0])
                pairs_c = sum(1 for i, x in enumerate(tc) for y in tc[i + 1:] if x["rc"][1] == y["rc"][1])
                s["tb_row_pairs"] += pairs_r
                s["tb_row_ok"] += pairs_r
                s["tb_col_pairs"] += pairs_c
                s["tb_col_ok"] += pairs_c
            s["tb_merged"] += sum(sum(v >= 3 for v in h.values()) >= 2 for h in holds.values())
        else:
            d6 = Counter()
            for k in ("tb_tables", "tb_cells", "tb_cells_ok", "tb_found", "tb_split", "tb_merged", "tb_row_pairs",
                      "tb_row_ok", "tb_col_pairs", "tb_col_ok"):
                d6[k] = 0
            d6_tables(single, arm.tcells, d6)
            s.update(d6)
        S[a].update(s)
        for _ in range(s["tb_tables"] - s["tb_found"]):
            fail(a, "table", "table", "not_found")
        for _ in range(s["tb_split"]):
            fail(a, "table", "table", "split")
        for _ in range(s["tb_merged"]):
            fail(a, "table", "table", "merged")

    # 4a header -> column
    count = Counter(norm(c.get("visible_text") or c["text"]) for c in cells)
    for c in cells:
        t = table_of(ans, c["sheet"], c["addr"])
        if not t or not t["header_rows"]:
            continue
        r, col = rc(c["addr"])
        if r < range_boundaries(t["range"])[1] + t["header_rows"] or count[norm(c.get("visible_text") or c["text"])] != 1:
            continue
        want = expected_header(ans, t, c["sheet"], col)
        if not want:
            continue
        key = f"{c['sheet']}!{c['addr']}"
        for a, arm in arms.items():
            S[a]["header"] += 1
            if a == "excel":
                got = arm.header.get(key)
            else:
                m = matched[a].get(key)
                got = arm.header.get((m[0], m[1], get_column_letter(m[2]))) if m else None
                if not m:
                    fail(a, "header", key, "cell_not_matched")
                    continue
            if got is not None and hnorm(got) == hnorm(want):
                S[a]["header_ok"] += 1
            else:
                fail(a, "header", key, "no_header" if not got else "wrong_header", want=want, got=got)

    # 4b merges that group columns or rows of a table
    on_page = {(c["sheet"],) + rc(c["addr"]): f"{c['sheet']}!{c['addr']}" for c in cells}
    for t in ans["tables"]:
        tc1, tr1, tc2, tr2 = range_boundaries(t["range"])
        sheet = t["sheet"]
        for m in ans["merged"].get(sheet, []):
            c1, r1, c2, r2 = range_boundaries(m)
            anchor = f"{sheet}!{get_column_letter(c1)}{r1}"
            if not (tr1 <= r1 and r2 <= tr2 and tc1 <= c1 and c2 <= tc2) or anchor not in by_key:
                continue
            cols_other = {(r, c) for (s, r, c) in on_page if s == sheet and c1 <= c <= c2 and not r1 <= r <= r2 and tr1 <= r <= tr2}
            rows_other = {(r, c) for (s, r, c) in on_page if s == sheet and r1 <= r <= r2 and not c1 <= c <= c2 and tc1 <= c <= tc2}
            horiz = len({c for _, c in cols_other}) >= 2
            vert = len({r for r, _ in rows_other}) >= 2
            if not (horiz or vert):
                continue
            for a, arm in arms.items():
                if a == "excel":
                    S[a]["merge"] += 1
                    if m in arm.merged.get(sheet, set()):
                        S[a]["merge_ok"] += 1
                    else:
                        fail(a, "merge", anchor, "not_merged")
                    continue
                at = matched[a].get(anchor)
                want_c = {matched[a][on_page[(sheet, r, c)]][2] for r, c in cols_other
                          if on_page[(sheet, r, c)] in matched[a]} if horiz else set()
                want_r = {matched[a][on_page[(sheet, r, c)]][1] for r, c in rows_other
                          if on_page[(sheet, r, c)] in matched[a]} if vert else set()
                if (horiz and len(want_c) < 2) and (vert and len(want_r) < 2) or \
                        (horiz and not vert and len(want_c) < 2) or (vert and not horiz and len(want_r) < 2):
                    S[a]["merge_unscored"] += 1
                    continue
                S[a]["merge"] += 1
                if not at:
                    fail(a, "merge", anchor, "cell_not_matched")
                    continue
                sr1, sc1, sr2, sc2 = arm.span.get(at, (at[1], at[2], at[1], at[2]))
                ok = (len(want_c) < 2 or (sc1 <= min(want_c) and sc2 >= max(want_c))) and \
                     (len(want_r) < 2 or (sr1 <= min(want_r) and sr2 >= max(want_r)))
                if ok:
                    S[a]["merge_ok"] += 1
                else:
                    fail(a, "merge", anchor, "not_merged")

    # 4c regions kept apart, total rows
    segs = [(t["sheet"], t["range"], f"table {t['id']}") for t in ans["tables"]] + \
           [(r["sheet"], r["range"], f"{r['kind']}") for r in ans["regions"]]
    seg_of = {}
    for i, (s, rng, _) in enumerate(segs):
        for a_ in cells_of(rng):
            seg_of.setdefault(f"{s}!{a_}", i)
    for a, arm in arms.items():
        holds = defaultdict(Counter)
        for key, i in seg_of.items():
            if key not in by_key:
                continue
            if a == "excel":
                b = arm.block_of(*key.split("!", 1))
            else:
                b = (matched[a].get(key) or (None,))[0]
            if b is not None:
                holds[b][i] += 1
        bad = sum(sum(v >= 3 for v in h.values()) >= 2 for h in holds.values())
        S[a]["region_merged"] += bad
        for _ in range(bad):
            fail(a, "region", "block", "segments_merged")
    for c in cells:
        if not vertical_sum(c):
            continue
        key = f"{c['sheet']}!{c['addr']}"
        for a, arm in arms.items():
            S[a]["total_rows"] += 1
            if a == "excel":
                ok = arm.kind.get(key) == "total"
            else:
                ms = [m for k, m in matched[a].items() if same_row(by_key[k], c)]
                ok = any(arm.kind.get((m[0], m[1])) == "total" for m in ms)
                if not ms:
                    fail(a, "total_row", key, "row_not_matched")
                    continue
            if ok:
                S[a]["total_rows_ok"] += 1
            else:
                fail(a, "total_row", key, "not_total")

    # 5 formulas
    for c in cells:
        if not c.get("formula"):
            continue
        key = f"{c['sheet']}!{c['addr']}"
        parts = []
        for ref in c["refs"]:
            s, rng = split_ref(ref, c["sheet"])
            parts += [f"{s}!{x}" for x in cells_of(rng)]
        parts = [p for p in parts if p in by_key or p in ans["key_cells"]]
        checkable = arithmetic(c["formula"]) and parts and all(p in by_key for p in parts)
        for a, arm in arms.items():
            S[a]["formula"] += 1
            if a == "excel":
                if norm_formula(arm.formula.get(key)) == norm_formula(c["formula"]):
                    S[a]["formula_expr_ok"] += 1
                else:
                    fail(a, "formula_expr", key, "not_read")
            else:
                fail(a, "formula_expr", key, "pdf_has_no_formula", 1)
            if not checkable:
                if a != "excel":
                    fail(a, "formula_check", key, "parts_not_on_page" if arithmetic(c["formula"]) else "not_arithmetic", 1)
                else:
                    S[a]["formula_check"] += 1
                    got = {f"{split_ref(r, c['sheet'])[0]}!{x}" for r in arm.refs.get(key, [])
                           for x in cells_of(split_ref(r, c["sheet"])[1])}
                    S[a]["formula_check_ok"] += got >= set(parts)
                continue
            S[a]["formula_check"] += 1
            if a == "excel":
                got = {f"{split_ref(r, c['sheet'])[0]}!{x}" for r in arm.refs.get(key, [])
                       for x in cells_of(split_ref(r, c["sheet"])[1])}
                ok = got >= set(parts)
            else:
                need = [key] + [p for p in parts if by_key[p].get("type") == "number"]
                ok = all(p in num_ok[a] for p in need) and len({matched[a][p][0] for p in need if p in matched[a]}) <= 1
            if ok:
                S[a]["formula_check_ok"] += 1
            else:
                fail(a, "formula_check", key, "not_rechecked")
            S[a]["formula_value"] += 1
            S[a]["formula_value_ok"] += key in num_ok[a]
    return {"counts": {a: dict(v) for a, v in S.items()}, "misses": miss}


# ---------- dev run ----------

def load_arms(base: Path, book: str, name: str, page: int) -> dict:
    return {"excel": ExcelArm(json.loads((base / "excel" / f"{book}.json").read_text(encoding="utf-8"))),
            "pdf": GridArm("pdf", json.loads((base / "pdf" / f"{book}.json").read_text(encoding="utf-8")), page),
            "scan": GridArm("scan", json.loads((base / "scan" / f"{name}.json").read_text(encoding="utf-8")), page)}


def summarize(pages: dict, perf: dict) -> dict:
    tot = {g: {a: Counter() for a in ARMS} for g in ("main", "wide")}
    cls = {g: {a: Counter() for a in ARMS} for g in ("main", "wide")}
    for p in pages.values():
        g = "wide" if p["wide"] else "main"
        for a in ARMS:
            tot[g][a].update(p["counts"].get(a, {}))
        for m in p["misses"]:
            cls[g][m["arm"]][(m["crit"], m["cls"])] += 1
    sp = {"excel": [v["sec"] for v in perf["excel"].values() if v.get("sec")],
          "pdf": [v["sec"] for v in perf["pdf"].values() if v.get("sec")],
          "pdf_pages": [v.get("pages") or 1 for v in perf["pdf"].values() if v.get("sec")],
          "ocr": [v["sec"] for v in perf["ocr"].values() if v.get("sec")],
          "scan": [v["sec"] for v in perf["scan"].values() if v.get("sec")]}
    mean = lambda xs: round(sum(xs) / len(xs), 2) if xs else None
    speed = {
        "excel": {"sec_per_file": mean(sp["excel"]), "max_rss_mb": max((v.get("max_rss_mb") or 0 for v in perf["excel"].values()), default=None), "device": "CPU"},
        "pdf": {"sec_per_file": mean(sp["pdf"]), "sec_per_page": round(sum(sp["pdf"]) / sum(sp["pdf_pages"]), 2) if sp["pdf"] else None,
                "max_rss_mb": max((v.get("max_rss_mb") or 0 for v in perf["pdf"].values()), default=None), "device": "CPU"},
        "scan": {"sec_per_page": round(mean(sp["ocr"]) + (mean(sp["scan"]) or 0), 2) if sp["ocr"] else None,
                 "ocr_sec_per_page": mean(sp["ocr"]), "shaping_sec_per_page": mean(sp["scan"]),
                 "max_rss_mb": max((v.get("max_rss_mb") or 0 for v in perf["scan"].values()), default=None),
                 "device": "GPU", "gpu": perf.get("gpu"),
                 "cut_pages": sum(bool(v.get("cut")) for v in perf["ocr"].values())},
    }
    return {"totals": {g: {a: dict(v) for a, v in t.items()} for g, t in tot.items()},
            "classes": {g: {a: {f"{k[0]}:{k[1]}": n for k, n in sorted(v.items())} for a, v in c.items()} for g, c in cls.items()},
            "speed": speed}


def table(summary: dict, group: str = "main") -> str:
    T = summary["totals"][group]
    pc = lambda a, k, n: f"{T[a].get(k, 0)}/{T[a].get(n, 0)}" if T[a].get(n) else "–"
    rows = [("Chữ", "text_ok", "text"), ("Ký tự đặc biệt giữ nguyên", "special_ok", "special"),
            ("Số tiền", "money_ok", "money"), ("Bảng tìm thấy", "tb_found", "tb_tables"),
            ("Ô bảng đúng cột", "tb_col_ok", "tb_col_pairs"), ("Ô dưới đúng tiêu đề", "header_ok", "header"),
            ("Ô gộp giữ được", "merge_ok", "merge"), ("Dòng tổng nhận ra", "total_rows_ok", "total_rows"),
            ("Biểu thức công thức", "formula_expr_ok", "formula"), ("Phép tính kiểm lại được", "formula_check_ok", "formula")]
    out = ["| Tiêu chí | Excel | PDF | Scan |", "|---|---|---|---|"]
    for label, k, n in rows:
        out.append(f"| {label} | " + " | ".join(pc(a, k, n) for a in ARMS) + " |")
    C = summary["classes"][group]
    c1 = {a: sum(v for k, v in C[a].items() if k.endswith(":1")) for a in ARMS}
    c2 = {a: sum(v for k, v in C[a].items() if k.endswith(":2")) for a in ARMS}
    out.append("| Lỗi nhóm 1 (định dạng) | " + " | ".join(str(c1[a]) for a in ARMS) + " |")
    out.append("| Lỗi nhóm 2 (công cụ) | " + " | ".join(str(c2[a]) for a in ARMS) + " |")
    return "\n".join(out)


def main(which: str) -> None:
    base = ROOT / "out" / "d8" / which
    perf = json.loads((base / "perf.json").read_text(encoding="utf-8"))
    words = _label_words("sales")
    trip = {t["id"].replace("/", "__"): t for t in
            json.loads((ROOT / "data/excel_fake/pdf/index.json").read_text(encoding="utf-8"))["triplets"]}
    pages, books = {}, {}
    for name, p in perf["pages"].items():
        t = trip[p["book"]]
        pdf_key = json.loads((ROOT / t["native_expected"]).read_text(encoding="utf-8"))
        xlsx_key = json.loads((ROOT / t["xlsx_expected"]).read_text(encoding="utf-8"))
        ans = page_answer(pdf_key, xlsx_key, p["page"])
        r = score_page(ans, load_arms(base, p["book"], name, p["page"]), words)
        pages[name] = {"book": p["book"], "page": p["page"], "level": p["level"], "wide": ans["wide"], **r}
        books[p["book"]] = book_absent(pdf_key)
    out = {"set": which, "summary": summarize(pages, perf), "books_absent_in_pdf": books, "pages": pages}
    (base / "scores.json").write_text(json.dumps(out, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    s = out["summary"]
    n_main = sum(not p["wide"] for p in pages.values())
    print(f"{n_main} trang chính, {len(pages) - n_main} trang sheet rộng\n")
    print(table(s, "main"))
    print("\nSheet rộng:\n" + table(s, "wide"))
    print("\nTốc độ:", json.dumps(s["speed"], ensure_ascii=False))
    kinds = Counter((m["arm"], m["crit"], m["kind"], m["cls"]) for p in pages.values() if not p["wide"] for m in p["misses"])
    print("\nLỗi theo loại (trang chính):")
    for (a, c, k, cl), n in sorted(kinds.items()):
        print(f"  {a:5} {c:14} {k:20} nhóm {cl}: {n}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "dev")
