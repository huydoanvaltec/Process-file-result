"""Answers a question from the cell store (store.cells) with the shared gpt-oss, and checks the answer by code.

The model never sees the database, only what fixed functions return, every cell with an id it must cite:
    search {query}                     store.cells.search (regions, option head): each region's first rows and its
                                       matched rows
    read {region, start}               a region's rows in order, from row `start`
    filter {region, col, op, value}    a region's rows whose cell in column `col` compares to `value` (Decimal)
    answer {answer, cites, calcs}      the answer, the cells it reads its numbers from, the calculations it made
The first search is made with the question before the model is asked. At most STEPS model turns; each turn is one
JSON object (structured outputs, the way bench/step2_gpt_oss.md found the model keeps to the format); the last turn's
schema allows only "answer". A search already made is not made again (the model is told so). A call that returns no
JSON or a server error is made once more.

A search shows a region that fits in READ_CHARS / 2 whole (every row: a list or a lookup needs rows the reranker did
not put first), a bigger one as its first rows and its matched rows. Under each region it shows the regions beside it: the other regions of its sheet or page and those of the pages
before and after it (a table printed over two pages, its columns or rows split), for the model to read.

Nothing tells the model which rows are headers: a column's meaning is read from the rows above in the same column.

Checks (CLAUDE.md 4), each a flag on the answer, never a correction:
    cite_unknown     a cited id that the evidence did not show (a bare address, H15, is taken when one shown cell has it)
    cite_value       a cited value that differs from the cell (its text, number or comment)
    calc             a calculation whose operands are not cited cells, or whose result is not what Decimal gives
    number_source    a number in the answer that is no cited value, no checked result and not in the question
    cell_flag        a cited cell the readers flagged (struck, hidden, two readers disagree...)
    no_answer        the model gave no answer, even when asked once more on the last turn
    late_answer      the model answered only on the last turn, when it had to: on the development questions these
                     answers were wrong far more often than the others
    computed         a result of the model's own calculation that no cell of the cited regions holds: the documents
                     may print another figure (a total, a tax) that should be cited instead
Each flag has a level: "check" (a person should look) or "note" (uncached: the workbook keeps no result for the formula,
so the cell holds the formula and no value; true of every file a program wrote and Excel never saved).

    .venv/bin/python -m agent.answer <cells.sqlite> "<question>"
"""

from __future__ import annotations

import ast
import json
import operator
import re
import sqlite3
import sys
import time
import unicodedata
import urllib.error
import urllib.request
from decimal import Decimal, InvalidOperation

from store import cells

URL = "http://10.0.0.44:8000/v1"
MODEL = "openai/gpt-oss-20b"
STEPS = 5  # model turns: the first search is free, then e.g. search again, read, filter, answer
REGIONS = 4  # regions a search shows (the reranker's top regions)
MATCHED = 6  # matched rows a search shows per region
# What one read shows; the size of the context the model reads well at once, as store/doc.py TABLE_CHARS
READ_CHARS = 4000
# All evidence the model gets in one question: its context is 16k tokens, Japanese is about one token a character,
# and the answer and its thinking need the rest
EVIDENCE_CHARS = 9000

SYSTEM = """You answer questions from a company's internal staff, using only the company's documents (spreadsheets, \
PDFs, scans) that the tools below show you. Answer in the language of the question.

The documents are shown as regions (a table or a block of text). Each line is one row of the region, with every \
cell as `id=text`. Nothing marks which rows are column headers: find what a cell means from the cells above it in \
the same column (several header rows can stack, a merged header covers the columns to its right) and from the \
region's first rows. A row may end with marks the file shows: ［取消線］ struck through, ［非表示］ hidden. \
`コメント` lines are cell comments. A cell's id is its region and address, `R12:H15` (region R12, cell H15): \
cite cells in that form. Under a region, `nearby` lists the regions beside it (same sheet or page, the pages before \
and after): a table split over pages continues there.

Each turn, reply with one JSON object, choosing one action:
- "search": look for other rows or regions, with `query` (other words, a product code, a name).
- "read": show a region's rows in order, with `region` (number) and `start` (row number, 0 = from the top).
- "filter": a region's rows whose cell in column `col` (letter) compares (`op`: <, <=, >, >=, =) to `value` (a \
number).
For a question about all the items that meet a condition, or the cheapest / largest one, read the whole region or \
filter it: the matched rows of a search are only some of its rows.
- "answer": your final answer in `answer`. Put in `cites` every cell id whose value your answer uses, with the value \
as the cell shows it. When the documents print a figure (a total, a subtotal, a tax, an amount), cite that cell \
instead of computing it. If you compute a number, put it in `calcs`: `expr` using cell ids and + - * / ( ) and plain \
numbers, and its `result`. If the documents do not hold the answer, say so in `answer` and leave `cites` empty. If \
a cell you use is struck through or hidden, say so.
Leave the fields an action does not use empty."""

SCHEMA = {"type": "object", "properties": {
    "action": {"type": "string", "enum": ["search", "read", "filter", "answer"]},
    "query": {"type": "string"}, "region": {"type": "integer"}, "start": {"type": "integer"},
    "col": {"type": "string"}, "op": {"type": "string", "enum": ["<", "<=", ">", ">=", "=", ""]},
    "value": {"type": "string"}, "answer": {"type": "string"},
    "cites": {"type": "array", "items": {"type": "object", "properties": {
        "cell": {"type": "string"}, "value": {"type": "string"}}, "required": ["cell", "value"]}},
    "calcs": {"type": "array", "items": {"type": "object", "properties": {
        "expr": {"type": "string"}, "result": {"type": "string"}}, "required": ["expr", "result"]}}},
    "required": ["action", "query", "region", "start", "col", "op", "value", "answer", "cites", "calcs"]}
LAST = {**SCHEMA, "properties": {**SCHEMA["properties"], "action": {"type": "string", "enum": ["answer"]}}}
NOTE_FLAGS = {"uncached"}  # cell flags that are information, not a doubt about the value


def chat(messages: list[dict], reasoning: str = "medium", schema: dict = SCHEMA) -> tuple[dict, dict]:
    """One turn; a reply without JSON (the thinking ran out of tokens) or a server error is asked once more with
    reasoning "low": at temperature 0 the same request gives the same reply, and the server's error comes from the
    reply itself (vLLM cannot split gpt-oss's thinking from its message, "unexpected tokens remaining in message
    header")."""
    for attempt, effort in ((1, reasoning), (2, "low")):
        body = {"model": MODEL, "messages": messages, "temperature": 0, "max_tokens": 4000,
                "reasoning_effort": effort, "structured_outputs": {"json": schema, "disable_any_whitespace": True}}
        req = urllib.request.Request(f"{URL}/chat/completions", data=json.dumps(body).encode(),
                                     headers={"content-type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=600) as r:
                d = json.load(r)
            return json.loads(d["choices"][0]["message"]["content"] or ""), d.get("usage") or {}
        except (json.JSONDecodeError, urllib.error.HTTPError) as e:
            if attempt == 2 or (isinstance(e, urllib.error.HTTPError) and e.code < 500):
                raise


def model_ready() -> None:
    """The server at URL serves MODEL (the address may now belong to another machine)."""
    with urllib.request.urlopen(f"{URL}/models", timeout=30) as r:
        names = [m["id"] for m in json.load(r)["data"]]
    if MODEL not in names:
        sys.exit(f"{URL} serves {names}, not {MODEL}")


class Session:
    """The evidence shown for one question: every cell id shown maps to its cell."""

    def __init__(self, db: sqlite3.Connection):
        self.db, self.ids, self.shown_chars, self.searched = db, {}, 0, set()

    @staticmethod
    def _parts(cite: str) -> tuple[str | None, str | None]:
        """(region number, cell address) of a cited id however it is written: R12:H15, R12.H15, R12 p1.t2 H15,
        r19:H15 (a row number before the address), H15."""
        cite = unicodedata.normalize("NFKC", cite).strip()
        reg = re.match(r"R(\d+)\b", cite)
        addr = re.findall(r"(?<![A-Za-z])([A-Z]{1,3}\d+)\b", cite[reg.end():] if reg else cite)
        return (reg[1] if reg else None), (addr[-1] if addr else None)

    def resolve(self, cite: str) -> int | None:
        reg, addr = self._parts(cite)
        if addr is None:
            return None
        if reg is not None:
            return self.ids.get(f"R{reg}:{addr}")
        same = {v for k, v in self.ids.items() if k.split(":", 1)[1] == addr}
        return same.pop() if len(same) == 1 else None

    def by_value(self, cite: str, said: str) -> int | None:
        """A bare address shown in several regions: the one cell among them whose text or comment holds the value."""
        cite, said = self._parts(cite)[1], unicodedata.normalize("NFKC", said).strip()
        same = [v for k, v in self.ids.items() if k.split(":", 1)[1] == cite]
        hit = [v for v in same if said and any(said in unicodedata.normalize("NFKC", x or "") for x in self.db.execute(
            "select raw, comment from cell where id = ?", (v,)).fetchone())]
        return hit[0] if len(hit) == 1 else None

    def _id(self, rid: int, addr: str) -> str:
        return f"R{rid}:{addr.rsplit('!', 1)[-1]}"

    def _row(self, rid: int, row: int, shown: bool = True) -> str:
        """A row as the model reads it; its cells become citable only when it is shown."""
        cs = self.db.execute("select id, addr, raw, comment, flags from cell where region_id = ? and row = ? "
                             "order by col", (rid, row)).fetchall()
        parts, notes, marks = [], [], set()
        for cid, addr, raw, comment, flags in cs:
            i = self._id(rid, addr)
            if shown:
                self.ids[i] = cid
            parts.append(f"{i.split(':', 1)[1]}={raw}")
            if comment:
                notes.append(f"   コメント {i}: {comment}")
            marks |= {cells.MARK[k] for k in json.loads(flags or "[]") if k in cells.MARK}
        return f" r{row}: " + " | ".join(parts) + (f" ［{'・'.join(sorted(marks))}］" if marks else "") + \
            "".join("\n" + n for n in notes)

    def _title(self, rid: int) -> str:
        f, sheet, kind, ref = self.db.execute("select f.name, r.sheet, r.kind, r.ref from region r join file f "
                                              "on f.id = r.file_id where r.id = ?", (rid,)).fetchone()
        return f"[R{rid}] {f} / {sheet} ({kind} {ref})"

    def _budget(self, lines: list[str], limit: int) -> list[str]:
        out = []
        for ln in lines:
            if out and (sum(len(x) + 1 for x in out) + len(ln) > limit or
                        self.shown_chars + sum(len(x) + 1 for x in out) + len(ln) > EVIDENCE_CHARS):
                out.append(" …")
                break
            out.append(ln)
        self.shown_chars += sum(len(x) + 1 for x in out)
        return out

    def nearby(self, rid: int) -> str:
        """The regions beside a region: the others of its sheet or page, and those of the pages before and after."""
        fid, sheet, page = self.db.execute("select file_id, sheet, page from region where id = ?", (rid,)).fetchone()
        rows = self.db.execute("select id, sheet, page from region where file_id = ? and id != ? and (sheet = ? or "
                               "page in (?, ?)) order by id", (fid, rid, sheet, (page or 0) - 1, (page or 0) + 1))
        got = [f"R{i} ({f'p{p}' if p else sh})" for i, sh, p in rows]
        return f" nearby: {', '.join(got)}" if got else ""

    def search(self, query: str) -> str:
        key = cells.key(query)
        if not query.strip():
            return "(empty query)"
        if key in self.searched:
            return "(this search was already made: read a region, filter one, search other words, or answer)"
        self.searched.add(key)
        out = []
        for res in cells.search(self.db, query, REGIONS, group=True, head=True):
            rid = res["region"]
            near = [self.nearby(rid)] if self.nearby(rid) else []
            every = [r for (r,) in self.db.execute("select distinct row from cell where region_id = ? order by row",
                                                   (rid,))]
            whole = [self._title(rid)] + [self._row(rid, r, shown=False) for r in every] + near
            if sum(len(x) + 1 for x in whole) <= READ_CHARS // 2:  # a region that fits is shown whole
                out += self._budget([self._title(rid)] + [self._row(rid, r) for r in every] + near, READ_CHARS // 2)
                continue
            rows = [r for (r,) in self.db.execute(
                f"select row from unit where id in ({','.join('?' * len(res['units']))})", res["units"])][:MATCHED]
            first = [r for (r,) in self.db.execute("select row from unit where region_id = ? order by row", (rid,))]
            head = []
            for r in first:  # the region's first rows, as the reranker read them (store.cells HEAD_CHARS)
                if r in rows or (head and sum(len(self._row(rid, x)) for x in head) > cells.HEAD_CHARS):
                    break
                head.append(r)
            lines = [self._title(rid)] + [self._row(rid, r) for r in head] + \
                ([" …"] if head and head[-1] + 1 < min(rows) else []) + [self._row(rid, r) for r in sorted(rows)] + \
                ([self.nearby(rid)] if self.nearby(rid) else [])
            out += self._budget(lines, READ_CHARS // 2)
        return "\n".join(out) or "(nothing found)"

    @staticmethod
    def region_no(v) -> int | None:
        """A region named as 12, "12" or "R12"."""
        m = re.search(r"\d+", str(v))
        return int(m[0]) if m else None

    def read(self, rid, start: int) -> str:
        rid = self.region_no(rid)
        if rid is None or not self.db.execute("select 1 from region where id = ?", (rid,)).fetchone():
            return f"(no region R{rid})"
        rows = [r for (r,) in self.db.execute("select distinct row from cell where region_id = ? and row >= ? "
                                              "order by row", (rid, start))]
        return "\n".join(self._budget([self._title(rid)] + [self._row(rid, r) for r in rows], READ_CHARS))

    def filter(self, rid, col: str, op: str, value: str) -> str:
        rid = self.region_no(rid)
        try:
            got = cells.rows(self.db, rid, cells.column_index_from_string(col.strip().upper()), op, value)
        except (ValueError, KeyError, InvalidOperation) as e:
            return f"(filter not done: {e})"
        lines = [self._title(rid), f" {len(got['rows'])} rows; {got['not_number']} cells in column {col} are not "
                                   f"numbers and were not compared"]
        return "\n".join(self._budget(lines + [self._row(rid, r["row"]) for r in got["rows"]], READ_CHARS))


# --- checks -------------------------------------------------------------------------------------------------------------
NUM = re.compile(r"(?<![A-Za-z0-9_.,\-‐‑–])[-+]?\d[\d,]*(?:\.\d+)?")  # not the digits of a code (GB-1251)
OPS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}


def _dec(s: str) -> Decimal | None:
    m = NUM.search(unicodedata.normalize("NFKC", str(s)))
    try:
        return Decimal(m[0].replace(",", "")) if m else None
    except InvalidOperation:
        return None


def _calc(expr: str, values: dict) -> Decimal:
    """expr with cell ids replaced by their Decimal values, evaluated with + - * / only."""
    names = {}

    def sub(m):
        names[f"v{len(names)}"] = values[m[0]] if m[0] in values else next(
            v for k, v in values.items() if k.split(":")[-1] == m[0])
        return f"v{len(names) - 1}"
    tree = ast.parse(re.sub(r"(?:R\d+:)?[A-Z]{1,3}\d+", sub, unicodedata.normalize("NFKC", expr).replace(",", "")),
                     mode="eval")

    def ev(n):
        if isinstance(n, ast.Expression):
            return ev(n.body)
        if isinstance(n, ast.BinOp) and type(n.op) in OPS:
            return OPS[type(n.op)](ev(n.left), ev(n.right))
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, ast.USub):
            return -ev(n.operand)
        if isinstance(n, ast.Name) and n.id in names:
            return names[n.id]
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return Decimal(str(n.value))
        raise ValueError(f"not allowed in a calculation: {ast.dump(n)[:60]}")
    return ev(tree)


def check(s: Session, question: str, ans: dict) -> tuple[list[dict], list[dict]]:
    """(cited cells, flags) for an answer."""
    flags, cited, values, cids = [], [], {}, []
    for c in ans.get("cites", []):
        cid = s.resolve(c["cell"]) or s.by_value(c["cell"], c["value"])
        if cid is None:
            flags.append({"kind": "cite_unknown", "cell": c["cell"]})
            continue
        file, addr, raw, nt, norm, comment, fl = s.db.execute(
            "select f.name, c.addr, c.raw, c.norm_type, c.norm, c.comment, c.flags from cell c join file f "
            "on f.id = c.file_id where c.id = ?", (cid,)).fetchone()
        cids.append(cid)
        cited.append({"id": c["cell"], "file": file, "addr": addr, "raw": raw, "norm": norm, "comment": comment})
        if nt == "decimal":
            values[c["cell"].strip()] = Decimal(norm)
        said = re.sub(r"\s*\[[^\]]*\]", "", unicodedata.normalize("NFKC", c["value"])).strip()  # not our marks ［取消線］
        shows = [unicodedata.normalize("NFKC", x) for x in (raw, comment) if x]
        if not ((nt == "decimal" and _dec(said) == Decimal(norm)) or any(said and said in x for x in shows) or
                any(_dec(said) is not None and _dec(said) in {_dec(n) for n in NUM.findall(x)} for x in shows)):
            flags.append({"kind": "cite_value", "cell": c["cell"], "said": c["value"], "cell_shows": raw})
        for k in json.loads(fl or "[]"):
            flags.append({"kind": "cell_flag", "cell": c["cell"], "flag": k, "level": "note" if k in NOTE_FLAGS else
                          "check"})
    results = set()
    for c in ans.get("calcs", []):
        try:
            got = _calc(c["expr"], values)
        except (KeyError, StopIteration, ValueError, SyntaxError, ZeroDivisionError, InvalidOperation) as e:
            flags.append({"kind": "calc", "expr": c["expr"], "problem": str(e)[:120]})
            continue
        said = _dec(c["result"])
        if said is None or abs(got - said) > Decimal("0.5"):  # the model may round a result to a whole number
            flags.append({"kind": "calc", "expr": c["expr"], "said": c["result"], "decimal_gives": str(got)})
        results.add(said)
        regions = {r for (r,) in s.db.execute(
            f"select distinct region_id from cell where id in ({','.join('?' * len(cids))})", cids)} if cids else set()
        printed = {Decimal(n) for (n,) in s.db.execute(
            f"select norm from cell where norm_type = 'decimal' and region_id in ({','.join('?' * len(regions))})",
            tuple(regions))} if regions else set()
        if said is not None and said not in printed:
            flags.append({"kind": "computed", "expr": c["expr"], "result": c["result"]})
    known = set(values.values()) | results | {_dec(x) for x in NUM.findall(unicodedata.normalize("NFKC", question))}
    texts = " ".join(unicodedata.normalize("NFKC", x["raw"] + " " + (x["comment"] or "")) for x in cited)
    for m in NUM.findall(unicodedata.normalize("NFKC", ans.get("answer", ""))):
        d = _dec(m)
        if d is not None and d not in known and m.replace(",", "") not in texts.replace(",", ""):
            flags.append({"kind": "number_source", "number": m})
    for f in flags:
        f.setdefault("level", "check")
    return cited, flags


def answer(db: sqlite3.Connection, question: str, reasoning: str = "medium") -> dict:
    s = Session(db)
    messages = [{"role": "system", "content": SYSTEM}, {"role": "user", "content": f"Question: {question}"},
                {"role": "user", "content": "search: " + question + "\n" + s.search(question)}]
    trace, usage, t0 = [{"action": "search", "query": question}], [], time.time()
    for step in range(STEPS):
        last = step == STEPS - 1
        if last:
            messages.append({"role": "user", "content": "Last turn: give your answer now."})
        act, u = chat(messages, reasoning, LAST if last else SCHEMA)
        if last and act.get("action") != "answer":  # the server does not always hold the model to the schema
            messages.append({"role": "assistant", "content": json.dumps(act, ensure_ascii=False)})
            messages.append({"role": "user", "content": 'You did not answer. Reply now with action "answer": give '
                             'what the documents show, and say what they do not show.'})
            act, u2 = chat(messages, reasoning, LAST)
            usage.append(u2)
        usage.append(u)
        trace.append({k: v for k, v in act.items() if v not in ("", [], None, 0) or k == "action"})
        messages.append({"role": "assistant", "content": json.dumps(act, ensure_ascii=False)})
        if act["action"] == "answer" or last:
            cited, flags = check(s, question, act)
            if act.get("action") != "answer" or not act.get("answer", "").strip():
                flags.append({"kind": "no_answer", "level": "check"})
            elif last:  # the model answered only when the turns ran out
                flags.append({"kind": "late_answer", "level": "check"})
            flags = [json.loads(x) for x in dict.fromkeys(json.dumps(f, ensure_ascii=False, sort_keys=True)
                                                           for f in flags)]  # a cell cited twice is flagged once
            return {"question": question, "answer": act.get("answer", ""), "cites": cited, "calcs": act.get("calcs"),
                    "flags": flags, "trace": trace, "seconds": round(time.time() - t0, 1),
                    "tokens": sum(x.get("total_tokens", 0) for x in usage)}
        if act["action"] == "search":
            got = s.search(act["query"])
        elif act["action"] == "read":
            got = s.read(act["region"], act.get("start") or 0)
        else:
            got = s.filter(act["region"], act["col"], act["op"], act["value"])
        messages.append({"role": "user", "content": f"{act['action']}:\n{got}"})


def main(args: list[str]) -> None:
    model_ready()
    db = sqlite3.connect(f"file:{args[0]}?mode=ro", uri=True)
    print(json.dumps(answer(db, args[1]), ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main(sys.argv[1:])
