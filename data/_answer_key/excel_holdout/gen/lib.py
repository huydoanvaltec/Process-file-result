"""Recorder around xlsxwriter: every write is recorded with its exact expected
value / display / format / formula so the answer key is exact by construction."""
import datetime as dt
import json
import os
import re
import shutil
import zipfile
from decimal import Decimal, ROUND_HALF_UP, ROUND_FLOOR

import xlsxwriter
from xlsxwriter.utility import xl_cell_to_rowcol, xl_rowcol_to_cell, xl_col_to_name

ROOT = "/home/valtec/Ai agent build/data"
OUT_DIR = os.path.join(ROOT, "holdout_excel")
KEY_DIR = os.path.join(ROOT, "_answer_key", "excel_holdout")
EXP_DIR = os.path.join(KEY_DIR, "expected")
TMP_DIR = os.path.join(KEY_DIR, "tmp")
FONT = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
FONT_B = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"
DEFAULT_FONT = "游ゴシック"

EPOCH = dt.datetime(1899, 12, 30)


class Err:
    def __init__(self, code):
        self.code = code

    def __repr__(self):
        return self.code


def D(x):
    return x if isinstance(x, Decimal) else Decimal(str(x))


def rdown(x, n=0):
    q = Decimal(1).scaleb(-n)
    x = D(x)
    # ROUNDDOWN truncates toward zero
    r = x.copy_abs().quantize(q, rounding=ROUND_FLOOR)
    return -r if x < 0 else r


def rround(x, n=0):
    q = Decimal(1).scaleb(-n)
    return D(x).quantize(q, rounding=ROUND_HALF_UP)


def num(x):
    """Decimal -> int if integral else float (what is stored in the file)."""
    if isinstance(x, Decimal):
        if x == x.to_integral_value():
            return int(x)
        return float(x)
    return x


def serial(v):
    if isinstance(v, dt.datetime):
        d = v - EPOCH
        return d.days + d.seconds / 86400
    if isinstance(v, dt.date):
        return (v - EPOCH.date()).days
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    raise TypeError(v)


def from_serial(s):
    days = int(s)
    secs = round((s - days) * 86400)
    return EPOCH + dt.timedelta(days=days, seconds=secs)


# ---------------------------------------------------------------- display
DATE_NFS = {
    "yyyy/m/d", "yyyy/mm/dd", "yyyy/m/d h:mm", "h:mm", "hh:mm", "[h]:mm",
    "m/d", 'yyyy"年"m"月"d"日"', 'm"月"d"日"', 58, 'yyyy"年"m"月"', "yyyy/m/d h:mm:ss",
    "d-mmm-yy", "yyyy-mm-dd", "h:mm AM/PM",
}


def era(d):
    if d >= dt.date(2019, 5, 1):
        return "令和", d.year - 2018
    if d >= dt.date(1989, 1, 8):
        return "平成", d.year - 1988
    return "昭和", d.year - 1925


MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def fmt_date(v, nf):
    if isinstance(v, (int, float)):
        v = from_serial(v)
    if isinstance(v, dt.time):
        t = v
        d = None
    else:
        if not isinstance(v, dt.datetime):
            v = dt.datetime(v.year, v.month, v.day)
        t = v.time()
        d = v.date()
    if nf == "yyyy/m/d":
        return f"{d.year}/{d.month}/{d.day}"
    if nf == "yyyy/mm/dd":
        return f"{d.year}/{d.month:02d}/{d.day:02d}"
    if nf == "yyyy-mm-dd":
        return f"{d.year}-{d.month:02d}-{d.day:02d}"
    if nf == "yyyy/m/d h:mm":
        return f"{d.year}/{d.month}/{d.day} {t.hour}:{t.minute:02d}"
    if nf == "yyyy/m/d h:mm:ss":
        return f"{d.year}/{d.month}/{d.day} {t.hour}:{t.minute:02d}:{t.second:02d}"
    if nf == "h:mm":
        return f"{t.hour}:{t.minute:02d}"
    if nf == "hh:mm":
        return f"{t.hour:02d}:{t.minute:02d}"
    if nf == "h:mm AM/PM":
        h = t.hour % 12 or 12
        return f"{h}:{t.minute:02d} {'AM' if t.hour < 12 else 'PM'}"
    if nf == "m/d":
        return f"{d.month}/{d.day}"
    if nf == 'yyyy"年"m"月"d"日"':
        return f"{d.year}年{d.month}月{d.day}日"
    if nf == 'yyyy"年"m"月"':
        return f"{d.year}年{d.month}月"
    if nf == 'm"月"d"日"':
        return f"{d.month}月{d.day}日"
    if nf == "d-mmm-yy":
        return f"{d.day}-{MON[d.month-1]}-{d.year % 100:02d}"
    if nf == 58:
        g, y = era(d)
        return f"{g}{y}年{d.month}月{d.day}日"
    raise ValueError(f"date nf {nf}")


def _grp(i):
    return f"{i:,}"


def _fixed(v, dec, comma):
    q = rround(v, dec)
    neg = q < 0
    q = abs(q)
    ip = int(q)
    s = _grp(ip) if comma else str(ip)
    if dec:
        frac = str(q).split(".")[1] if "." in str(q) else ""
        frac = (frac + "0" * dec)[:dec]
        s += "." + frac
    return neg and q != 0, s


def fmt_num(v, nf):
    if nf in (None, "General", "@"):
        if isinstance(v, Decimal):
            v = num(v)
        if float(v) == int(float(v)) and abs(v) < 1e11:
            return str(int(v))
        s = f"{float(v):.10g}"
        if "e" in s:
            raise ValueError(f"general sci {v}")
        return s
    if nf in DATE_NFS:
        return fmt_date(v, nf)
    simple = {
        "#,##0": (0, True, ""), "#,##0.0": (1, True, ""), "#,##0.00": (2, True, ""),
        "0": (0, False, ""), "0.0": (1, False, ""), "0.00": (2, False, ""),
        '"¥"#,##0': (0, True, "¥"), '"$"#,##0.00': (2, True, "$"),
        '#,##0"円"': (0, True, ""),
    }
    if nf in simple:
        dec, comma, pre = simple[nf]
        neg, s = _fixed(v, dec, comma)
        suf = "円" if nf.endswith('"円"') else ""
        return ("-" if neg else "") + pre + s + suf
    if nf in ("0%", "0.0%", "0.00%"):
        dec = {"0%": 0, "0.0%": 1, "0.00%": 2}[nf]
        neg, s = _fixed(D(v) * 100, dec, False)
        return ("-" if neg else "") + s + "%"
    if nf == "#,##0;(#,##0)":
        neg, s = _fixed(v, 0, True)
        return f"({s})" if neg else s
    if nf in ('#,##0;"▲"#,##0', '#,##0;[Red]"▲"#,##0'):
        neg, s = _fixed(v, 0, True)
        return "▲" + s if neg else s
    if nf == '"¥"#,##0;"▲¥"#,##0':
        neg, s = _fixed(v, 0, True)
        return ("▲¥" if neg else "¥") + s
    if re.fullmatch(r"0{2,}", nf):
        return str(int(rround(v))).zfill(len(nf))
    raise ValueError(f"nf {nf}")


def display(v, nf):
    if v is None:
        return ""
    if isinstance(v, Err):
        return v.code
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, str):
        return v
    if isinstance(v, (dt.date, dt.time)):
        return fmt_date(v, nf)
    return fmt_num(v, nf)


def jval(v):
    if isinstance(v, Err):
        return v.code
    if isinstance(v, dt.datetime):
        return v.isoformat()
    if isinstance(v, (dt.date, dt.time)):
        return v.isoformat()
    if isinstance(v, Decimal):
        return num(v)
    return v


def vtype(v, nf):
    if v is None:
        return "empty-cached"
    if isinstance(v, Err):
        return "error"
    if isinstance(v, bool):
        return "bool"
    if isinstance(v, str):
        return "text"
    if isinstance(v, (dt.date, dt.time)):
        return "date"
    if nf in DATE_NFS:
        return "date"
    return "number"


# ---------------------------------------------------------------- refs
REF_RE = re.compile(
    r"(?:(?:'[^']+'|[A-Za-z0-9_　-鿿＀-￯.]+)(?::(?:'[^']+'|[A-Za-z0-9_　-鿿＀-￯.]+))?!)?"
    r"\$?[A-Z]{1,3}\$?[0-9]+(?::\$?[A-Z]{1,3}\$?[0-9]+)?"
    r"|(?:(?:'[^']+'|[A-Za-z0-9_　-鿿＀-￯.]+)!)?\$?[A-Z]{1,3}:\$?[A-Z]{1,3}"
)


def extract_refs(formula, names=(), tables=()):
    f = re.sub(r'"[^"]*"', '""', formula)
    refs = []
    for t in tables:
        for m in re.finditer(re.escape(t) + r"\[(?:\[[^\]]*\]|[^\]])*\]", f):
            refs.append(m.group(0))
        f = re.sub(re.escape(t) + r"\[(?:\[[^\]]*\]|[^\]])*\]", " ", f)
    for m in REF_RE.finditer(f):
        s = m.group(0)
        if s not in refs:
            refs.append(s)
    for n in names:
        if re.search(r"(?<![\w　-鿿])" + re.escape(n) + r"(?![\w　-鿿(])", f):
            refs.append(n)
    return refs


# ---------------------------------------------------------------- recorder
class Sheet:
    def __init__(self, book, name, state="visible"):
        self.book = book
        self.name = name
        self.ws = book.wb.add_worksheet(name)
        self.state = state
        self.cells = {}
        self.merged = []
        self.hidden_rows = set()
        self.hidden_cols = set()
        self.row_opts = {}
        self.images = []
        self.textboxes = []
        self.comments = []
        self.validations = []
        self.hyperlinks = []
        self.charts = []
        self.print_area = None
        self.print_titles = None
        self.header = None
        self.footer = None
        self.protected = False
        self.outline_rows = {}
        self.outline_cols = {}
        self.notes = []
        self.nocache = []
        if state == "hidden":
            self.ws.hide()
        elif state == "veryHidden":
            self.ws.very_hidden()

    # ---- cell writers
    def _rec(self, addr, value, nf, formula=None, refs=None, recalc=None, extra=None):
        rec = {
            "addr": addr,
            "type": vtype(value, nf),
            "value": jval(value),
            "display": display(value, nf) if value is not None else "",
            "number_format": nf if nf is not None else "General",
            "formula": formula,
        }
        if formula is not None:
            rec["refs"] = refs if refs is not None else extract_refs(
                formula, self.book.names.keys(), self.book.table_names)
        if recalc is not None:
            rv, = recalc
            rec["value_if_recalculated"] = jval(rv)
            rec["display_if_recalculated"] = display(rv, nf)
            rec["type_if_recalculated"] = vtype(rv, nf)
        if extra:
            rec.update(extra)
        self.cells[addr] = rec
        return rec

    def v(self, addr, value, nf=None, extra=None, **style):
        r, c = xl_cell_to_rowcol(addr)
        fmt = self.book.fmt(nf, **style)
        ws = self.ws
        if value is None:
            if fmt is not None:
                ws.write_blank(r, c, None, fmt)
            return None
        if isinstance(value, bool):
            ws.write_boolean(r, c, value, fmt)
        elif isinstance(value, str):
            ws.write_string(r, c, value, fmt)
        elif isinstance(value, (dt.date, dt.time)):
            assert nf in DATE_NFS, (addr, nf)
            ws.write_datetime(r, c, value if not isinstance(value, dt.date) or isinstance(value, dt.datetime)
                              else dt.datetime(value.year, value.month, value.day), fmt)
        elif isinstance(value, Err):
            raise ValueError("constant errors not supported")
        else:
            ws.write_number(r, c, num(D(value)) if isinstance(value, Decimal) else value, fmt)
        return self._rec(addr, value, nf, extra=extra)

    def fx(self, addr, formula, value, nf=None, refs=None, stale=None, nocache=False,
           extra=None, **style):
        """value = true (recalculated) result. stale=X stores X as cached value.
        nocache=True stores no cached value."""
        r, c = xl_cell_to_rowcol(addr)
        fmt = self.book.fmt(nf, **style)
        cached = value if stale is None else stale

        def tofile(x):
            if isinstance(x, Err):
                return x.code
            if isinstance(x, bool):
                return x
            if isinstance(x, Decimal):
                return num(x)
            if isinstance(x, (dt.date, dt.time)):
                return serial(x)
            return x
        if nocache:
            self.ws.write_formula(r, c, formula, fmt, "")
            self.nocache.append(addr)
            rec = self._rec(addr, None, nf, formula, refs, recalc=(value,), extra=extra)
            rec["cached"] = "none"
        else:
            self.ws.write_formula(r, c, formula, fmt, tofile(cached))
            rec = self._rec(addr, cached, nf, formula, refs,
                            recalc=(value,) if stale is not None else None, extra=extra)
            if stale is not None:
                rec["cached"] = "stale"
        rec["formula"] = formula
        return rec

    def arr(self, addr, formula, value, nf=None, refs=None, **style):
        r, c = xl_cell_to_rowcol(addr)
        fmt = self.book.fmt(nf, **style)
        self.ws.write_array_formula(r, c, r, c, formula, fmt, num(D(value)) if isinstance(value, Decimal) else value)
        rec = self._rec(addr, value, nf, formula, refs)
        rec["array"] = True
        return rec

    def mg(self, rng, value, nf=None, formula=None, refs=None, stale=None, nocache=False, **style):
        fmt = self.book.fmt(nf, **style) or self.book.fmt("General")
        a, b = rng.split(":")
        r1, c1 = xl_cell_to_rowcol(a)
        r2, c2 = xl_cell_to_rowcol(b)
        self.merged.append(rng)
        if formula is None:
            if isinstance(value, (dt.date, dt.time)):
                self.ws.merge_range(r1, c1, r2, c2, "", fmt)
                self.v(a, value, nf, **style)
            else:
                self.ws.merge_range(r1, c1, r2, c2, (num(value) if isinstance(value, Decimal) else value) if value is not None else "", fmt)
                if value is not None and value != "":
                    self._rec(a, value, nf)
        else:
            self.ws.merge_range(r1, c1, r2, c2, "", fmt)
            self.fx(a, formula, value, nf, refs=refs, stale=stale, nocache=nocache, **style)
        return self.cells.get(a)

    def link(self, addr, url, text, tip=None, **style):
        r, c = xl_cell_to_rowcol(addr)
        fmt = self.book.fmt(None, color="#0563C1", underline=1, **style)
        self.ws.write_url(r, c, url, fmt, string=text, tip=tip)
        self._rec(addr, text, None)
        self.hyperlinks.append({"addr": addr, "target": url, "text": text})

    # ---- layout
    def col(self, first, last, width, hidden=False, level=0, collapsed=False):
        c1 = xl_cell_to_rowcol(first + "1")[1]
        c2 = xl_cell_to_rowcol(last + "1")[1]
        opts = {}
        if hidden:
            opts["hidden"] = True
            for c in range(c1, c2 + 1):
                self.hidden_cols.add(xl_col_to_name(c))
        if level:
            opts["level"] = level
            for c in range(c1, c2 + 1):
                self.outline_cols[xl_col_to_name(c)] = level
        if collapsed:
            opts["collapsed"] = True
        self.ws.set_column(c1, c2, width, None, opts)

    def row(self, rownum, height=None, hidden=False, level=0, collapsed=False):
        o = self.row_opts.setdefault(rownum, {})
        if height is not None:
            o["height"] = height
        if hidden:
            o["hidden"] = True
            self.hidden_rows.add(rownum)
        if level:
            o["level"] = level
            self.outline_rows[rownum] = level
        if collapsed:
            o["collapsed"] = True

    def comment(self, addr, text, author="管理者"):
        r, c = xl_cell_to_rowcol(addr)
        self.ws.write_comment(r, c, text, {"author": author, "x_scale": 2, "y_scale": 1.5})
        self.comments.append({"addr": addr, "author": author, "text": text})

    def validate(self, rng, opts, meaning=""):
        a = rng.split(":")
        r1, c1 = xl_cell_to_rowcol(a[0])
        r2, c2 = xl_cell_to_rowcol(a[-1])
        self.ws.data_validation(r1, c1, r2, c2, opts)
        rec = {"range": rng, "meaning": meaning}
        rec.update({k: v for k, v in opts.items() if k in ("validate", "source", "criteria", "minimum", "maximum", "value", "input_message", "error_message")})
        self.validations.append(rec)

    def image(self, addr, path, text, scale=1.0, desc=""):
        r, c = xl_cell_to_rowcol(addr)
        self.ws.insert_image(r, c, path, {"x_scale": scale, "y_scale": scale, "object_position": 1,
                                          "description": desc or "image"})
        self.images.append({"anchor": addr, "text": text, "file": os.path.basename(path)})

    def textbox(self, addr, text, opts=None):
        r, c = xl_cell_to_rowcol(addr)
        o = {"width": 320, "height": 120, "font": {"name": DEFAULT_FONT, "size": 10},
             "object_position": 1}
        if opts:
            o.update(opts)
        self.ws.insert_textbox(r, c, text, o)
        self.textboxes.append({"anchor": addr, "text": text})

    def chart(self, addr, chart, meta):
        r, c = xl_cell_to_rowcol(addr)
        self.ws.insert_chart(r, c, chart)
        m = {"anchor": addr}
        m.update(meta)
        self.charts.append(m)

    def set_print_area(self, rng):
        a, b = rng.split(":")
        r1, c1 = xl_cell_to_rowcol(a)
        r2, c2 = xl_cell_to_rowcol(b)
        self.ws.print_area(r1, c1, r2, c2)
        self.print_area = rng

    def set_print_titles(self, r1, r2):
        self.ws.repeat_rows(r1 - 1, r2 - 1)
        self.print_titles = f"${r1}:${r2}"

    def set_header_footer(self, header=None, footer=None):
        if header:
            self.ws.set_header(header)
            self.header = header
        if footer:
            self.ws.set_footer(footer)
            self.footer = footer

    def protect(self):
        self.ws.protect("", {"select_locked_cells": True, "select_unlocked_cells": True})
        self.protected = True

    def finish(self):
        for rn, o in sorted(self.row_opts.items()):
            opts = {k: v for k, v in o.items() if k in ("hidden", "level", "collapsed")}
            self.ws.set_row(rn - 1, o.get("height"), None, opts)

    def to_json(self):
        cells = sorted(self.cells.values(), key=lambda c: (xl_cell_to_rowcol(c["addr"])))
        return {
            "name": self.name,
            "state": self.state,
            "protected": self.protected,
            "print_area": self.print_area,
            "print_titles": self.print_titles,
            "header": self.header,
            "footer": self.footer,
            "hidden_rows": sorted(self.hidden_rows),
            "hidden_cols": sorted(self.hidden_cols, key=lambda x: (len(x), x)),
            "outline_rows": {str(k): v for k, v in sorted(self.outline_rows.items())},
            "outline_cols": self.outline_cols,
            "merged": self.merged,
            "images": self.images,
            "textboxes": self.textboxes,
            "comments": self.comments,
            "validations": self.validations,
            "hyperlinks": self.hyperlinks,
            "charts": self.charts,
            "notes": self.notes,
            "cells": cells,
        }


class Book:
    def __init__(self, fname, group, level, route, features, difficulty_notes, lang="ja"):
        self.fname = fname
        self.base = os.path.splitext(fname)[0]
        self.group = group
        self.level = level
        self.route = route
        self.features = features
        self.difficulty_notes = difficulty_notes
        self.lang = lang
        os.makedirs(TMP_DIR, exist_ok=True)
        self.xlsx_path = os.path.join(OUT_DIR, self.base + ".xlsx")
        self.wb = xlsxwriter.Workbook(self.xlsx_path, {
            "strings_to_numbers": False, "strings_to_formulas": False, "strings_to_urls": False})
        self.wb.calc_on_load = False
        self.wb.formats[0].set_font_name(DEFAULT_FONT if lang == "ja" else "Calibri")
        self.wb.formats[0].set_font_size(11)
        self._fmts = {}
        self.sheets = []
        self.names = {}
        self.table_names = []
        self.tables = []
        self.regions = []
        self.relations = []
        self.extra = {}

    def sheet(self, name, state="visible"):
        s = Sheet(self, name, state)
        self.sheets.append(s)
        return s

    def fmt(self, nf=None, **style):
        props = {}
        if nf is not None and nf != "General":
            props["num_format"] = nf
        m = {"bold": "bold", "italic": "italic", "wrap": "text_wrap", "size": "font_size",
             "strike": "font_strikeout", "color": "font_color", "align": "align",
             "valign": "valign", "border": "border", "underline": "underline", "indent": "indent",
             "rotation": "rotation", "shrink": "shrink", "locked": "locked", "font": "font_name"}
        for k, v in style.items():
            if k == "bg":
                props["fg_color"] = v
                props["pattern"] = 1
            elif k in m:
                props[m[k]] = v
            else:
                raise KeyError(k)
        if not props:
            return None
        if "font_name" not in props:
            props["font_name"] = DEFAULT_FONT if self.lang == "ja" else "Calibri"
        key = tuple(sorted((k, str(v)) for k, v in props.items()))
        if key not in self._fmts:
            self._fmts[key] = self.wb.add_format(props)
        return self._fmts[key]

    def name(self, name, ref, meaning=""):
        self.wb.define_name(name, "=" + ref)
        self.names[name] = {"refers_to": ref, "meaning": meaning}

    def add_table(self, sh, rng, tname, columns, data, meta, style="Table Style Medium 2"):
        """columns: list of dicts for xlsxwriter (header, formula, format)."""
        a, b = rng.split(":")
        r1, c1 = xl_cell_to_rowcol(a)
        r2, c2 = xl_cell_to_rowcol(b)
        o = {"name": tname, "columns": columns, "style": style}
        if data is not None:
            o["data"] = data
        sh.ws.add_table(r1, c1, r2, c2, o)
        self.table_names.append(tname)

    def save(self, xls=False):
        for s in self.sheets:
            s.finish()
        self.wb.close()
        self._postprocess()
        out = {
            "file": self.base + (".xls" if xls else ".xlsx"),
            "generated_from": self.base + ".xlsx" if xls else None,
            "group": self.group,
            "level": self.level,
            "route": self.route,
            "features": self.features,
            "difficulty_notes": self.difficulty_notes,
            "defined_names": self.names,
            "excel_tables": self.table_names,
            "sheets": [s.to_json() for s in self.sheets],
            "tables": self.tables,
            "regions": self.regions,
            "relations": self.relations,
        }
        out.update(self.extra)
        if xls:
            out["xls_note"] = ("Workbook authored as xlsx then converted to BIFF8 .xls with LibreOffice; "
                               "cached values in the .xls are LibreOffice's recalculated values.")
        with open(os.path.join(EXP_DIR, out["file"] + ".json"), "w", encoding="utf-8") as fh:
            json.dump(out, fh, ensure_ascii=False, indent=1)
        return out

    def _postprocess(self):
        need = any(s.nocache for s in self.sheets)
        if not need:
            return
        tmp = self.xlsx_path + ".tmp"
        with zipfile.ZipFile(self.xlsx_path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
                if m:
                    s = self.sheets[int(m.group(1)) - 1]
                    if s.nocache:
                        x = data.decode("utf-8")
                        for addr in s.nocache:
                            x, n = re.subn(r'(<c r="%s"[^>]*>)(<f>[^<]*</f>)<v></v>(</c>)' % addr,
                                           r"\1\2\3", x)
                            assert n == 1, (s.name, addr)
                        data = x.encode("utf-8")
                zout.writestr(item, data)
        shutil.move(tmp, self.xlsx_path)


def text_png(path, lines, size=(520, 220), fsize=26, border=True, color=(30, 30, 30), bg=(255, 255, 255),
             circle=False, red=False):
    from PIL import Image, ImageDraw, ImageFont
    im = Image.new("RGB", size, bg)
    d = ImageDraw.Draw(im)
    f = ImageFont.truetype(FONT_B if red else FONT, fsize)
    col = (200, 30, 30) if red else color
    if border:
        d.rectangle([3, 3, size[0] - 4, size[1] - 4], outline=col, width=4)
    if circle:
        d.ellipse([6, 6, size[0] - 7, size[1] - 7], outline=col, width=5)
    total = len(lines) * (fsize + 10)
    y = (size[1] - total) // 2 + 4
    for ln in lines:
        w = d.textlength(ln, font=f)
        d.text(((size[0] - w) / 2, y), ln, font=f, fill=col)
        y += fsize + 10
    im.save(path)
    return path
