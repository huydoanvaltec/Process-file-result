"""Test set for ingest.external_check: workbooks that read other workbooks, with the other workbooks as handed in.

Each case is a workbook whose formulas read another workbook through a real external link (xl/externalLinks: the
target name and the copy of the values at the last save, as Excel writes them), and the files handed in with it.
The answers are written with the files (_expected.json): for each link, found or not; for each copied cell, its state
and the source value now; the formula cells that must get the flag `external_changed`.

Made after ingest/external_check.py was frozen (reports/external_check_rubric.md). Trades and names differ from the
development files (an electricity bill and its price table).

Usage: .venv/bin/python -m bench.make_external_pairs [data/excel_fake/external_pairs]
"""

from __future__ import annotations

import json
import sys
import zipfile
from decimal import Decimal
from pathlib import Path

import openpyxl
import xlsxwriter
from xlsxwriter.utility import xl_cell_to_rowcol

OUT = Path(__file__).resolve().parent.parent / "data" / "excel_fake" / "external_pairs"


def _v(v):
    return str(v) if isinstance(v, Decimal) else v


def source(path: Path, sheet: str, cells: dict[str, object]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for a, v in cells.items():
        ws[a] = float(v) if isinstance(v, Decimal) else v
    wb.save(path)


def book(path: Path, sheet: str, cells: dict[str, object], links: list[dict]) -> None:
    """cells: address -> value, or (formula, cached value). links: {target, sheet, cache: {address: value}}."""
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet(sheet)
    for a, v in cells.items():
        if isinstance(v, tuple):
            f, cached = v
            ws.write_formula(a, f, None, float(cached) if isinstance(cached, Decimal) else cached)
        else:
            ws.write(a, float(v) if isinstance(v, Decimal) else v)
    wb.close()
    z = zipfile.ZipFile(path)
    files = {n: z.read(n) for n in z.namelist()}
    z.close()
    w = files["xl/workbook.xml"].decode()
    rels = files["xl/_rels/workbook.xml.rels"].decode()
    ct = files["[Content_Types].xml"].decode()
    refs = "".join(f'<externalReference r:id="rIdExt{n}"/>' for n in range(1, len(links) + 1))
    w = w.replace("</sheets>", f"</sheets><externalReferences>{refs}</externalReferences>")
    for n, e in enumerate(links, 1):
        rels = rels.replace("</Relationships>", f'<Relationship Id="rIdExt{n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink{n}.xml"/></Relationships>')
        ct = ct.replace("</Types>", f'<Override PartName="/xl/externalLinks/externalLink{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>')
        rows: dict[int, list[str]] = {}
        for a, v in sorted(e["cache"].items(), key=lambda kv: xl_cell_to_rowcol(kv[0])):
            r = xl_cell_to_rowcol(a)[0] + 1
            t = ' t="str"' if isinstance(v, str) else ""
            rows.setdefault(r, []).append(f'<cell r="{a}"{t}><v>{v}</v></cell>')
        data = "".join(f'<row r="{r}">{"".join(c)}</row>' for r, c in rows.items())
        files[f"xl/externalLinks/externalLink{n}.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<externalBook r:id="rId1"><sheetNames><sheetName val="{e["sheet"]}"/></sheetNames>'
            f'<sheetDataSet><sheetData sheetId="0">{data}</sheetData></sheetDataSet></externalBook></externalLink>').encode()
        target = e["target"].replace("&", "&amp;")
        files[f"xl/externalLinks/_rels/externalLink{n}.xml.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
            f'Target="{target}" TargetMode="External"/></Relationships>').encode()
    files["xl/workbook.xml"] = w.encode()
    files["xl/_rels/workbook.xml.rels"] = rels.encode()
    files["[Content_Types].xml"] = ct.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in files.items():
            z.writestr(n, b)


def priced(sheet: str, src_sheet: str, col: str, items: list[tuple[str, int]], prices: list, first_src_row: int = 2,
           first_row: int = 5) -> tuple[dict, dict]:
    """A quote-like sheet: item, quantity, unit price read from the other workbook, amount, total."""
    cells = {"A4": "品名", "B4": "数量", "C4": "単価", "D4": "金額"}
    cache = {}
    total = Decimal(0)
    for i, ((name, qty), p) in enumerate(zip(items, prices)):
        r, sr = first_row + i, first_src_row + i
        cache[f"{col}{sr}"] = p
        cells[f"A{r}"] = name
        cells[f"B{r}"] = qty
        cells[f"C{r}"] = (f"='[1]{src_sheet}'!${col}${sr}", p)
        cells[f"D{r}"] = (f"=B{r}*C{r}", qty * p)
        total += qty * p
    last = first_row + len(items) - 1
    cells[f"C{last + 1}"] = "合計"
    cells[f"D{last + 1}"] = (f"=SUM(D{first_row}:D{last})", total)
    return cells, cache


def cases(out: Path) -> dict:
    exp = {}

    def done(name, companions, links, flagged):
        exp[name] = {"companions": companions, "links": links, "flagged": sorted(flagged)}

    def cellstates(cache, now, missing=None):
        st = {}
        for a, v in cache.items():
            key = a
            if missing:
                st[key] = {"status": missing}
            elif now.get(a) == v:
                st[key] = {"status": "same"}
            else:
                st[key] = {"status": "changed", "source": _v(now.get(a))}
        return st

    # 1. building materials quote: price table handed in, one price changed
    items = [("石膏ボード 12.5mm", 40), ("合板 12mm", 25), ("断熱材 50mm", 30), ("フローリング材", 18), ("サッシ W1690", 2), ("巾木", 60)]
    prices = [Decimal(680), Decimal(2480), Decimal(1360), Decimal(4200), Decimal(15800), Decimal(650)]
    cells, cache = priced("見積", "単価表", "B", items, prices)
    now = dict(cache)
    now["B5"] = Decimal(4620)
    book(out / "建材見積書_2026年5月.xlsx", "見積", {"A1": "御見積書", **cells}, [{"target": "建材単価表.xlsx", "sheet": "単価表", "cache": cache}])
    source(out / "建材単価表.xlsx", "単価表", {"A1": "品名", "B1": "単価", **now})
    done("建材見積書_2026年5月.xlsx", ["建材単価表.xlsx"],
         [{"name": "建材単価表.xlsx", "status": "found", "cells": {"単価表!" + a: s for a, s in cellstates(cache, now).items()}}],
         ["見積!C8"])

    # 2. haulage bill: fare table handed in, nothing changed
    items = [("2t車 市内", 6), ("4t車 市内", 3), ("4t車 県外", 2), ("待機料 1時間", 5)]
    prices = [Decimal(18000), Decimal(26000), Decimal(48000), Decimal(3500)]
    cells, cache = priced("請求", "運賃", "C", items, prices)
    book(out / "運送請求書_4月.xlsx", "請求", {"A1": "請求書", **cells}, [{"target": "運賃表.xlsx", "sheet": "運賃", "cache": cache}])
    source(out / "運賃表.xlsx", "運賃", {"A1": "区分", "C1": "運賃", **cache})
    done("運送請求書_4月.xlsx", ["運賃表.xlsx"],
         [{"name": "運賃表.xlsx", "status": "found", "cells": {"運賃!" + a: s for a, s in cellstates(cache, cache).items()}}], [])

    # 3. payslip: allowance master not handed in
    cache = {"B2": Decimal(15000), "B3": Decimal(8000), "B4": Decimal(12000)}
    cells = {"A1": "給与明細", "A3": "役職手当", "B3": ("='[1]手当'!$B$2", cache["B2"]), "A4": "住宅手当",
             "B4": ("='[1]手当'!$B$3", cache["B3"]), "A5": "家族手当", "B5": ("='[1]手当'!$B$4", cache["B4"]),
             "A6": "手当計", "B6": ("=SUM(B3:B5)", sum(cache.values()))}
    book(out / "給与明細_山田.xlsx", "明細", cells, [{"target": "手当マスタ.xlsx", "sheet": "手当", "cache": cache}])
    done("給与明細_山田.xlsx", [],
         [{"name": "手当マスタ.xlsx", "status": "source_missing", "cells": {"手当!" + a: {"status": "source_missing"} for a in cache}}], [])

    # 4. sales summary of two shops: two links, one shop's figures revised
    east = {"B2": Decimal(1820000), "B3": Decimal(1945000), "B4": Decimal(1760000)}
    west = {"B2": Decimal(1310000), "B3": Decimal(1285000), "B4": Decimal(1402000)}
    east_now = {**east, "B3": Decimal(1952000), "B4": Decimal(1771500)}
    cells = {"A1": "店舗別売上集計", "B4": "東店", "C4": "西店", "D4": "合計"}
    for i, m in enumerate(["4月", "5月", "6月"]):
        r, sr = 5 + i, 2 + i
        cells[f"A{r}"] = m
        cells[f"B{r}"] = (f"='[1]月次'!$B${sr}", east[f"B{sr}"])
        cells[f"C{r}"] = (f"='[2]月次'!$B${sr}", west[f"B{sr}"])
        cells[f"D{r}"] = (f"=B{r}+C{r}", east[f"B{sr}"] + west[f"B{sr}"])
    book(out / "店舗別売上集計_Q1.xlsx", "集計", cells,
         [{"target": "東店売上.xlsx", "sheet": "月次", "cache": east}, {"target": "西店売上.xlsx", "sheet": "月次", "cache": west}])
    source(out / "東店売上.xlsx", "月次", {"A1": "月", "B1": "売上", **east_now})
    source(out / "西店売上.xlsx", "月次", {"A1": "月", "B1": "売上", **west})
    done("店舗別売上集計_Q1.xlsx", ["東店売上.xlsx", "西店売上.xlsx"],
         [{"name": "東店売上.xlsx", "status": "found", "cells": {"月次!" + a: s for a, s in cellstates(east, east_now).items()}},
          {"name": "西店売上.xlsx", "status": "found", "cells": {"月次!" + a: s for a, s in cellstates(west, west).items()}}],
         ["集計!B6", "集計!B7"])

    # 5. parts order: the link keeps the author's Windows path
    items = [("ベアリング 6204", 20), ("Vベルト A-45", 12), ("オイルシール 35x52", 30)]
    prices = [Decimal(820), Decimal(1150), Decimal(390)]
    cells, cache = priced("発注", "部品", "C", items, prices)
    now = {**cache, "C4": Decimal(420)}
    book(out / "部品発注書_0512.xlsx", "発注", {"A1": "発注書", **cells},
         [{"target": "C:\\Users\\tanaka\\Documents\\購買\\部品単価.xlsx", "sheet": "部品", "cache": cache}])
    source(out / "部品単価.xlsx", "部品", {"A1": "品番", "C1": "単価", **now})
    done("部品発注書_0512.xlsx", ["部品単価.xlsx"],
         [{"name": "部品単価.xlsx", "status": "found", "cells": {"部品!" + a: s for a, s in cellstates(cache, now).items()}}],
         ["発注!C7"])

    # 6. training expenses: the price workbook was handed in, but its sheet was renamed since
    cache = {"B2": Decimal(35000), "B3": Decimal(12000)}
    cells = {"A1": "研修費精算", "A3": "受講料", "B3": ("='[1]単価'!$B$2", cache["B2"]), "A4": "教材費",
             "B4": ("='[1]単価'!$B$3", cache["B3"]), "A5": "合計", "B5": ("=B3+B4", sum(cache.values()))}
    book(out / "研修費精算_6月.xlsx", "精算", cells, [{"target": "研修単価.xlsx", "sheet": "単価", "cache": cache}])
    source(out / "研修単価.xlsx", "単価_2026", {"A1": "項目", "B1": "単価", "B2": 38000, "B3": 12000})
    done("研修費精算_6月.xlsx", ["研修単価.xlsx"],
         [{"name": "研修単価.xlsx", "status": "found", "cells": {"単価!" + a: {"status": "sheet_missing"} for a in cache}}], [])

    # 7. equipment loan slip: a text value and a range read through the link
    cache = {"B2": "佐藤 健", "B3": "経理部", "C2": Decimal(3), "C3": Decimal(2), "C4": Decimal(4)}
    now = {**cache, "B2": "佐藤 健一", "C3": Decimal(5)}
    cells = {"A1": "備品貸出票", "A3": "担当者", "B3": ("='[1]社員'!$B$2", cache["B2"]), "A4": "部署",
             "B4": ("='[1]社員'!$B$3", cache["B3"]), "A6": "貸出中の台数", "B6": ("=SUM('[1]社員'!C2:C4)", Decimal(9))}
    book(out / "備品貸出票_0601.xlsx", "貸出", cells, [{"target": "社員マスタ.xlsx", "sheet": "社員", "cache": cache}])
    source(out / "社員マスタ.xlsx", "社員", {"A1": "社員番号", **now})
    done("備品貸出票_0601.xlsx", ["社員マスタ.xlsx"],
         [{"name": "社員マスタ.xlsx", "status": "found", "cells": {"社員!" + a: s for a, s in cellstates(cache, now).items()}}],
         ["貸出!B3", "貸出!B6"])

    # 8. subcontract quote: full-width digits in the link, half-width in the file handed in
    items = [("配管工 1人工", 4), ("電気工 1人工", 3)]
    prices = [Decimal(28000), Decimal(30000)]
    cells, cache = priced("見積", "単価", "B", items, prices)
    book(out / "外注見積_設備.xlsx", "見積", {"A1": "外注見積", **cells}, [{"target": "協力会社単価２０２６.xlsx", "sheet": "単価", "cache": cache}])
    source(out / "協力会社単価2026.xlsx", "単価", {"A1": "職種", "B1": "単価", **cache})
    done("外注見積_設備.xlsx", ["協力会社単価2026.xlsx"],
         [{"name": "協力会社単価２０２６.xlsx", "status": "found", "cells": {"単価!" + a: s for a, s in cellstates(cache, cache).items()}}], [])

    # 9. cleaning report: the price table was renamed when it was handed in
    items = [("定期清掃 1F", 1), ("ワックス 2F", 1)]
    prices = [Decimal(45000), Decimal(62000)]
    cells, cache = priced("報告", "単価", "B", items, prices)
    book(out / "清掃作業報告_7月.xlsx", "報告", {"A1": "作業報告", **cells}, [{"target": "清掃単価表.xlsx", "sheet": "単価", "cache": cache}])
    source(out / "清掃単価表(1).xlsx", "単価", {"A1": "作業", "B1": "単価", **{**cache, "B3": Decimal(65000)}})
    done("清掃作業報告_7月.xlsx", ["清掃単価表(1).xlsx"],
         [{"name": "清掃単価表.xlsx", "status": "source_missing", "cells": {"単価!" + a: {"status": "source_missing"} for a in cache}}], [])
    return exp


def main(out: Path) -> None:
    out.mkdir(parents=True, exist_ok=True)
    exp = cases(out)
    (out / "_expected.json").write_text(json.dumps(exp, ensure_ascii=False, indent=1, default=_v), encoding="utf-8")
    print(len(exp), "workbooks with links ->", out)


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else OUT)
