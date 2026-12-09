import datetime as dt
import os
import random
from decimal import Decimal

from lib import Book, Err, D, rdown, num, text_png, TMP_DIR

H = dict(bold=True, bg="#D9E1F2", border=1, align="center", valign="vcenter", wrap=True)
BD = dict(border=1)
NEG = '#,##0;"▲"#,##0'


# ------------------------------------------------------------------ C1
def c1():
    bk = Book("C1_ビル清掃_請求明細.xlsx", "C", 1, "JSON",
              ["1 sheet", "1 table from A1", "1 header row", "formulas (qty x price)", "subtotal + tax + total"],
              "Simple line table from A1; totals block directly under the table in columns E:F (label in E, value in F).")
    s = bk.sheet("請求明細")
    hdr = ["作業日", "作業内容", "数量", "単位", "単価", "金額"]
    for i, (h, w) in enumerate(zip(hdr, [11, 36, 7, 6, 14, 12])):
        c = "ABCDEF"[i]
        s.v(f"{c}1", h, **H)
        s.col(c, c, w)
    lines = [(dt.date(2025, 10, 1), "日常清掃（共用部）", 22, "日", 6500),
             (dt.date(2025, 10, 4), "定期清掃 床洗浄ワックス 1F", 1, "式", 38000),
             (dt.date(2025, 10, 4), "定期清掃 床洗浄ワックス 2F", 1, "式", 34000),
             (dt.date(2025, 10, 11), "ガラス清掃（外面・ゴンドラ不要）", 86, "㎡", 280),
             (dt.date(2025, 10, 11), "ブラインド清掃", 14, "台", 1800),
             (dt.date(2025, 10, 15), "カーペットシャンプー 会議室", 64, "㎡", 450),
             (dt.date(2025, 10, 18), "トイレ尿石除去", 6, "基", 3500),
             (dt.date(2025, 10, 18), "排水管高圧洗浄", 1, "式", 42000),
             (dt.date(2025, 10, 25), "エアコンフィルター清掃", 12, "台", 1200),
             (dt.date(2025, 10, 25), "粗大ゴミ搬出", 2, "回", 8500),
             (dt.date(2025, 10, 31), "衛生消耗品補充（トイレットペーパー等）", 1, "式", 15600),
             (dt.date(2025, 10, 31), "出張費", 1, "式", 3000)]
    for i, (d, w, q, u, p) in enumerate(lines):
        r = i + 2
        s.v(f"A{r}", d, "yyyy/m/d", **BD); s.v(f"B{r}", w, **BD); s.v(f"C{r}", q, "#,##0", **BD)
        s.v(f"D{r}", u, align="center", **BD); s.v(f"E{r}", p, "#,##0", **BD)
        s.fx(f"F{r}", f"=C{r}*E{r}", q * p, "#,##0", **BD)
    last = len(lines) + 1
    sub = sum(q * p for _, _, q, _, p in lines)
    tax = int(rdown(D(sub) * D("0.1")))
    s.v(f"E{last+2}", "小計", bold=True, **BD)
    s.fx(f"F{last+2}", f"=SUM(F2:F{last})", sub, "#,##0", **BD)
    s.v(f"E{last+3}", "消費税（10%）", bold=True, **BD)
    s.fx(f"F{last+3}", f"=ROUNDDOWN(F{last+2}*0.1,0)", tax, "#,##0", **BD)
    s.v(f"E{last+4}", "合計", bold=True, **BD)
    s.fx(f"F{last+4}", f"=F{last+2}+F{last+3}", sub + tax, "#,##0", bold=True, **BD)
    bk.tables.append({"sheet": "請求明細", "range": f"A1:F{last}", "header_rows": [1], "columns": hdr,
                      "data_rows": len(lines), "title": None, "route": "JSON (line_items)"})
    bk.regions.append({"sheet": "請求明細", "range": f"E{last+2}:F{last+4}", "kind": "totals (subtotal, tax 10%, total)",
                       "route": "JSON (totals)"})
    bk.relations += [
        {"target": f"F2:F{last}", "sources": ["C", "E (same row)"], "meaning": "amount = qty x unit price"},
        {"target": f"F{last+2}", "sources": [f"F2:F{last}"], "meaning": "subtotal"},
        {"target": f"F{last+3}", "sources": [f"F{last+2}"], "meaning": "tax 10% rounded down"},
        {"target": f"F{last+4}", "sources": [f"F{last+2}", f"F{last+3}"], "meaning": "total"},
    ]
    bk.save()


# ------------------------------------------------------------------ C2
def c2():
    bk = Book("C2_精密板金_注文書.xlsx", "C", 2, "JSON (注意事項: RAG)",
              ["several sheets", "hidden sheet", "header not on row 1", "header block (label/value)", "dates stored as text",
               "leading zeros (text drawing numbers)", "data validation (list)", "hidden row", "cross-sheet formulas (VLOOKUP)",
               "subtotal + tax + total"],
              "Order header block (rows 3-7, two label/value columns) above a line table whose header is on row 9. "
              "Unit prices are VLOOKUPs into a hidden price sheet. 発注日 is a text date. One cancelled line (qty 0) is on a "
              "hidden row. 材質 cells have a list validation.")
    s = bk.sheet("注文書")
    n = bk.sheet("注意事項")
    pt = bk.sheet("単価表", "hidden")
    for c, w in zip("ABCDEFGHIJ", [6, 12, 28, 10, 9, 8, 11, 12, 14, 14]):
        s.col(c, c, w)
    s.v("A1", "注 文 書", bold=True, size=18)
    hd = [("A3", "注文番号", "B3", "PO-2025-0418"), ("A4", "発注日", "B4", "2025年10月3日"),
          ("A5", "仕入先", "B5", "有限会社 桐ヶ丘精密板金 御中"), ("A7", "納入場所", "B7", "当社 第1工場 資材受入口")]
    for la, lt, va, vt in hd:
        s.v(la, lt, bold=True); s.v(va, vt)
    s.v("A6", "希望納期", bold=True); s.v("B6", dt.date(2025, 10, 24), "yyyy/m/d", align="left")
    s.v("G3", "発注元", bold=True); s.v("H3", "株式会社 ハルニレ機工 購買課")
    s.v("G4", "担当", bold=True); s.v("H4", "森下")
    s.v("G5", "TEL", bold=True); s.v("H5", "000-123-4567")
    hdr = ["No", "図番", "品名", "材質", "板厚(mm)", "数量", "単価", "金額", "納期", "備考"]
    for i, h in enumerate(hdr):
        s.v(f"{'ABCDEFGHIJ'[i]}9", h, **H)
    prices = [("0012-A", "ブラケット L型", "SPCC", 2.3, 380), ("0012-B", "ブラケット L型 左", "SPCC", 2.3, 380),
              ("0045-C", "カバー 天板", "SECC", 1.2, 1450), ("0101-A", "ベースプレート", "SS400", 6.0, 2980),
              ("0102-A", "サイドパネル", "SUS304", 1.5, 3650), ("0230-D", "取付金具", "SUS304", 2.0, 520),
              ("0231-A", "放熱カバー", "A5052", 2.0, 1880), ("0300-B", "制御盤扉", "SPCC", 1.6, 6200),
              ("0301-A", "ヒンジ座", "SPCC", 3.2, 290), ("0412-A", "ダクトカバー", "SECC", 0.8, 760)]
    pt.col("A", "A", 10); pt.col("B", "B", 22); pt.col("C", "E", 10)
    for i, h in enumerate(["図番", "品名", "材質", "単価", "改定日"]):
        pt.v(f"{'ABCDE'[i]}1", h, bold=True)
    for i, (z, nm, m, t, p) in enumerate(prices):
        r = i + 2
        pt.v(f"A{r}", z, "@"); pt.v(f"B{r}", nm); pt.v(f"C{r}", m); pt.v(f"D{r}", p, "#,##0")
        pt.v(f"E{r}", "2025/04/01" if i % 3 else "2024/10/01", "@")
    plast = len(prices) + 1
    order = [(0, 200, dt.date(2025, 10, 24), ""), (1, 200, dt.date(2025, 10, 24), ""), (2, 50, dt.date(2025, 10, 24), ""),
             (3, 20, dt.date(2025, 10, 31), "溶接ナット圧入"), (4, 40, "別途協議", "ヘアライン仕上げ"),
             (5, 0, None, "取消（10/6連絡済）"), (6, 60, dt.date(2025, 10, 31), "アルマイト白"),
             (7, 12, dt.date(2025, 11, 7), "メラミン焼付 グレー"), (8, 300, dt.date(2025, 10, 24), ""),
             (9, 80, dt.date(2025, 10, 31), "")]
    r = 10
    sub = 0
    for k, (pi, q, due, note) in enumerate(order):
        z, nm, m, t, p = prices[pi]
        s.v(f"A{r}", k + 1, align="center", **BD)
        s.v(f"B{r}", z, "@", **BD); s.v(f"C{r}", nm, **BD); s.v(f"D{r}", m, align="center", **BD)
        s.v(f"E{r}", t, "0.0", align="center", **BD); s.v(f"F{r}", q, "#,##0", **BD)
        s.fx(f"G{r}", f"=VLOOKUP(B{r},単価表!$A$2:$D${plast},4,FALSE)", p, "#,##0", **BD)
        s.fx(f"H{r}", f"=F{r}*G{r}", q * p, "#,##0", **BD)
        sub += q * p
        if isinstance(due, dt.date):
            s.v(f"I{r}", due, "yyyy/m/d", align="center", **BD)
        else:
            s.v(f"I{r}", due, align="center", **BD)
        s.v(f"J{r}", note or None, **BD)
        if q == 0:
            s.row(r, hidden=True)
        r += 1
    last = r - 1
    s.validate(f"D10:D{last}", {"validate": "list", "source": ["SPCC", "SECC", "SS400", "SUS304", "A5052"]}, "material")
    tax = int(rdown(D(sub) * D("0.1")))
    s.v(f"G{last+2}", "小計", bold=True, **BD); s.fx(f"H{last+2}", f"=SUM(H10:H{last})", sub, "#,##0", **BD)
    s.v(f"G{last+3}", "消費税(10%)", bold=True, **BD)
    s.fx(f"H{last+3}", f"=ROUNDDOWN(H{last+2}*0.1,0)", tax, "#,##0", **BD)
    s.v(f"G{last+4}", "合計", bold=True, **BD); s.fx(f"H{last+4}", f"=H{last+2}+H{last+3}", sub + tax, "#,##0", bold=True, **BD)
    s.v(f"A{last+6}", "※注意事項シートの取引条件に従って納入してください。")
    n.col("A", "A", 5); n.col("B", "B", 90)
    n.v("A1", "取引条件・注意事項", bold=True, size=13)
    notes = ["図面・仕様書の版数は注文書記載のものを正とする。",
             "納入時は納品書2部（控・受領）を添付すること。",
             "検査で不合格となった品は、仕入先の負担で引き取り・再製作とする。",
             "支払条件：月末締め翌月末払い（銀行振込、振込手数料は当社負担）。",
             "納期遅延が見込まれる場合は、判明した時点で購買課へ連絡すること。",
             "梱包材はできるだけ通い箱を使用すること。"]
    n.v("A3", "No", **H); n.v("B3", "内容", **H)
    for i, t in enumerate(notes):
        n.v(f"A{4+i}", i + 1, align="center", **BD); n.v(f"B{4+i}", t, wrap=True, **BD)
    bk.tables += [
        {"sheet": "注文書", "range": f"A9:J{last}", "header_rows": [9], "columns": hdr, "data_rows": len(order),
         "data_rows_visible": len(order) - 1, "title": None, "route": "JSON (line_items)",
         "note": "row with 数量 0 / 備考 取消 is hidden; 納期 mixes dates and text"},
        {"sheet": "注意事項", "range": f"A3:B{3+len(notes)}", "header_rows": [3], "columns": ["No", "内容"],
         "data_rows": len(notes), "title": "取引条件・注意事項", "route": "RAG"},
        {"sheet": "単価表", "range": f"A1:E{plast}", "header_rows": [1], "columns": ["図番", "品名", "材質", "単価", "改定日"],
         "data_rows": len(prices), "title": None, "route": "DB (hidden lookup)", "note": "改定日 is text"},
    ]
    bk.regions += [
        {"sheet": "注文書", "range": "A1:H7", "kind": "document header (order no, text date, supplier, due date, buyer)", "route": "JSON (header)"},
        {"sheet": "注文書", "range": f"G{last+2}:H{last+4}", "kind": "totals", "route": "JSON (totals)"},
        {"sheet": "注文書", "range": f"A{last+6}", "kind": "note", "route": "RAG"},
    ]
    bk.relations += [
        {"target": f"注文書!G10:G{last}", "sources": ["注文書!B (same row)", f"単価表!A2:D{plast}"], "meaning": "unit price lookup"},
        {"target": f"注文書!H10:H{last}", "sources": ["F", "G (same row)"], "meaning": "amount"},
        {"target": f"注文書!H{last+2}:H{last+4}", "sources": [f"注文書!H10:H{last}"], "meaning": "subtotal → tax → total"},
    ]
    bk.save()


# ------------------------------------------------------------------ C3
def c3():
    bk = Book("C3_食品卸_請求書.xlsx", "C", 3, "JSON",
              ["merged cells", "several tables in one sheet", "tax with two rates (8%/10%)", "discount line (▲ format)",
               "subtotal + tax + total", "named ranges", "hidden sheet", "comments", "13+ digit code (invoice registration T+13)",
               "cross-sheet dependency chain depth >= 3", "merged cell with formula"],
              "Japanese invoice: reduced-rate items (8%, marked ※) mixed with 10% items; tax is computed per rate with SUMIF over "
              "a rate column using names defined on a hidden sheet. A discount line uses ▲ for negatives. The 'billing summary' "
              "table near the top depends on the totals block at the bottom (chain: line → per-rate subtotal → tax → summary → "
              "big merged amount box).")
    s = bk.sheet("請求書")
    cfg = bk.sheet("設定", "hidden")
    cfg.v("A1", "軽減税率"); cfg.v("B1", 0.08, "0%")
    cfg.v("A2", "標準税率"); cfg.v("B2", 0.1, "0%")
    bk.name("軽減税率", "設定!$B$1", "reduced rate 8%")
    bk.name("標準税率", "設定!$B$2", "standard rate 10%")
    for c, w in zip("ABCDEFGHIJ", [7, 9, 20, 14, 7, 6, 12, 12, 8, 20]):
        s.col(c, c, w)
    s.ws.fit_to_pages(1, 0)
    s.mg("A1:J1", "請　求　書", bold=True, size=20, align="center")
    s.mg("A3:E3", "株式会社 ことぶき亭 御中", bold=True, size=14, underline=1)
    s.v("H3", "請求日", bold=True, align="right")
    s.mg("I3:J3", dt.date(2025, 10, 31), 'yyyy"年"m"月"d"日"', align="right")
    s.v("H4", "請求書番号", bold=True, align="right")
    s.mg("I4:J4", "INV-2510-0087", align="right")
    s.mg("G5:J8", "あさひ食品卸株式会社\n〒000-0000 白鷺市港南2-8-1\nTEL 000-765-4321\n登録番号 T7010001098765",
         wrap=True, valign="top")
    s.comment("G5", "適格請求書発行事業者 登録番号は T＋13桁", "経理")
    s.v("A4", "下記のとおりご請求申し上げます。")
    # summary table rows 10-11 (filled later)
    shdr = ["前回御請求額", "御入金額", "繰越金額", "今回御買上額", "消費税額", "今回御請求額"]
    scols = ["A10:B10", "C10", "D10", "E10:F10", "G10", "H10:I10"]
    # line items
    s.v("A13", "日付", **H); s.v("B13", "伝票No", **H); s.mg("C13:D13", "品名", **H); s.v("E13", "数量", **H)
    s.v("F13", "単位", **H); s.v("G13", "単価", **H); s.v("H13", "金額", **H); s.v("I13", "税率", **H); s.v("J13", "備考", **H)
    R8, R10 = Decimal("0.08"), Decimal("0.1")
    lines = [
        (dt.date(2025, 10, 2), "D-4411", "鶏もも肉 2kg", 6, "袋", 2380, R8, ""),
        (dt.date(2025, 10, 2), "D-4411", "豚ロース スライス 1kg", 4, "kg", 1980, R8, ""),
        (dt.date(2025, 10, 2), "D-4411", "配送料", 1, "回", 800, R10, ""),
        (dt.date(2025, 10, 6), "D-4432", "長ねぎ 1箱", 2, "箱", 3200, R8, ""),
        (dt.date(2025, 10, 6), "D-4432", "白米 10kg", 5, "袋", 5480, R8, ""),
        (dt.date(2025, 10, 6), "D-4432", "使い捨て容器 丼用 50個", 6, "袋", 1150, R10, ""),
        (dt.date(2025, 10, 9), "D-4460", "生食用サーモン 1kg", 3, "kg", 4600, R8, ""),
        (dt.date(2025, 10, 9), "D-4460", "割り箸 100膳", 10, "袋", 380, R10, ""),
        (dt.date(2025, 10, 14), "D-4498", "鶏もも肉 2kg", 8, "袋", 2380, R8, ""),
        (dt.date(2025, 10, 14), "D-4498", "醤油 18L", 1, "缶", 6800, R8, ""),
        (dt.date(2025, 10, 14), "D-4498", "配送料", 1, "回", 800, R10, ""),
        (dt.date(2025, 10, 20), "D-4523", "冷凍えび 1.8kg", 4, "袋", 4950, R8, ""),
        (dt.date(2025, 10, 20), "D-4523", "揚げ油 16.5kg", 2, "缶", 7480, R8, ""),
        (dt.date(2025, 10, 20), "D-4523", "業務用洗剤 4L", 2, "本", 1680, R10, ""),
        (dt.date(2025, 10, 27), "D-4561", "豚ロース スライス 1kg", 6, "kg", 1980, R8, ""),
        (dt.date(2025, 10, 27), "D-4561", "生ビール樽 10L", 3, "樽", 9800, R10, "酒類は標準税率"),
        (dt.date(2025, 10, 27), "D-4561", "配送料", 1, "回", 800, R10, ""),
        (dt.date(2025, 10, 31), "—", "値引き（10月 精肉キャンペーン）", 1, "式", -3000, R8, ""),
    ]
    r = 14
    tot = {R8: Decimal(0), R10: Decimal(0)}
    for d, no, nm, q, u, p, rate, note in lines:
        s.v(f"A{r}", d, "m/d", align="center", **BD)
        s.v(f"B{r}", no, align="center", **BD)
        s.mg(f"C{r}:D{r}", nm + ("※" if rate == R8 else ""), **BD)
        s.v(f"E{r}", q, "#,##0", **BD); s.v(f"F{r}", u, align="center", **BD)
        s.v(f"G{r}", p, NEG, **BD)
        s.fx(f"H{r}", f"=E{r}*G{r}", q * p, NEG, **BD)
        s.v(f"I{r}", float(rate), "0%", align="center", **BD)
        s.v(f"J{r}", note or None, **BD)
        tot[rate] += q * p
        r += 1
    last = r - 1
    s.comment(f"G{last}", "精肉（鶏・豚）の10月合計が5万円以上のため3,000円値引き。軽減税率対象から差し引く。", "営業 佐伯")
    s.mg(f"A{last+1}:J{last+1}", "※印は軽減税率（8%）対象品目です。", size=9)
    # totals block
    tb = last + 3
    sub8, sub10 = tot[R8], tot[R10]
    tax8, tax10 = rdown(sub8 * R8), rdown(sub10 * R10)
    labels = [("8%対象 小計", f"=SUMIF(I14:I{last},軽減税率,H14:H{last})", sub8),
              ("8% 消費税", f"=ROUNDDOWN(H{tb}*軽減税率,0)", tax8),
              ("10%対象 小計", f"=SUMIF(I14:I{last},標準税率,H14:H{last})", sub10),
              ("10% 消費税", f"=ROUNDDOWN(H{tb+2}*標準税率,0)", tax10),
              ("小計（税抜）", f"=H{tb}+H{tb+2}", sub8 + sub10),
              ("消費税合計", f"=H{tb+1}+H{tb+3}", tax8 + tax10),
              ("合計（税込）", f"=H{tb+4}+H{tb+5}", sub8 + sub10 + tax8 + tax10)]
    for i, (lb, f, v) in enumerate(labels):
        rr = tb + i
        bold = i == 6
        s.mg(f"F{rr}:G{rr}", lb, bold=True, bg="#F2F2F2", border=1)
        s.fx(f"H{rr}", f, v, NEG, bold=bold, border=1)
    # summary table rows 10-11
    prev, paid = 286450, 286450
    carry = prev - paid
    buy = sub8 + sub10
    taxt = tax8 + tax10
    total = carry + buy + taxt
    for rng, h in zip(scols, shdr):
        if ":" in rng:
            s.mg(rng, h, **H)
        else:
            s.v(rng, h, **H)
    s.mg("A11:B11", prev, NEG, **BD)
    s.v("C11", paid, NEG, **BD)
    s.fx("D11", "=A11-C11", carry, NEG, **BD)
    s.mg("E11:F11", buy, NEG, formula=f"=H{tb+4}", **BD)
    s.fx("G11", f"=H{tb+5}", taxt, NEG, **BD)
    s.mg("H11:I11", total, NEG, formula="=D11+E11+G11", bold=True, **BD)
    s.mg("A6:C7", "今回御請求額", bold=True, size=12, valign="vcenter", bg="#DDEBF7", border=1)
    s.mg("D6:E7", total, '"¥"#,##0', formula="=H11", bold=True, size=16, valign="vcenter", border=1)
    s.v("A8", "お支払期限：2025年11月30日　振込先：白鷺信用金庫 港南支店 普通 0001234", size=9)
    s.set_print_area(f"A1:J{tb+7}")
    bk.tables += [
        {"sheet": "請求書", "range": "A10:I11", "header_rows": [10], "columns": shdr, "data_rows": 1,
         "title": None, "route": "JSON (summary)", "note": "merged headers A10:B10, E10:F10, H10:I10"},
        {"sheet": "請求書", "range": f"A13:J{last}", "header_rows": [13],
         "columns": ["日付", "伝票No", "品名", "数量", "単位", "単価", "金額", "税率", "備考"],
         "data_rows": len(lines), "title": None, "route": "JSON (line_items)",
         "note": "品名 merged C:D; ※ suffix = reduced rate; last line is a discount (negative)"},
    ]
    bk.regions += [
        {"sheet": "請求書", "range": "A1:J8", "kind": "document header (title, customer, date, number, issuer, registration no., amount box, payment terms)",
         "route": "JSON (header)"},
        {"sheet": "請求書", "range": f"A{last+1}", "kind": "legend for ※", "route": "Rules"},
        {"sheet": "請求書", "range": f"F{tb}:H{tb+6}", "kind": "totals per tax rate", "route": "JSON (totals)"},
    ]
    bk.relations += [
        {"target": f"請求書!H14:H{last}", "sources": ["E", "G (same row)"], "meaning": "line amount"},
        {"target": f"請求書!H{tb}", "sources": [f"I14:I{last}", f"H14:H{last}", "軽減税率"], "meaning": "8% subtotal"},
        {"target": f"請求書!H{tb+2}", "sources": [f"I14:I{last}", f"H14:H{last}", "標準税率"], "meaning": "10% subtotal"},
        {"target": f"請求書!H{tb+1}", "sources": [f"H{tb}", "軽減税率"], "meaning": "8% tax"},
        {"target": f"請求書!H{tb+3}", "sources": [f"H{tb+2}", "標準税率"], "meaning": "10% tax"},
        {"target": "請求書!E11", "sources": [f"H{tb+4}"], "meaning": "今回御買上額 = subtotal"},
        {"target": "請求書!G11", "sources": [f"H{tb+5}"], "meaning": "消費税額"},
        {"target": "請求書!H11", "sources": ["D11", "E11", "G11"], "meaning": "今回御請求額"},
        {"target": "請求書!D6", "sources": ["H11"], "meaning": "big amount box (chain depth 5 from line items)"},
    ]
    bk.save()


# ------------------------------------------------------------------ C4
def quote_sheet(bk, name, meta, lines, mode, stamp_png):
    """mode: 'protect' | 'stale' | 'nocache'"""
    s = bk.sheet(name)
    s.col("A", "AP", 2.4)
    cell = dict(border=1, valign="vcenter")
    nc = mode == "nocache"
    s.mg("B2:AG3", "御　見　積　書", bold=True, size=20, align="center", valign="vcenter")
    s.mg("Y5:AB5", "見積番号", **cell); s.mg("AC5:AG5", meta["no"], align="center", **cell)
    s.mg("Y6:AB6", "見積日", **cell); s.mg("AC6:AG6", meta["date_text"], align="center", shrink=True, **cell)
    s.mg("B6:P7", meta["customer"], bold=True, size=14, underline=1, valign="vcenter")
    s.mg("B9:P9", "件名：" + meta["subject"])
    s.mg("B10:P10", "工事場所：" + meta["place"])
    s.mg("B11:P11", "有効期限：見積日より30日")
    s.mg("U8:AG12", "株式会社 すみれ住設\n若葉台市中央4-1-7\nTEL 000-321-0987\n担当：" + meta["staff"], wrap=True, valign="top")
    s.image("AC8", stamp_png, "すみれ住設 / 之印", scale=0.35, desc="社印")
    hdrs = [("B", "C", "No"), ("D", "O", "品名・仕様"), ("P", "R", "数量"), ("S", "T", "単位"), ("U", "Y", "単価"), ("Z", "AG", "金額")]
    for a, b, h in hdrs:
        s.mg(f"{a}16:{b}16", h, **H)
    first = 17
    nrows = 12
    amounts = []
    for i in range(nrows):
        r = first + i
        if i < len(lines):
            nm, q, u, p, cost = lines[i]
            s.mg(f"B{r}:C{r}", i + 1, align="center", **cell)
            s.mg(f"D{r}:O{r}", nm, shrink=True, **cell)
            s.mg(f"P{r}:R{r}", q, "#,##0.0" if isinstance(q, float) else "#,##0", align="right", **cell)
            s.mg(f"S{r}:T{r}", u, align="center", **cell)
            s.mg(f"U{r}:Y{r}", p, NEG, **cell)
            amt = rdown(D(q) * D(p)) if isinstance(q, float) else D(q * p)
            amounts.append(amt)
            s.mg(f"Z{r}:AG{r}", amt, NEG, formula=f"=ROUNDDOWN(P{r}*U{r},0)", nocache=nc, **cell)
        else:
            for a, b, _ in hdrs:
                s.mg(f"{a}{r}:{b}{r}", None, **cell)
            amounts.append(None)
    last = first + nrows - 1
    sub = sum(a for a in amounts if a is not None)
    tax = rdown(sub * D("0.1"))
    tot = sub + tax
    stale = {}
    if mode == "stale":
        # one line price was edited after the last calculation: cached totals are the old ones
        old_sub = sub - D(meta["stale_delta"])
        old_tax = rdown(old_sub * D("0.1"))
        stale = {"sub": old_sub, "tax": old_tax, "tot": old_sub + old_tax}
    tr = last + 2
    s.mg(f"U{tr}:Y{tr}", "小計", bold=True, **cell)
    s.mg(f"Z{tr}:AG{tr}", sub, NEG, formula=f"=SUM(Z{first}:Z{last})", nocache=nc, stale=stale.get("sub"), **cell)
    s.mg(f"U{tr+1}:Y{tr+1}", "消費税(10%)", bold=True, **cell)
    s.mg(f"Z{tr+1}:AG{tr+1}", tax, NEG, formula=f"=ROUNDDOWN(Z{tr}*0.1,0)", nocache=nc, stale=stale.get("tax"), **cell)
    s.mg(f"U{tr+2}:Y{tr+2}", "合計", bold=True, **cell)
    s.mg(f"Z{tr+2}:AG{tr+2}", tot, NEG, formula=f"=Z{tr}+Z{tr+1}", nocache=nc, stale=stale.get("tot"), bold=True, **cell)
    s.mg("B13:H14", "御見積金額", bold=True, bg="#DDEBF7", align="center", **cell)
    s.mg("I13:P14", tot, '"¥"#,##0', formula=f"=Z{tr+2}", nocache=nc, stale=stale.get("tot"), bold=True, size=16,
         align="center", **cell)
    s.mg("Q13:T14", "（税込）", **cell)
    br = tr + 4
    s.mg(f"B{br}:AG{br}", "備考", bold=True)
    s.mg(f"B{br+1}:AG{br+5}", meta["remarks"], wrap=True, valign="top", border=1)
    s.set_print_area(f"A1:AH{br+6}")
    s.ws.fit_to_pages(1, 1)
    # internal columns outside the print area
    s.mg(f"AJ16:AL16", "原価(社内)", **H)
    s.mg(f"AM16:AP16", "粗利率", **H)
    cost_rows = []
    for i in range(len(lines)):
        r = first + i
        cost = lines[i][4]
        s.mg(f"AJ{r}:AL{r}", cost, "#,##0", **cell)
        amt = amounts[i]
        if amt == 0:
            val = Err("#DIV/0!")
        else:
            val = (1 - D(cost) / amt)
            val = float(val)
        s.mg(f"AM{r}:AP{r}", val, "0.0%", formula=f"=1-AJ{r}/Z{r}", nocache=nc, **cell)
        cost_rows.append(r)
    return s, dict(first=first, last=last, tr=tr, br=br, sub=sub, tax=tax, tot=tot, stale=stale, nlines=len(lines))


def c4():
    bk = Book("C4_リフォーム_見積書.xlsx", "C", 4, "JSON (one quote per sheet; columns AJ:AP internal → ignore)",
              ["方眼紙 grid layout", "everything merged", "one quote per sheet", "same template on several sheets",
               "image containing text (company stamp)", "full-width digits", "dates stored as text",
               "value hidden inside a merged range (not top-left)", "data outside the print area",
               "formula with no cached value", "stale cached value", "error cells (#DIV/0!, #N/A)",
               "protected sheet", "discount line", "subtotal + tax + total", "formulas in merged cells"],
              "Three quotes, one per sheet, on a grid-paper template where every field is a merged block. 見積日 is a "
              "full-width text date. The キッチン sheet's totals are stale (cached values from before a price edit); the 外壁 "
              "sheet's formulas have no cached values at all (cached-value readers get nothing). Internal cost / margin "
              "columns sit outside the print area and include #DIV/0! for a free line and a #N/A lookup. 浴室 hides an "
              "internal note in a non-top-left cell of the merged 備考 block and is a protected sheet.")
    stamp = text_png(os.path.join(TMP_DIR, "c4_stamp.png"), ["すみれ住設", "之印"], size=(220, 220), fsize=40,
                     border=False, circle=True, red=True)
    bath = [("既存ユニットバス解体・撤去", 1, "式", 85000, 52000), ("ユニットバス 1616サイズ 本体", 1, "台", 698000, 489000),
            ("ユニットバス組立工事", 1, "式", 120000, 80000), ("給排水接続工事", 1, "式", 68000, 41000),
            ("電気工事（換気扇・照明）", 1, "式", 45000, 27000), ("入口ドア枠補修・内装", 1, "式", 38000, 22000),
            ("産業廃棄物処理費", 1.5, "㎥", 18000, 12000), ("既存浴槽撤去 サービス", 1, "式", 0, 6000),
            ("端数値引き", 1, "式", -9600, 0)]
    kit = [("システムキッチン I型2550 本体", 1, "台", 780000, 546000), ("既存キッチン解体・撤去", 1, "式", 58000, 35000),
           ("キッチン組付け工事", 1, "式", 96000, 64000), ("給排水・ガス接続", 1, "式", 72000, 45000),
           ("キッチンパネル貼り", 6.5, "㎡", 9800, 5200), ("床クッションフロア張替", 8, "㎡", 5400, 2900),
           ("値引き（キャンペーン）", 1, "式", -50000, 0)]
    wall = [("仮設足場", 182, "㎡", 950, 600), ("高圧洗浄", 165, "㎡", 250, 120), ("下地補修（クラック）", 1, "式", 48000, 25000),
            ("シーリング打ち替え", 210, "m", 1100, 650), ("外壁塗装 シリコン 3回塗り", 165, "㎡", 3200, 1900),
            ("付帯部塗装（雨樋・破風）", 1, "式", 85000, 52000), ("養生・清掃", 1, "式", 30000, 15000)]
    m_bath = dict(no="RF-25-1043", date_text="令和７年１０月２０日", customer="朝倉 様", subject="浴室改修工事（ユニットバス交換）",
                  place="若葉台市北町3-5-12", staff="宮下",
                  remarks="・工期：約5日（うち浴室使用不可 4日間）\n・既存の床下に腐食がある場合は別途お見積りとなります。\n"
                          "・お支払い：着工時50%、完了時50%")
    m_kit = dict(no="RF-25-1051", date_text="令和７年１０月２４日", customer="二宮 様", subject="キッチン入替工事",
                 place="白鷺市本町1-14-2", staff="宮下",
                 remarks="・工期：約3日\n・ガス工事は提携業者が行います。\n・キャンペーン値引きは2025年11月末までのご契約に適用。",
                 stale_delta=13000)
    m_wall = dict(no="RF-25-1060", date_text="令和７年１１月２日", customer="有限会社 ひばり荘 様", subject="外壁塗装工事（第２期）",
                  place="月見野町4-2", staff="大森",
                  remarks="・足場設置期間：約14日\n・雨天時は工期が延長になります。\n・色は色見本（3案）からお選びください。")
    s1, i1 = quote_sheet(bk, "見積_浴室", m_bath, bath, "protect", stamp)
    s1.protect()
    # hidden internal note inside the merged remarks block (not top-left)
    br = i1["br"]
    hid_addr = f"AD{br+4}"
    s1.ws.write_string(br + 3, 29, "社内メモ：値引き上限は5%まで（部長承認済）", bk.fmt(None, border=1, wrap=True, valign="top"))
    s1._rec(hid_addr, "社内メモ：値引き上限は5%まで（部長承認済）", None,
            extra={"covered": True, "covered_by": f"B{br+1}:AG{br+5}",
                   "excel_display": "", "note": "value stored in a covered (non-top-left) cell of a merged range; Excel does not show it"})
    s1.cells[hid_addr]["display"] = ""
    s1.cells[hid_addr]["value_text"] = "社内メモ：値引き上限は5%まで（部長承認済）"
    # kitchen: the price of line 5 was changed from 9,800 → but cached totals still reflect old line amount
    s2, i2 = quote_sheet(bk, "見積_キッチン", m_kit, kit, "stale", stamp)
    s3, i3 = quote_sheet(bk, "見積_外壁", m_wall, wall, "nocache", stamp)
    # #N/A lookup outside print area on kitchen sheet ("足場" row lookup used on exterior quotes)
    for s, info, nc in ((s2, i2, False), (s3, i3, True)):
        r = info["last"] + 2
        s.mg(f"AJ{r}:AL{r}", "足場行", **H)
        lines = kit if s is s2 else wall
        idx = next((k for k, l in enumerate(lines) if l[0].startswith("仮設足場")), None)
        val = Err("#N/A") if idx is None else idx + 1
        s.mg(f"AM{r}:AP{r}", val, "0", formula=f'=MATCH("仮設足場*",D{info["first"]}:D{info["last"]},0)', nocache=nc,
             border=1)
    bk.tables += []
    # kitchen: line 5 unit price was raised 7,800 -> 9,800 after the last calculation (cached totals are the old ones)
    for s, info, m in ((s1, i1, m_bath), (s2, i2, m_kit), (s3, i3, m_wall)):
        bk.tables.append({"sheet": s.name, "range": f"B16:AG{info['last']}", "header_rows": [16],
                          "columns": ["No", "品名・仕様", "数量", "単位", "単価", "金額"], "data_rows": info["nlines"],
                          "blank_template_rows": 12 - info["nlines"], "title": None, "route": "JSON (line_items)",
                          "note": "each logical cell is merged (B:C, D:O, P:R, S:T, U:Y, Z:AG); negative unit price = discount"})
        bk.tables.append({"sheet": s.name, "range": f"AJ16:AP{info['last']}", "header_rows": [16],
                          "columns": ["原価(社内)", "粗利率"], "data_rows": info["nlines"], "title": None,
                          "route": "ignore (internal, outside print area)"})
        bk.regions += [
            {"sheet": s.name, "range": "B2:AG14", "kind": "quote header (number, text date, customer, subject, place, issuer, stamp image, amount box)", "route": "JSON (header)"},
            {"sheet": s.name, "range": f"U{info['tr']}:AG{info['tr']+2}", "kind": "totals", "route": "JSON (totals)"},
            {"sheet": s.name, "range": f"B{info['br']}:AG{info['br']+5}", "kind": "remarks", "route": "RAG / JSON notes"},
        ]
        bk.relations += [
            {"target": f"{s.name}!Z{info['first']}:Z{info['last']}", "sources": ["P", "U (same row)"], "meaning": "amount = ROUNDDOWN(qty x price)"},
            {"target": f"{s.name}!Z{info['tr']}", "sources": [f"Z{info['first']}:Z{info['last']}"], "meaning": "subtotal"},
            {"target": f"{s.name}!Z{info['tr']+1}", "sources": [f"Z{info['tr']}"], "meaning": "tax 10%"},
            {"target": f"{s.name}!Z{info['tr']+2}", "sources": [f"Z{info['tr']}", f"Z{info['tr']+1}"], "meaning": "total"},
            {"target": f"{s.name}!I13", "sources": [f"Z{info['tr']+2}"], "meaning": "amount box (incl. tax)"},
        ]
    bk.extra["stale_note"] = ("見積_キッチン: cached Z/I totals are from before line 5 (キッチンパネル) price was raised; "
                              "recalculation gives different subtotal/tax/total. 見積_外壁: no cached values for any formula.")
    bk.save()


# ------------------------------------------------------------------ C5
def c5():
    rnd = random.Random(55)
    bk = Book("C5_イベント機材_レンタル見積.xlsx", "C", 3, "JSON (one quote per sheet) + DB (集計)",
              ["many same-template sheets (12)", "one quote per sheet", "3-D reference across sheets", "merged cells",
               "cross-sheet formulas", "discount line (conditional)", "subtotal + tax + total", "dates"],
              "12 quote sheets share one template; 集計 lists each quote via cross-sheet refs and totals them with a 3-D "
              "SUM('No.001:No.012'!E23). Days = end-start+1; a long-rental discount applies only when days >= 3 (IF).")
    summ = bk.sheet("集計")
    items = [("PAスピーカー（ペア）", 12000), ("ワイヤレスマイク", 3500), ("ミキサー 12ch", 8000), ("LEDパーライト", 1800),
             ("プロジェクター 5000lm", 15000), ("スクリーン 120インチ", 6000), ("折りたたみテーブル", 900),
             ("パイプ椅子", 150), ("テント 2間×3間", 14000), ("発電機 2.8kVA", 9000), ("照明スタンド", 1200),
             ("トランシーバー", 1500)]
    custs = ["若葉台商店会", "白鷺市観光協会", "月見野まつり実行委員会", "株式会社 こもれび企画", "桜川高校PTA",
             "白鷺港マルシェ事務局", "若葉台スポーツクラブ", "合同会社 ほたる舎", "北町自治会", "そよかぜ保育園",
             "株式会社 ひなた広告", "桜川市文化振興財団"]
    events = ["秋の商店街フェア", "港まつり", "夏まつり", "新商品発表会", "文化祭", "マルシェ", "記念式典", "ワークショップ",
              "防災訓練", "運動会", "展示会", "市民コンサート"]
    names = [f"No.{i+1:03d}" for i in range(12)]
    totals = []
    for k, nm in enumerate(names):
        s = bk.sheet(nm)
        for c, w in zip("ABCDEF", [26, 12, 14, 12, 14, 18]):
            s.col(c, c, w)
        s.mg("A1:F1", "機材レンタル御見積書", bold=True, size=16, align="center")
        s.v("A3", "見積No", bold=True); s.v("B3", f"EV-25-{k+1:03d}")
        s.v("E3", "見積日", bold=True, align="right")
        qd = dt.date(2025, 6, 2) + dt.timedelta(days=k * 9)
        s.v("F3", qd, "yyyy/m/d")
        s.v("A4", "お客様", bold=True); s.mg("B4:D4", custs[k] + " 様")
        s.v("A5", "イベント名", bold=True); s.mg("B5:D5", events[k])
        start = qd + dt.timedelta(days=20 + rnd.randint(0, 20))
        days = rnd.choice([1, 1, 2, 3, 4])
        end = start + dt.timedelta(days=days - 1)
        s.v("A6", "使用期間", bold=True); s.v("B6", start, "yyyy/m/d"); s.v("C6", "～", align="center"); s.v("D6", end, "yyyy/m/d")
        s.v("A7", "日数", bold=True); s.fx("B7", "=D6-B6+1", days, "0")
        s.v("E5", "担当", bold=True, align="right"); s.v("F5", rnd.choice(["小松", "有田", "千葉"]))
        hdr = ["品目", "数量", "単価(日額)", "日数", "金額", "備考"]
        for i, h in enumerate(hdr):
            s.v(f"{'ABCDEF'[i]}9", h, **H)
        chosen = rnd.sample(items, rnd.randint(3, 7))
        sub = 0
        for i in range(8):
            r = 10 + i
            if i < len(chosen):
                it, p = chosen[i]
                q = rnd.choice([1, 2, 2, 4, 6, 10]) if p < 2000 else rnd.choice([1, 1, 2])
                s.v(f"A{r}", it, **BD); s.v(f"B{r}", q, "#,##0", **BD); s.v(f"C{r}", p, "#,##0", **BD)
                s.fx(f"D{r}", "=$B$7", days, "0", **BD)
                s.fx(f"E{r}", f"=B{r}*C{r}*D{r}", q * p * days, "#,##0", **BD)
                s.v(f"F{r}", "設営込み" if it.startswith("テント") else None, **BD)
                sub += q * p * days
            else:
                for c in "ABCDEF":
                    s.v(f"{c}{r}", None, **BD)
        disc = -int(rdown(D(sub) * D("0.1"))) if days >= 3 else 0
        net = sub + disc
        tax = int(rdown(D(net) * D("0.1")))
        rows = [(19, "小計", "=SUM(E10:E17)", sub), (20, "長期割引(3日以上10%)", "=IF(B7>=3,-ROUNDDOWN(E19*0.1,0),0)", disc),
                (21, "税抜合計", "=E19+E20", net), (22, "消費税(10%)", "=ROUNDDOWN(E21*0.1,0)", tax),
                (23, "総合計", "=E21+E22", net + tax)]
        for r, lb, f, v in rows:
            s.mg(f"C{r}:D{r}", lb, bold=True, border=1, bg="#F2F2F2")
            s.fx(f"E{r}", f, v, NEG, bold=(r == 23), border=1)
        s.mg("A25:F27", "※機材の搬入・搬出費は別途。雨天中止の場合、前日17時までのご連絡でキャンセル料は無料です。", wrap=True, valign="top")
        totals.append((nm, f"EV-25-{k+1:03d}", custs[k] + " 様", net, net + tax))
        bk.tables.append({"sheet": nm, "range": f"A9:F{9+len(chosen)}", "header_rows": [9], "columns": hdr,
                          "data_rows": len(chosen), "title": None, "route": "JSON (line_items)",
                          "note": "template rows to 17; 日数 = $B$7"})
        bk.regions += [{"sheet": nm, "range": "A1:F7", "kind": "quote header", "route": "JSON (header)"},
                       {"sheet": nm, "range": "C19:E23", "kind": "totals incl. conditional discount", "route": "JSON (totals)"},
                       {"sheet": nm, "range": "A25:F27", "kind": "terms note", "route": "RAG"}]
    for c, w in zip("ABCDE", [10, 12, 32, 14, 14]):
        summ.col(c, c, w)
    summ.v("A1", "レンタル見積 集計（2025年度）", bold=True, size=14)
    for i, h in enumerate(["シート", "見積No", "お客様", "税抜合計", "総合計"]):
        summ.v(f"{'ABCDE'[i]}3", h, **H)
    for i, (nm, no, cu, net, tot) in enumerate(totals):
        r = 4 + i
        summ.v(f"A{r}", nm, **BD)
        summ.fx(f"B{r}", f"='{nm}'!B3", no, **BD)
        summ.fx(f"C{r}", f"='{nm}'!B4", cu, **BD)
        summ.fx(f"D{r}", f"='{nm}'!E21", net, "#,##0", **BD)
        summ.fx(f"E{r}", f"='{nm}'!E23", tot, "#,##0", **BD)
    r = 4 + len(totals)
    summ.v(f"C{r}", "合計（3-D参照）", bold=True, **BD)
    summ.fx(f"D{r}", f"=SUM('{names[0]}:{names[-1]}'!E21)", sum(t[3] for t in totals), "#,##0", bold=True, **BD)
    summ.fx(f"E{r}", f"=SUM('{names[0]}:{names[-1]}'!E23)", sum(t[4] for t in totals), "#,##0", bold=True, **BD)
    summ.v(f"C{r+1}", "件数", bold=True)
    summ.fx(f"D{r+1}", f"=COUNTA(B4:B{r-1})", len(totals), "0")
    bk.tables.append({"sheet": "集計", "range": f"A3:E{r}", "header_rows": [3], "columns": ["シート", "見積No", "お客様", "税抜合計", "総合計"],
                      "data_rows": len(totals), "total_row": r, "title": "レンタル見積 集計（2025年度）", "route": "DB (derived)"})
    bk.relations += [
        {"target": f"集計!B4:E{r-1}", "sources": [f"'{n}'!B3/B4/E21/E23" for n in names], "meaning": "one row per quote sheet"},
        {"target": f"集計!D{r}:E{r}", "sources": [f"'{names[0]}:{names[-1]}'!E21", f"'{names[0]}:{names[-1]}'!E23"], "meaning": "3-D sums"},
    ]
    for nm in names:
        bk.relations += [{"target": f"{nm}!E10:E17", "sources": ["B", "C", "D (same row)", "B7"], "meaning": "qty x daily price x days"},
                         {"target": f"{nm}!E19:E23", "sources": ["E10:E17", "B7"], "meaning": "subtotal → discount(IF days>=3) → net → tax → total"}]
    bk.save()


ALL = [c1, c2, c3, c4, c5]
