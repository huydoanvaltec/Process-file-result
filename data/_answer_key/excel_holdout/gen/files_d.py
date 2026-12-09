import datetime as dt
import os
import random
from decimal import Decimal

from lib import Book, Err, D, rdown, rround, num

H = dict(bold=True, bg="#D9E1F2", border=1, align="center", valign="vcenter", wrap=True)
BD = dict(border=1)
ACC = "#,##0;(#,##0)"


# ------------------------------------------------------------------ D1
def d1():
    bk = Book("D1_ペットホテル_料金表.xlsx", "D", 1, "DB (備考 column: Rules)",
              ["1 sheet", "1 table from A1", "1 header row", "prices + rule text in the same table"],
              "Single table, but the 備考 column carries business rules (surcharges, discounts, conditions) that a "
              "DB-only import would lose.")
    s = bk.sheet("料金表")
    hdr = ["区分", "サイズ", "体重目安", "1泊料金", "日帰り(1日)", "延長1時間", "備考"]
    for i, (h, w) in enumerate(zip(hdr, [8, 10, 14, 10, 11, 10, 52])):
        c = "ABCDEFG"[i]
        s.v(f"{c}1", h, **H)
        s.col(c, c, w)
    rows = [("犬", "超小型", "〜3kg", 3800, 2400, 500, "2頭目以降は1泊料金の20%引き（同室の場合）"),
            ("犬", "小型", "3〜8kg", 4400, 2800, 500, "2頭目以降は1泊料金の20%引き（同室の場合）"),
            ("犬", "中型", "8〜18kg", 5500, 3500, 600, ""),
            ("犬", "大型", "18〜30kg", 7200, 4600, 800, "散歩1日2回込み"),
            ("犬", "超大型", "30kg〜", 9000, 5800, 1000, "事前面談が必要"),
            ("猫", "全サイズ", "—", 3800, 2400, 500, "個室（ケージ2段）。2頭目以降20%引き"),
            ("うさぎ", "全サイズ", "—", 2800, 1800, 300, "牧草は持参をお願いします"),
            ("小動物", "ハムスター等", "—", 1500, 1000, 200, "ケージ持参の場合は1泊500円引き"),
            ("オプション", "シャンプー", "小型", 3300, None, None, "中型 +1,100円、大型 +2,200円"),
            ("オプション", "お迎え送迎", "片道", 1500, None, None, "10kmを超える場合 1kmあたり100円加算"),
            ("オプション", "投薬", "1回", 300, None, None, "獣医師の処方がある薬のみ"),
            ("繁忙期", "加算", "1泊", 1000, None, None, "GW・お盆・年末年始は1泊ごとに加算")]
    for i, rw in enumerate(rows):
        r = i + 2
        for j, v in enumerate(rw):
            c = "ABCDEFG"[j]
            nf = "#,##0" if j in (3, 4, 5) else None
            s.v(f"{c}{r}", v if v != "" else None, nf, **BD)
    bk.tables.append({"sheet": "料金表", "range": f"A1:G{len(rows)+1}", "header_rows": [1], "columns": hdr,
                      "data_rows": len(rows), "title": None, "route": "DB + Rules (備考)",
                      "note": "rows with 区分 オプション/繁忙期 are surcharges, not room types"})
    bk.save()


# ------------------------------------------------------------------ D2
def d2():
    bk = Book("D2_クリーニング店_料金と規定.xlsx", "D", 2, "DB (料金表) + Rules (規定, 設定)",
              ["several sheets", "hidden sheet", "header not on row 1", "cross-sheet formulas", "percent", "bool",
               "time values", "datetime values", "hidden rows", "leading zeros (text codes)", "ROUND to tens"],
              "Express and member prices are formulas on parameters stored on a hidden 設定 sheet; the 規定 sheet shows "
              "the same parameters via cross-sheet formulas plus time-of-day cutoffs. Two suspended items are on hidden rows.")
    p = bk.sheet("料金表")
    r_ = bk.sheet("規定")
    cfg = bk.sheet("設定", "hidden")
    EXP, MEM = Decimal("0.5"), Decimal("0.1")
    cfg.col("A", "A", 14); cfg.col("B", "B", 16)
    cfg.v("A1", "パラメータ", bold=True)
    cfg.v("A3", "特急割増率"); cfg.v("B3", 0.5, "0%")
    cfg.v("A4", "会員割引率"); cfg.v("B4", 0.1, "0%")
    cfg.v("A5", "改定日時"); cfg.v("B5", dt.datetime(2025, 4, 1, 9, 0), "yyyy/m/d h:mm")
    for c, w in zip("ABCDEFGHI", [9, 8, 24, 10, 10, 10, 10, 10, 26]):
        p.col(c, c, w)
    p.v("A1", "クリーニング料金表", bold=True, size=14)
    p.v("A2", "（税込・円）2025年4月改定")
    hdr = ["品目コード", "区分", "品目", "通常料金", "特急料金", "会員価格", "撥水加工可", "仕上がり日数", "備考"]
    for i, h in enumerate(hdr):
        p.v(f"{'ABCDEFGHI'[i]}3", h, **H)
    items = [("0101", "衣類", "ワイシャツ（たたみ）", 330, False, 2, ""), ("0102", "衣類", "ワイシャツ（ハンガー）", 280, False, 2, ""),
             ("0110", "衣類", "スーツ上下", 1650, True, 3, ""), ("0111", "衣類", "ジャケット", 990, True, 3, ""),
             ("0112", "衣類", "スラックス", 660, True, 3, ""), ("0120", "衣類", "ダウンジャケット", 2970, True, 7, "撥水加工は＋1,100円"),
             ("0121", "衣類", "コート（ウール）", 1980, True, 5, ""), ("0130", "衣類", "着物（正絹）", 8800, False, 21, "特急不可"),
             ("0201", "寝具", "毛布", 2200, False, 7, ""), ("0202", "寝具", "羽毛布団（シングル）", 6600, True, 14, "特急不可"),
             ("0301", "その他", "カーテン（1㎡あたり）", 770, False, 7, ""), ("0302", "その他", "ぬいぐるみ（30cm以下）", 2200, False, 10, "受付可否は店頭で確認"),
             ("0401", "その他", "革ジャケット", 9900, False, 21, "取扱停止"), ("0402", "その他", "ムートンコート", 13200, False, 28, "取扱停止")]
    for i, (code, cat, nm, price, wp, days, note) in enumerate(items):
        r = 4 + i
        p.v(f"A{r}", code, "@", align="center", **BD); p.v(f"B{r}", cat, **BD); p.v(f"C{r}", nm, **BD)
        p.v(f"D{r}", price, "#,##0", **BD)
        if "特急不可" in note or note == "取扱停止":
            p.v(f"E{r}", "—", align="center", **BD)
        else:
            p.fx(f"E{r}", f"=ROUND(D{r}*(1+設定!$B$3),-1)", rround(D(price) * (1 + EXP), -1), "#,##0", **BD)
        p.fx(f"F{r}", f"=ROUNDDOWN(D{r}*(1-設定!$B$4),0)", rdown(D(price) * (1 - MEM)), "#,##0", **BD)
        p.v(f"G{r}", wp, align="center", **BD)
        p.v(f"H{r}", days, "0", align="center", **BD)
        p.v(f"I{r}", note or None, **BD)
        if note == "取扱停止":
            p.row(r, hidden=True)
    last = 3 + len(items)
    p.v(f"A{last+2}", "※特急料金は通常料金の1.5倍（10円単位で四捨五入）。会員価格は会員証提示で適用（特急との併用不可）。")
    r_.col("A", "A", 20); r_.col("B", "B", 60); r_.col("C", "C", 12)
    r_.v("A1", "受付・お渡しの規定", bold=True, size=14)
    for i, h in enumerate(["項目", "内容", "値"]):
        r_.v(f"{'ABC'[i]}2", h, **H)
    rules = [("受付締切（通常）", "当日受付分として扱う締切時刻", dt.time(18, 30), "h:mm"),
             ("受付締切（特急）", "翌日仕上げの特急は午前中の受付分のみ", dt.time(10, 0), "h:mm"),
             ("営業時間（開店）", "平日・土曜", dt.time(9, 0), "h:mm"),
             ("営業時間（閉店）", "平日・土曜（日曜・祝日は17:00）", dt.time(19, 0), "h:mm"),
             ("保管期限（日）", "仕上がり予定日から起算。過ぎた品物は処分する場合があります", 90, "0"),
             ("再仕上げ無料期間（日）", "お渡し日から起算。仕上がりにご不満の場合", 7, "0")]
    for i, (k, d, v, nf) in enumerate(rules):
        rr = 3 + i
        r_.v(f"A{rr}", k, **BD); r_.v(f"B{rr}", d, wrap=True, **BD); r_.v(f"C{rr}", v, nf, align="center", **BD)
    rr = 3 + len(rules)
    r_.v(f"A{rr}", "特急割増率", **BD); r_.v(f"B{rr}", "通常料金に対する割増", **BD)
    r_.fx(f"C{rr}", "=設定!B3", float(EXP), "0%", align="center", **BD)
    r_.v(f"A{rr+1}", "会員割引率", **BD); r_.v(f"B{rr+1}", "会員価格の割引率（1円未満切捨て）", **BD)
    r_.fx(f"C{rr+1}", "=設定!B4", float(MEM), "0%", align="center", **BD)
    r_.v(f"A{rr+2}", "最終改定", **BD); r_.v(f"B{rr+2}", "料金・規定の改定日時", **BD)
    r_.fx(f"C{rr+2}", "=設定!B5", dt.datetime(2025, 4, 1, 9, 0), "yyyy/m/d h:mm", align="center", **BD)
    r_.col("C", "C", 16)
    r_.v(f"A{rr+4}", "事故賠償", bold=True)
    r_.v(f"B{rr+4}", "クリーニング事故賠償基準に基づき補償します。ボタン・付属品の破損は対象外です。", wrap=True)
    bk.tables += [
        {"sheet": "料金表", "range": f"A3:I{last}", "header_rows": [3], "columns": hdr, "data_rows": len(items),
         "data_rows_visible": len(items) - 2, "title": "クリーニング料金表", "route": "DB",
         "note": "特急料金 is '—' (text) where express is not available; hidden rows = 取扱停止"},
        {"sheet": "規定", "range": f"A2:C{rr+2}", "header_rows": [2], "columns": ["項目", "内容", "値"],
         "data_rows": len(rules) + 3, "title": "受付・お渡しの規定", "route": "Rules"},
        {"sheet": "設定", "range": "A3:B5", "header_rows": [], "columns": ["パラメータ", "値"], "data_rows": 3,
         "title": "パラメータ", "route": "Rules (hidden)"},
    ]
    bk.regions += [{"sheet": "料金表", "range": "A1:A2", "kind": "title + tax note", "route": "Rules (prices incl. tax)"},
                   {"sheet": "料金表", "range": f"A{last+2}", "kind": "pricing rule note", "route": "Rules"},
                   {"sheet": "規定", "range": f"A{rr+4}:B{rr+4}", "kind": "rule text", "route": "RAG"}]
    bk.relations += [
        {"target": "料金表!E (each row with express)", "sources": ["料金表!D", "設定!B3"], "meaning": "express price"},
        {"target": "料金表!F (each row)", "sources": ["料金表!D", "設定!B4"], "meaning": "member price"},
        {"target": f"規定!C{rr}:C{rr+2}", "sources": ["設定!B3", "設定!B4", "設定!B5"], "meaning": "parameters shown on rules sheet"},
    ]
    bk.save()


# ------------------------------------------------------------------ D3
def d3():
    bk = Book("D3_産廃処理_料金と見積計算.xlsx", "D", 3, "DB (料金表) + Rules (見積計算) + RAG (注意事項)",
              ["multi-level header (2 rows)", "merged cells (category vertical)", "named ranges (one per waste type)",
               "INDIRECT", "OFFSET", "INDEX/MATCH", "data validation (list from named range, fixed list)", "hyperlinks (external, internal)",
               "comments", "outline grouping", "subtotal + tax + total", "MAX minimum-charge rule"],
              "Price table with a 2-row header (処分費 → 持込/収集運搬込) and categories merged vertically; each waste type "
              "has its own named range used by INDIRECT on the calculator sheet, minimum charges come via OFFSET. "
              "Calculator inputs are validated drop-downs. Special-management rows are outline-grouped.")
    p = bk.sheet("料金表")
    c = bk.sheet("見積計算")
    n = bk.sheet("注意事項")
    for col, w in zip("ABCDEFG", [14, 22, 7, 11, 13, 11, 34]):
        p.col(col, col, w)
    p.mg("A1:G1", "産業廃棄物 処理料金表", bold=True, size=15, align="center")
    p.mg("A2:G2", "単位：円（税抜）　2025年7月1日改定　株式会社 白鷺クリーンサービス", align="right")
    p.mg("A4:A5", "区分", **H); p.mg("B4:B5", "廃棄物の種類", **H); p.mg("C4:C5", "単位", **H)
    p.mg("D4:E4", "処分費", **H); p.v("D5", "持込", **H); p.v("E5", "収集運搬込", **H)
    p.mg("F4:F5", "最低料金", **H); p.mg("G4:G5", "備考", **H)
    cats = [("産業廃棄物", [("汚泥", "kg", 28, 45, 5000, "含水率85%以下"), ("廃油", "L", 35, 52, 5000, ""),
                            ("廃酸", "kg", 48, 70, 8000, "pH2以下は要相談"), ("廃アルカリ", "kg", 46, 68, 8000, ""),
                            ("廃プラスチック類", "kg", 42, 60, 3000, "金属付着物は別料金"), ("木くず", "kg", 18, 32, 3000, "建設系のみ"),
                            ("金属くず", "kg", 5, 15, 2000, "相場により変動"), ("がれき類", "t", 4500, 9800, 4500, "")]),
            ("特別管理", [("引火性廃油", "L", 120, 160, 15000, "専用容器で搬入"), ("感染性廃棄物", "箱", 2400, 3200, 12000, "容器代別途")]),
            ("事業系一般", [("可燃ごみ", "kg", 25, 40, 2000, "市の許可区域のみ")])]
    r = 6
    first = r
    names_map = {}
    for cat, rows in cats:
        k = len(rows)
        if k > 1:
            p.mg(f"A{r}:A{r+k-1}", cat, bold=True, valign="top", border=1)
        else:
            p.v(f"A{r}", cat, bold=True, valign="top", border=1)
        for (nm, u, a, b, mn, note) in rows:
            p.v(f"B{r}", nm, **BD); p.v(f"C{r}", u, align="center", **BD)
            p.v(f"D{r}", a, "#,##0", **BD); p.v(f"E{r}", b, "#,##0", **BD); p.v(f"F{r}", mn, "#,##0", **BD)
            p.v(f"G{r}", note or None, **BD)
            names_map[nm] = (r, u, a, b, mn)
            bk.name(f"料金_{nm}", f"料金表!$D${r}:$E${r}", f"prices for {nm} (持込, 収集運搬込)")
            if cat == "特別管理":
                p.row(r, level=1)
            r += 1
    last = r - 1
    bk.name("品目リスト", f"料金表!$B${first}:$B${last}", "list of waste types")
    p.comment(f"B{names_map['感染性廃棄物'][0]}", "専用容器（段ボール・プラ）代は1箱あたり別途 600円", "営業部")
    p.comment(f"D{names_map['金属くず'][0]}", "2025年7月の相場で設定。四半期ごとに見直し。", "営業部")
    p.v(f"A{last+2}", "※収集運搬込は当社収集エリア（白鷺市・若葉台市）の料金です。エリア外は別途お見積り。")
    p.ws.set_landscape()
    p.ws.fit_to_pages(1, 0)
    # calculator
    for col, w in zip("ABCDEFGH", [5, 18, 12, 9, 7, 10, 10, 12]):
        c.col(col, col, w)
    c.v("A1", "処理料金 見積計算", bold=True, size=14)
    c.v("A2", "※黄色セルを選択・入力してください。単価・最低料金は料金表から自動参照。")
    ch = ["No", "廃棄物の種類", "区分", "数量", "単位", "単価", "最低料金", "金額"]
    for i, h in enumerate(ch):
        c.v(f"{'ABCDEFGH'[i]}3", h, **H)
    calc = [("汚泥", "収集運搬込", 1200), ("廃プラスチック類", "持込", 40), ("がれき類", "持込", 3.5), ("感染性廃棄物", "収集運搬込", 6)]
    sub = Decimal(0)
    for i, (nm, kind, q) in enumerate(calc):
        rr = 4 + i
        row, u, a, b, mn = names_map[nm]
        price = a if kind == "持込" else b
        amt = max(D(q) * D(price), D(mn))
        sub += amt
        c.v(f"A{rr}", i + 1, align="center", **BD)
        c.v(f"B{rr}", nm, bg="#FFF2CC", **BD)
        c.v(f"C{rr}", kind, bg="#FFF2CC", **BD)
        c.v(f"D{rr}", q, "#,##0.0" if isinstance(q, float) else "#,##0", bg="#FFF2CC", **BD)
        c.fx(f"E{rr}", f"=INDEX(料金表!$C${first}:$C${last},MATCH(B{rr},品目リスト,0))", u, align="center", **BD)
        c.fx(f"F{rr}", f'=INDEX(INDIRECT("料金_"&B{rr}),1,IF(C{rr}="持込",1,2))', price, "#,##0", **BD)
        c.fx(f"G{rr}", f"=OFFSET(料金表!$F${first-1},MATCH(B{rr},品目リスト,0),0)", mn, "#,##0", **BD)
        c.fx(f"H{rr}", f"=MAX(D{rr}*F{rr},G{rr})", amt, "#,##0", **BD)
    cl = 3 + len(calc)
    c.validate(f"B4:B{cl}", {"validate": "list", "source": "=品目リスト"}, "waste type from named range")
    c.validate(f"C4:C{cl}", {"validate": "list", "source": ["持込", "収集運搬込"]}, "delivery mode")
    c.validate(f"D4:D{cl}", {"validate": "decimal", "criteria": ">", "value": 0}, "quantity > 0")
    tax = rdown(sub * D("0.1"))
    for j, (lb, f, v) in enumerate([("小計", f"=SUM(H4:H{cl})", sub), ("消費税(10%)", f"=ROUNDDOWN(H{cl+2}*0.1,0)", tax),
                                    ("合計", f"=H{cl+2}+H{cl+3}", sub + tax)]):
        rr = cl + 2 + j
        c.v(f"G{rr}", lb, bold=True, **BD)
        c.fx(f"H{rr}", f, v, "#,##0", bold=(j == 2), **BD)
    c.link(f"A{cl+7}", "https://example.jp/sangyo/manifest", "マニフェスト（産業廃棄物管理票）制度の説明")
    c.link(f"A{cl+8}", "internal:注意事項!A1", "注意事項を確認する")
    c.comment(f"G3", "数量×単価が最低料金を下回る場合は最低料金を適用（MAX）", "営業部")
    n.col("A", "A", 5); n.col("B", "B", 90)
    n.v("A1", "ご依頼時の注意事項", bold=True, size=14)
    notes = ["マニフェスト（紙または電子）の交付が必要です。電子マニフェストの場合は加入者番号をお知らせください。",
             "汚泥は含水率85%を超える場合、処理できないことがあります。事前に分析結果をご提出ください。",
             "特別管理産業廃棄物は、特別管理産業廃棄物管理責任者の設置が必要です。",
             "収集運搬は平日8:00〜17:00。土曜は追加料金（1回 8,000円）で対応します。",
             "料金は税抜です。重量は当社計量器の値を正とします。",
             "見積の有効期限は発行日から60日です。"]
    for i, t in enumerate(notes):
        n.v(f"A{3+i}", i + 1, align="center"); n.v(f"B{3+i}", t, wrap=True)
    n.link("B10", "internal:見積計算!A1", "見積計算シートへ戻る")
    bk.tables += [
        {"sheet": "料金表", "range": f"A4:G{last}", "header_rows": [4, 5],
         "columns": ["区分", "廃棄物の種類", "単位", "処分費/持込", "処分費/収集運搬込", "最低料金", "備考"],
         "data_rows": last - 5, "title": "産業廃棄物 処理料金表", "route": "DB",
         "note": "区分 merged vertically; 特別管理 rows outline level 1"},
        {"sheet": "見積計算", "range": f"A3:H{cl}", "header_rows": [3], "columns": ch, "data_rows": len(calc),
         "title": "処理料金 見積計算", "route": "Rules (calculator; inputs B:D)"},
        {"sheet": "注意事項", "range": "A3:B8", "header_rows": [], "columns": ["No", "内容"], "data_rows": 6,
         "title": "ご依頼時の注意事項", "route": "RAG"},
    ]
    bk.regions += [
        {"sheet": "料金表", "range": "A1:G2", "kind": "title + unit/revision", "route": "JSON metadata"},
        {"sheet": "料金表", "range": f"A{last+2}", "kind": "area rule note", "route": "Rules"},
        {"sheet": "見積計算", "range": f"G{cl+2}:H{cl+4}", "kind": "totals", "route": "Rules/JSON"},
        {"sheet": "見積計算", "range": f"A{cl+7}:A{cl+8}", "kind": "hyperlinks", "route": "RAG"},
    ]
    bk.relations += [
        {"target": f"見積計算!E4:E{cl}", "sources": ["見積計算!B", f"料金表!C{first}:C{last}", "品目リスト"], "meaning": "unit"},
        {"target": f"見積計算!F4:F{cl}", "sources": ["見積計算!B", "見積計算!C", "料金_<種類> (INDIRECT)"], "meaning": "unit price by mode"},
        {"target": f"見積計算!G4:G{cl}", "sources": ["見積計算!B", f"料金表!F{first-1} (OFFSET)", "品目リスト"], "meaning": "minimum charge"},
        {"target": f"見積計算!H4:H{cl}", "sources": ["D", "F", "G"], "meaning": "MAX(qty x price, minimum)"},
        {"target": f"見積計算!H{cl+2}:H{cl+4}", "sources": [f"H4:H{cl}"], "meaning": "subtotal → tax → total"},
    ]
    bk.save()


# ------------------------------------------------------------------ D4
def d4():
    bk = Book("D4_電気工事_積算書.xlsx", "D", 4, "Rules/JSON (積算) + DB (材料単価, 労務単価)",
              ["very hidden sheet", "protected sheet", "Excel Table + structured references", "array formula (CSE)",
               "tables side by side without a blank column", "transposed table", "cross-sheet dependency chain depth >= 3",
               "named ranges on a very hidden sheet", "stale cached value", "error cells (#N/A, #REF!)",
               "accounting negatives (1,000)", "text box", "chart", "subtotal + tax + total", "MOD rounding adjustment"],
              "Material and labour tables touch (E|F) with no blank column; the step table is transposed (fields in column A, "
              "records across columns). Unit prices come from an Excel Table via structured references and from a protected "
              "sheet; overhead rate etc. are names on a very hidden sheet. One material code is unknown, producing #N/A that "
              "the CSE array formula {=SUM(IFERROR(...))} skips. The overhead line and everything after it hold stale cached "
              "values (rate changed, not recalculated). An old link formula shows #REF!. Notes exist only in a text box.")
    sk = bk.sheet("積算")
    mt = bk.sheet("材料単価")
    lb = bk.sheet("労務単価")
    kf = bk.sheet("係数", "veryHidden")
    # coefficients (very hidden)
    kf.v("A1", "項目"); kf.v("B1", "値")
    kf.v("A2", "諸経費率"); kf.v("B2", 0.15, "0%")
    kf.v("A3", "夜間割増"); kf.v("B3", 0.25, "0%")
    kf.v("A4", "端数単位"); kf.v("B4", 1000, "#,##0")
    bk.name("諸経費率", "係数!$B$2", "overhead rate")
    bk.name("夜間割増", "係数!$B$3", "night surcharge")
    bk.name("端数単位", "係数!$B$4", "rounding unit")
    OH, NIGHT, UNIT = Decimal("0.15"), Decimal("0.25"), 1000
    OH_OLD = Decimal("0.12")
    # material table (Excel Table)
    mats = [("EM-1001", "VVFケーブル", "2.0mm-3C", "m", 185), ("EM-1002", "VVFケーブル", "1.6mm-2C", "m", 98),
            ("EM-2010", "PF管", "16mm", "m", 72), ("EM-3001", "埋込コンセント", "2口 接地付", "個", 640),
            ("EM-3002", "埋込スイッチ", "片切 ほたる", "個", 520), ("EM-3010", "スイッチボックス", "1個用", "個", 85),
            ("EM-4001", "LEDダウンライト", "φ100 昼白色", "台", 4800), ("EM-4005", "LEDベースライト", "40形 逆富士", "台", 9600),
            ("EM-5001", "分電盤", "主幹50A 12回路", "面", 38500), ("EM-5002", "漏電ブレーカー", "2P 20A", "個", 4200),
            ("EM-6001", "接地棒", "10mm×1.5m", "本", 1800), ("EM-9001", "雑材料", "結束・ビス等", "式", 6000)]
    for col, w in zip("ABCDE", [11, 18, 16, 6, 10]):
        mt.col(col, col, w)
    mhdr = ["材料コード", "品名", "規格", "単位", "単価"]
    bk.add_table(mt, f"A1:E{len(mats)+1}", "T材料", [{"header": h} for h in mhdr], None, None, style="Table Style Light 9")
    for i, h in enumerate(mhdr):
        mt.v(f"{'ABCDE'[i]}1", h)
    for i, m in enumerate(mats):
        r = i + 2
        for j, v in enumerate(m):
            mt.v(f"{'ABCDE'[j]}{r}", v, "#,##0" if j == 4 else None)
    price = {m[0]: m[4] for m in mats}
    # labour (protected)
    for col, w in zip("ABC", [14, 16, 16]):
        lb.col(col, col, w)
    for i, h in enumerate(["職種", "基本単価(円/人工)", "夜間単価"]):
        lb.v(f"{'ABC'[i]}1", h, **H)
    labour = [("電工", 24800), ("電工見習", 17600), ("普通作業員", 19400)]
    for i, (k, v) in enumerate(labour):
        r = 2 + i
        lb.v(f"A{r}", k, **BD); lb.v(f"B{r}", v, "#,##0", **BD)
        lb.fx(f"C{r}", f"=ROUNDDOWN(B{r}*(1+夜間割増),0)", rdown(D(v) * (1 + NIGHT)), "#,##0", **BD)
    lb.v("A6", "※2025年度 公共工事設計労務単価を参考に当社で設定（保護シート：変更は工務課のみ）")
    lb.protect()
    lprice = dict(labour)
    # main sheet
    for col, w in zip("ABCDEFGHI", [16, 20, 8, 10, 12, 12, 8, 10, 12]):
        sk.col(col, col, w)
    sk.v("A1", "電気設備工事 積算書", bold=True, size=15)
    sk.v("A2", "工事名：若葉台市北町 店舗改装電気工事　／　作成：工務課")
    sk.v("A4", "■ 材料費", bold=True); sk.v("F4", "■ 労務費", bold=True)
    for i, h in enumerate(["材料コード", "品名", "数量", "単価", "金額"]):
        sk.v(f"{'ABCDE'[i]}5", h, **H)
    for i, h in enumerate(["職種", "人工", "単価", "金額"]):
        sk.v(f"{'FGHI'[i]}5", h, **H)
    use = [("EM-1001", 240), ("EM-1002", 180), ("EM-2010", 60), ("EM-3001", 18), ("EM-3002", 12), ("EM-3010", 30),
           ("EM-4001", 24), ("EM-4007", 6), ("EM-5001", 1)]
    mat_sum = 0
    nm_lookup = {m[0]: m[1] for m in mats}
    for i, (code, q) in enumerate(use):
        r = 6 + i
        sk.v(f"A{r}", code, **BD)
        nmv = nm_lookup.get(code, Err("#N/A"))
        sk.fx(f"B{r}", f"=INDEX(T材料[品名],MATCH(A{r},T材料[材料コード],0))", nmv, **BD)
        sk.v(f"C{r}", q, "#,##0", **BD)
        if code in price:
            sk.fx(f"D{r}", f"=INDEX(T材料[単価],MATCH(A{r},T材料[材料コード],0))", price[code], "#,##0", **BD)
            sk.fx(f"E{r}", f"=C{r}*D{r}", q * price[code], "#,##0", **BD)
            mat_sum += q * price[code]
        else:
            sk.fx(f"D{r}", f"=INDEX(T材料[単価],MATCH(A{r},T材料[材料コード],0))", Err("#N/A"), "#,##0", **BD)
            sk.fx(f"E{r}", f"=C{r}*D{r}", Err("#N/A"), "#,##0", **BD)
    ml = 5 + len(use)
    sk.v(f"D{ml+1}", "材料費計", bold=True, **BD)
    sk.arr(f"E{ml+1}", f"{{=SUM(IFERROR(E6:E{ml},0))}}", mat_sum, "#,##0", bold=True, **BD)
    # transposed step table
    tr0 = ml + 4
    sk.v(f"A{tr0-1}", "■ 工程別歩掛（電工）", bold=True)
    steps = [("配線", 4, 2), ("器具付け", 2, 2), ("盤工事", 1, 2), ("試験調整", 1, 1)]
    sk.v(f"A{tr0}", "工程", **H)
    sk.v(f"A{tr0+1}", "日数", **H)
    sk.v(f"A{tr0+2}", "人員", **H)
    sk.v(f"A{tr0+3}", "人工", **H)
    for j, (nm, d, p_) in enumerate(steps):
        col = "BCDE"[j]
        sk.v(f"{col}{tr0}", nm, align="center", **BD)
        sk.v(f"{col}{tr0+1}", d, "0", align="center", **BD)
        sk.v(f"{col}{tr0+2}", p_, "0", align="center", **BD)
        sk.fx(f"{col}{tr0+3}", f"={col}{tr0+1}*{col}{tr0+2}", d * p_, "0", align="center", **BD)
    man_e = sum(d * p_ for _, d, p_ in steps)
    # labour table side by side (F:I) directly adjacent to E
    lab = [("電工", f"=SUM(B{tr0+3}:E{tr0+3})", man_e), ("電工見習", None, 4), ("普通作業員", None, 2)]
    lab_sum = 0
    for i, (k, f, man) in enumerate(lab):
        r = 6 + i
        sk.v(f"F{r}", k, **BD)
        if f:
            sk.fx(f"G{r}", f, man, "0.0", **BD)
        else:
            sk.v(f"G{r}", man, "0.0", **BD)
        sk.fx(f"H{r}", f"=VLOOKUP(F{r},労務単価!$A$2:$C$4,2,FALSE)", lprice[k], "#,##0", **BD)
        sk.fx(f"I{r}", f"=G{r}*H{r}", man * lprice[k], "#,##0", **BD)
        lab_sum += man * lprice[k]
    ll = 5 + len(lab)
    sk.v(f"H{ll+1}", "労務費計", bold=True, **BD)
    sk.fx(f"I{ll+1}", f"=SUM(I6:I{ll})", lab_sum, "#,##0", bold=True, **BD)
    # summary (chain)
    s0 = tr0 + 6
    sk.v(f"A{s0-1}", "■ 積算集計", bold=True)
    sk.v(f"A{s0}", "項目", **H); sk.v(f"B{s0}", "今回", **H); sk.v(f"C{s0}", "前回見積", **H); sk.v(f"D{s0}", "差額", **H)
    direct = mat_sum + lab_sum
    oh = rdown(D(direct) * OH)
    pre = direct + oh
    adj = -(pre % UNIT)
    price_ = pre + adj
    tax = rdown(price_ * D("0.1"))
    total = price_ + tax
    # stale chain: computed with old overhead rate
    oh_o = rdown(D(direct) * OH_OLD)
    pre_o = direct + oh_o
    adj_o = -(pre_o % UNIT)
    price_o = pre_o + adj_o
    tax_o = rdown(price_o * D("0.1"))
    total_o = price_o + tax_o
    prev = [612000, 498000, 1110000, 166500, 1276500, -500, 1276000, 127600, 1403600]
    rows = [("材料費", f"=E{ml+1}", mat_sum, None), ("労務費", f"=I{ll+1}", lab_sum, None),
            ("直接工事費", f"=B{s0+1}+B{s0+2}", direct, None),
            ("諸経費", f"=ROUNDDOWN(B{s0+3}*諸経費率,0)", oh, oh_o),
            ("工事価格（調整前）", f"=B{s0+3}+B{s0+4}", pre, pre_o),
            ("端数調整", f"=-MOD(B{s0+5},端数単位)", adj, adj_o),
            ("工事価格", f"=B{s0+5}+B{s0+6}", price_, price_o),
            ("消費税(10%)", f"=ROUNDDOWN(B{s0+7}*0.1,0)", tax, tax_o),
            ("総額（税込）", f"=B{s0+7}+B{s0+8}", total, total_o)]
    for i, (k, f, v, old) in enumerate(rows):
        r = s0 + 1 + i
        sk.v(f"A{r}", k, bold=(i in (6, 8)), **BD)
        sk.fx(f"B{r}", f, D(v), ACC, stale=(D(old) if old is not None else None), bold=(i in (6, 8)), **BD)
        sk.v(f"C{r}", prev[i], ACC, **BD)
        dv = D(v) - prev[i]
        dold = (D(old) - prev[i]) if old is not None else None
        sk.fx(f"D{r}", f"=B{r}-C{r}", dv, ACC, stale=dold, **BD)
    se = s0 + len(rows)
    sk.v(f"A{se+2}", "旧単価表からの参照", size=9)
    sk.fx(f"B{se+2}", "=#REF!*1.05", Err("#REF!"), "#,##0", size=9)
    sk.cells[f"B{se+2}"]["note"] = "Excel shows #REF! (reference to a deleted sheet); LibreOffice imports it as #NAME?"
    sk.textbox(f"F{tr0-1}", "注記\n・既設配線の流用可否は現地調査後に確定します。\n・夜間作業となる場合は労務費に夜間割増（労務単価シート）を適用します。\n"
                            "・材料コード EM-4007 は単価未登録（メーカー確認中）。", {"width": 340, "height": 110})
    chart = bk.wb.add_chart({"type": "pie"})
    chart.add_series({"name": "工事価格の内訳", "categories": f"=積算!$A${s0+1}:$A${s0+2}",
                      "values": f"=積算!$B${s0+1}:$B${s0+2}", "data_labels": {"percentage": True}})
    chart.set_title({"name": "直接工事費の内訳"})
    sk.chart(f"F{s0}", chart, {"type": "pie", "title": "直接工事費の内訳", "series": [f"積算!$B${s0+1}:$B${s0+2}"]})
    bk.tables += [
        {"sheet": "積算", "range": f"A5:E{ml+1}", "header_rows": [5], "columns": ["材料コード", "品名", "数量", "単価", "金額"],
         "data_rows": len(use), "total_row": ml + 1, "title": "■ 材料費", "route": "JSON (line_items)",
         "note": "one row has an unknown code → #N/A in 品名/単価/金額; subtotal is a CSE array formula ignoring errors"},
        {"sheet": "積算", "range": f"F5:I{ll+1}", "header_rows": [5], "columns": ["職種", "人工", "単価", "金額"],
         "data_rows": len(lab), "total_row": ll + 1, "title": "■ 労務費", "route": "JSON (line_items)",
         "note": "directly adjacent to the material table (no blank column between E and F)"},
        {"sheet": "積算", "range": f"A{tr0}:E{tr0+3}", "orientation": "transposed", "header_cols": ["A"],
         "columns": ["工程", "日数", "人員", "人工"], "data_rows": len(steps), "title": "■ 工程別歩掛（電工）",
         "route": "JSON/Rules", "note": "records are columns B..E"},
        {"sheet": "積算", "range": f"A{s0}:D{se}", "header_rows": [s0], "columns": ["項目", "今回", "前回見積", "差額"],
         "data_rows": len(rows), "title": "■ 積算集計", "route": "JSON (totals)",
         "note": "B/D from 諸経費 down hold stale cached values (old overhead rate)"},
        {"sheet": "材料単価", "range": f"A1:E{len(mats)+1}", "excel_table": "T材料", "header_rows": [1], "columns": mhdr,
         "data_rows": len(mats), "title": None, "route": "DB"},
        {"sheet": "労務単価", "range": "A1:C4", "header_rows": [1], "columns": ["職種", "基本単価(円/人工)", "夜間単価"],
         "data_rows": 3, "title": None, "route": "DB (protected sheet)"},
        {"sheet": "係数", "range": "A1:B4", "header_rows": [1], "columns": ["項目", "値"], "data_rows": 3, "title": None,
         "route": "Rules (very hidden)"},
    ]
    bk.regions += [
        {"sheet": "積算", "range": "A1:A2", "kind": "title + project name", "route": "JSON header"},
        {"sheet": "積算", "range": f"text box at F{tr0-1}", "kind": "notes only in text box", "route": "RAG"},
        {"sheet": "積算", "range": f"chart at F{s0}", "kind": "pie chart", "route": "ignore"},
        {"sheet": "積算", "range": f"A{se+2}:B{se+2}", "kind": "broken legacy reference (#REF!)", "route": "ignore (flag)"},
        {"sheet": "労務単価", "range": "A6", "kind": "note", "route": "RAG"},
    ]
    bk.relations += [
        {"target": f"積算!B6:B{ml}, D6:D{ml}", "sources": ["積算!A", "T材料[材料コード]", "T材料[品名]", "T材料[単価]"], "meaning": "material lookup"},
        {"target": f"積算!E{ml+1}", "sources": [f"E6:E{ml}"], "meaning": "material subtotal (array, errors as 0)"},
        {"target": f"積算!B{tr0+3}:E{tr0+3}", "sources": [f"B{tr0+1}:E{tr0+2}"], "meaning": "man-days = days x people"},
        {"target": "積算!G6", "sources": [f"B{tr0+3}:E{tr0+3}"], "meaning": "electrician man-days from transposed table"},
        {"target": f"積算!H6:H{ll}", "sources": ["F", "労務単価!A2:C4"], "meaning": "labour rate"},
        {"target": f"積算!I{ll+1}", "sources": [f"I6:I{ll}"], "meaning": "labour subtotal"},
        {"target": f"積算!B{s0+1}:B{se}", "sources": [f"E{ml+1}", f"I{ll+1}", "諸経費率", "端数単位"],
         "meaning": "chain: subtotal → direct → overhead → pre-price → rounding → price → tax → total"},
        {"target": f"積算!D{s0+1}:D{se}", "sources": ["B", "C (same row)"], "meaning": "difference vs previous estimate"},
        {"target": "労務単価!C2:C4", "sources": ["B", "夜間割増"], "meaning": "night rate"},
    ]
    bk.extra["stale_note"] = ("積算!B/D from 諸経費 down: cached values were computed with an old overhead rate (12%); "
                              "係数!B2 is now 15%.")
    bk.save()


# ------------------------------------------------------------------ D5 (English)
def d5():
    bk = Book("D5_Bakery_Wholesale_Terms.xlsx", "D", 2, "DB (Price List) + Rules (Terms, Volume Discounts)",
              ["English", "several sheets", "hidden sheet", "header not on row 1", "leading zeros (text SKU)", "bool",
               "time values", "percent", "hidden rows", "cross-sheet formulas"],
              "Header on row 4. Discounted price uses a tier on a hidden sheet. Seasonal items out of season are on hidden "
              "rows. Order cutoff times are time values; terms are free text with numbers in sentences.", lang="en")
    pl = bk.sheet("Price List")
    tm = bk.sheet("Terms")
    vd = bk.sheet("Volume Discounts", "hidden")
    vd.col("A", "B", 18)
    vd.v("A1", "Minimum order (JPY, excl. tax)", bold=True); vd.v("B1", "Discount", bold=True)
    tiers = [(20000, 0.03), (50000, 0.05), (100000, 0.08)]
    for i, (m, d) in enumerate(tiers):
        vd.v(f"A{i+2}", m, "#,##0"); vd.v(f"B{i+2}", d, "0%")
    for col, w in zip("ABCDEFGHI", [9, 30, 12, 11, 13, 12, 10, 14, 26]):
        pl.col(col, col, w)
    pl.v("A1", "Wholesale Price List", bold=True, size=14)
    pl.v("A2", "Prices in JPY excluding consumption tax. Valid from 2025-09-01.")
    hdr = ["SKU", "Product", "Pack", "Unit price", "Contains nuts", "Order cutoff", "Lead days", "Price at 5% tier", "Note"]
    for i, h in enumerate(hdr):
        pl.v(f"{'ABCDEFGHI'[i]}4", h, bold=True, bg="#FCE4D6", border=1, wrap=True)
    prods = [("000417", "Country loaf", "1 loaf", 420, False, dt.time(14, 0), 1, ""),
             ("000418", "Rye sourdough", "1 loaf", 560, False, dt.time(14, 0), 2, ""),
             ("000502", "Butter croissant", "10 pcs", 1650, False, dt.time(16, 0), 1, "Frozen dough option available"),
             ("000503", "Almond croissant", "10 pcs", 2100, True, dt.time(16, 0), 1, ""),
             ("000611", "Walnut raisin bread", "1 loaf", 640, True, dt.time(14, 0), 2, ""),
             ("000720", "Brioche bun", "12 pcs", 1440, False, dt.time(16, 0), 1, ""),
             ("000731", "Pumpkin bread", "1 loaf", 580, False, dt.time(14, 0), 2, "Seasonal: Oct-Nov"),
             ("000732", "Chestnut danish", "10 pcs", 2400, True, dt.time(14, 0), 2, "Seasonal: winter only"),
             ("000801", "Baguette", "1 pc", 300, False, dt.time(17, 0), 1, ""),
             ("000802", "Strawberry tart", "6 pcs", 2700, False, dt.time(12, 0), 3, "Seasonal: spring only")]
    for i, (sku, nm, pk, p, nut, cut, lead, note) in enumerate(prods):
        r = 5 + i
        pl.v(f"A{r}", sku, "@", border=1); pl.v(f"B{r}", nm, border=1); pl.v(f"C{r}", pk, border=1)
        pl.v(f"D{r}", p, "#,##0", border=1); pl.v(f"E{r}", nut, border=1, align="center")
        pl.v(f"F{r}", cut, "h:mm", border=1, align="center"); pl.v(f"G{r}", lead, "0", border=1, align="center")
        pl.fx(f"H{r}", f"=ROUNDDOWN(D{r}*(1-'Volume Discounts'!$B$3),0)", rdown(D(p) * (1 - D("0.05"))), "#,##0", border=1)
        pl.v(f"I{r}", note or None, border=1)
        if note.startswith("Seasonal") and ("winter" in note or "spring" in note):
            pl.row(r, hidden=True)
    last = 4 + len(prods)
    pl.v(f"A{last+2}", "Cutoff = latest order time on the day before delivery (for lead days 1).")
    tm.col("A", "A", 4); tm.col("B", "B", 26); tm.col("C", "C", 70)
    tm.v("A1", "Terms of Trade", bold=True, size=14)
    terms = [("Delivery window", "Deliveries arrive between 6:00 and 8:00. Saturday deliveries carry a JPY 1,500 fee."),
             ("Minimum order", "JPY 5,000 per delivery (excluding tax). Smaller orders can be collected at the bakery."),
             ("Volume discount", "Monthly totals of JPY 20,000 / 50,000 / 100,000 or more get 3% / 5% / 8% off the following month."),
             ("Returns", "Unsold bread is not returnable. Damaged goods must be reported within 2 hours of delivery."),
             ("Allergens", "All products are made in a facility that handles wheat, milk, egg and tree nuts."),
             ("Payment", "Invoice at month end; payment by bank transfer within 30 days.")]
    for i, (k, v) in enumerate(terms):
        tm.v(f"A{3+i}", i + 1); tm.v(f"B{3+i}", k, bold=True); tm.v(f"C{3+i}", v, wrap=True)
    tm.v("B10", "Delivery start", bold=True); tm.v("C10", dt.time(6, 0), "h:mm", align="left")
    tm.v("B11", "Delivery end", bold=True); tm.v("C11", dt.time(8, 0), "h:mm", align="left")
    tm.v("B12", "Top discount", bold=True); tm.fx("C12", "=MAX('Volume Discounts'!B2:B4)", 0.08, "0%", align="left")
    bk.tables += [
        {"sheet": "Price List", "range": f"A4:I{last}", "header_rows": [4], "columns": hdr, "data_rows": len(prods),
         "data_rows_visible": len(prods) - 2, "title": "Wholesale Price List", "route": "DB",
         "note": "hidden rows = out-of-season items"},
        {"sheet": "Volume Discounts", "range": "A1:B4", "header_rows": [1], "columns": ["Minimum order (JPY, excl. tax)", "Discount"],
         "data_rows": 3, "title": None, "route": "Rules (hidden)"},
        {"sheet": "Terms", "range": "A3:C8", "header_rows": [], "columns": ["No", "Topic", "Text"], "data_rows": 6,
         "title": "Terms of Trade", "route": "RAG"},
    ]
    bk.regions += [{"sheet": "Price List", "range": "A1:A2", "kind": "title + validity/tax note", "route": "Rules"},
                   {"sheet": "Price List", "range": f"A{last+2}", "kind": "rule note", "route": "Rules"},
                   {"sheet": "Terms", "range": "B10:C12", "kind": "key/value parameters", "route": "Rules"}]
    bk.relations += [{"target": f"Price List!H5:H{last}", "sources": ["D (same row)", "Volume Discounts!B3"], "meaning": "price at 5% tier"},
                     {"target": "Terms!C12", "sources": ["Volume Discounts!B2:B4"], "meaning": "max discount"}]
    bk.save()


ALL = [d1, d2, d3, d4, d5]
