import datetime as dt
import os
import random
import shutil
import subprocess
import tempfile
from decimal import Decimal

from lib import Book, D, rdown, num, OUT_DIR, EXP_DIR

H = dict(bold=True, bg="#D9E1F2", border=1, align="center", valign="vcenter", wrap=True)
BD = dict(border=1)


def jan(prefix12):
    d = [int(x) for x in prefix12]
    s = sum(d[i] * (3 if i % 2 else 1) for i in range(12))
    return prefix12 + str((10 - s % 10) % 10)


def gtin14(prefix13):
    d = [int(x) for x in prefix13]
    s = sum(d[i] * (3 if i % 2 == 0 else 1) for i in range(13))
    return prefix13 + str((10 - s % 10) % 10)


# ------------------------------------------------------------------ B1
def b1():
    rnd = random.Random(101)
    bk = Book("B1_自動車部品_品番マスタ.xlsx", "B", 1, "DB",
              ["1 sheet", "1 table from A1", "1 header row", "13-digit JAN codes stored as text", "dates", "currency format"],
              "Clean master table. JANコード is 13-digit text (must not become a float / exponent); "
              "仕入先コード has leading letters+zeros.")
    s = bk.sheet("品番マスタ")
    hdr = ["品番", "品名", "適合車種", "JANコード", "単位", "標準単価", "仕入先コード", "登録日"]
    for i, (h, w) in enumerate(zip(hdr, [12, 30, 22, 16, 6, 11, 11, 12])):
        c = "ABCDEFGH"[i]
        s.v(f"{c}1", h, **H)
        s.col(c, c, w)
    parts = [("BRK", "ブレーキパッド フロント", 4800), ("BRK", "ブレーキパッド リア", 4200), ("BRK", "ブレーキローター", 9800),
             ("FLT", "オイルフィルター", 980), ("FLT", "エアフィルター", 2200), ("FLT", "エアコンフィルター 活性炭", 2600),
             ("WPR", "ワイパーブレード 600mm", 1500), ("WPR", "ワイパーブレード 350mm", 1100), ("PLG", "スパークプラグ イリジウム", 1650),
             ("BLT", "ファンベルト", 2900), ("LMP", "LEDヘッドランプバルブ H4", 7800), ("LMP", "ポジションランプ T10", 880),
             ("BAT", "バッテリー 60B24L", 13800), ("BAT", "バッテリー 80D26R", 19800), ("SUS", "ショックアブソーバー フロント", 15600),
             ("CLT", "クラッチディスク", 12400), ("RAD", "ラジエーターキャップ", 1450), ("HOS", "ラジエーターホース アッパー", 3300)]
    cars = ["軽乗用 2015-2020", "コンパクト 2017-", "ミニバン 2014-2022", "SUV 2019-", "軽トラック 2014-", "セダン 2016-2023", "汎用"]
    sups = ["S0012", "S0034", "S0105", "S0220", "S0007"]
    r = 2
    used = set()
    for n in range(60):
        cat, name, base = parts[n % len(parts)]
        pn = f"{cat}-{rnd.randint(1000, 9899)}"
        while pn in used:
            pn = f"{cat}-{rnd.randint(1000, 9899)}"
        used.add(pn)
        price = int(round(base * rnd.choice([0.9, 1.0, 1.0, 1.1, 1.2, 1.35]), -1))
        s.v(f"A{r}", pn, **BD)
        s.v(f"B{r}", name, **BD)
        s.v(f"C{r}", rnd.choice(cars), **BD)
        s.v(f"D{r}", jan("45" + "9" + f"{rnd.randint(0, 999999999):09d}"), "@", **BD)
        s.v(f"E{r}", "個" if cat not in ("WPR",) else "本", align="center", **BD)
        s.v(f"F{r}", price, '"¥"#,##0', **BD)
        s.v(f"G{r}", rnd.choice(sups), align="center", **BD)
        s.v(f"H{r}", dt.date(2023, 1, 10) + dt.timedelta(days=rnd.randint(0, 960)), "yyyy/m/d", **BD)
        r += 1
    s.ws.freeze_panes(1, 0)
    s.ws.autofilter(0, 0, r - 2, 7)
    bk.tables.append({"sheet": "品番マスタ", "range": f"A1:H{r-1}", "header_rows": [1], "columns": hdr,
                      "data_rows": r - 2, "title": None, "route": "DB", "keys": ["品番"]})
    bk.save()


# ------------------------------------------------------------------ B2 (.xls)
def b2():
    rnd = random.Random(202)
    bk = Book("B2_酒類卸_取引先一覧.xlsx", "B", 2, "DB",
              ["xls (BIFF8)", "several sheets", "hidden sheet", "header not on row 1", "leading zeros (text and number format)",
               "era date (built-in format 58)", "percent", "flag column 有/無", "hidden column", "cross-sheet formulas (VLOOKUP)"],
              "Legacy .xls. Header on row 4 under a title and an extraction date (era format). 取引先コード is text with "
              "leading zeros; 担当者コード is a number shown with leading zeros by format 0000. 担当者名 is a VLOOKUP into "
              "a hidden sheet. 内部評価 column M is hidden. 酒類販売免許 is a 有/無 text flag (booleans do not survive LibreOffice's BIFF export).")
    s = bk.sheet("取引先一覧")
    agg = bk.sheet("集計")
    st = bk.sheet("担当者", "hidden")
    staff = [(7, "北村 誠", "本社"), (12, "三好 亜紀", "本社"), (25, "柏木 拓也", "東営業所"), (31, "長谷 由美", "東営業所"), (48, "平松 健", "西営業所")]
    st.col("A", "C", 12)
    for i, h in enumerate(["コード", "氏名", "営業所"]):
        st.v(f"{'ABC'[i]}1", h, bold=True)
    for i, (c, n, o) in enumerate(staff):
        st.v(f"A{i+2}", c, "0000"); st.v(f"B{i+2}", n); st.v(f"C{i+2}", o)
    s.v("A1", "業務用 取引先一覧", bold=True, size=14)
    s.v("A2", "抽出日", bold=True)
    s.v("B2", dt.date(2025, 10, 31), 58)
    hdr = ["取引先コード", "取引先名", "業態", "郵便番号", "住所", "電話番号", "担当者コード", "担当者名", "掛率",
           "酒類販売免許", "取引開始日", "与信限度額", "内部評価"]
    widths = [12, 26, 10, 10, 30, 14, 10, 12, 8, 10, 16, 12, 8]
    for i, (h, w) in enumerate(zip(hdr, widths)):
        c = "ABCDEFGHIJKLM"[i]
        s.v(f"{c}4", h, **H)
        s.col(c, c, w, hidden=(c == "M"))
    kinds = [("居酒屋", 0.72, False), ("料亭", 0.75, False), ("ホテル", 0.70, False), ("酒販店", 0.65, True),
             ("スーパー", 0.62, True), ("バー", 0.74, False), ("寿司店", 0.73, False)]
    pre = ["縁", "灯", "結", "凪", "楓", "暁", "葵", "朔", "椿", "澪", "蒼", "蛍"]
    suf = {"居酒屋": "酒場", "料亭": "亭", "ホテル": "ホテル", "酒販店": "酒店", "スーパー": "ストア", "バー": "バー", "寿司店": "鮨"}
    towns = ["若葉台市中央", "若葉台市北町", "白鷺市本町", "白鷺市港南", "月見野町", "桜川市栄町"]
    r = 5
    nrows = 80
    for n in range(nrows):
        k, rate, lic = kinds[rnd.randrange(len(kinds))]
        name = f"{rnd.choice(pre)}{rnd.choice(pre)}{suf[k]}" + ("" if rnd.random() < .6 else f" {rnd.choice(['本店','駅前店','2号店'])}")
        code = f"{(n * 37 + 101) % 100000:06d}"
        sc = rnd.choice(staff)
        s.v(f"A{r}", code, "@", **BD)
        s.v(f"B{r}", name, **BD)
        s.v(f"C{r}", k, **BD)
        s.v(f"D{r}", f"{rnd.randint(100, 999):03d}-{rnd.randint(0, 9999):04d}", "@", **BD)
        s.v(f"E{r}", f"{rnd.choice(towns)}{rnd.randint(1, 9)}-{rnd.randint(1, 30)}-{rnd.randint(1, 20)}", **BD)
        s.v(f"F{r}", f"0{rnd.randint(10, 99)}-{rnd.randint(100, 999)}-{rnd.randint(0, 9999):04d}", "@", **BD)
        s.v(f"G{r}", sc[0], "0000", align="center", **BD)
        s.fx(f"H{r}", f"=VLOOKUP(G{r},担当者!$A$2:$B$6,2,FALSE)", sc[1], **BD)
        rr = Decimal(str(rate)) + Decimal(rnd.choice([-2, -1, 0, 0, 1, 2])) / 100
        s.v(f"I{r}", float(rr), "0.0%", align="center", **BD)
        s.v(f"J{r}", "有" if lic else "無", align="center", **BD)
        s.v(f"K{r}", dt.date(2008, 4, 1) + dt.timedelta(days=rnd.randint(0, 6200)), 58, **BD)
        s.v(f"L{r}", rnd.choice([300000, 500000, 500000, 1000000, 2000000, 3000000]), "#,##0", **BD)
        s.v(f"M{r}", rnd.choice(["A", "B", "B", "C"]), align="center", **BD)
        r += 1
    last = r - 1
    s.ws.freeze_panes(4, 2)
    # aggregate sheet
    agg.col("A", "A", 14); agg.col("B", "C", 14)
    agg.v("A1", "業態別 集計", bold=True, size=13)
    agg.v("A3", "業態", **H); agg.v("B3", "件数", **H); agg.v("C3", "与信限度額計", **H)
    rows = list(s.cells.values())
    for i, (k, _, _) in enumerate(kinds):
        rr = 4 + i
        cnt = sum(1 for x in range(5, last + 1) if s.cells[f"C{x}"]["value"] == k)
        tot = sum(s.cells[f"L{x}"]["value"] for x in range(5, last + 1) if s.cells[f"C{x}"]["value"] == k)
        agg.v(f"A{rr}", k, **BD)
        agg.fx(f"B{rr}", f"=COUNTIF(取引先一覧!$C$5:$C${last},A{rr})", cnt, "0", **BD)
        agg.fx(f"C{rr}", f"=SUMIF(取引先一覧!$C$5:$C${last},A{rr},取引先一覧!$L$5:$L${last})", tot, "#,##0", **BD)
    tr = 4 + len(kinds)
    agg.v(f"A{tr}", "合計", bold=True, **BD)
    agg.fx(f"B{tr}", f"=SUM(B4:B{tr-1})", nrows, "0", bold=True, **BD)
    agg.fx(f"C{tr}", f"=SUM(C4:C{tr-1})", sum(s.cells[f"L{x}"]["value"] for x in range(5, last + 1)), "#,##0", bold=True, **BD)
    nlic = sum(1 for x in range(5, last + 1) if s.cells[f"J{x}"]["value"] == "有")
    agg.v(f"A{tr+2}", "免許保有先", bold=True)
    agg.fx(f"B{tr+2}", f'=COUNTIF(取引先一覧!$J$5:$J${last},"有")', nlic, "0")
    bk.tables += [
        {"sheet": "取引先一覧", "range": f"A4:M{last}", "header_rows": [4], "columns": hdr, "data_rows": nrows,
         "title": "業務用 取引先一覧 (A1)", "route": "DB", "keys": ["取引先コード"], "note": "column M hidden (internal)"},
        {"sheet": "集計", "range": f"A3:C{tr}", "header_rows": [3], "columns": ["業態", "件数", "与信限度額計"],
         "data_rows": len(kinds), "total_row": tr, "title": "業態別 集計", "route": "DB (derived)"},
        {"sheet": "担当者", "range": "A1:C6", "header_rows": [1], "columns": ["コード", "氏名", "営業所"], "data_rows": 5,
         "title": None, "route": "DB (hidden lookup)"},
    ]
    bk.regions += [{"sheet": "取引先一覧", "range": "A1:B2", "kind": "title + extraction date", "route": "JSON metadata"},
                   {"sheet": "集計", "range": f"A{tr+2}:B{tr+2}", "kind": "single KPI", "route": "DB (derived)"}]
    bk.relations += [
        {"target": f"取引先一覧!H5:H{last}", "sources": ["取引先一覧!G (same row)", "担当者!A2:B6"], "meaning": "staff name lookup"},
        {"target": f"集計!B4:C{tr-1}", "sources": [f"取引先一覧!C5:C{last}", f"取引先一覧!L5:L{last}"], "meaning": "count / credit sum per 業態"},
    ]
    bk.save(xls=True)
    to_xls(bk.xlsx_path)


def to_xls(xlsx_path):
    from verify_lo import lo_run
    work = tempfile.mkdtemp(prefix="xhx_", dir="/tmp")
    inp = os.path.join(work, "in.xlsx")
    shutil.copy(xlsx_path, inp)
    out = os.path.join(work, "out")
    os.makedirs(out)
    lo_run(["--convert-to", "xls:MS Excel 97", "--outdir", out, inp], 0, work)
    dst = os.path.splitext(xlsx_path)[0] + ".xls"
    shutil.copy(os.path.join(out, "in.xls"), dst)
    keep = os.path.join(os.path.dirname(EXP_DIR), "xls_sources")
    os.makedirs(keep, exist_ok=True)
    shutil.move(xlsx_path, os.path.join(keep, os.path.basename(xlsx_path)))
    shutil.rmtree(work, ignore_errors=True)


# ------------------------------------------------------------------ B3
def b3():
    bk = Book("B3_建材卸_価格表.xlsx", "B", 3, "DB",
              ["3-level header", "merged cells", "several tables in one sheet", "named ranges", "cross-sheet formulas via names",
               "comments", "fill colour with meaning + legend", "strikethrough with meaning + legend"],
              "Two price tables on one sheet with identical 3-row headers (価格 → 一般/工務店 → 税抜/税込). "
              "Tax-included and builder prices are formulas using names defined on 設定. Strikethrough rows = discontinued, "
              "yellow fill = price revised this time (meaning only in legend). Old prices only in comments.")
    s = bk.sheet("価格表")
    cfg = bk.sheet("設定")
    cfg.col("A", "A", 16); cfg.col("B", "B", 10); cfg.col("C", "C", 40)
    cfg.v("A1", "設定値", bold=True, size=13)
    cfg.v("A3", "消費税率", bold=True); cfg.v("B3", 0.1, "0%"); cfg.v("C3", "税込価格は1円未満切捨て")
    cfg.v("A4", "工務店掛率", bold=True); cfg.v("B4", 0.78, "0%"); cfg.v("C4", "登録工務店向け（一般価格×掛率、1円未満切捨て）")
    bk.name("税率", "設定!$B$3", "consumption tax rate")
    bk.name("工務店掛率", "設定!$B$4", "builder discount factor")
    TAX, KAKE = Decimal("0.1"), Decimal("0.78")
    widths = [10, 30, 6, 7, 7, 10, 10, 10, 10, 24]
    for c, w in zip("ABCDEFGHIJ", widths):
        s.col(c, c, w)
    s.mg("A1:J1", "建材価格表　2025年10月改定版", bold=True, size=16, align="center")
    s.mg("A2:J2", "みずなら建材株式会社 営業部　／　単位：円　／　税込価格は1円未満切捨て", align="right")

    def header(r, unit):
        s.mg(f"A{r}:A{r+2}", "品番", **H); s.mg(f"B{r}:B{r+2}", "品名", **H)
        s.mg(f"C{r}:E{r}", "寸法(mm)", **H)
        s.mg(f"C{r+1}:C{r+2}", "厚", **H); s.mg(f"D{r+1}:D{r+2}", "幅", **H); s.mg(f"E{r+1}:E{r+2}", "長さ", **H)
        s.mg(f"F{r}:I{r}", f"価格({unit})", **H)
        s.mg(f"F{r+1}:G{r+1}", "一般", **H); s.mg(f"H{r+1}:I{r+1}", "工務店", **H)
        for c, t in zip("FGHI", ["税抜", "税込", "税抜", "税込"]):
            s.v(f"{c}{r+2}", t, **H)
        s.mg(f"J{r}:J{r+2}", "備考", **H)
        return [f"品番", "品名", "寸法(mm)/厚", "寸法(mm)/幅", "寸法(mm)/長さ", f"価格({unit})/一般/税抜", f"価格({unit})/一般/税込",
                f"価格({unit})/工務店/税抜", f"価格({unit})/工務店/税込", "備考"]

    def rows(r0, items, comments):
        r = r0
        for it in items:
            code, name, t, w, l, price, flag, note, old = it
            st = dict(border=1)
            if flag == "廃番":
                st["strike"] = True
            s.v(f"A{r}", code, **st); s.v(f"B{r}", name, **st)
            s.v(f"C{r}", t, "General", align="center", **st)
            s.v(f"D{r}", w, "0", align="center", **st)
            s.v(f"E{r}", l, "0", align="center", **st)
            pst = dict(st)
            if flag == "改定":
                pst["bg"] = "#FFFF00"
            s.v(f"F{r}", price, "#,##0", **pst)
            p = D(price)
            s.fx(f"G{r}", f"=ROUNDDOWN(F{r}*(1+税率),0)", rdown(p * (1 + TAX)), "#,##0", **st)
            h = rdown(p * KAKE)
            s.fx(f"H{r}", f"=ROUNDDOWN(F{r}*工務店掛率,0)", h, "#,##0", **st)
            s.fx(f"I{r}", f"=ROUNDDOWN(H{r}*(1+税率),0)", rdown(h * (1 + TAX)), "#,##0", **st)
            s.v(f"J{r}", note or None, wrap=True, **st)
            s.cells[f"A{r}"]["meaning_flags"] = {"discontinued": flag == "廃番", "price_revised": flag == "改定"}
            if old:
                s.comment(f"F{r}", f"旧価格 {old:,}円（2025年9月まで）", "営業部")
            r += 1
        return r - 1

    s.v("A4", "■ 合板・ボード類", bold=True, size=12)
    cols1 = header(5, "円/枚")
    ply = [("PW-1209", "構造用合板 F☆☆☆☆", 9, 910, 1820, 1380, "", "", None),
           ("PW-1212", "構造用合板 F☆☆☆☆", 12, 910, 1820, 1720, "改定", "", 1650),
           ("PW-1224", "構造用合板 F☆☆☆☆", 24, 910, 1820, 3980, "改定", "床下地用", 3780),
           ("PW-2112", "針葉樹合板 実付き", 12, 910, 1820, 1890, "", "", None),
           ("PW-3005", "ラワン合板", 5.5, 910, 1820, 1240, "廃番", "在庫限り", None),
           ("GB-0995", "石膏ボード 準不燃", 9.5, 910, 1820, 520, "", "", None),
           ("GB-1250", "石膏ボード 準不燃", 12.5, 910, 1820, 640, "改定", "", 598),
           ("GB-1251", "強化石膏ボード", 12.5, 910, 1820, 1180, "", "", None),
           ("OS-0900", "OSB合板", 9, 910, 1820, 1560, "", "", None),
           ("MD-0300", "MDF", 3, 910, 1820, 980, "廃番", "後継品 MD-0302", None),
           ("MD-0302", "MDF 低ホルム", 3, 910, 1820, 1020, "", "", None),
           ("CB-1210", "ケイカル板", 12, 910, 1820, 2380, "", "水回り用", None)]
    t1_last = rows(8, ply, True)
    bk.name("合板価格", f"価格表!$A$8:$I${t1_last}", "table 1 data body")
    r = t1_last + 2
    t2_title = r
    s.v(f"A{r}", "■ 断熱材", bold=True, size=12)
    cols2 = header(r + 1, "円/ケース")
    ins = [("IN-GW50", "グラスウール 16K", 50, 430, 1370, 4680, "", "12枚入", None),
           ("IN-GW100", "グラスウール 16K", 100, 430, 1370, 5980, "改定", "6枚入", 5600),
           ("IN-XPS30", "押出法ポリスチレン 3種", 30, 910, 1820, 7420, "", "6枚入", None),
           ("IN-XPS50", "押出法ポリスチレン 3種", 50, 910, 1820, 8960, "", "4枚入", None),
           ("IN-PF45", "フェノールフォーム", 45, 910, 1820, 14800, "", "4枚入", None),
           ("IN-RW55", "ロックウール", 55, 425, 1370, 6980, "廃番", "在庫限り", None),
           ("IN-CF00", "セルロースファイバー(袋)", 0, 0, 0, 3200, "", "1袋10kg・寸法なし", None)]
    t2_first = r + 4
    t2_last = rows(t2_first, ins, True)
    bk.name("断熱材価格", f"価格表!$A${t2_first}:$I${t2_last}", "table 2 data body")
    lr = t2_last + 2
    s.v(f"A{lr}", "凡例", bold=True)
    s.v(f"B{lr+1}", "今回価格改定", bg="#FFFF00", border=1)
    s.v(f"C{lr+1}", "＝2025年10月改定（旧価格はコメント参照）")
    s.v(f"B{lr+2}", "廃番品", strike=True, border=1)
    s.v(f"C{lr+2}", "＝取り消し線は廃番（在庫限り）")
    s.v(f"A{lr+4}", "※配送料は別途。10万円（税抜）以上の注文は市内配送無料。")
    s.set_print_titles(1, 2)
    s.ws.set_landscape()
    s.ws.fit_to_pages(1, 0)
    bk.tables += [
        {"sheet": "価格表", "range": f"A5:J{t1_last}", "header_rows": [5, 6, 7], "columns": cols1,
         "data_rows": t1_last - 7, "title": "■ 合板・ボード類", "route": "DB",
         "row_flags": "strikethrough = discontinued (廃番); yellow fill on 税抜 = revised price"},
        {"sheet": "価格表", "range": f"A{t2_title+1}:J{t2_last}", "header_rows": [t2_title + 1, t2_title + 2, t2_title + 3],
         "columns": cols2, "data_rows": t2_last - t2_title - 3, "title": "■ 断熱材", "route": "DB",
         "row_flags": "same legend"},
        {"sheet": "設定", "range": "A3:C4", "header_rows": [], "columns": ["項目", "値", "説明"], "data_rows": 2,
         "title": "設定値", "route": "Rules"},
    ]
    bk.regions += [
        {"sheet": "価格表", "range": "A1:J2", "kind": "title + issuer/unit line", "route": "JSON metadata"},
        {"sheet": "価格表", "range": f"A{lr}:C{lr+2}", "kind": "legend (format semantics)", "route": "Rules"},
        {"sheet": "価格表", "range": f"A{lr+4}", "kind": "note (delivery rule)", "route": "RAG/Rules"},
    ]
    bk.relations += [
        {"target": "価格表!G (each data row)", "sources": ["価格表!F same row", "税率 (設定!B3)"], "meaning": "general price incl. tax"},
        {"target": "価格表!H (each data row)", "sources": ["価格表!F same row", "工務店掛率 (設定!B4)"], "meaning": "builder price excl. tax"},
        {"target": "価格表!I (each data row)", "sources": ["価格表!H same row", "税率"], "meaning": "builder price incl. tax (chain F→H→I)"},
    ]
    bk.save()


# ------------------------------------------------------------------ B4
def b4():
    rnd = random.Random(404)
    bk = Book("B4_農業資材_出荷実績.xlsx", "B", 4, "DB (集計: derived, chart: ignore)",
              ["large table (5,200 rows)", "Excel Table (ListObject)", "structured references (calculated column, SUMIFS)",
               "datetime values", "14-digit GTIN stored as number", "tables side by side with a blank column",
               "outline grouping", "chart", "data validation (list)", "print titles", "header/footer", "freeze panes"],
              "出荷明細 is a 5,200-row Excel Table whose 金額 column is a calculated column with structured refs. "
              "GTIN-14 codes are numbers formatted 0 (General would show an exponent). 集計 has two tables on the same rows "
              "separated by one blank column; the month table contains quarter subtotal rows grouped by outline; a chart and "
              "a dropdown-driven lookup cell sit next to them.")
    s = bk.sheet("出荷明細")
    sm = bk.sheet("集計")
    items = [("培養土 25L", 45, "袋", 780), ("鶏ふん堆肥 15kg", 46, "袋", 420), ("化成肥料 8-8-8 20kg", 47, "袋", 2380),
             ("苦土石灰 20kg", 48, "袋", 980), ("マルチフィルム 黒 95cm×200m", 49, "巻", 3480),
             ("防虫ネット 1.8m×100m", 50, "巻", 12800), ("育苗トレイ 128穴", 51, "枚", 165),
             ("液体肥料 2L", 52, "本", 1680), ("支柱 φ16×1800", 53, "本", 128), ("寒冷紗 白 1.8m×50m", 54, "巻", 6450)]
    gt = {it[0]: int(gtin14("1" + "4560" + f"{8000 + it[1]:04d}" + f"{it[1]*7:04d}")) for it in items}
    custs = [(f"C{n:04d}", nm) for n, nm in [(12, "みどり野ファーム"), (35, "丘の上農園"), (58, "川辺ナーセリー"),
                                             (77, "朝霧野菜組合"), (103, "陽だまり果樹園"), (140, "北原アグリ"),
                                             (166, "そよかぜ苗センター"), (201, "やまびこ農産")]]
    hdr = ["出荷ID", "出荷日時", "得意先コード", "得意先名", "品目コード(GTIN)", "品目名", "数量", "単価", "金額"]
    N = 5200
    for c, w in zip("ABCDEFGHI", [13, 16, 11, 18, 17, 28, 7, 9, 11]):
        s.col(c, c, w)
    start = dt.datetime(2025, 4, 1, 8, 0)
    recs = []
    t = start
    for i in range(N):
        t = t + dt.timedelta(minutes=rnd.choice([30, 45, 50, 55, 60, 65, 70]))
        if t.hour >= 18:
            t = dt.datetime(t.year, t.month, t.day, 8, rnd.choice([0, 15, 30])) + dt.timedelta(days=1)
        it = items[rnd.randrange(len(items))]
        cu = custs[rnd.randrange(len(custs))]
        q = rnd.choice([1, 2, 3, 5, 10, 10, 20, 30, 50])
        recs.append((f"SH25-{i+1:06d}", t, cu[0], cu[1], gt[it[0]], it[0], q, it[3]))
    last = N + 1
    data_rows = [list(r) + [None] for r in recs]
    bk.add_table(s, f"A1:I{last}", "T出荷",
                 [{"header": h} for h in hdr[:-1]] + [{"header": "金額", "formula": "=[@数量]*[@単価]"}],
                 None, None)
    for i, h in enumerate(hdr):
        s.v(f"{'ABCDEFGHI'[i]}1", h)
    for i, rec in enumerate(recs):
        r = i + 2
        sid, t, cc, cn, g, nm, q, p = rec
        s.v(f"A{r}", sid); s.v(f"B{r}", t, "yyyy/m/d h:mm"); s.v(f"C{r}", cc); s.v(f"D{r}", cn)
        s.v(f"E{r}", g, "0"); s.v(f"F{r}", nm); s.v(f"G{r}", q, "#,##0"); s.v(f"H{r}", p, "#,##0")
        s.fx(f"I{r}", "=T出荷[[#This Row],[数量]]*T出荷[[#This Row],[単価]]", q * p, "#,##0",
             refs=["T出荷[[#This Row],[数量]]", "T出荷[[#This Row],[単価]]"])
    s.ws.freeze_panes(1, 0)
    s.set_print_titles(1, 1)
    s.set_header_footer("&L出荷明細&C2025年度上期&R&D", "&C&P / &N")
    s.ws.set_landscape()
    s.ws.fit_to_pages(1, 0)
    # summary sheet
    for c, w in zip("ABCDEFGH", [28, 10, 14, 3, 14, 8, 14, 3]):
        sm.col(c, c, w)
    sm.v("A1", "出荷集計（2025年度上期）", bold=True, size=14)
    sm.v("A2", "※金額は税抜。出荷明細シートのテーブル「T出荷」から集計。")
    sm.v("A4", "品目名", **H); sm.v("B4", "数量計", **H); sm.v("C4", "金額計", **H)
    for i, it in enumerate(items):
        r = 5 + i
        nm = it[0]
        qs = sum(x[6] for x in recs if x[5] == nm)
        am = sum(x[6] * x[7] for x in recs if x[5] == nm)
        sm.v(f"A{r}", nm, **BD)
        sm.fx(f"B{r}", f"=SUMIFS(T出荷[数量],T出荷[品目名],A{r})", qs, "#,##0", **BD)
        sm.fx(f"C{r}", f"=SUMIFS(T出荷[金額],T出荷[品目名],A{r})", am, "#,##0", **BD)
    tl = 5 + len(items)
    sm.v(f"A{tl}", "合計", bold=True, **BD)
    sm.fx(f"B{tl}", f"=SUBTOTAL(9,B5:B{tl-1})", sum(x[6] for x in recs), "#,##0", bold=True, **BD)
    sm.fx(f"C{tl}", f"=SUBTOTAL(9,C5:C{tl-1})", sum(x[6] * x[7] for x in recs), "#,##0", bold=True, **BD)
    # month table side by side (E:G), blank column D
    sm.v("E4", "月", **H); sm.v("F4", "件数", **H); sm.v("G4", "金額計", **H)
    r = 5
    month_rows = []
    qrows = []
    for q in range(2):
        qstart = r
        for m in range(3):
            mon = 4 + q * 3 + m
            d0 = dt.date(2025, mon, 1)
            d1 = dt.date(2025, mon + 1, 1)
            sel = [x for x in recs if d0 <= x[1].date() < d1]
            sm.v(f"E{r}", d0, 'yyyy"年"m"月"', **BD)
            sm.fx(f"F{r}", f'=COUNTIFS(T出荷[出荷日時],">="&E{r},T出荷[出荷日時],"<"&EDATE(E{r},1))', len(sel), "#,##0", **BD)
            sm.fx(f"G{r}", f'=SUMIFS(T出荷[金額],T出荷[出荷日時],">="&E{r},T出荷[出荷日時],"<"&EDATE(E{r},1))',
                  sum(x[6] * x[7] for x in sel), "#,##0", **BD)
            sm.row(r, level=1)
            month_rows.append(r)
            r += 1
        sm.v(f"E{r}", f"第{q+1}四半期計", bold=True, bg="#F2F2F2", **BD)
        sel = [x for x in recs if dt.date(2025, 4 + q * 3, 1) <= x[1].date() < dt.date(2025, 7 + q * 3, 1)]
        sm.fx(f"F{r}", f"=SUBTOTAL(9,F{qstart}:F{r-1})", len(sel), "#,##0", bold=True, bg="#F2F2F2", **BD)
        sm.fx(f"G{r}", f"=SUBTOTAL(9,G{qstart}:G{r-1})", sum(x[6] * x[7] for x in sel), "#,##0", bold=True, bg="#F2F2F2", **BD)
        qrows.append(r)
        r += 1
    sm.v(f"E{r}", "上期合計", bold=True, **BD)
    sel = [x for x in recs if x[1].date() < dt.date(2025, 10, 1)]
    sm.fx(f"F{r}", f"=SUBTOTAL(9,F5:F{r-1})", len(sel), "#,##0", bold=True, **BD)
    sm.fx(f"G{r}", f"=SUBTOTAL(9,G5:G{r-1})", sum(x[6] * x[7] for x in sel), "#,##0", bold=True, **BD)
    mlast = r
    later = [x for x in recs if x[1].date() >= dt.date(2025, 10, 1)]
    sm.v(f"E{r+1}", f"※10月以降の出荷は集計対象外", size=9)
    # dropdown lookup
    lr = tl + 3
    sm.v(f"A{lr}", "品目を選択", bold=True)
    sm.v(f"B{lr}", items[2][0], bg="#FFF2CC", border=1)
    sm.validate(f"B{lr}", {"validate": "list", "source": f"=$A$5:$A${tl-1}"}, "choose an item name")
    am = sum(x[6] * x[7] for x in recs if x[5] == items[2][0])
    sm.fx(f"C{lr}", f"=SUMIFS(T出荷[金額],T出荷[品目名],B{lr})", am, "#,##0", border=1)
    sm.v(f"A{lr+1}", "（選択した品目の金額計）", size=9)
    ch = bk.wb.add_chart({"type": "column"})
    cats = "=集計!$E$" + str(month_rows[0]) + ":$E$" + str(month_rows[2])
    ch.add_series({"name": "金額計（4-6月）", "categories": f"=集計!$E${month_rows[0]}:$E${month_rows[2]}",
                   "values": f"=集計!$G${month_rows[0]}:$G${month_rows[2]}"})
    ch.add_series({"name": "金額計（7-9月）", "categories": f"=集計!$E${month_rows[3]}:$E${month_rows[5]}",
                   "values": f"=集計!$G${month_rows[3]}:$G${month_rows[5]}"})
    ch.set_title({"name": "月別出荷金額"})
    ch.set_legend({"position": "bottom"})
    sm.chart("I4", ch, {"type": "column", "title": "月別出荷金額",
                        "series": [f"集計!$G${month_rows[0]}:$G${month_rows[2]}", f"集計!$G${month_rows[3]}:$G${month_rows[5]}"]})
    sm.ws.set_landscape()
    bk.tables += [
        {"sheet": "出荷明細", "range": f"A1:I{last}", "excel_table": "T出荷", "header_rows": [1], "columns": hdr,
         "data_rows": N, "title": None, "route": "DB", "keys": ["出荷ID"],
         "note": "金額 is a calculated column; rows dated Oct 2025 or later exist (" + str(len(later)) + " rows)"},
        {"sheet": "集計", "range": f"A4:C{tl}", "header_rows": [4], "columns": ["品目名", "数量計", "金額計"],
         "data_rows": len(items), "total_row": tl, "title": "品目別", "route": "DB (derived)"},
        {"sheet": "集計", "range": f"E4:G{mlast}", "header_rows": [4], "columns": ["月", "件数", "金額計"],
         "data_rows": 6, "subtotal_rows": qrows, "total_row": mlast, "title": "月別", "route": "DB (derived)",
         "note": "side by side with 品目別, blank column D; month rows outline level 1"},
    ]
    bk.regions += [
        {"sheet": "集計", "range": "A1:A2", "kind": "title + note", "route": "RAG"},
        {"sheet": "集計", "range": f"A{lr}:C{lr+1}", "kind": "interactive lookup (dropdown + SUMIFS)", "route": "ignore/Rules"},
        {"sheet": "集計", "range": "chart at I4", "kind": "chart of 月別 金額計", "route": "ignore"},
        {"sheet": "集計", "range": f"E{mlast+1}", "kind": "note: Oct+ excluded", "route": "RAG"},
    ]
    bk.relations += [
        {"target": f"出荷明細!I2:I{last}", "sources": ["T出荷[数量]", "T出荷[単価]"], "meaning": "amount = qty x price"},
        {"target": f"集計!B5:C{tl-1}", "sources": ["T出荷[数量]", "T出荷[金額]", "T出荷[品目名]"], "meaning": "per-item totals"},
        {"target": f"集計!F5:G{mlast}", "sources": ["T出荷[出荷日時]", "T出荷[金額]"], "meaning": "per-month counts/amounts, quarter SUBTOTALs"},
        {"target": f"集計!C{lr}", "sources": [f"集計!B{lr}", "T出荷[金額]", "T出荷[品目名]"], "meaning": "amount for selected item"},
    ]
    bk.save()


# ------------------------------------------------------------------ B5
def b5():
    rnd = random.Random(505)
    bk = Book("B5_楽器店_商品マスタ.xlsx", "B", 2, "DB",
              ["many sheets with the same columns (one per category)", "header not on row 1", "hidden sheet",
               "hidden rows", "leading zeros (text codes)", "13-digit JAN stored as text", "percent", "bool",
               "dates mixed with text in one column", "cross-sheet formulas"],
              "Same table split over 3 category sheets (header on row 3) that must be unioned with the sheet name as category. "
              "入荷予定 mixes dates and text (未定). Discontinued rows are hidden. 旧価格 sheet is hidden. "
              "販売価格 = ROUNDDOWN to 10 yen.")
    cats = {"ギター": [("ヤマビコ", "アコースティックギター AG-120", 39800), ("ヤマビコ", "エレキギター ST-300", 64800),
                       ("カゼノネ", "クラシックギター CG-50", 29800), ("カゼノネ", "ウクレレ コンサート UK-23", 15800),
                       ("ホシゾラ", "エレキベース PB-400", 72800), ("ホシゾラ", "ミニギター TR-10", 19800),
                       ("ヤマビコ", "12弦ギター AG-212", 88000), ("カゼノネ", "エレアコ EA-70", 54800)],
            "管楽器": [("シロガネ", "アルトサックス AS-500", 168000), ("シロガネ", "トランペット TR-200", 98000),
                       ("アオイ", "フルート FL-300", 118000), ("アオイ", "クラリネット CL-150", 89800),
                       ("シロガネ", "トロンボーン TB-260", 112000), ("アオイ", "ピッコロ PC-100", 76000)],
            "周辺機器": [("オトノハ", "ギターアンプ 20W", 18800), ("オトノハ", "チューナー クリップ式", 1980),
                         ("オトノハ", "シールド 3m", 1480), ("ナミマ", "譜面台 折りたたみ", 2480),
                         ("ナミマ", "ギタースタンド", 2980), ("ナミマ", "メトロノーム 電子", 3480),
                         ("オトノハ", "エフェクター ディストーション", 9800), ("ナミマ", "弦 エレキ用 10-46", 980),
                         ("ナミマ", "リード アルトサックス 10枚", 3280)]}
    hdr = ["商品コード", "JANコード", "メーカー", "商品名", "定価", "値引率", "販売価格", "在庫あり", "入荷予定", "備考"]
    summary = bk.sheet("一覧表紙")
    old = None
    sheets = {}
    for cat in cats:
        sheets[cat] = bk.sheet(cat)
    old = bk.sheet("旧価格", "hidden")
    code0 = {"ギター": 1, "管楽器": 2, "周辺機器": 3}
    counts = {}
    for cat, its in cats.items():
        s = sheets[cat]
        for c, w in zip("ABCDEFGHIJ", [11, 15, 10, 30, 10, 8, 10, 9, 12, 18]):
            s.col(c, c, w)
        s.v("A1", f"商品マスタ（{cat}）", bold=True, size=13)
        s.v("F1", "更新日", bold=True, align="right")
        s.v("G1", dt.date(2025, 11, 1), "yyyy/m/d")
        for i, h in enumerate(hdr):
            s.v(f"{'ABCDEFGHIJ'[i]}3", h, **H)
        r = 4
        n_active = 0
        for j, (mk, nm, price) in enumerate(its):
            disc = rnd.choice([0, 0, 0.05, 0.1, 0.15, 0.2])
            sale = rdown(D(price) * (1 - D(str(disc))), -1)
            stock = rnd.random() < 0.7
            discontinued = (cat == "ギター" and j == 5) or (cat == "周辺機器" and j in (2, 7))
            s.v(f"A{r}", f"{code0[cat]:02d}{j+1:05d}", "@", **BD)
            s.v(f"B{r}", jan("49" + f"{rnd.randint(0, 9999999999):010d}"), "@", **BD)
            s.v(f"C{r}", mk, **BD); s.v(f"D{r}", nm, **BD)
            s.v(f"E{r}", price, "#,##0", **BD)
            s.v(f"F{r}", disc, "0%", align="center", **BD)
            s.fx(f"G{r}", f"=ROUNDDOWN(E{r}*(1-F{r}),-1)", sale, "#,##0", **BD)
            s.v(f"H{r}", stock, align="center", **BD)
            if stock:
                s.v(f"I{r}", None, **BD)
            elif rnd.random() < 0.5:
                s.v(f"I{r}", dt.date(2025, 11, 1) + dt.timedelta(days=rnd.randint(5, 60)), "yyyy/m/d", align="center", **BD)
            else:
                s.v(f"I{r}", "未定", align="center", **BD)
            s.v(f"J{r}", "廃番" if discontinued else None, **BD)
            if discontinued:
                s.row(r, hidden=True)
            else:
                n_active += 1
            r += 1
        last = r - 1
        counts[cat] = (len(its), last, n_active)
        bk.tables.append({"sheet": cat, "range": f"A3:J{last}", "header_rows": [3], "columns": hdr, "data_rows": len(its),
                          "title": f"商品マスタ（{cat}）", "route": "DB", "keys": ["商品コード"],
                          "note": "union with other category sheets; hidden rows = discontinued"})
        bk.regions.append({"sheet": cat, "range": "A1:G1", "kind": "title + update date", "route": "JSON metadata"})
    summary.col("A", "A", 14); summary.col("B", "C", 12)
    summary.v("A1", "商品マスタ 一覧", bold=True, size=14)
    summary.v("A3", "カテゴリ", **H); summary.v("B3", "登録件数", **H); summary.v("C3", "廃番除く", **H)
    for i, cat in enumerate(cats):
        n, last, act = counts[cat]
        summary.v(f"A{4+i}", cat, **BD)
        summary.fx(f"B{4+i}", f"=COUNTA({cat}!A4:A{last})", n, "0", **BD)
        summary.fx(f"C{4+i}", f'=B{4+i}-COUNTIF({cat}!J4:J{last},"廃番")', act, "0", **BD)
    summary.v("A7", "合計", bold=True, **BD)
    summary.fx("B7", "=SUM(B4:B6)", sum(v[0] for v in counts.values()), "0", bold=True, **BD)
    summary.fx("C7", "=SUM(C4:C6)", sum(v[2] for v in counts.values()), "0", bold=True, **BD)
    summary.v("A9", "※価格はすべて税込。販売価格は10円未満切捨て。")
    old.col("A", "C", 14)
    for i, h in enumerate(["商品コード", "旧定価", "改定日"]):
        old.v(f"{'ABC'[i]}1", h, bold=True)
    old.v("A2", "0100001", "@"); old.v("B2", 36800, "#,##0"); old.v("C2", dt.date(2025, 4, 1), "yyyy/m/d")
    old.v("A3", "0200003", "@"); old.v("B3", 112000, "#,##0"); old.v("C3", dt.date(2025, 4, 1), "yyyy/m/d")
    bk.tables += [
        {"sheet": "一覧表紙", "range": "A3:C7", "header_rows": [3], "columns": ["カテゴリ", "登録件数", "廃番除く"], "data_rows": 3,
         "total_row": 7, "title": "商品マスタ 一覧", "route": "DB (derived)"},
        {"sheet": "旧価格", "range": "A1:C3", "header_rows": [1], "columns": ["商品コード", "旧定価", "改定日"], "data_rows": 2,
         "title": None, "route": "ignore (hidden, historical)"}]
    bk.regions.append({"sheet": "一覧表紙", "range": "A9", "kind": "note (prices incl. tax, rounding)", "route": "Rules"})
    bk.relations += [{"target": f"{c}!G (each row)", "sources": [f"{c}!E", f"{c}!F"], "meaning": "sale price = list x (1-discount), floor to 10"} for c in cats]
    bk.relations += [{"target": "一覧表紙!B4:C6", "sources": [f"{c}!A/J" for c in cats], "meaning": "row counts per category sheet"}]
    bk.save()


ALL = [b1, b2, b3, b4, b5]
