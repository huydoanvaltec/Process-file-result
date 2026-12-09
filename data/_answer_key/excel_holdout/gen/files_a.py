import datetime as dt
import os
from decimal import Decimal
import xlsxwriter
from lib import Book, Err, D, rdown, text_png, TMP_DIR

H = dict(bold=True, bg="#D9E1F2", border=1, align="center", valign="vcenter", wrap=True)
B = dict(border=1, valign="top", wrap=True)
BC = dict(border=1, valign="top", align="center", wrap=True)


# ------------------------------------------------------------------ A1
def a1():
    bk = Book("A1_歯科医院_受付FAQ.xlsx", "A", 1, "RAG",
              ["1 sheet", "1 table from A1", "1 header row", "dates", "long wrapped text"],
              "Simple Q/A table. Answers are long multi-sentence cells with wrap; row height varies. "
              "Tools must keep each Q with its A (one row = one chunk).")
    s = bk.sheet("FAQ")
    hdr = ["No", "分類", "質問", "回答", "最終更新日"]
    for i, h in enumerate(hdr):
        s.v(f"{'ABCDE'[i]}1", h, **H)
    for c, w in zip("ABCDE", [6, 12, 38, 70, 13]):
        s.col(c, c, w)
    qa = [
        ("予約", "初めての受診ですが予約は必要ですか。", "初診の方も原則として予約制です。お電話またはWeb予約からお申し込みください。急な痛みや腫れがある場合は、当日でも受付時間内にお電話いただければ可能な範囲で対応します。", dt.date(2025, 4, 1)),
        ("予約", "予約の変更・キャンセルはいつまでにすればよいですか。", "前日の診療終了時刻までにご連絡ください。当日のキャンセルが続く場合、次回以降のご予約をお受けできないことがあります。", dt.date(2025, 4, 1)),
        ("予約", "Web予約で希望の時間が空いていません。", "Web予約の枠は全体の約半分です。表示がない時間でもお電話でお取りできる場合があります。", dt.date(2025, 6, 12)),
        ("受付", "保険証を忘れた場合はどうなりますか。", "当日は一旦自費でお支払いいただき、同じ月内に保険証（またはマイナ保険証）をお持ちいただければ差額を返金します。月をまたぐと返金できませんのでご注意ください。", dt.date(2025, 2, 3)),
        ("受付", "マイナ保険証は使えますか。", "使えます。受付の顔認証付きカードリーダーをご利用ください。読み取りができない場合は資格確認書をご提示ください。", dt.date(2025, 9, 1)),
        ("受付", "子どもだけで受診できますか。", "中学生以上で保護者の同意書がある場合は可能です。小学生以下は保護者の付き添いをお願いします。", dt.date(2024, 11, 20)),
        ("診療", "治療中に痛みが出たらどうすればよいですか。", "我慢せず左手を挙げて合図してください。麻酔の追加や休憩をとります。", dt.date(2024, 11, 20)),
        ("診療", "妊娠中でも治療を受けられますか。", "安定期（おおむね妊娠5〜7か月）であれば多くの治療が可能です。問診票に妊娠週数を必ずご記入ください。レントゲンは防護エプロンを使用します。", dt.date(2025, 1, 15)),
        ("診療", "ホワイトニングは保険が使えますか。", "ホワイトニングは自費診療です。料金は院内掲示の自費料金表をご確認ください。", dt.date(2025, 3, 10)),
        ("会計", "支払いにクレジットカードは使えますか。", "自費診療のみクレジットカードと電子マネーがご利用いただけます。保険診療の窓口負担は現金またはコード決済でお願いします。", dt.date(2025, 7, 1)),
        ("会計", "領収書を再発行してもらえますか。", "領収書の再発行はできません。代わりに「支払証明書」を発行します（1通につき手数料がかかります）。", dt.date(2025, 7, 1)),
        ("会計", "医療費控除の明細書は出してもらえますか。", "受付で1年分の診療明細書をまとめて印刷できます。お渡しまで3営業日ほどいただきます。", dt.date(2025, 1, 15)),
        ("その他", "駐車場はありますか。", "医院裏に3台分あります。満車の場合は近隣のコインパーキングをご利用ください。駐車券の補助はありません。", dt.date(2024, 8, 5)),
        ("その他", "車いすで受診できますか。", "入口はスロープ対応で、診療台へは介助して移乗します。来院前にお電話でお知らせください。", dt.date(2024, 8, 5)),
        ("その他", "訪問歯科診療はしていますか。", "医院から半径16km以内のご自宅・施設に伺います。事前に担当歯科衛生士がお電話で状況を確認します。", dt.date(2025, 5, 20)),
        ("その他", "歯科検診の結果用紙を学校に出したいのですが。", "学校から配布された用紙をお持ちください。治療完了後に記入してお返しします。", dt.date(2025, 5, 20)),
    ]
    for i, (cat, q, a, d) in enumerate(qa):
        r = i + 2
        s.v(f"A{r}", i + 1, align="center", valign="top", border=1)
        s.v(f"B{r}", cat, **B)
        s.v(f"C{r}", q, **B)
        s.v(f"D{r}", a, **B)
        s.v(f"E{r}", d, "yyyy/m/d", **BC)
    n = len(qa)
    bk.tables.append({"sheet": "FAQ", "range": f"A1:E{n+1}", "header_rows": [1],
                      "columns": hdr, "data_rows": n, "title": None, "route": "RAG",
                      "note": "one row = one Q/A chunk; 分類 and 最終更新日 are metadata"})
    bk.save()


# ------------------------------------------------------------------ A2
def a2():
    bk = Book("A2_訪問介護_業務手順書.xlsx", "A", 2, "RAG (表紙 header facts: JSON)",
              ["several sheets", "hidden sheet", "header not on row 1", "era date (built-in format 58)",
               "dates stored as text", "full-width digits", "time values", "datetime values",
               "leading zeros (text codes)", "bool", "hidden rows", "cross-sheet formulas"],
              "表紙 sheet has label/value pairs and cross-sheet COUNTA/COUNTIF/SUM. 手順一覧 header is on row 4. "
              "改訂日 column mixes real dates and text dates in several notations (full-width, R7.x.x). "
              "Two retired procedures are on hidden rows but still counted by the formulas on 表紙. "
              "改訂履歴 sheet is hidden.")
    cov = bk.sheet("表紙")
    st = bk.sheet("手順一覧")
    hist = bk.sheet("改訂履歴", "hidden")
    cov.col("A", "A", 20)
    cov.col("B", "B", 40)
    cov.v("A1", "訪問介護 業務手順書", bold=True, size=16)
    rows = [
        ("事業所名", "ひだまり訪問介護ステーション北杜", None),
        ("版数", "第３版", None),
        ("作成日", dt.date(2025, 4, 1), 58),
        ("改訂日", "令和7年10月1日", None),
    ]
    for i, (k, v, nf) in enumerate(rows):
        cov.v(f"A{i+3}", k, bold=True)
        cov.v(f"B{i+3}", v, nf, align="left")
    # procedures
    st.v("A1", "訪問介護 手順一覧", bold=True, size=14)
    st.v("A2", "※廃止した手順は行を非表示にしています。所要時間は1回あたりの目安。")
    hdr = ["手順No", "区分", "作業名", "手順内容", "開始目安時刻", "所要時間", "担当資格", "2名対応", "改訂日", "備考"]
    widths = [8, 10, 18, 52, 12, 10, 14, 9, 14, 30]
    for i, (h, w) in enumerate(zip(hdr, widths)):
        c = "ABCDEFGHIJ"[i]
        st.v(f"{c}4", h, **H)
        st.col(c, c, w)
    T = dt.time
    procs = [
        ("001", "共通", "訪問前準備", "利用者情報・前回記録を確認し、必要物品（手袋・エプロン・記録用端末）を準備する。", T(8, 30), T(0, 10), "全職員", False, dt.date(2025, 4, 1), ""),
        ("002", "共通", "到着時の確認", "挨拶後、顔色・表情・室温を確認する。体温を測定し記録する。", T(9, 0), T(0, 5), "全職員", False, dt.date(2025, 4, 1), "体温３７．５℃以上はサ責へ連絡"),
        ("003", "身体介護", "排せつ介助", "トイレ誘導またはおむつ交換を行う。皮膚の発赤・ただれの有無を確認する。", T(9, 5), T(0, 20), "初任者研修以上", False, "2025年4月1日", ""),
        ("004", "身体介護", "入浴介助（一般浴）", "湯温を確認（目安４０℃）し、浴室・脱衣室の温度差を少なくする。入浴前後に血圧を測る。", T(10, 0), T(0, 45), "初任者研修以上", True, "R7.6.1", "血圧が基準外の場合は清拭に変更"),
        ("005", "身体介護", "清拭", "蒸しタオルで顔・上肢・背部・下肢の順に拭き、すぐに乾いたタオルで水分を取る。", T(10, 0), T(0, 30), "初任者研修以上", False, dt.date(2025, 4, 1), ""),
        ("006", "身体介護", "移乗介助", "ベッドから車いすへの移乗。ブレーキ・フットレストを確認してから実施する。", T(10, 45), T(0, 10), "初任者研修以上", True, dt.date(2025, 6, 1), "スライディングボード使用可"),
        ("007", "身体介護", "食事介助", "姿勢を整え、一口量を少なくする。むせ込みがあれば中止し記録する。", T(12, 0), T(0, 30), "初任者研修以上", False, dt.date(2025, 4, 1), ""),
        ("008", "身体介護", "服薬確認", "お薬カレンダーで日付と時間帯を確認し、服薬を見守る。介護職は薬の仕分けをしない。", T(12, 30), T(0, 5), "全職員", False, "２０２５／１０／１", "看護師の指示がある場合のみ点眼補助可"),
        ("009", "身体介護", "口腔ケア（旧）", "旧手順。新手順No.010に統合。", T(12, 35), T(0, 10), "全職員", False, dt.date(2024, 4, 1), "廃止"),
        ("010", "身体介護", "口腔ケア", "うがいまたはスポンジブラシで口腔内を清拭する。入れ歯は外して洗浄する。", T(12, 35), T(0, 10), "全職員", False, dt.date(2025, 4, 1), ""),
        ("011", "生活援助", "掃除", "居室・トイレ・台所の掃除。利用者の私物は動かす前に声をかける。", T(14, 0), T(0, 30), "全職員", False, dt.date(2025, 4, 1), "大掃除・窓拭きは対象外"),
        ("012", "生活援助", "洗濯", "洗濯機で洗い、干す・取り込む・たたむ。乾燥機の利用は利用者の希望による。", T(14, 30), T(0, 20), "全職員", False, dt.date(2025, 4, 1), ""),
        ("013", "生活援助", "調理", "献立に沿って１食分を調理する。塩分制限のある利用者は計量スプーンを使用する。", T(16, 0), T(0, 40), "全職員", False, "2025年10月1日", "家族分の調理は対象外"),
        ("014", "生活援助", "買い物代行", "預かり金は封筒に金額を記入し、レシートと釣り銭を利用者と一緒に確認する。", T(15, 0), T(0, 30), "全職員", False, dt.date(2025, 4, 1), ""),
        ("015", "生活援助", "布団干し（旧）", "旧手順。転倒リスクのため実施しない。", T(15, 30), T(0, 15), "全職員", False, dt.date(2024, 4, 1), "廃止"),
        ("016", "共通", "記録", "サービス内容・バイタル・特記事項を端末に入力する。手書きの場合は黒ボールペンで記入する。", T(17, 0), T(0, 10), "全職員", False, dt.date(2025, 4, 1), ""),
        ("017", "共通", "緊急時対応", "意識がない・呼吸がおかしい場合は１１９番通報し、サービス提供責任者へ連絡する。", T(9, 0), T(0, 15), "全職員", True, "R7.10.1", "AED設置場所を事前確認"),
        ("018", "共通", "事故・ヒヤリハット報告", "当日中に報告書を作成し提出する。家族への連絡はサービス提供責任者が行う。", T(17, 10), T(0, 15), "全職員", False, dt.date(2025, 4, 1), ""),
    ]
    first = 5
    for i, p in enumerate(procs):
        r = first + i
        no, kubun, name, body, start, dur, qual, two, rev, note = p
        st.v(f"A{r}", no, "@", **BC)
        st.v(f"B{r}", kubun, **B)
        st.v(f"C{r}", name, **B)
        st.v(f"D{r}", body, **B)
        st.v(f"E{r}", start, "h:mm", **BC)
        st.v(f"F{r}", dur, "h:mm", **BC)
        st.v(f"G{r}", qual, **B)
        st.v(f"H{r}", two, **BC)
        if isinstance(rev, str):
            st.v(f"I{r}", rev, **BC)
        else:
            st.v(f"I{r}", rev, "yyyy/m/d", **BC)
        if note:
            st.v(f"J{r}", note, **B)
        else:
            st.v(f"J{r}", None, **B)
        if note == "廃止":
            st.row(r, hidden=True)
    last = first + len(procs) - 1
    st.set_print_titles(4, 4)
    st.ws.set_landscape()
    st.ws.fit_to_pages(1, 0)
    # cover formulas
    nproc = len(procs)
    ntwo = sum(1 for p in procs if p[7])
    tot = sum((p[5].hour * 60 + p[5].minute) for p in procs)
    cov.v("A7", "掲載手順数", bold=True)
    cov.fx("B7", f"=COUNTA(手順一覧!C{first}:C40)", nproc, "0", align="left")
    cov.v("A8", "うち2名対応", bold=True)
    cov.fx("B8", f"=COUNTIF(手順一覧!H{first}:H40,TRUE)", ntwo, "0", align="left")
    cov.v("A9", "標準所要時間合計", bold=True)
    cov.fx("B9", f"=SUM(手順一覧!F{first}:F40)", dt.time(tot // 60, tot % 60), "h:mm", align="left")
    cov.v("A11", "※本書は事業所内での研修・業務用です。手順の変更はサービス提供責任者の承認を得てください。")
    # history (hidden)
    hist.col("A", "A", 6); hist.col("B", "B", 18); hist.col("C", "C", 12); hist.col("D", "D", 60)
    for i, h in enumerate(["版", "改訂日時", "改訂者", "内容"]):
        hist.v(f"{'ABCD'[i]}1", h, **H)
    hl = [(1, dt.datetime(2023, 4, 1, 9, 0), "佐野", "初版作成"),
          (2, dt.datetime(2024, 4, 1, 13, 30), "佐野", "口腔ケア・布団干しの手順を見直し（旧手順は非表示化）"),
          (3, dt.datetime(2025, 10, 1, 10, 15), "大川", "服薬確認・調理・緊急時対応の記述を改訂")]
    for i, (v, t, who, what) in enumerate(hl):
        r = i + 2
        hist.v(f"A{r}", v)
        hist.v(f"B{r}", t, "yyyy/m/d h:mm")
        hist.v(f"C{r}", who)
        hist.v(f"D{r}", what)
    bk.tables += [
        {"sheet": "手順一覧", "range": f"A4:J{last}", "header_rows": [4], "columns": hdr,
         "data_rows": len(procs), "data_rows_visible": len(procs) - 2, "title": "訪問介護 手順一覧 (A1)",
         "route": "RAG", "note": "rows with 備考=廃止 are hidden"},
        {"sheet": "改訂履歴", "range": "A1:D4", "header_rows": [1], "columns": ["版", "改訂日時", "改訂者", "内容"],
         "data_rows": 3, "title": None, "route": "RAG (hidden sheet)"},
    ]
    bk.regions += [
        {"sheet": "表紙", "range": "A1:B9", "kind": "header block (label/value pairs)", "route": "JSON"},
        {"sheet": "表紙", "range": "A11", "kind": "note text", "route": "RAG"},
        {"sheet": "手順一覧", "range": "A1:A2", "kind": "title + note", "route": "RAG"},
    ]
    bk.relations += [
        {"target": "表紙!B7", "sources": [f"手順一覧!C{first}:C40"], "meaning": "number of procedures incl. hidden retired rows"},
        {"target": "表紙!B8", "sources": [f"手順一覧!H{first}:H40"], "meaning": "count of procedures needing 2 staff"},
        {"target": "表紙!B9", "sources": [f"手順一覧!F{first}:F40"], "meaning": "sum of standard durations incl. hidden rows"},
    ]
    bk.save()


# ------------------------------------------------------------------ A3
def a3():
    bk = Book("A3_食品工場_衛生管理規程.xlsx", "A", 3, "RAG (表3 温度管理基準: Rules/DB)",
              ["merged cells", "multi-level header (2 rows)", "several tables in one sheet", "named range",
               "comments", "print titles", "header/footer"],
              "One sheet holds 3 tables with different headers. 章 is merged vertically over its articles; "
              "表2 has a 2-row header (頻度 → 日次/週次/月次) and ○ marks; 表3 is referenced by a named range and a MAX formula. "
              "Revision notes exist only in comments.")
    s = bk.sheet("衛生管理規程")
    g = bk.sheet("用語集")
    for c, w in zip("ABCDEF", [16, 9, 18, 62, 11, 11]):
        s.col(c, c, w)
    s.mg("A1:F1", "しらかば食品工業株式会社 第二工場 衛生管理規程", bold=True, size=16, align="center")
    s.mg("A2:F2", "制定 2023年4月1日 ／ 最終改訂 2025年9月1日 ／ 管理責任者：品質保証課長", align="right")
    # table 1
    s.v("A3", "表1 規程条文", bold=True)
    s.mg("A4:A5", "章", **H); s.mg("B4:B5", "条", **H); s.mg("C4:C5", "見出し", **H); s.mg("D4:D5", "条文", **H)
    s.mg("E4:F4", "適用区域", **H); s.v("E5", "製造区域", **H); s.v("F5", "包装区域", **H)
    arts = [
        ("第1章 総則", [
            ("第1条", "目的", "この規程は、第二工場で製造する食品の安全を確保するため、従業員が守るべき衛生管理の基準を定める。", "○", "○"),
            ("第2条", "適用範囲", "この規程は、第二工場に立ち入るすべての者（従業員、派遣社員、委託業者、来訪者）に適用する。", "○", "○"),
        ]),
        ("第2章 個人衛生", [
            ("第3条", "健康状態の申告", "従業員は始業前に健康チェック表へ記入する。下痢・嘔吐・発熱・手指の化膿創がある者は製造区域に入らない。", "○", "○"),
            ("第4条", "手洗い", "入室時、トイレ使用後、生肉・卵を扱った後は、所定の手順で30秒以上手洗いし、アルコールで消毒する。", "○", "○"),
            ("第5条", "服装", "所定の作業着・帽子・マスクを着用する。毛髪が帽子から出ないようにし、入室前に粘着ローラーをかける。", "○", "○"),
            ("第6条", "持込禁止物", "時計・指輪・ピアス等の装飾品、私物の携帯電話、ガラス製品は製造区域に持ち込まない。", "○", "－"),
        ]),
        ("第3章 施設・設備", [
            ("第7条", "清掃・消毒", "施設・設備の清掃・消毒は表2の頻度で行い、清掃記録表に記録する。", "○", "○"),
            ("第8条", "温度管理", "冷蔵・冷凍設備および加熱工程の温度は表3の基準で管理し、逸脱時は直ちに責任者へ報告する。", "○", "－"),
            ("第9条", "防虫・防鼠", "捕虫器の捕獲数を毎週記録し、月1回外部業者による点検を受ける。", "○", "○"),
        ]),
        ("第4章 記録・教育", [
            ("第10条", "記録の保存", "衛生管理に関する記録は、製造日から2年間保存する。", "○", "○"),
            ("第11条", "教育訓練", "新規入場者には入場前に衛生教育を行い、従業員には年2回以上の再教育を行う。", "○", "○"),
        ]),
    ]
    r = 6
    for ch, items in arts:
        n = len(items)
        if n > 1:
            s.mg(f"A{r}:A{r+n-1}", ch, border=1, valign="top", wrap=True, bold=True)
        else:
            s.v(f"A{r}", ch, border=1, valign="top", wrap=True, bold=True)
        for it in items:
            s.v(f"B{r}", it[0], **BC); s.v(f"C{r}", it[1], **B); s.v(f"D{r}", it[2], **B)
            s.v(f"E{r}", it[3], **BC); s.v(f"F{r}", it[4], **BC)
            r += 1
    t1_last = r - 1
    s.comment("D9", "2025/9/1改訂：手洗い時間を20秒以上→30秒以上に変更", "品質保証課")
    s.comment("D13", "冷凍庫No.3は2025年度中に更新予定。更新までは1日3回記録。", "品質保証課")
    # table 2
    r += 1
    t2_title = r
    s.v(f"A{r}", "表2 清掃・消毒頻度表", bold=True)
    h1, h2 = r + 1, r + 2
    s.mg(f"A{h1}:A{h2}", "エリア", **H); s.mg(f"B{h1}:C{h2}", "対象", **H)
    s.mg(f"D{h1}:D{h2}", "方法・使用薬剤", **H)
    s.mg(f"E{h1}:F{h1}", "頻度", **H); s.v(f"E{h2}", "日次", **H); s.v(f"F{h2}", "週次", **H)
    clean = [
        ("製造室", "床・排水溝", "中性洗剤で洗浄後、次亜塩素酸ナトリウム200ppmで消毒", "○", ""),
        ("製造室", "作業台・まな板", "洗剤洗浄→すすぎ→アルコール噴霧", "○", ""),
        ("製造室", "壁・天井", "中性洗剤で拭き取り", "", "○"),
        ("包装室", "包装機", "分解できる部品を外して洗浄・乾燥", "○", ""),
        ("包装室", "床", "中性洗剤で洗浄", "○", ""),
        ("冷蔵庫", "庫内・棚", "アルコール拭き取り", "", "○"),
        ("トイレ", "便器・手洗い器・ドアノブ", "次亜塩素酸ナトリウム200ppmで拭き取り", "○", ""),
    ]
    r = h2 + 1
    t2_first = r
    for a, b, m, d, w in clean:
        s.v(f"A{r}", a, **B)
        s.mg(f"B{r}:C{r}", b, **B)
        s.v(f"D{r}", m, **B)
        s.v(f"E{r}", d or None, **BC)
        s.v(f"F{r}", w or None, **BC)
        r += 1
    t2_last = r - 1
    # table 3
    r += 1
    t3_title = r
    s.v(f"A{r}", "表3 温度管理基準", bold=True)
    hr = r + 1
    for i, h in enumerate(["区分", "下限(℃)", "上限(℃)", "記録頻度・逸脱時の措置"]):
        c = "ABCD"[i]
        if c == "D":
            s.mg(f"D{hr}:F{hr}", h, **H)
        else:
            s.v(f"{c}{hr}", h, **H)
    temps = [("冷蔵庫", 0, 10, "1日2回（始業時・終業時）。上限超過時は製品を隔離し責任者判断"),
             ("冷凍庫", -25, -18, "1日2回。-15℃を超えた場合は製品を廃棄検討"),
             ("加熱工程（中心温度）", 75, 95, "ロットごと。75℃・1分未満の場合は再加熱"),
             ("冷却工程（30分後）", 0, 20, "ロットごと。基準外は原因を記録"),
             ("包装室（室温）", 15, 25, "1日2回"),
             ("原料受入（冷蔵品）", 0, 10, "受入ごと。10℃超は受入拒否")]
    r = hr + 1
    t3_first = r
    for k, lo, hi, m in temps:
        s.v(f"A{r}", k, **B); s.v(f"B{r}", lo, "0", **BC); s.v(f"C{r}", hi, "0", **BC)
        s.mg(f"D{r}:F{r}", m, **B)
        r += 1
    t3_last = r - 1
    bk.name("温度基準", f"衛生管理規程!$A${t3_first}:$C${t3_last}", "表3 区分/下限/上限")
    bk.name("温度上限", f"衛生管理規程!$C${t3_first}:$C${t3_last}", "表3 上限列")
    s.v(f"A{r}", "上限の最大値", bold=True)
    s.fx(f"C{r}", "=MAX(温度上限)", max(t[2] for t in temps), "0", align="center", bold=True)
    s.fx(f"D{r}", f'=COUNTIF(温度上限,"<=10")&"区分が10℃以下で管理"', f"{sum(1 for t in temps if t[2] <= 10)}区分が10℃以下で管理")
    s.comment(f"B{t3_first+1}", "冷凍庫は-18℃以下（上限が-18）。逆に読まないこと。", "品質保証課")
    s.set_print_titles(1, 2)
    s.set_header_footer("&C&\"-,Bold\"衛生管理規程（社外秘）", "&L管理番号 QA-002&R&P / &N")
    # glossary
    g.col("A", "A", 18); g.col("B", "B", 20); g.col("C", "C", 70)
    for i, h in enumerate(["用語", "よみ", "説明"]):
        g.v(f"{'ABC'[i]}1", h, **H)
    terms = [("HACCP", "ハサップ", "危害要因を分析し、重要な工程を連続的に管理する衛生管理の手法。"),
             ("CCP", "シーシーピー", "重要管理点。加熱工程の中心温度など、危害を防ぐために必ず管理する工程。"),
             ("一般衛生管理", "いっぱんえいせいかんり", "清掃・手洗い・防虫など、HACCPの前提となる基本的な衛生管理。"),
             ("交差汚染", "こうさおせん", "生の原料から加熱済み食品などへ、手・器具を介して微生物が移ること。"),
             ("ppm", "ピーピーエム", "濃度の単位。200ppmは0.02%。"),
             ("逸脱", "いつだつ", "管理基準から外れた状態。記録と是正措置が必要。")]
    for i, (a, b, c) in enumerate(terms):
        g.v(f"A{i+2}", a, **B); g.v(f"B{i+2}", b, **B); g.v(f"C{i+2}", c, **B)
    g.comment("A6", "ppmの換算例は教育資料p.12参照", "品質保証課")
    bk.tables += [
        {"sheet": "衛生管理規程", "range": f"A4:F{t1_last}", "header_rows": [4, 5],
         "columns": ["章", "条", "見出し", "条文", "適用区域/製造区域", "適用区域/包装区域"],
         "data_rows": t1_last - 5, "title": "表1 規程条文", "route": "RAG",
         "note": "章 merged vertically; each article row inherits the chapter"},
        {"sheet": "衛生管理規程", "range": f"A{h1}:F{t2_last}", "header_rows": [h1, h2],
         "columns": ["エリア", "対象", "方法・使用薬剤", "頻度/日次", "頻度/週次"],
         "data_rows": t2_last - h2, "title": "表2 清掃・消毒頻度表", "route": "RAG/Rules",
         "note": "対象 merged B:C; ○ = applies, blank = not"},
        {"sheet": "衛生管理規程", "range": f"A{hr}:F{t3_last}", "header_rows": [hr],
         "columns": ["区分", "下限(℃)", "上限(℃)", "記録頻度・逸脱時の措置"],
         "data_rows": t3_last - hr, "title": "表3 温度管理基準", "route": "Rules/DB",
         "note": "named ranges 温度基準 / 温度上限"},
        {"sheet": "用語集", "range": "A1:C7", "header_rows": [1], "columns": ["用語", "よみ", "説明"],
         "data_rows": 6, "title": None, "route": "RAG"},
    ]
    bk.regions += [
        {"sheet": "衛生管理規程", "range": "A1:F2", "kind": "document title + revision line", "route": "RAG (metadata)"},
        {"sheet": "衛生管理規程", "range": f"A{t3_last+1}:F{t3_last+1}", "kind": "summary formulas under 表3", "route": "Rules"},
    ]
    bk.relations += [
        {"target": f"衛生管理規程!C{t3_last+1}", "sources": ["温度上限"], "meaning": "max of upper limits"},
        {"target": f"衛生管理規程!D{t3_last+1}", "sources": ["温度上限"], "meaning": "count of 区分 with upper limit <=10"},
        {"target": "衛生管理規程!D12 (第7条)", "sources": ["表2"], "meaning": "text reference to table 2"},
        {"target": "衛生管理規程!D13 (第8条)", "sources": ["表3"], "meaning": "text reference to table 3"},
    ]
    bk.save()


# ------------------------------------------------------------------ A4
def a4():
    bk = Book("A4_賃貸マンション_入居のしおり.xlsx", "A", 4, "RAG (outside print area: ignore/internal)",
              ["方眼紙 grid layout", "everything merged", "tables side by side on the same rows (with blank column)",
               "content only in text box", "image containing text", "data outside the print area",
               "hyperlink", "formulas inside merged cells", "print area"],
              "Grid-paper sheet: ~2.6-wide columns, every paragraph and table cell is a merged block. "
              "Two tables share rows 14-20 separated by one blank column. Parking rules exist only inside a PNG image; "
              "the leak/emergency note exists only in a text box. An internal key-number memo sits outside the print area "
              "(must not reach residents). 設備一覧 is also grid-merged and has date formulas in merged cells.")
    s = bk.sheet("入居のしおり")
    e = bk.sheet("設備一覧")
    s.col("A", "AZ", 2.6)
    s.mg("B2:AG3", "グランシエル若葉台 入居のしおり", bold=True, size=18, align="center", valign="vcenter")
    s.mg("B5:AG5", "管理会社：若葉台住環境サービス株式会社　〒000-0000 若葉台市中央1-2-3　TEL 000-111-2222", align="center")
    para = dict(wrap=True, valign="top")
    s.mg("B7:AG7", "1. ゴミの出し方", bold=True, bg="#E2EFDA")
    s.mg("B8:AG11", "ゴミは収集日の朝8時30分までに、1階東側のゴミ置場へ出してください。前日の夜に出すことはできません。"
                    "分別は若葉台市のルールに従い、指定袋を使用してください。粗大ゴミは市の受付センターに申し込み、"
                    "収集日当日の朝に出してください。", **para)
    # side by side tables rows 13-20
    s.mg("B13:P13", "ゴミ収集日", bold=True, align="center", bg="#FFF2CC", border=1)
    s.mg("R13:AG13", "緊急連絡先", bold=True, align="center", bg="#FFF2CC", border=1)
    for rng, h in [("B14:G14", "種別"), ("H14:L14", "曜日"), ("M14:P14", "時間"),
                   ("R14:W14", "区分"), ("X14:AC14", "連絡先"), ("AD14:AG14", "受付時間")]:
        s.mg(rng, h, **H)
    garbage = [("燃やすゴミ", "月・木", "8:30まで"), ("燃やさないゴミ", "第2水曜", "8:30まで"),
               ("資源（缶・びん）", "火", "8:30まで"), ("資源（紙）", "金", "8:30まで"),
               ("ペットボトル", "第1・3水曜", "8:30まで"), ("粗大ゴミ", "申込制", "受付後に案内")]
    contacts = [("管理会社", "000-111-2222", "9:00〜18:00"), ("夜間・休日窓口", "000-111-9999", "24時間"),
                ("水道", "000-222-3333", "24時間"), ("ガス", "000-333-4444", "24時間"),
                ("電気", "000-444-5555", "24時間"), ("鍵の紛失", "000-555-6666", "24時間")]
    cell = dict(border=1, valign="vcenter")
    for i in range(6):
        r = 15 + i
        s.mg(f"B{r}:G{r}", garbage[i][0], **cell); s.mg(f"H{r}:L{r}", garbage[i][1], align="center", **cell)
        s.mg(f"M{r}:P{r}", garbage[i][2], align="center", **cell)
        s.mg(f"R{r}:W{r}", contacts[i][0], **cell); s.mg(f"X{r}:AC{r}", contacts[i][1], align="center", **cell)
        s.mg(f"AD{r}:AG{r}", contacts[i][2], align="center", **cell)
    s.mg("B22:AG22", "2. 共用部の利用", bold=True, bg="#E2EFDA")
    s.mg("B23:AG27", "廊下・階段・バルコニーは避難経路です。私物（自転車・植木鉢・物置など）を置かないでください。"
                     "エントランスのオートロックは、入居時にお渡しする非接触キーで解錠します。宅配ボックスは48時間以内に"
                     "受け取ってください。共用部での喫煙は禁止です。", **para)
    s.mg("B29:AG29", "3. 駐輪場・駐車場", bold=True, bg="#E2EFDA")
    png = os.path.join(TMP_DIR, "a4_parking.png")
    text_png(png, ["駐輪場・駐車場のルール", "・駐輪シールのない自転車は撤去します", "・駐車場は契約区画のみ利用可",
                   "・来客用駐車場は最大3時間まで", "・洗車・オイル交換は禁止"], size=(560, 260), fsize=24)
    s.image("B30", png, "駐輪場・駐車場のルール / ・駐輪シールのない自転車は撤去します / ・駐車場は契約区画のみ利用可 / "
                        "・来客用駐車場は最大3時間まで / ・洗車・オイル交換は禁止", scale=0.8, desc="駐輪場ルール")
    tb = ("【重要】水漏れ・漏電に気づいたら\n1. 元栓・ブレーカーを切る\n2. 夜間・休日窓口（000-111-9999）へ連絡\n"
          "3. 下の階への被害は入居者の保険で対応する場合があります")
    s.textbox("S30", tb, {"width": 300, "height": 150, "fill": {"color": "#FFE5E5"},
                          "line": {"color": "#C00000", "width": 1.5}})
    s.mg("B41:AG41", "4. 退去の手続き", bold=True, bg="#E2EFDA")
    s.mg("B42:AG45", "退去する場合は、退去日の1か月前までに管理会社へ書面で通知してください。退去立会いでは、"
                     "鍵（非接触キー含む）をすべて返却していただきます。原状回復の費用負担は国のガイドラインと"
                     "契約書の特約に基づいて算定します。", **para)
    s.link("B47", "https://example.jp/wakabadai/residents", "入居者専用ページ（各種申請書のダウンロード）")
    s.mg("B49:AG49", "発行日", align="right")
    s.mg("B50:AG50", "令和7年4月1日（第2版）", align="right")
    s.set_print_area("A1:AH52")
    s.ws.fit_to_pages(1, 0)
    # outside print area: internal memo
    s.mg("AL2:AT2", "管理メモ（社内用・印刷範囲外）", bold=True, bg="#FCE4D6")
    for rng, h in [("AL3:AN3", "部屋"), ("AO3:AQ3", "鍵番号"), ("AR3:AT3", "保管")]:
        s.mg(rng, h, **H)
    keys = [("101", "K-0457", "金庫A"), ("102", "K-0458", "金庫A"), ("201", "K-0512", "金庫B"), ("202", "K-0513", "金庫B")]
    for i, (a, b, c) in enumerate(keys):
        r = 4 + i
        s.mg(f"AL{r}:AN{r}", a, **cell); s.mg(f"AO{r}:AQ{r}", b, **cell); s.mg(f"AR{r}:AT{r}", c, **cell)
    # equipment sheet (grid)
    e.col("A", "AH", 2.6)
    e.mg("B2:AF2", "共用設備一覧（点検予定）", bold=True, size=14)
    cols = [("B", "H", "設備"), ("I", "P", "メーカー・型番"), ("Q", "U", "設置日"), ("V", "Y", "点検周期"), ("Z", "AF", "次回点検日")]
    for a, b, h in cols:
        e.mg(f"{a}4:{b}4", h, **H)
    eq = [("エレベーター", "架空昇降機 EV-600", dt.date(2021, 3, 15), 1),
          ("自動火災報知設備", "SF-2000R", dt.date(2021, 3, 1), 1),
          ("給水ポンプ", "WP-50A", dt.date(2021, 2, 20), 1),
          ("機械式駐車場", "PK-12", dt.date(2021, 3, 10), 1),
          ("防犯カメラ", "CAM-4K x8", dt.date(2023, 9, 1), 2)]
    for i, (n, m, d, y) in enumerate(eq):
        r = 5 + i
        e.mg(f"B{r}:H{r}", n, **cell); e.mg(f"I{r}:P{r}", m, **cell)
        e.mg(f"Q{r}:U{r}", d, "yyyy/m/d", align="center", **cell)
        e.mg(f"V{r}:Y{r}", y, None, align="center", **cell)
        e.cells[f"V{r}"]["note"] = "years"
        nd = dt.date(d.year + y, d.month, d.day)
        e.mg(f"Z{r}:AF{r}", nd, "yyyy/m/d", formula=f"=DATE(YEAR(Q{r})+V{r},MONTH(Q{r}),DAY(Q{r}))",
             align="center", **cell)
    e.mg("B11:AF12", "※点検周期の単位は「年」。点検日は管理会社から掲示でお知らせします。", wrap=True, valign="top")
    e.set_print_area("A1:AG13")
    bk.tables += [
        {"sheet": "入居のしおり", "range": "B13:P20", "header_rows": [14], "title": "ゴミ収集日 (B13)",
         "columns": ["種別", "曜日", "時間"], "data_rows": 6, "route": "RAG/DB",
         "note": "each logical cell is a merged block (B:G, H:L, M:P)"},
        {"sheet": "入居のしおり", "range": "R13:AG20", "header_rows": [14], "title": "緊急連絡先 (R13)",
         "columns": ["区分", "連絡先", "受付時間"], "data_rows": 6, "route": "RAG/DB",
         "note": "side by side with ゴミ収集日 on the same rows; column Q blank"},
        {"sheet": "入居のしおり", "range": "AL3:AT7", "header_rows": [3], "title": "管理メモ（社内用・印刷範囲外）(AL2)",
         "columns": ["部屋", "鍵番号", "保管"], "data_rows": 4, "route": "ignore (internal, outside print area)"},
        {"sheet": "設備一覧", "range": "B4:AF9", "header_rows": [4], "title": "共用設備一覧（点検予定）",
         "columns": ["設備", "メーカー・型番", "設置日", "点検周期", "次回点検日"], "data_rows": 5, "route": "DB",
         "note": "次回点検日 = DATE formula in merged cells"},
    ]
    bk.regions += [
        {"sheet": "入居のしおり", "range": "B2:AG5", "kind": "title + issuer", "route": "RAG"},
        {"sheet": "入居のしおり", "range": "B7:AG11", "kind": "section 1 heading + paragraph", "route": "RAG"},
        {"sheet": "入居のしおり", "range": "B22:AG27", "kind": "section 2 heading + paragraph", "route": "RAG"},
        {"sheet": "入居のしおり", "range": "B29 + image at B30", "kind": "section 3: content only in image", "route": "RAG (needs OCR)"},
        {"sheet": "入居のしおり", "range": "text box at S30", "kind": "emergency note only in text box", "route": "RAG"},
        {"sheet": "入居のしおり", "range": "B41:AG45", "kind": "section 4 heading + paragraph", "route": "RAG"},
        {"sheet": "入居のしおり", "range": "B47", "kind": "hyperlink", "route": "RAG"},
        {"sheet": "入居のしおり", "range": "B49:AG50", "kind": "issue date (text)", "route": "RAG metadata"},
        {"sheet": "設備一覧", "range": "B11:AF12", "kind": "note", "route": "RAG"},
    ]
    bk.relations += [{"target": f"設備一覧!Z{5+i}", "sources": [f"設備一覧!Q{5+i}", f"設備一覧!V{5+i}"],
                      "meaning": "next inspection = install date + cycle years"} for i in range(5)]
    bk.save()


# ------------------------------------------------------------------ A5 (English)
def a5():
    bk = Book("A5_Inn_Housekeeping_SOP.xlsx", "A", 2, "RAG", [
        "English", "several sheets", "hidden sheet", "header not on row 1", "hidden column", "bool",
        "time values", "dates stored as text", "formulas"],
        "English SOP. Checklist header on row 3, an internal code column is hidden, one review date is text. "
        "Old_v1 sheet is hidden and outdated (should not be mixed with current steps).", lang="en")
    H2 = dict(bold=True, bg="#DDEBF7", border=1, wrap=True, valign="vcenter")
    cv = bk.sheet("Cover")
    ck = bk.sheet("Checklist")
    old = bk.sheet("Old_v1", "hidden")
    cv.col("A", "A", 22); cv.col("B", "B", 44)
    cv.v("A1", "Guest Room Housekeeping - Standard Operating Procedure", bold=True, size=14)
    info = [("Property", "Seabreeze Hill Inn", None), ("Version", "2.1", "@"),
            ("Effective date", dt.date(2025, 5, 1), "yyyy-mm-dd"),
            ("Guest check-out time", dt.time(11, 0), "h:mm"),
            ("Rooms ready by", dt.time(15, 0), "h:mm")]
    for i, (k, v, nf) in enumerate(info):
        cv.v(f"A{i+3}", k, bold=True)
        cv.v(f"B{i+3}", v, nf, align="left")
    ck.col("A", "A", 6); ck.col("B", "B", 12); ck.col("C", "C", 34); ck.col("D", "D", 48)
    ck.col("E", "E", 10); ck.col("F", "F", 10); ck.col("G", "G", 12, hidden=True); ck.col("H", "H", 14)
    ck.v("A1", "Departure room checklist", bold=True, size=13)
    hdr = ["Step", "Area", "Task", "Standard", "Minutes", "Required", "Internal code", "Last reviewed"]
    for i, h in enumerate(hdr):
        ck.v(f"{'ABCDEFGH'[i]}3", h, **H2)
    steps = [
        ("Entry", "Knock, announce Housekeeping, prop door open", "Wait 10 seconds before entering", 1, True, "HK-01", dt.date(2025, 4, 10)),
        ("Bedroom", "Strip bed linen", "Check linen for stains; bag stained items separately", 4, True, "HK-02", dt.date(2025, 4, 10)),
        ("Bedroom", "Make bed", "Hospital corners, pillow opening away from door", 6, True, "HK-03", dt.date(2025, 4, 10)),
        ("Bedroom", "Dust surfaces", "Top to bottom, left to right", 4, True, "HK-04", "Mar 3, 2025"),
        ("Bathroom", "Clean toilet", "Use the red cloth only for toilets", 3, True, "HK-05", dt.date(2025, 4, 10)),
        ("Bathroom", "Clean shower and sink", "Remove hair from drains; polish fixtures", 6, True, "HK-06", dt.date(2025, 4, 10)),
        ("Bathroom", "Replace towels and amenities", "2 bath towels, 2 hand towels, 1 mat per guest room", 2, True, "HK-07", dt.date(2025, 4, 10)),
        ("Bedroom", "Restock minibar", "Record consumed items on the tablet", 2, False, "HK-08", dt.date(2025, 4, 10)),
        ("Bedroom", "Vacuum floor", "Include under the bed and behind the door", 5, True, "HK-09", dt.date(2025, 4, 10)),
        ("Exit", "Final check", "Lights off, curtains half open, A/C set to 24C", 2, True, "HK-10", dt.date(2025, 4, 10)),
        ("Exit", "Report lost and found", "Hand items to front desk within 1 hour", 1, False, "HK-11", dt.date(2025, 4, 10)),
    ]
    for i, (area, task, std, m, req, code, rev) in enumerate(steps):
        r = 4 + i
        ck.v(f"A{r}", i + 1, border=1, align="center")
        ck.v(f"B{r}", area, border=1); ck.v(f"C{r}", task, border=1, wrap=True)
        ck.v(f"D{r}", std, border=1, wrap=True); ck.v(f"E{r}", m, "0", border=1, align="center")
        ck.v(f"F{r}", req, border=1, align="center"); ck.v(f"G{r}", code, border=1)
        if isinstance(rev, str):
            ck.v(f"H{r}", rev, border=1)
        else:
            ck.v(f"H{r}", rev, "yyyy-mm-dd", border=1)
    last = 3 + len(steps)
    tr = last + 1
    ck.v(f"D{tr}", "Total minutes per room", bold=True, align="right")
    ck.fx(f"E{tr}", f"=SUM(E4:E{last})", sum(s[3] for s in steps), "0", bold=True, align="center")
    ck.v(f"D{tr+1}", "Required steps", bold=True, align="right")
    ck.fx(f"E{tr+1}", f"=COUNTIF(F4:F{last},TRUE)", sum(1 for s in steps if s[4]), "0", bold=True, align="center")
    ck.v(f"A{tr+3}", "Note: rooms with a Do Not Disturb sign are skipped and reported to the front desk at 14:00.")
    old.col("A", "C", 30)
    for i, h in enumerate(["Step", "Task", "Minutes"]):
        old.v(f"{'ABC'[i]}1", h, bold=True)
    olds = [("1", "Strip bed", 5), ("2", "Make bed", 8), ("3", "Clean bathroom", 12), ("4", "Vacuum", 6)]
    for i, (a, b, c) in enumerate(olds):
        old.v(f"A{i+2}", a); old.v(f"B{i+2}", b); old.v(f"C{i+2}", c)
    old.v("A7", "Superseded by version 2.1 - do not use.")
    bk.tables += [
        {"sheet": "Checklist", "range": f"A3:H{last}", "header_rows": [3], "columns": hdr, "data_rows": len(steps),
         "title": "Departure room checklist (A1)", "route": "RAG", "note": "column G hidden (internal)"},
        {"sheet": "Old_v1", "range": "A1:C5", "header_rows": [1], "columns": ["Step", "Task", "Minutes"], "data_rows": 4,
         "title": None, "route": "ignore (hidden, superseded)"},
    ]
    bk.regions += [
        {"sheet": "Cover", "range": "A1:B7", "kind": "title + key/value facts", "route": "RAG/JSON"},
        {"sheet": "Checklist", "range": f"D{tr}:E{tr+1}", "kind": "totals", "route": "Rules"},
        {"sheet": "Checklist", "range": f"A{tr+3}", "kind": "note", "route": "RAG"},
    ]
    bk.relations += [{"target": f"Checklist!E{tr}", "sources": [f"Checklist!E4:E{last}"], "meaning": "total minutes"},
                     {"target": f"Checklist!E{tr+1}", "sources": [f"Checklist!F4:F{last}"], "meaning": "count of required steps"}]
    bk.save()


ALL = [a1, a2, a3, a4, a5]
