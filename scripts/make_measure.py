import sys, random, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment

FONT = "Meiryo"
NAVY, TEAL, AMBER = "12355B", "1A8C80", "F2A541"
thin = Side(style="thin", color="BFBFBF")
B = Border(left=thin, right=thin, top=thin, bottom=thin)
HF = PatternFill("solid", fgColor=NAVY)
INPUT = PatternFill("solid", fgColor="FFF2CC")
LIGHT = PatternFill("solid", fgColor="EEF4F3")
f = lambda **k: Font(name=FONT, size=k.pop("size", 10), **k)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

DEPTS = ["総務", "営業", "経理", "人事", "企画", "製造", "開発", "その他"]
TASKS = ["メール作成", "文章作成・校正", "要約・議事録", "資料作成", "アイデア出し", "翻訳", "Excel・データ集計", "その他"]
FIRST, LAST = 6, 1005  # 記録 data rows


def hdr(ws, row, col, text):
    c = ws.cell(row, col, text)
    c.font = f(bold=True, color="FFFFFF"); c.fill = HF; c.border = B; c.alignment = CENTER
    return c


def build(out, sample):
    wb = Workbook()

    # ---------------- 使い方 ----------------
    ws = wb.active; ws.title = "使い方"; ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3; ws.column_dimensions["B"].width = 20; ws.column_dimensions["C"].width = 90
    ws["B2"] = "AI活用 効果測定シート"; ws["B2"].font = f(size=18, bold=True, color=NAVY)
    ws["B3"] = "社内AI導入スターターキット ｜ AIで節約できた時間を記録し、部署別・業務別・月別に自動で集計します"
    ws["B3"].font = f(size=10, color="595959")
    r = 5
    def section(t):
        nonlocal r
        for c in (2, 3): ws.cell(r, c).fill = HF
        ws.cell(r, 2, t).font = f(size=12, bold=True, color="FFFFFF"); r += 1
    def line(a, b):
        nonlocal r
        ws.cell(r, 2, a).font = f(bold=True); ws.cell(r, 2).alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(r, 3, b).font = f(); ws.cell(r, 3).alignment = Alignment(vertical="top", wrap_text=True)
        ws.row_dimensions[r].height = max(18, 15 * (b.count("\n") + 1 + len(b) // 62)); r += 1
    section("最初にやること（担当者向け・5分）")
    line("1. 設定シート", "黄色のセルを自社に合わせて書き換えます。\n・部署名（8つまで）　・業務の種類（8つまで）　・集計を始める月　・時間を金額に換算するための平均時給")
    line("2. 共有する", "Googleスプレッドシート、またはSharePoint・Teamsなどに置き、社員が書き込めるようにします。\nGoogleで使う場合は、Googleドライブにアップロードして「Googleスプレッドシートで開く」を選んでください。")
    if sample:
        line("3. サンプルを消す", "このファイルには、見本としてサンプルデータが入っています。\n使い始める前に、記録シートの6行目以降のデータ（黄色のセルの中身）を削除してください。")
    r += 1
    section("記録のしかた（社員向け・1回1分）")
    line("記録シート", "AIを使ったら、黄色のセルに1行記録します。\n・日付　・部署（リストから選択）　・業務の種類（リストから選択）\n・使ったプロンプトのNo（プロンプト集を使った場合。空欄でもOK）\n・節約できた時間（分）：AIを使わなかった場合と比べて、だいたい何分短くなったか\n・ひとことメモ：うまくいったコツや、困ったこと")
    line("記入例", "記録シートの3行目に記入例があります。")
    r += 1
    section("集計を見る")
    line("集計シート", "記録すると自動で更新されます。\n・全体の数字（記録件数、節約時間、金額換算）\n・上司への報告にそのまま使える一文\n・部署別、業務の種類別、月別の集計表とグラフ")
    line("金額換算について", "金額換算は「節約時間 × 設定シートの平均時給」で計算した目安です。実際の人件費削減額とは異なります。")
    r += 1
    n = ws.cell(r, 2, "※本シートは一般的な利用を想定したサンプルです。数値は自己申告に基づく目安であり、正確性を保証するものではありません。")
    n.font = f(size=9, color="7F7F7F"); ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)

    # ---------------- 設定 ----------------
    st = wb.create_sheet("設定"); st.sheet_view.showGridLines = False
    st["A1"] = "設定（黄色のセルを自社に合わせて書き換えてください）"; st["A1"].font = f(size=14, bold=True, color=NAVY)
    for col, w in zip("ABCDE", [22, 4, 22, 4, 30]): st.column_dimensions[col].width = w
    hdr(st, 4, 1, "部署名"); hdr(st, 4, 3, "業務の種類")
    for i in range(8):
        for col, vals in ((1, DEPTS), (3, TASKS)):
            c = st.cell(5 + i, col, vals[i]); c.fill = INPUT; c.border = B; c.font = f()
    hdr(st, 4, 5, "集計の設定")
    st["E5"] = "集計を始める月"; st["E5"].font = f(bold=True)
    st["E6"] = datetime.date(2026, 1, 1) if sample else datetime.date(2027, 1, 1)
    st["E6"].number_format = "yyyy年m月"; st["E6"].fill = INPUT; st["E6"].border = B; st["E6"].font = f()
    st["E6"].comment = Comment("月の初日（例：2027/1/1）を入力してください。ここから12か月分を月別に集計します。", "")
    st["E8"] = "平均時給（円）"; st["E8"].font = f(bold=True)
    st["E9"] = 2500; st["E9"].number_format = "#,##0"; st["E9"].fill = INPUT; st["E9"].border = B; st["E9"].font = f()
    st["E9"].comment = Comment("仮の値です（2,500円）。社員の平均的な時給（給与＋会社負担分の目安）に書き換えてください。金額換算に使います。", "")
    st["E10"] = "※仮の値です。自社の目安に書き換えてください"; st["E10"].font = f(size=9, color="7F7F7F")
    st["A14"] = "※部署名・業務の種類を書き換えると、記録シートの選択肢と集計シートに自動で反映されます。"
    st["A14"].font = f(size=9, color="595959")

    # ---------------- 記録 ----------------
    rc = wb.create_sheet("記録"); rc.sheet_view.showGridLines = False
    rc["A1"] = "AI活用の記録（AIを使ったら1行記録）"; rc["A1"].font = f(size=14, bold=True, color=NAVY)
    heads = ["日付", "部署", "業務の種類", "プロンプトNo\n（任意）", "節約できた時間\n（分）", "ひとことメモ（うまくいったコツ・困ったこと）"]
    widths = [13, 13, 18, 12, 14, 60]
    for i, (h, w) in enumerate(zip(heads, widths), start=1):
        rc.column_dimensions[rc.cell(1, i).column_letter].width = w
    ex = [datetime.date(2027, 1, 15), "営業", "メール作成", 1, 8, "相手との関係と要点を書くと、ほぼ修正なしで使えた"]
    for i, v in enumerate(ex, start=1):
        c = rc.cell(3, i, v)
        c.font = f(italic=True, color="7F7F7F"); c.border = B; c.alignment = LEFT if i == 6 else CENTER
    rc.cell(3, 1).number_format = "yyyy/m/d"
    rc["A2"] = "下の記入例（3行目・グレー）は集計されません。6行目から黄色のセルに記入してください。"
    rc["A2"].font = f(size=9, color="595959")
    for i, h in enumerate(heads, start=1): hdr(rc, 5, i, h)
    rc.row_dimensions[5].height = 34
    for r_ in range(FIRST, LAST + 1):
        for i in range(1, 7):
            c = rc.cell(r_, i); c.fill = INPUT; c.border = B; c.font = f()
            c.alignment = LEFT if i == 6 else CENTER
        rc.cell(r_, 1).number_format = "yyyy/m/d"
    rc.freeze_panes = "A6"
    rng = lambda col: f"{col}{FIRST}:{col}{LAST}"
    dv_dept = DataValidation(type="list", formula1="=設定!$A$5:$A$12", allow_blank=True, showErrorMessage=True,
                             errorTitle="部署", error="リストから選んでください（設定シートで変更できます）")
    dv_task = DataValidation(type="list", formula1="=設定!$C$5:$C$12", allow_blank=True, showErrorMessage=True,
                             errorTitle="業務の種類", error="リストから選んでください（設定シートで変更できます）")
    dv_date = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, showErrorMessage=True,
                             errorTitle="日付", error="日付を入力してください（例：2027/1/15）")
    dv_min = DataValidation(type="whole", operator="between", formula1="0", formula2="600", allow_blank=True, showErrorMessage=True,
                            errorTitle="節約できた時間", error="0〜600の整数（分）で入力してください")
    for dv, col in ((dv_dept, "B"), (dv_task, "C"), (dv_date, "A"), (dv_min, "E")):
        rc.add_data_validation(dv); dv.add(rng(col))

    if sample:
        random.seed(7)
        start = datetime.date(2026, 1, 5)
        memos = ["条件を細かく書くと修正が減った", "議事録の要約がとても楽になった", "数字の確認に時間がかかった", "",
                 "プロンプト集をそのまま使えた", "英文メールの下書きが早くなった", "", "表にしてと頼むと見やすい"]
        w_dept = [3, 5, 2, 2, 2, 1, 2, 1]
        task_min = {"メール作成": (5, 12), "文章作成・校正": (5, 15), "要約・議事録": (10, 30), "資料作成": (15, 45),
                    "アイデア出し": (10, 30), "翻訳": (10, 25), "Excel・データ集計": (10, 40), "その他": (5, 15)}
        rows = []
        for m in range(6):
            n_rows = 18 + m * 9
            for _ in range(n_rows):
                d = start + datetime.timedelta(days=m * 30 + random.randint(0, 27))
                dept = random.choices(DEPTS, weights=w_dept)[0]
                task = random.choice(TASKS[:-1])
                lo, hi = task_min[task]
                rows.append([d, dept, task, random.choice([None, None, random.randint(1, 50)]), random.randint(lo, hi), random.choice(memos) or None])
        rows.sort(key=lambda x: x[0])
        for k, row in enumerate(rows):
            for i, v in enumerate(row, start=1):
                rc.cell(FIRST + k, i, v)

    # ---------------- 集計 ----------------
    sm = wb.create_sheet("集計"); sm.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGHIJ", [20, 12, 16, 16, 3, 20, 12, 16, 16, 3]): sm.column_dimensions[col].width = w
    sm["A1"] = "集計（自動計算・入力不要）"; sm["A1"].font = f(size=14, bold=True, color=NAVY)
    D, T_, M = f"記録!$A${FIRST}:$A${LAST}", f"記録!$B${FIRST}:$B${LAST}", f"記録!$E${FIRST}:$E${LAST}"
    TK = f"記録!$C${FIRST}:$C${LAST}"
    kpis = [("記録件数", f"=COUNT({D})", '#,##0"件"'),
            ("節約時間の合計", f"=SUM({M})/60", '#,##0.0"時間"'),
            ("金額換算（目安）", "=B4*設定!$E$9", '#,##0"円"'),
            ("1件あたりの節約時間", f"=IF(B3=0,0,SUM({M})/B3)", '0.0"分"')]
    for i, (lab, fm, nf) in enumerate(kpis):
        r_ = 3 + i
        a = sm.cell(r_, 1, lab); a.font = f(bold=True); a.fill = LIGHT; a.border = B; a.alignment = LEFT
        b = sm.cell(r_, 2, fm); b.font = f(size=12, bold=True, color=TEAL); b.border = B; b.number_format = nf
        b.alignment = Alignment(horizontal="right", vertical="center")
        sm.merge_cells(start_row=r_, start_column=2, end_row=r_, end_column=3)
        sm.row_dimensions[r_].height = 22
    sm["A8"] = "報告用の一文"; sm["A8"].font = f(bold=True)
    sm["B8"] = ('=IF(B3=0,"まだ記録がありません。",'
                '"AIの活用により、"&B3&"件の業務で合計"&TEXT(B4,"#,##0.0")&"時間（金額換算で約"&TEXT(B5,"#,##0")&"円）を節約しました。'
                '最も効果が大きかった部署は"&INDEX(A13:A20,MATCH(MAX(C13:C20),C13:C20,0))&"、業務は"&INDEX(F13:F20,MATCH(MAX(H13:H20),H13:H20,0))&"です。")')
    sm["B8"].font = f(); sm["B8"].alignment = Alignment(wrap_text=True, vertical="top")
    sm.merge_cells("B8:I9"); sm.row_dimensions[8].height = 22; sm.row_dimensions[9].height = 22
    sm["B10"] = "※そのままコピーして、上司への報告やメールに使えます。"; sm["B10"].font = f(size=9, color="7F7F7F")

    # 部署別 (A12:D20)
    for i, h in enumerate(["部署", "件数", "節約時間（時間）", "金額換算（円）"], start=1): hdr(sm, 12, i, h)
    for k in range(8):
        r_ = 13 + k
        sm.cell(r_, 1, f"=設定!A{5 + k}")
        sm.cell(r_, 2, f"=COUNTIF({T_},A{r_})").number_format = "#,##0"
        sm.cell(r_, 3, f"=SUMIF({T_},A{r_},{M})/60").number_format = "#,##0.0"
        sm.cell(r_, 4, f"=C{r_}*設定!$E$9").number_format = "#,##0"
    # 業務別 (F12:I20)
    for i, h in enumerate(["業務の種類", "件数", "節約時間（時間）", "金額換算（円）"], start=6): hdr(sm, 12, i, h)
    for k in range(8):
        r_ = 13 + k
        sm.cell(r_, 6, f"=設定!C{5 + k}")
        sm.cell(r_, 7, f"=COUNTIF({TK},F{r_})").number_format = "#,##0"
        sm.cell(r_, 8, f"=SUMIF({TK},F{r_},{M})/60").number_format = "#,##0.0"
        sm.cell(r_, 9, f"=H{r_}*設定!$E$9").number_format = "#,##0"
    # 月別 (A23:D35)
    sm["A22"] = "月別の推移（設定シートの「集計を始める月」から12か月）"; sm["A22"].font = f(bold=True, color=NAVY)
    for i, h in enumerate(["月", "件数", "節約時間（時間）", "金額換算（円）"], start=1): hdr(sm, 23, i, h)
    for k in range(12):
        r_ = 24 + k
        a = sm.cell(r_, 1, "=設定!$E$6" if k == 0 else f"=EDATE(A{r_ - 1},1)"); a.number_format = "yyyy年m月"
        sm.cell(r_, 2, f'=COUNTIFS({D},">="&A{r_},{D},"<"&EDATE(A{r_},1))').number_format = "#,##0"
        sm.cell(r_, 3, f'=SUMIFS({M},{D},">="&A{r_},{D},"<"&EDATE(A{r_},1))/60').number_format = "#,##0.0"
        sm.cell(r_, 4, f"=C{r_}*設定!$E$9").number_format = "#,##0"
    for rr in list(range(13, 21)) + list(range(24, 36)):
        for cc in list(range(1, 5)) + ([6, 7, 8, 9] if rr <= 20 else []):
            c = sm.cell(rr, cc); c.border = B; c.font = f(bold=cc in (1, 6))
            c.alignment = LEFT if cc in (1, 6) else Alignment(horizontal="right", vertical="center")

    def bar(title, cats, vals, anchor, color, horiz=False):
        ch = BarChart(); ch.type = "bar" if horiz else "col"; ch.style = 10
        ch.title = title; ch.y_axis.title = "時間"; ch.legend = None
        ch.add_data(vals, titles_from_data=True); ch.set_categories(cats)
        s = ch.series[0]; s.graphicalProperties.solidFill = color; s.graphicalProperties.line.solidFill = color
        ch.y_axis.majorGridlines = None
        ch.x_axis.delete = False; ch.y_axis.delete = False
        ch.roundedCorners = False
        ch.width, ch.height = 16, 8
        from openpyxl.chart.label import DataLabelList
        s.dLbls = DataLabelList(); s.dLbls.showVal = True; s.dLbls.showSerName = False; s.dLbls.showCatName = False; s.dLbls.showLegendKey = False; s.dLbls.showPercent = False; s.dLbls.numFmt = "0.0"
        ch.x_axis.number_format = "yyyy年m月" if not horiz else "General"
        if ch.title: ch.title.overlay = False
        if ch.y_axis.title: ch.y_axis.title.overlay = False
        sm.add_chart(ch, anchor)
    bar("部署別の節約時間（時間）", Reference(sm, min_col=1, min_row=13, max_row=20), Reference(sm, min_col=3, min_row=12, max_row=20), "K3", TEAL, horiz=True)
    bar("業務の種類別の節約時間（時間）", Reference(sm, min_col=6, min_row=13, max_row=20), Reference(sm, min_col=8, min_row=12, max_row=20), "K20", NAVY, horiz=True)
    bar("月別の節約時間（時間）", Reference(sm, min_col=1, min_row=24, max_row=35), Reference(sm, min_col=3, min_row=23, max_row=35), "A38", AMBER)

    for w in wb.worksheets:
        w.page_setup.orientation = "landscape"; w.page_setup.paperSize = w.PAPERSIZE_A4
        w.page_setup.fitToWidth = 1; w.page_setup.fitToHeight = 0; w.sheet_properties.pageSetUpPr.fitToPage = True
    rc.print_title_rows = "5:5"
    wb._sheets = [wb["使い方"], wb["記録"], wb["集計"], wb["設定"]]
    wb.active = 0
    wb.save(out)
    print("saved", out)


build("kit/05_効果測定シート.xlsx", sample=False)
build("marketing/販促用_効果測定シート_サンプルデータ入り.xlsx", sample=True)
