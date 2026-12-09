from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

FONT = "Meiryo"
OUT = "review/00_確認作業チェックリスト.xlsx"
NAVY = "12355B"
thin = Side(style="thin", color="BFBFBF")
B = Border(left=thin, right=thin, top=thin, bottom=thin)
HF = PatternFill("solid", fgColor=NAVY)
INPUT = PatternFill("solid", fgColor="FFF2CC")
PH = PatternFill("solid", fgColor="DDEBF7")
f = lambda **k: Font(name=FONT, size=k.pop("size", 10), **k)
TOP = Alignment(wrap_text=True, vertical="top")
CTR = Alignment(horizontal="center", vertical="top", wrap_text=True)

# (ステップ, ファイル, 場所, 観点, 具体的に見ること, 分, 優先度)
S0 = "0. 始める前に"
S1 = "1. ガイドライン"
S2 = "2. プロンプト集"
S3 = "3. 説明会スライド"
S4 = "4. 効果測定シート"
S5 = "5. アンケート"
S6 = "6. ロードマップ"
S7 = "7. 販売の準備"
ITEMS = [
 (S0, "（本業）", "就業規則", "副業の可否", "副業が認められているか、届け出が必要かを確認する。勤務先がAI導入支援を事業にしている場合は、競業にあたらないかも確認する。", 20, "必須"),
 (S0, "全ファイル", "全体", "ファイルが開けるか", "01〜06を、普段使うソフト（Word・Excel・PowerPoint、またはGoogle）で開き、文字化けやエラーがないか確認する。", 15, "必須"),
 (S0, "全ファイル", "全体", "本業の情報が入っていないか", "全体を通して、勤務先の社内資料・社内ルール・固有の事例に似すぎている内容がないか意識しながら確認する（以降のステップでも常に意識する）。", 0, "必須"),

 (S1, "03 ガイドライン", "1ページ目 記入ガイド", "購入者が迷わないか", "初めて読む担当者の立場で、何をすればいいか分かるか。足りない説明はないか。", 10, "推奨"),
 (S1, "03 ガイドライン", "第4条 利用を認めるAIツール", "例が現実的か", "表の例（Copilot、ChatGPT法人プラン）が、今の中小企業の実情に合っているか。第3項の「ツールを許可するときの確認事項」に、インフラの観点で足すことはないか。", 15, "必須"),
 (S1, "03 ガイドライン", "第6条 入力してはいけない情報", "線引きの妥当性（最重要）", "×・△・○の区分が厳しすぎたり緩すぎたりしないか。「重要な機密情報」の例は分かりやすいか。現場で迷いやすい情報が抜けていないか。", 25, "必須"),
 (S1, "03 ガイドライン", "第7条〜第9条", "出力・禁止事項・著作権", "第7条4の「AIで作成したことの明示」の例は妥当か。第8条の禁止事項に抜けはないか。", 15, "必須"),
 (S1, "03 ガイドライン", "第10条 セキュリティ", "専門性を足す（差別化）", "インフラの経験から追加できることを足す（例：多要素認証、拡張機能・外部連携の管理、ログの扱いなど）。", 20, "推奨"),
 (S1, "03 ガイドライン", "第11条 問題が起きたときの対応", "報告の流れが現実的か", "中小企業の担当者が実際に回せる手順か。", 10, "必須"),
 (S1, "03 ガイドライン", "別紙2 Q&A", "現場の質問を足す（差別化）", "AI活用推進の中で実際によく聞かれる質問を2〜4問追加する。", 30, "推奨"),
 (S1, "03 ガイドライン", "全体", "誤字・表現", "誤字脱字、分かりにくい表現、条文番号の参照ミス（例：「第6条」「第11条」）がないか。", 20, "必須"),
 (S1, "03 ガイドライン", "全体", "専門家の確認（検討）", "販売前に弁護士・社労士に見てもらうか決める。見てもらう場合は、販売ページに「専門家監修」と書ける。", 0, "推奨"),

 (S2, "02 プロンプト集", "プロンプト一覧", "実際にAIで試す（最重要）", "各カテゴリから2本以上（計10本以上）を、実際にAIに入力して、使える答えが返ってくるか確認する。【 】は架空の内容で埋める。", 60, "必須"),
 (S2, "02 プロンプト集", "プロンプト一覧 G列", "削減時間の目安", "試したときの感覚で、1回あたりの削減時間が大げさすぎないか調整する。", 15, "必須"),
 (S2, "02 プロンプト集", "No.34、No.40（経理）", "専門的な内容の扱い", "勘定科目・制度変更のプロンプトが、AIの答えをそのまま使わせるような誤解を招かないか。注意点列の書き方を確認する。", 10, "必須"),
 (S2, "02 プロンプト集", "No.43、No.44（人事）", "採用での使い方", "面接の質問や評価で、不適切な使い方につながらないか。注意点列を確認する。", 10, "必須"),
 (S2, "02 プロンプト集", "プロンプト一覧 F列・H列", "置き換え箇所と注意点", "本文の【 】と「置き換える箇所」列が一致しているか。個人情報を扱うプロンプトに注意点が付いているか。", 20, "必須"),
 (S2, "02 プロンプト集", "使い方シート", "説明の分かりやすさ", "ルールの説明（入力禁止の情報など）が、ガイドライン第6条と食い違っていないか。", 10, "必須"),
 (S2, "02 プロンプト集", "プロンプト一覧", "経験を足す（差別化）", "現場で効果が高かった使い方があれば、プロンプトを差し替える・書き足す（本数は50本のままでOK）。", 30, "推奨"),
 (S2, "（マイルストーン）", "―", "ライト版を先に出すか決める", "ここまで終われば、ライト版（02＋03）は出品できる状態。フル版を待たずにライト版だけ先に出すかを決める。", 5, "推奨"),

 (S3, "04 スライド", "全19枚", "レイアウト崩れ", "PowerPointで開き、文字のはみ出し・重なり・改行のおかしい所がないか確認する（作成時と環境が違うため、必ず確認）。", 20, "必須"),
 (S3, "04 スライド", "全19枚", "Googleスライドで開いた見た目", "Googleドライブにアップロードして開き、大きく崩れないか確認する。", 15, "推奨"),
 (S3, "04 スライド", "スライド6 なぜ今導入するのか", "説得力（差別化）", "AI活用推進の経験から、より説得力のある理由に差し替える。", 15, "推奨"),
 (S3, "04 スライド", "スライド9 入力してはいけない情報", "ガイドラインとの一致", "ステップ1で第6条を修正した場合は、このスライドにも反映する。", 10, "必須"),
 (S3, "04 スライド", "スライド13・15", "例と実演の内容", "「よい例」のプロンプトが実際にうまく動くか。実演の「約10分→約2分」が大げさでないか。", 15, "必須"),
 (S3, "04 スライド", "全19枚のノート欄", "台本", "声に出して読み、不自然な所を直す。全体で30分程度に収まるか確認する。", 40, "必須"),
 (S3, "04 スライド", "全体", "見た目の好み", "色や雰囲気に違和感があれば、直したい点をClaudeに伝える。", 10, "推奨"),

 (S4, "05 効果測定シート", "記録シート", "動作確認（最重要）", "架空のデータを5行ほど入力し、集計シートの数字・グラフ・報告用の一文が正しく変わるか確認する。", 20, "必須"),
 (S4, "05 効果測定シート", "全体", "Googleスプレッドシートでの動作", "Googleで開き、部署・業務の選択肢（プルダウン）と集計・グラフが動くか確認する。", 20, "必須"),
 (S4, "05 効果測定シート", "設定シート", "初期値", "部署8つ・業務の種類8つの初期値が、ターゲットの中小企業に合っているか。", 10, "推奨"),
 (S4, "05 効果測定シート", "使い方シート", "説明の分かりやすさ", "担当者向け・社員向けの説明で分かるか。", 10, "推奨"),
 (S4, "05 効果測定シート", "記録シート", "テストデータの削除", "確認で入力したデータを、出品前に必ず削除する。", 5, "必須"),

 (S5, "06 アンケート", "導入前・1か月後", "設問の妥当性", "設問が多すぎないか（回答3分程度）。導入前の問4・問5（個人でのAI利用）の聞き方が責める印象になっていないか。", 20, "必須"),
 (S5, "06 アンケート", "導入前アンケート", "フォームで作れるか", "Googleフォームで実際に1つ作ってみて、手順の説明どおりに作れるか確認する。", 30, "推奨"),
 (S5, "06 アンケート", "案内文シート", "依頼文", "社内に送る文章として自然か。", 10, "推奨"),

 (S6, "01 ロードマップ", "4ページ 1週目", "ツール選定の観点", "インフラの経験から、比較の観点に足すことはないか。", 10, "推奨"),
 (S6, "01 ロードマップ", "3ページ", "作業時間の目安", "週ごとの作業時間が現実的か。", 10, "必須"),
 (S6, "01 ロードマップ", "8ページ よくあるつまずき", "現場の経験（差別化）", "実際によくあるつまずきと対策を足す・差し替える。", 20, "推奨"),
 (S6, "01 ロードマップ", "全体", "ほかのファイルとの整合", "ステップ1〜5でスライド番号や条文番号が変わった場合、ロードマップ内の参照（例：スライド8、第4条）がずれていないか。", 15, "必須"),
 (S6, "01 ロードマップ", "全体", "修正の伝え方", "PDFは直接編集しにくいので、直したい点をまとめてClaudeに伝える（作り直して送ってもらう）。", 0, "必須"),

 (S7, "販売ページ_文章.txt", "作成者について・Q&A", "【 】の書き換え", "経歴（勤務先名は出さない）、領収書の発行方法、問い合わせ方法、日付を書き換える。", 20, "必須"),
 (S7, "販売ページ_文章.txt", "プランと価格", "価格の最終決定", "ライト4,980円／フル14,800円のままでよいか。発売記念価格にするか。", 10, "必須"),
 (S7, "販売用画像", "全6枚", "差し替えの要否", "ファイルを修正した結果、画像の画面と中身が大きく変わった場合は、作り直しをClaudeに依頼する。", 10, "推奨"),
 (S7, "販売サイト", "規約・設定", "出品の準備", "販売サイト（BOOTHまたはnote）を決め、デジタル商品の規約、特定商取引法に基づく表記、領収書の発行方法を確認する。", 40, "必須"),
 (S7, "出品用ZIP", "ライト・フル", "最新版で作り直す", "修正後のファイルで、ライト用・フル用のZIPを作り直す（Claudeに依頼も可）。サンプルデータ入りシートが入っていないか確認する。", 10, "必須"),
 (S7, "note記事 3本", "経歴・URL・価格", "【 】の書き換え", "記事①の経歴、3本すべての販売ページURLと価格を書き換える。", 15, "必須"),
 (S7, "note記事 3本", "全体", "公開の順番", "発売日に記事①、その後週1本ずつ②、③を公開する予定を立てる。", 5, "推奨"),
]

wb = Workbook()
ws = wb.active; ws.title = "チェックリスト"; ws.sheet_view.showGridLines = False
ws["A1"] = "確認作業チェックリスト（社内AI導入スターターキット）"; ws["A1"].font = f(size=15, bold=True, color=NAVY)
ws["A2"] = "上から順番に進めてください。「状態」列をプルダウンで更新すると、進み具合が自動で集計されます（「進み具合」シート）。所要時間は目安です。"
ws["A2"].font = f(size=9, color="595959")
heads = ["No", "ステップ", "ファイル", "場所", "チェックする観点", "具体的に見ること", "目安（分）", "優先度", "状態", "メモ"]
widths = [5, 16, 17, 22, 22, 60, 8, 8, 10, 30]
HR = 4
for i, (h, w) in enumerate(zip(heads, widths), start=1):
    c = ws.cell(HR, i, h); c.font = f(bold=True, color="FFFFFF"); c.fill = HF; c.border = B
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.column_dimensions[c.column_letter].width = w
ws.row_dimensions[HR].height = 28
first = HR + 1
for n, it in enumerate(ITEMS, start=1):
    r = HR + n
    vals = [n, *it, "未着手", None]
    for i, v in enumerate(vals, start=1):
        c = ws.cell(r, i, v); c.border = B; c.font = f(bold=(i == 5))
        c.alignment = CTR if i in (1, 7, 8, 9) else TOP
    ws.cell(r, 2).fill = PH
    ws.cell(r, 9).fill = INPUT; ws.cell(r, 10).fill = INPUT
    if it[6] == "必須": ws.cell(r, 8).font = f(bold=True, color="C00000")
    ws.row_dimensions[r].height = max(30, 15 * (len(it[4]) // 30 + 1))
last = HR + len(ITEMS)
ws.freeze_panes = "C5"
ws.auto_filter.ref = f"A{HR}:J{last}"
dv = DataValidation(type="list", formula1='"未着手,作業中,完了,スキップ"', allow_blank=False)
ws.add_data_validation(dv); dv.add(f"I{first}:I{last}")
gray = PatternFill("solid", fgColor="E7E6E6")
ws.conditional_formatting.add(f"A{first}:H{last}", FormulaRule(formula=[f'OR($I{first}="完了",$I{first}="スキップ")'], fill=gray, font=Font(color="808080")))
ws.conditional_formatting.add(f"I{first}:I{last}", FormulaRule(formula=[f'$I{first}="完了"'], fill=PatternFill("solid", fgColor="C6EFCE")))
ws.conditional_formatting.add(f"I{first}:I{last}", FormulaRule(formula=[f'$I{first}="作業中"'], fill=PatternFill("solid", fgColor="FFEB9C")))

# 進み具合
pg = wb.create_sheet("進み具合"); pg.sheet_view.showGridLines = False
pg["A1"] = "進み具合（自動計算）"; pg["A1"].font = f(size=14, bold=True, color=NAVY)
h2 = ["ステップ", "項目数", "完了", "完了率", "残りの目安（分）", "うち必須の残り（項目）"]
for i, (h, w) in enumerate(zip(h2, [20, 10, 10, 10, 16, 20]), start=1):
    c = pg.cell(3, i, h); c.font = f(bold=True, color="FFFFFF"); c.fill = HF; c.border = B; c.alignment = CTR
    pg.column_dimensions[c.column_letter].width = w
steps = [S0, S1, S2, S3, S4, S5, S6, S7]
Bc, Gc, Hc, Ic = (f"チェックリスト!${c}${first}:${c}${last}" for c in "BGHI")
for k, s in enumerate(steps):
    r = 4 + k
    pg.cell(r, 1, s)
    pg.cell(r, 2, f"=COUNTIF({Bc},A{r})")
    pg.cell(r, 3, f'=COUNTIFS({Bc},A{r},{Ic},"完了")+COUNTIFS({Bc},A{r},{Ic},"スキップ")')
    pg.cell(r, 4, f"=IF(B{r}=0,0,C{r}/B{r})").number_format = "0%"
    pg.cell(r, 5, f'=SUMIFS({Gc},{Bc},A{r})-SUMIFS({Gc},{Bc},A{r},{Ic},"完了")-SUMIFS({Gc},{Bc},A{r},{Ic},"スキップ")')
    pg.cell(r, 6, f'=COUNTIFS({Bc},A{r},{Hc},"必須")-COUNTIFS({Bc},A{r},{Hc},"必須",{Ic},"完了")-COUNTIFS({Bc},A{r},{Hc},"必須",{Ic},"スキップ")')
tr = 4 + len(steps)
pg.cell(tr, 1, "合計")
for col in "BCEF":
    pg[f"{col}{tr}"] = f"=SUM({col}4:{col}{tr-1})"
pg[f"D{tr}"] = f"=IF(B{tr}=0,0,C{tr}/B{tr})"; pg[f"D{tr}"].number_format = "0%"
for r in range(4, tr + 1):
    for c in range(1, 7):
        cell = pg.cell(r, c); cell.border = B; cell.font = f(bold=(r == tr or c == 1))
        cell.alignment = Alignment(horizontal="left" if c == 1 else "right", vertical="center")
pg[f"A{tr+2}"] = f'="残りの作業時間の目安：約"&ROUND(E{tr}/60,1)&"時間（週7〜9時間なら、約"&ROUNDUP(E{tr}/60/8,0)&"週間）"'
pg[f"A{tr+2}"].font = f(size=11, bold=True, color=NAVY)
pg[f"A{tr+3}"] = "※「スキップ」は、やらないと決めた推奨項目に使ってください（完了として数えます）。"
pg[f"A{tr+3}"].font = f(size=9, color="595959")

for w in wb.worksheets:
    w.page_setup.orientation = "landscape"; w.page_setup.paperSize = w.PAPERSIZE_A4
    w.page_setup.fitToWidth = 1; w.page_setup.fitToHeight = 0; w.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = f"{HR}:{HR}"
wb.save(OUT)
tot = sum(i[5] for i in ITEMS); must = sum(i[5] for i in ITEMS if i[6] == "必須")
print("saved", len(ITEMS), "items", tot, "min total", must, "min must")
for s in steps:
    print(s, sum(i[5] for i in ITEMS if i[0] == s), "min,", sum(1 for i in ITEMS if i[0] == s), "items")
