const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
// applyTheme (optional): set APPLY_THEME to the path of an apply_theme.js helper to embed the theme colors.
const applyTheme = process.env.APPLY_THEME ? require(process.env.APPLY_THEME).applyTheme : async () => {};

const OUT = "kit/04_社内説明会スライド.pptx";
const HEX = {
  dk1: "1F2933", lt1: "FFFFFF", dk2: "12355B", lt2: "EEF4F3",
  accent1: "1A8C80", accent2: "F2A541", accent3: "D9534F", accent4: "5B8DB8",
  accent5: "7A9E3D", accent6: "8E6C8A", hlink: "1A8C80", folHlink: "8E6C8A",
};
const THEME = { name: "AI Starter Kit", headFontFace: "Yu Gothic", bodyFontFace: "Yu Gothic", colors: HEX };

async function icon(Comp, hex, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Comp, { color: "#" + hex, size: String(size) }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "生成AI活用 社内説明会";
  const C = pres.SchemeColor;
  const W = 13.333;

  // ---------- layouts ----------
  pres.defineSlideMaster({
    title: "TITLE_DARK",
    background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.2, w: 11.7, h: 1.4, fontSize: 44, bold: true, color: C.background1, valign: "bottom", margin: 0, align: "left" }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.9, w: 11.7, h: 1.6, fontSize: 20, color: C.background2, valign: "top", margin: 0, align: "left" }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "SECTION",
    background: { color: C.accent1 },
    objects: [
      { placeholder: { options: { name: "num", type: "body", x: 0.8, y: 2.0, w: 4, h: 1.2, fontSize: 60, bold: true, color: C.background1, margin: 0, align: "left" }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 3.3, w: 11.7, h: 1.2, fontSize: 40, bold: true, color: C.background1, margin: 0, valign: "top", align: "left" }, text: "" } },
    ],
    slideNumber: { x: 12.3, y: 6.9, w: 0.6, h: 0.35, fontSize: 11, color: C.background1, align: "right" },
  });
  pres.defineSlideMaster({
    title: "CONTENT",
    background: { color: C.background1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.35, w: 12.1, h: 0.9, fontSize: 32, bold: true, color: C.text2, valign: "middle", margin: 0, align: "left" }, text: "" } },
      { text: { text: "【会社名】 生成AI活用 社内説明会", options: { x: 0.6, y: 6.95, w: 8, h: 0.35, fontSize: 10, color: "7B8794", margin: 0 } } },
    ],
    slideNumber: { x: 12.1, y: 6.95, w: 0.6, h: 0.35, fontSize: 10, color: "7B8794", align: "right" },
  });

  const ic = {};
  const want = {
    robot: [fa.FaRobot, HEX.lt1], pen: [fa.FaPenNib, HEX.lt1], sum: [fa.FaAlignLeft, HEX.lt1], bulb: [fa.FaLightbulb, HEX.lt1],
    lang: [fa.FaLanguage, HEX.lt1], clock: [fa.FaClock, HEX.lt1], star: [fa.FaStar, HEX.lt1], users: [fa.FaUsers, HEX.lt1],
    check: [fa.FaCheck, HEX.lt1], times: [fa.FaTimes, HEX.lt1], tri: [fa.FaExclamationTriangle, HEX.lt1],
    shield: [fa.FaShieldAlt, HEX.lt1], search: [fa.FaSearch, HEX.lt1], bell: [fa.FaBell, HEX.lt1],
    building: [fa.FaBuilding, HEX.lt1], calc: [fa.FaCalculator, HEX.lt1], hand: [fa.FaHandshake, HEX.lt1],
    badge: [fa.FaIdBadge, HEX.lt1], env: [fa.FaEnvelope, HEX.lt1], chart: [fa.FaChartLine, HEX.lt1],
    plus: [fa.FaPlus, HEX.lt1], comment: [fa.FaComments, HEX.lt1], phone: [fa.FaPhoneAlt, HEX.dk2],
  };
  for (const [k, [comp, col]] of Object.entries(want)) ic[k] = await icon(comp, col);

  // icon in a colored circle
  function circ(slide, key, x, y, d, fill) {
    slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill }, objectName: "icon-bg" });
    const p = d * 0.25;
    slide.addImage({ data: ic[key], x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, altText: key });
  }
  const shadow = () => ({ type: "outer", color: "000000", opacity: 0.12, blur: 6, offset: 2, angle: 90 });
  function card(slide, x, y, w, h, fill = C.background1) {
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.12, fill: { color: fill }, line: { color: "D9E2E1", width: 0.75 }, shadow: shadow(), objectName: "card" });
  }
  const T = (slide, text, o) => slide.addText(text, { isTextBox: true, margin: 0, fontSize: 16, color: C.text1, valign: "top", ...o });

  let n = 0;
  const sec = t => pres.addSection({ title: t });
  let curSec = "";
  const S = (master) => pres.addSlide({ masterName: master, sectionTitle: curSec });

  // ===== 1. Title =====
  curSec = "導入"; sec(curSec);
  let s = S("TITLE_DARK");
  s.addText("生成AI活用 社内説明会", { placeholder: "title" });
  s.addText([
    { text: "安全に使って、仕事の時間を生み出そう", options: { breakLine: true } },
    { text: "【20XX年X月X日】　【部署名・担当者名】", options: { fontSize: 16 } },
  ], { placeholder: "body" });
  circ(s, "robot", 10.9, 0.8, 1.5, C.accent1);
  s.addNotes("本日はお集まりいただきありがとうございます。【部署名】の【氏名】です。\n今日は、当社で生成AIの利用を始めるにあたって、「生成AIとは何か」「社内ルール」「具体的な使い方」の3点をお話しします。所要時間は約30分です。最後に質問の時間を設けます。");

  // ===== 2. Agenda =====
  s = S("CONTENT");
  s.addText("本日お話しすること", { placeholder: "title" });
  const ag = [
    ["01", "生成AIとは", "できること・\n苦手なこと"],
    ["02", "社内ルール", "使えるツール、\n入力禁止の情報"],
    ["03", "使い方の例", "上手な指示の出し方、\n部署別の活用例"],
    ["04", "これからの予定", "導入スケジュール、\n効果の測り方"],
  ];
  ag.forEach(([num, t, d], i) => {
    const x = 0.6 + i * 3.08;
    card(s, x, 2.0, 2.84, 3.6);
    T(s, num, { x: x + 0.3, y: 2.3, w: 2.2, h: 0.9, fontSize: 40, bold: true, color: C.accent1 });
    T(s, t, { x: x + 0.3, y: 3.3, w: 2.3, h: 0.6, fontSize: 22, bold: true, color: C.text2 });
    T(s, d, { x: x + 0.3, y: 4.05, w: 2.4, h: 1.3, fontSize: 16, color: C.text1 });
  });
  s.addNotes("今日の流れです。まず生成AIとは何かを簡単に説明し、次に一番大事な社内ルール、そのあと具体的な使い方の例、最後に今後のスケジュールをお伝えします。");

  // ===== Section 1 =====
  curSec = "生成AIとは"; sec(curSec);
  s = S("SECTION"); s.addText("01", { placeholder: "num" }); s.addText("生成AIとは", { placeholder: "title" });

  // 3. What is
  s = S("CONTENT");
  s.addText("生成AIは「指示に応じて文章などを作るAI」", { placeholder: "title" });
  card(s, 0.6, 1.6, 5.2, 4.9, C.background2);
  T(s, "ひとことで言うと", { x: 0.95, y: 1.9, w: 4.5, h: 0.5, fontSize: 16, bold: true, color: C.accent1 });
  T(s, "文章で指示（プロンプト）を出すと、文章・要約・アイデアなどを数秒で作ってくれる道具です。", { x: 0.95, y: 2.5, w: 4.6, h: 1.8, fontSize: 20, bold: true, color: C.text2 });
  T(s, "例：ChatGPT、Microsoft Copilot、Gemini、Claude など", { x: 0.95, y: 4.6, w: 4.6, h: 0.9, fontSize: 15, color: C.text1 });
  const can = [["pen", "文章を書く", "メール、案内文、報告書の下書き"], ["sum", "要約する", "長い資料や議事録を短くまとめる"], ["bulb", "アイデアを出す", "企画やキャッチコピーの案出し"], ["lang", "翻訳・言い換え", "英文メール、分かりやすい表現への書き換え"]];
  can.forEach(([k, t, d], i) => {
    const y = 1.6 + i * 1.25;
    circ(s, k, 6.3, y + 0.1, 0.85, C.accent1);
    T(s, t, { x: 7.4, y: y + 0.05, w: 5.3, h: 0.45, fontSize: 19, bold: true, color: C.text2 });
    T(s, d, { x: 7.4, y: y + 0.5, w: 5.3, h: 0.5, fontSize: 15 });
  });
  s.addNotes("生成AIは、文章で指示を出すと、それに応じて文章などを作ってくれる道具です。検索エンジンが「答えを探す」道具だとすると、生成AIは「下書きを作ってくれる」道具だと考えてください。\n右側の4つが、仕事でよく使う使い方です。");

  // 4. Can / cannot
  s = S("CONTENT");
  s.addText("得意なこと・苦手なこと", { placeholder: "title" });
  const colw = 5.9;
  [[0.6, "得意なこと", "check", C.accent1, ["下書きを素早く作る", "長い文章を要約する", "アイデアをたくさん出す", "文章の言い換え・校正・翻訳"]],
   [6.83, "苦手なこと・注意すること", "tri", C.accent3, ["最新の情報や社内の事情は知らない", "もっともらしい誤りを書くことも", "計算や数字の正確さ", "最終的な判断と責任（人が行う）"]]]
    .forEach(([x, t, k, col, items]) => {
      card(s, x, 1.6, colw, 4.2);
      circ(s, k, x + 0.35, 1.85, 0.75, col);
      T(s, t, { x: x + 1.3, y: 1.95, w: 4.4, h: 0.55, fontSize: 22, bold: true, color: col, valign: "middle" });
      T(s, items.map((it, i) => ({ text: it, options: { bullet: true, breakLine: i < items.length - 1 } })), { x: x + 0.4, y: 2.9, w: colw - 0.8, h: 2.7, fontSize: 20, paraSpaceAfter: 16 });
    });
  s.addNotes("生成AIは万能ではありません。特に右側の「もっともらしい誤りを書くことがある」点に注意してください。自信満々に間違えることがあるので、数字や固有名詞は必ず確認が必要です。\nAIはあくまで「優秀なアシスタント」で、最終的な判断と責任は私たちにあります。");

  // 5. Why now
  s = S("CONTENT");
  s.addText("なぜ今、当社でAIを導入するのか", { placeholder: "title" });
  const why = [["clock", "時間を生み出す", "メールや資料作成などの定型作業を短くし、お客様対応や考える仕事に時間を使えるようにします。"],
               ["star", "仕事の質をそろえる", "文章の書き方や資料の構成をAIが手伝うことで、誰が作っても一定の品質を保ちやすくなります。"],
               ["users", "安全に使う環境をつくる", "ルールがないまま個人で使うと情報漏えいのリスクがあります。会社として安全な使い方を決めます。"]];
  why.forEach(([k, t, d], i) => {
    const x = 0.6 + i * 4.1;
    card(s, x, 1.6, 3.85, 4.9);
    circ(s, k, x + 1.37, 1.95, 1.1, C.accent1);
    T(s, t, { x: x + 0.3, y: 3.3, w: 3.25, h: 0.6, fontSize: 21, bold: true, color: C.text2, align: "center" });
    T(s, d, { x: x + 0.35, y: 4.05, w: 3.15, h: 2.2, fontSize: 15 });
  });
  s.addNotes("導入の目的は3つです。【自社の目的に合わせて調整してください】\n特に3つ目が重要です。すでに個人的にAIを使っている方もいると思いますが、ルールがないまま使うと、気づかないうちに大事な情報を外部に送ってしまう危険があります。会社として安全な使い方を決めることも、今回の目的です。");

  // ===== Section 2 =====
  curSec = "社内ルール"; sec(curSec);
  s = S("SECTION"); s.addText("02", { placeholder: "num" }); s.addText("社内ルール", { placeholder: "title" });

  // 6. Tools
  s = S("CONTENT");
  s.addText("業務で使えるのは、会社が許可したツールだけ", { placeholder: "title" });
  const hdr = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text2 }, fontSize: 15 } });
  const cell = (t) => ({ text: t, options: { fontSize: 15, color: C.text1 } });
  s.addTable([
    [hdr("ツール名"), hdr("使える人"), hdr("使い方")],
    [cell("【例：Microsoft Copilot】"), cell("【例：全社員】"), cell("【例：会社のアカウントでログイン】")],
    [cell("【例：ChatGPT（法人プラン）】"), cell("【例：申請した社員】"), cell("【例：〇〇から利用申請】")],
    [cell("【ツール名】"), cell("【使える人】"), cell("【使い方】")],
  ], { x: 0.6, y: 1.6, w: 12.1, colW: [4.2, 3.4, 4.5], rowH: 0.6, border: { type: "solid", pt: 0.75, color: "C9D3D2" }, fill: { color: C.background1 }, valign: "middle", margin: 0.1 });
  card(s, 0.6, 4.4, 12.1, 1.9, C.background2);
  circ(s, "times", 0.95, 4.75, 1.0, C.accent3);
  T(s, "無料版や個人のアカウントで、仕事の情報を扱うのは禁止", { x: 2.25, y: 4.7, w: 10.2, h: 0.55, fontSize: 20, bold: true, color: C.accent3 });
  T(s, "入力した内容がAIの学習に使われる場合があるためです。ほかのツールを使いたいときは【管理部署】に申請してください。", { x: 2.25, y: 5.3, w: 10.2, h: 0.9, fontSize: 16 });
  s.addNotes("業務で使えるのは、この表のツールだけです。【自社のツールに書き換えてください】\n無料版のサービスは、入力した内容がAIの学習に使われる設定になっていることがあります。仕事の情報は、必ず会社が契約したツールで扱ってください。");

  // 7. Input rules
  s = S("CONTENT");
  s.addText("入力してはいけない情報", { placeholder: "title" });
  const lv = [["times", "入力禁止", C.accent3, ["個人情報（氏名・連絡先・評価など）", "パスワード・ID", "取引先から預かった秘密情報", "未公開の重要情報（決算・人事など）"]],
              ["tri", "条件付きでOK", C.accent2, ["社内の議事録・マニュアル", "社内通知の下書き", "→ 許可ツールのみ", "→ 個人名は伏せ字に"]],
              ["check", "入力OK", C.accent1, ["当社のWebサイトの内容", "公開済みのプレスリリース", "一般的な知識や質問"]]];
  lv.forEach(([k, t, col, items], i) => {
    const x = 0.6 + i * 4.1;
    card(s, x, 1.6, 3.85, 4.4);
    circ(s, k, x + 0.3, 1.85, 0.8, col);
    T(s, t, { x: x + 1.25, y: 1.95, w: 2.5, h: 0.6, fontSize: 22, bold: true, color: col, valign: "middle" });
    T(s, items.map((it, j) => ({ text: it, options: { bullet: !it.startsWith("→"), breakLine: j < items.length - 1 } })), { x: x + 0.3, y: 2.9, w: 3.3, h: 2.9, fontSize: 15, paraSpaceAfter: 10 });
  });
  T(s, "迷ったら「入力しない」。そして【管理部署】に相談を", { x: 0.6, y: 6.2, w: 12.1, h: 0.5, fontSize: 18, bold: true, color: C.text2 });
  s.addNotes("ここが今日一番大事なところです。\n左の赤い「入力禁止」の情報は、どんな場合でも入力しないでください。\n真ん中の黄色は条件付きです。会社が許可したツールであれば使えますが、個人名は「A様」「社員X」のように伏せ字にしてください。\n迷ったら入力しない、そして相談する。これだけ覚えて帰ってください。");

  // 8. Flow
  s = S("CONTENT");
  s.addText("AIの答えは「下書き」。必ず人が確認する", { placeholder: "title" });
  const steps = [["shield", "入力前に確認", "入力禁止の情報が\n含まれていないか"], ["robot", "AIで作成", "指示を出して\n下書きを作る"], ["search", "人が確認", "数字・日付・名前・\n専門的な内容をチェック"], ["check", "仕事に使う", "社外に出すものは\n【所属長】の確認も"]];
  steps.forEach(([k, t, d], i) => {
    const x = 0.6 + i * 3.1;
    card(s, x, 1.9, 2.7, 3.9, i === 2 ? C.background2 : C.background1);
    circ(s, k, x + 0.85, 2.2, 1.0, i === 2 ? C.accent2 : C.accent1);
    T(s, `STEP ${i + 1}`, { x: x + 0.2, y: 3.35, w: 2.3, h: 0.35, fontSize: 13, bold: true, color: C.accent1, align: "center" });
    T(s, t, { x: x + 0.2, y: 3.75, w: 2.3, h: 0.5, fontSize: 20, bold: true, color: C.text2, align: "center" });
    T(s, d, { x: x + 0.2, y: 4.35, w: 2.3, h: 1.2, fontSize: 14, align: "center" });
    if (i < 3) s.addShape(pres.shapes.CHEVRON, { x: x + 2.76, y: 3.6, w: 0.3, h: 0.4, fill: { color: "B8C4C3" }, line: { color: "B8C4C3" }, flipH: false });
  });
  T(s, "AIの答えをそのまま使って問題が起きても、AIのせいにはできません", { x: 0.6, y: 6.1, w: 12.1, h: 0.5, fontSize: 17, bold: true, color: C.accent3 });
  s.addNotes("AIの答えは、いつも「下書き」として扱ってください。\n特にSTEP3の確認が大切です。数字、日付、人の名前、法律や制度の内容は、必ず元の資料で確認してください。\nお客様に出すもの、社外に公開するものは、【所属長】の確認も受けてください。");

  // 9. Incident
  s = S("CONTENT");
  s.addText("困ったとき・間違えたときは、すぐに報告", { placeholder: "title" });
  card(s, 0.6, 1.6, 6.6, 4.9, C.text2);
  circ(s, "bell", 0.95, 1.95, 1.0, C.accent2);
  T(s, "報告した人が、不利益な扱いを受けることはありません", { x: 0.95, y: 3.2, w: 5.9, h: 1.4, fontSize: 24, bold: true, color: C.background1 });
  T(s, "早く報告するほど、被害を小さくできます。迷ったときも報告してください。", { x: 0.95, y: 4.75, w: 5.9, h: 1.2, fontSize: 16, color: C.background2 });
  T(s, "こんなときは報告", { x: 7.6, y: 1.7, w: 5.1, h: 0.5, fontSize: 18, bold: true, color: C.text2 });
  const inc = ["入力禁止の情報を、誤って入力してしまった", "AIで作った資料に、重大な誤りが見つかった", "アカウントの不正利用が疑われる"];
  T(s, inc.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < inc.length - 1 } })), { x: 7.6, y: 2.3, w: 5.1, h: 2.2, fontSize: 16, paraSpaceAfter: 10 });
  card(s, 7.6, 4.7, 5.1, 1.8, C.background2);
  s.addImage({ data: ic.phone, x: 7.9, y: 5.0, w: 0.45, h: 0.45, altText: "連絡先" });
  T(s, "報告先", { x: 8.5, y: 5.0, w: 3.9, h: 0.45, fontSize: 15, bold: true, color: C.accent1, valign: "middle" });
  T(s, "【例：総務部 AI推進担当】\n【内線XXX／メールアドレス】", { x: 7.9, y: 5.55, w: 4.6, h: 0.85, fontSize: 15, color: C.text1 });
  s.addNotes("もし間違えて入力してしまったら、隠さずにすぐ報告してください。報告したことで不利益な扱いを受けることはありません。\n一番困るのは、問題が起きているのに誰も気づかないことです。報告先は【報告先】です。");

  // ===== Section 3 =====
  curSec = "使い方の例"; sec(curSec);
  s = S("SECTION"); s.addText("03", { placeholder: "num" }); s.addText("使い方の例", { placeholder: "title" });

  // 10. Prompting
  s = S("CONTENT");
  s.addText("上手な指示は「4つの要素」で決まる", { placeholder: "title" });
  const four = [["役割", "あなたは〇〇です"], ["目的", "何のために、何を作るか"], ["条件", "読み手、トーン、長さ"], ["出力形式", "箇条書き、表、文字数"]];
  four.forEach(([t, d], i) => {
    const y = 1.6 + i * 1.2;
    s.addShape(pres.shapes.OVAL, { x: 0.6, y: y + 0.12, w: 0.75, h: 0.75, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: "num-bg" });
    T(s, String(i + 1), { x: 0.6, y: y + 0.12, w: 0.75, h: 0.75, fontSize: 22, bold: true, color: C.background1, align: "center", valign: "middle" });
    T(s, t, { x: 1.6, y: y + 0.05, w: 3.6, h: 0.45, fontSize: 20, bold: true, color: C.text2 });
    T(s, d, { x: 1.6, y: y + 0.52, w: 3.6, h: 0.45, fontSize: 15 });
  });
  card(s, 5.6, 1.6, 7.1, 1.3, "FBE9E8");
  T(s, "よくない例", { x: 5.9, y: 1.75, w: 6.5, h: 0.4, fontSize: 14, bold: true, color: C.accent3 });
  T(s, "「お礼メールを書いて」", { x: 5.9, y: 2.2, w: 6.5, h: 0.5, fontSize: 18, color: C.text1 });
  card(s, 5.6, 3.15, 7.1, 3.3, C.background2);
  T(s, "よい例", { x: 5.9, y: 3.3, w: 6.5, h: 0.4, fontSize: 14, bold: true, color: C.accent1 });
  T(s, [
    { text: "あなたは営業担当です。", options: { breakLine: true } },
    { text: "本日の商談のお礼メールを書いてください。", options: { breakLine: true } },
    { text: "相手は製造業の総務部長、トーンは丁寧に、", options: { breakLine: true } },
    { text: "200字以内で、件名も3案出してください。" },
  ], { x: 5.9, y: 3.75, w: 6.5, h: 2.5, fontSize: 17, color: C.text1, paraSpaceAfter: 4 });
  s.addNotes("AIへの指示は、この4つの要素を入れるだけで、答えの質が大きく変わります。\n左下の「よくない例」だと、AIは誰に、どんな調子で、どれくらいの長さで書けばいいか分かりません。右の「よい例」のように具体的に伝えると、ほぼそのまま使える下書きが返ってきます。\n部署別のプロンプト集を配布しますので、まずはそれをコピーして使ってみてください。");

  // 11. Dept grid
  s = S("CONTENT");
  s.addText("部署別の活用例", { placeholder: "title" });
  const dept = [["comment", "全部署", "メール返信、会議の議事録、長文の要約"], ["building", "総務", "社内通知、FAQ、マニュアルの作成"], ["hand", "営業", "提案書の構成、商談準備、お礼メール"],
                ["calc", "経理", "請求書の送付メール、Excel関数、予実コメント"], ["badge", "人事", "求人票、面接の質問、研修の企画"], ["plus", "【自社の事例】", "【実際に効果があった使い方を追加】"]];
  dept.forEach(([k, t, d], i) => {
    const x = 0.6 + (i % 3) * 4.1, y = 1.6 + Math.floor(i / 3) * 2.5;
    card(s, x, y, 3.85, 2.25, i === 5 ? C.background2 : C.background1);
    circ(s, k, x + 0.3, y + 0.3, 0.8, i === 5 ? C.accent2 : C.accent1);
    T(s, t, { x: x + 1.25, y: y + 0.4, w: 2.45, h: 0.6, fontSize: 20, bold: true, color: C.text2, valign: "middle" });
    T(s, d, { x: x + 0.3, y: y + 1.3, w: 3.3, h: 0.8, fontSize: 15 });
  });
  s.addNotes("部署ごとの使い方の例です。配布するプロンプト集には、各部署10本ずつ、すぐ使える指示文が入っています。\n右下は、当社で実際に効果があった使い方を追加する場所です。【自社の事例に書き換えてください】");

  // 12. Demo
  s = S("CONTENT");
  s.addText("実演：受信メールへの返信を30秒で作る", { placeholder: "title" });
  card(s, 0.6, 1.6, 6.0, 4.4, C.background2);
  T(s, "AIへの指示（プロンプト集 No.1）", { x: 0.9, y: 1.8, w: 5.4, h: 0.4, fontSize: 15, bold: true, color: C.accent1 });
  T(s, [
    { text: "以下の受信メールに対する返信を作成してください。", options: { breakLine: true } },
    { text: "・相手との関係：取引先", options: { breakLine: true } },
    { text: "・伝えたい要点：日程は承諾、資料は来週送付", options: { breakLine: true } },
    { text: "・トーン：丁寧だが簡潔に", options: { breakLine: true } },
    { text: "・件名も提案すること", options: { breakLine: true } },
    { text: "（受信メールを貼り付け ※社名・氏名は伏せ字に）" },
  ], { x: 0.9, y: 2.35, w: 5.4, h: 3.4, fontSize: 16, paraSpaceAfter: 8 });
  const res = [["clock", "作業時間", "約10分 → 約2分（目安）"], ["search", "人がやること", "内容の確認と、日付・名前のチェック"], ["star", "ポイント", "条件を足すほど、修正が少なくなる"]];
  res.forEach(([k, t, d], i) => {
    const y = 1.7 + i * 1.6;
    circ(s, k, 7.1, y + 0.1, 0.8, C.accent1);
    T(s, t, { x: 8.15, y: y + 0.05, w: 4.5, h: 0.45, fontSize: 18, bold: true, color: C.text2 });
    T(s, d, { x: 8.15, y: y + 0.55, w: 4.5, h: 0.7, fontSize: 15 });
  });
  s.addNotes("ここで実際に使ってみます。【可能であれば、画面を共有して実演してください】\nプロンプト集のNo.1をコピーし、【 】の部分を書き換えて、受信メールを貼り付けます。社名や氏名は伏せ字にしているのがポイントです。\n作業時間の数字は目安です。【実演で計測した時間に書き換えてもOKです】");

  // ===== Section 4 =====
  curSec = "これからの予定"; sec(curSec);
  s = S("SECTION"); s.addText("04", { placeholder: "num" }); s.addText("これからの予定", { placeholder: "title" });

  // 13. Timeline
  s = S("CONTENT");
  s.addText("導入スケジュール", { placeholder: "title" });
  const tl = [["【X月】", "利用開始", "ガイドラインの公開、アカウントの発行"], ["【X月】", "使ってみる", "プロンプト集を使って、日々の業務で試す"], ["【X月】", "効果を測る", "節約できた時間を記録し、良い使い方を共有"], ["【X月】", "広げる", "効果のあった使い方を全社に展開"]];
  s.addShape(pres.shapes.LINE, { x: 1.2, y: 2.65, w: 11.0, h: 0, line: { color: "B8C4C3", width: 2 } });
  tl.forEach(([m, t, d], i) => {
    const x = 0.6 + i * 3.1;
    s.addShape(pres.shapes.OVAL, { x: x + 0.45, y: 2.4, w: 0.5, h: 0.5, fill: { color: i === 0 ? C.accent2 : C.accent1 }, line: { color: C.background1, width: 2 }, objectName: "dot" });
    T(s, m, { x: x + 0.2, y: 1.6, w: 2.6, h: 0.5, fontSize: 18, bold: true, color: C.accent1 });
    card(s, x, 3.2, 2.85, 2.3);
    T(s, t, { x: x + 0.25, y: 3.45, w: 2.4, h: 0.5, fontSize: 20, bold: true, color: C.text2 });
    T(s, d, { x: x + 0.25, y: 4.1, w: 2.4, h: 1.2, fontSize: 16 });
  });
  s.addNotes("今後のスケジュールです。【自社の予定に書き換えてください】\n最初から完璧に使いこなす必要はありません。まずは使ってみて、良い使い方をみんなで共有していきましょう。");

  // 14. Measurement
  s = S("CONTENT");
  s.addText("効果を見える化するため、記録にご協力ください", { placeholder: "title" });
  card(s, 0.6, 1.6, 5.6, 4.9, C.text2);
  circ(s, "chart", 0.95, 1.95, 1.0, C.accent2);
  T(s, "1回使ったら、1行記録", { x: 0.95, y: 3.2, w: 5.0, h: 0.7, fontSize: 26, bold: true, color: C.background1 });
  T(s, "記録は1分で終わります。集まったデータは、良い使い方の共有と、ツールの継続判断に使います。", { x: 0.95, y: 4.05, w: 4.9, h: 1.8, fontSize: 16, color: C.background2 });
  T(s, "記録する内容", { x: 6.7, y: 1.7, w: 6.0, h: 0.5, fontSize: 18, bold: true, color: C.text2 });
  const rec = [["日付・部署", "いつ、どの部署で使ったか"], ["業務の種類", "メール、要約、資料作成など"], ["節約できた時間", "AIなしの場合と比べて何分か（だいたいでOK）"], ["ひとことメモ", "うまくいったコツ、困ったこと"]];
  rec.forEach(([t, d], i) => {
    const y = 2.35 + i * 1.0;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.7, y, w: 6.0, h: 0.82, rectRadius: 0.08, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: "row" });
    T(s, t, { x: 6.95, y: y + 0.1, w: 2.3, h: 0.62, fontSize: 16, bold: true, color: C.accent1, valign: "middle" });
    T(s, d, { x: 9.3, y: y + 0.1, w: 3.25, h: 0.62, fontSize: 14, valign: "middle" });
  });
  s.addNotes("最後にお願いです。AIを使ったら、効果測定シートに1行だけ記録してください。【記録シートの場所：〇〇】\n節約できた時間は、だいたいで大丈夫です。集まったデータは、良い使い方の共有や、ツールを続けるかどうかの判断に使います。");

  // 15. Summary
  curSec = "まとめ"; sec(curSec);
  s = S("TITLE_DARK");
  s.addText("今日のまとめ", { placeholder: "title" });
  s.addText([
    { text: "1. 使うのは、会社が許可したツールだけ", options: { breakLine: true } },
    { text: "2. 入力禁止の情報は入れない。迷ったら相談", options: { breakLine: true } },
    { text: "3. AIの答えは下書き。必ず人が確認する", options: { breakLine: true } },
    { text: "問い合わせ先：【例：総務部 AI推進担当（内線XXX）】", options: { fontSize: 16 } },
  ], { placeholder: "body", paraSpaceAfter: 8 });
  s.addNotes("今日お伝えしたことは、この3つです。\n特に2番目、入力禁止の情報は入れない、迷ったら相談、を忘れないでください。\nガイドラインとプロンプト集は【保存場所】に置いてあります。ご質問があればどうぞ。");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("saved", OUT);
})();
