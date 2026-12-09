// ガイドライン作成ツールのE2Eテスト
// 使い方: node tool/build.js && node tool/test/e2e.js
// ブラウザでツールを開き、回答パターンごとにWordファイルを作成して、中身を確認する。
const { chromium } = require("playwright");
const { execFileSync } = require("child_process");
const fs = require("fs");
const path = require("path");

const HTML = path.join(__dirname, "..", "..", "kit", "03_AI利用ガイドライン作成ツール.html");
const OUT = path.join(__dirname, "out");
fs.mkdirSync(OUT, { recursive: true });

const SCENARIOS = [
  {
    name: "s1_default",
    text: { company: "株式会社テスト", dept: "総務部" },
    radios: {},
    ui: { "q-personal": true, "q-sensitive": true, "warn-free": false },
    must: ["株式会社テスト", "総務部", "法人向けプラン", "業務に必要な範囲で入力可", "半年ごと", "会社が貸与した端末"],
    mustNot: ["シングルサインオン", "派遣社員、業務委託先", "届け出たアカウント", "伏せ字にすれば可"],
  },
  {
    name: "s2_free",
    text: { company: "テスト商店" },
    radios: { plan: "free" },
    ui: { "q-personal": false, "q-sensitive": false, "warn-free": true, "info-personal-forced": true },
    must: ["個人向け無料版", "届け出たアカウント", "伏せ字にすれば可", "学習に使わない設定になっている", "【管理部署】"],
    mustNot: ["法人向けプラン", "契約内容や利用規約に変更がないか", "シングルサインオン"],
  },
  {
    name: "s3_enterprise_all",
    text: { company: "テスト工業", dept: "情報システム部", tools: "Microsoft Copilot、ChatGPT", reviewer: "部長", contact: "情シス（内線100）", date: "2027年4月1日" },
    radios: { plan: "enterprise", personal: "allow", sensitive: "approval", nda: "contract", contractors: "yes", byod: "yes", training: "no", cycle: "3か月" },
    ui: { "q-personal": true, "q-sensitive": true },
    must: ["Enterpriseプラン", "シングルサインオン", "派遣社員、業務委託先", "3か月ごと", "情報システム部の許可がある場合のみ可", "契約で外部サービスへの入力が認められている場合のみ可", "Microsoft Copilot", "ChatGPT", "部長の確認", "情シス（内線100）", "2027年4月1日から施行", "私物の端末（パソコン・スマートフォンなど）から利用する場合も"],
    mustNot: ["【例：社内のAI研修の受講】", "【会社名】"],
  },
  {
    name: "s4_business_mask",
    text: {},
    radios: { plan: "business", personal: "mask" },
    ui: { "q-personal": true, "q-sensitive": false },
    must: ["伏せ字にすれば可", "会社が発行したアカウント", "【会社名】", "契約内容や利用規約に変更がないか"],
    mustNot: ["業務に必要な範囲で入力可", "シングルサインオン"],
  },
];

(async () => {
  const browser = await chromium.launch();
  const errors = [];
  let failed = 0;
  for (const sc of SCENARIOS) {
    const ctx = await browser.newContext({ acceptDownloads: true });
    const page = await ctx.newPage();
    page.on("pageerror", (e) => errors.push(`${sc.name}: ${e.message}`));
    page.on("console", (m) => m.type() === "error" && errors.push(`${sc.name}: ${m.text()}`));
    await page.goto("file://" + HTML);
    for (const [k, v] of Object.entries(sc.text)) await page.fill(`[name="${k}"]`, v);
    for (const [k, v] of Object.entries(sc.radios)) await page.check(`input[name="${k}"][value="${v}"]`, { force: true });
    for (const [id, visible] of Object.entries(sc.ui)) {
      const isVis = await page.isVisible("#" + id);
      if (isVis !== visible) { failed++; console.log(`FAIL ${sc.name}: #${id} visible=${isVis}, expected ${visible}`); }
    }
    if (sc.name === "s1_default") await page.screenshot({ path: path.join(OUT, "ui.png"), fullPage: true });
    const [dl] = await Promise.all([page.waitForEvent("download"), page.click("#generate")]);
    const file = path.join(OUT, sc.name + ".docx");
    await dl.saveAs(file);
    const status = await page.textContent("#status");
    if (!status.includes("作成しました")) { failed++; console.log(`FAIL ${sc.name}: status=${status}`); }
    const text = execFileSync("pandoc", ["-t", "plain", "--wrap=none", file], { encoding: "utf8" });
    for (const m of sc.must) if (!text.includes(m)) { failed++; console.log(`FAIL ${sc.name}: missing "${m}"`); }
    for (const m of sc.mustNot) if (text.includes(m)) { failed++; console.log(`FAIL ${sc.name}: should not contain "${m}"`); }
    const expectName = `AI利用ガイドライン_${(sc.text.company || "自社")}.docx`;
    if (dl.suggestedFilename() !== expectName) { failed++; console.log(`FAIL ${sc.name}: filename ${dl.suggestedFilename()} (expected ${expectName}; run with a UTF-8 locale, e.g. LANG=C.UTF-8)`); }
    console.log(`${sc.name}: ${dl.suggestedFilename()} (${fs.statSync(file).size} bytes)`);
    await ctx.close();
  }
  // localStorage への保存と復元
  {
    const ctx = await browser.newContext();
    const page = await ctx.newPage();
    await page.goto("file://" + HTML);
    await page.fill('[name="company"]', "保存テスト株式会社");
    await page.check('input[name="plan"][value="enterprise"]', { force: true });
    await page.reload();
    const v = await page.inputValue('[name="company"]');
    const p = await page.isChecked('input[name="plan"][value="enterprise"]');
    if (v !== "保存テスト株式会社" || !p) { failed++; console.log("FAIL restore: ", v, p); } else console.log("restore: ok");
    await ctx.close();
  }
  await browser.close();
  if (errors.length) { failed += errors.length; console.log("JS errors:\n" + errors.join("\n")); }
  console.log(failed ? `\n${failed} check(s) FAILED` : "\nall checks passed");
  process.exit(failed ? 1 : 0);
})();
