// ガイドライン作成ツールを、1つのHTMLファイルにまとめる（オフラインで動くように、ライブラリを埋め込む）
const fs = require("fs");
const path = require("path");

const docxDir = path.dirname(require.resolve("docx"));
const docxLib = fs.readFileSync(path.join(docxDir, "index.iife.js"), "utf8");
const builder = fs.readFileSync(path.join(__dirname, "src", "guideline-builder.js"), "utf8");
const template = fs.readFileSync(path.join(__dirname, "src", "app.html"), "utf8");

// </script> がスクリプト内に現れるとHTMLが壊れるため、念のためエスケープする
const safe = (js) => js.replace(/<\/script/gi, "<\\/script");
const html = template
  .replace("/*__DOCX__*/", () => safe(docxLib))
  .replace("/*__BUILDER__*/", () => safe(builder));
if (html.includes("/*__DOCX__*/") || html.includes("/*__BUILDER__*/")) throw new Error("placeholder not replaced");

const outDir = path.join(__dirname, "..", "kit");
fs.mkdirSync(outDir, { recursive: true });
const out = path.join(outDir, "03_AI利用ガイドライン作成ツール.html");
fs.writeFileSync(out, html);
console.log("built", out, Math.round(html.length / 1024) + " KB");
