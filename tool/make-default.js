// ツールを使えない購入者向けに、標準的な設定（標準型）で作ったWordファイルを出力する
const fs = require("fs");
const path = require("path");
const docx = require("docx");
const { build } = require("./src/guideline-builder.js");

const DEFAULT_ANSWERS = {
  plan: "business",
  personal: "allow",
  sensitive: "prohibit",
  nda: "prohibit",
  contractors: "no",
  byod: "no",
  training: "yes",
  cycle: "半年",
};

async function main(outPath, answers) {
  const buf = await docx.Packer.toBuffer(build(docx, answers));
  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  fs.writeFileSync(outPath, buf);
  console.log("saved", outPath);
}

if (require.main === module) {
  main(path.join(__dirname, "..", "kit", "03_AI利用ガイドライン_ひな形_標準型.docx"), DEFAULT_ANSWERS);
}
module.exports = { main, DEFAULT_ANSWERS };
