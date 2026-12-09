const { chromium } = require('playwright');
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 1700, height: 1000 }, deviceScaleFactor: 1 });
  await p.goto('file://' + __dirname + '/images.html', { waitUntil: 'networkidle' });
  await p.evaluate(() => document.fonts.ready);
  const names = { i1: '画像1_キット全体', i1sq: '画像0_BOOTHサムネイル_正方形', i2: '画像2_プロンプト集', i3: '画像3_ガイドライン', i4: '画像4_説明会スライド', i5: '画像5_効果測定シート' };
  for (const [id, n] of Object.entries(names)) {
    await p.locator('#' + id).screenshot({ path: `marketing/images/${n}.png` });
  }
  await b.close();
})();
