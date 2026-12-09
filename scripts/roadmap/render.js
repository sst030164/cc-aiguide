const { chromium } = require('playwright');
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage();
  await p.goto('file://' + __dirname + '/roadmap.html', { waitUntil: 'networkidle' });
  await p.evaluate(() => document.fonts.ready);
  // overflow check
  const over = await p.evaluate(() => [...document.querySelectorAll('.page')].map((pg, i) => {
    const foot = pg.querySelector('.foot').getBoundingClientRect().top;
    let maxB = 0; pg.querySelectorAll(':scope > *:not(.foot)').forEach(e => { if (!e.classList.contains('inner') && !e.classList.contains('band')) maxB = Math.max(maxB, e.getBoundingClientRect().bottom); });
    return [i + 1, Math.round(foot - maxB)];
  }));
  console.log('space above footer (px):', JSON.stringify(over));
  await p.pdf({ path: 'kit/01_導入ロードマップ.pdf', format: 'A4', printBackground: true, preferCSSPageSize: true });
  await b.close();
})();
