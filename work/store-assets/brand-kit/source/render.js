// Usage: node render.js jobs.json   jobs: [{src, out, w, h, html?:bool, pdf?:bool, transparent?:bool}]
const { chromium } = require('playwright');
const fs = require('fs');
(async () => {
  const jobs = JSON.parse(fs.readFileSync(process.argv[2]));
  const b = await chromium.launch();
  const p = await b.newPage({ deviceScaleFactor: 1 });
  for (const j of jobs) {
    await p.setViewportSize({ width: j.w, height: j.h });
    if (j.html) await p.goto('file://' + j.src);
    else {
      const svg = fs.readFileSync(j.src, 'utf8').replace(/^<svg([^>]*?) width="[^"]*" height="[^"]*"/, `<svg$1 width="${j.w}" height="${j.h}" preserveAspectRatio="none" style="display:block"`);
      await p.setContent(`<html><body style="margin:0;background:transparent">${svg}</body></html>`);
    }
    await p.evaluate(() => document.fonts.ready);
    await p.waitForTimeout(150);
    if (j.pdf) await p.pdf({ path: j.pdf, width: j.w + 'px', height: j.h + 'px', printBackground: true, pageRanges: '1' });
    await p.screenshot({ path: j.out, omitBackground: !!j.transparent });
  }
  await b.close();
})();
