// Opens every .html page in the repo root in Chromium and fails on any JS error.
const { chromium } = require('playwright');
const path = require('path'); const fs = require('fs');
(async () => {
  const b = await chromium.launch(); let bad = 0;
  for (const f of fs.readdirSync('.').filter(f => f.endsWith('.html'))) {
    const p = await b.newPage(); const errs = [];
    p.on('pageerror', e => errs.push(e.message));
    p.on('console', m => m.type() === 'error' && errs.push(m.text()));
    await p.goto('file://' + path.resolve(f)); await p.waitForTimeout(1000);
    console.log(f, errs.length ? errs : 'OK'); bad += errs.length; await p.close();
  }
  await b.close(); process.exit(bad ? 1 : 0);
})();
