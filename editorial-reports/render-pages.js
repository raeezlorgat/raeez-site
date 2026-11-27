const fs = require('fs');
const path = require('path');
const { chromium } = require('/Users/raeez/.npm/_npx/e41f203b7505f1fb/node_modules/playwright');
const root = path.resolve(__dirname, '..');
const out = path.join(__dirname, 'renders');
const assertions = JSON.parse(fs.readFileSync(path.join(__dirname, 'render-assertions.json'), 'utf8'));
fs.mkdirSync(out, { recursive: true });

(async () => {
  const browser = await chromium.launch({ headless: true, executablePath: '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
  const priorPath = path.join(out, 'render-checks.json');
  const reports = fs.existsSync(priorPath) ? JSON.parse(fs.readFileSync(priorPath, 'utf8')).filter(r => !process.argv.slice(2).includes(r.file)) : []; 
  for (const file of process.argv.slice(2)) {
    for (const [label, width, height] of [['desktop', 1440, 1000], ['narrow', 390, 844]]) {
      const page = await browser.newPage({ viewport: { width, height }, deviceScaleFactor: 1 });
      await page.route('**/*', route => /googletagmanager|google-analytics/.test(route.request().url()) ? route.abort() : route.continue());
      await page.goto('file://' + path.join(root, file), { waitUntil: 'load', timeout: 60000 });
      await page.evaluate(() => document.fonts.ready);
      if (!assertions[file] || !await page.evaluate(text => document.body.innerText.includes(text), assertions[file])) {
        throw new Error(file + ': revised-content assertion failed');
      }
      await page.waitForTimeout(2000);
      const heights = [];
      for (let i = 0; i < 3; i++) {
        heights.push(await page.evaluate(() => document.documentElement.scrollHeight));
        await page.waitForTimeout(300);
      }
      const info = await page.evaluate(() => ({
        title: document.title,
        textLength: document.body.innerText.length,
        width: document.documentElement.clientWidth,
        scrollWidth: document.documentElement.scrollWidth,
        fontStatus: document.fonts.status,
        imageFailures: [...document.images].filter(i => !i.complete || i.naturalWidth === 0).map(i => i.src.startsWith('data:') ? 'embedded image' : i.src),
        text: document.body.innerText.slice(0, 120),
      }));
      if (info.textLength < 200 || new Set(heights).size !== 1) throw new Error(file + ': unstable or empty render');
      const stem = path.basename(file, '.html') + '-' + label;
      await page.screenshot({ path: path.join(out, stem + '-top.png') });
      await page.evaluate(() => window.scrollTo(0, document.documentElement.scrollHeight / 2));
      await page.waitForTimeout(100);
      await page.screenshot({ path: path.join(out, stem + '-middle.png') });
      await page.evaluate(() => window.scrollTo(0, document.documentElement.scrollHeight));
      await page.waitForTimeout(100);
      await page.screenshot({ path: path.join(out, stem + '-end.png') });
      reports.push({ file, viewport: label, heights, ...info });
      console.log(file, label, JSON.stringify(info));
      await page.close();
    }
  }
  fs.writeFileSync(path.join(out, 'render-checks.json'), JSON.stringify(reports, null, 2));
  await browser.close();
})().catch(error => { console.error(error); process.exit(1); });
