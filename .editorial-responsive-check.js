const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { chromium } = require('/Users/raeez/.npm/_npx/e41f203b7505f1fb/node_modules/playwright');
const root = __dirname;
const out = path.join(root, '.editorial-responsive');
const final = process.argv.includes('--final');
fs.mkdirSync(out, { recursive: true });
let browser;

(async () => {
  browser = await chromium.launch({ headless: true, executablePath: '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
  const reports = [];
  for (const [state, widths] of [['before', [390, 1400]], ['after', [375, 390, 480, 680, 681, 768, 1024, 1400]]]) {
    for (const width of widths) {
      const page = await browser.newPage({ viewport: { width, height: 900 }, deviceScaleFactor: 1 });
      await page.route('**/*', route => /googletagmanager|google-analytics/.test(route.request().url()) ? route.abort() : route.continue());
      const file = state === 'before' ? (final ? '.monograph-responsive-label-baseline.html' : '.monograph-responsive-before.html') : 'momentum-monograph.html';
      await page.goto('file://' + path.join(root, file), { waitUntil: 'load', timeout: 60000 });
      await page.evaluate(() => document.fonts.ready);
      if (!await page.evaluate(() => document.body.innerText.includes('The ecosystem itself is the unit of analysis.'))) throw Error('Content assertion failed');
      await page.waitForTimeout(2000);
      const heights = [];
      for (let i = 0; i < 3; i++) {
        heights.push(await page.evaluate(() => document.documentElement.scrollHeight));
        await page.waitForTimeout(300);
      }
      if (new Set(heights).size !== 1) throw Error('Unstable render: ' + file + ' ' + width);
      const info = await page.evaluate(() => {
        const image = document.querySelector('[id="h.l4nuvwbo8jtt"] img');
        const link = [...document.querySelectorAll('.article-body a')].find(a => a.href.includes('1ycmoPuAK7jqdh0N9Rr6zwuVkVy0cviNk'));
        const box = e => { const b = e.getBoundingClientRect(); return { left: b.left, right: b.right, width: b.width, height: b.height, top: b.top + scrollY }; };
        return {
          clientWidth: document.documentElement.clientWidth,
          scrollWidth: document.documentElement.scrollWidth,
          fontStatus: document.fonts.status,
          textLength: document.body.innerText.length,
          imageFailures: [...document.images].filter(i => !i.complete || !i.naturalWidth).length,
          image: box(image), wrapper: box(image.parentElement), link: box(link),
          imageNaturalRatio: image.naturalWidth / image.naturalHeight,
          allImages: [...document.images].map(box),
          table: box(document.querySelector('.article-body table')),
          overflow: [...document.body.querySelectorAll('*')].map(e => ({ tag: e.tagName, id: e.id, box: box(e) })).filter(e => e.box.right > innerWidth + 1 || e.box.left < -1),
        };
      });
      fs.appendFileSync(path.join(out, (final ? 'final-' : '') + 'progress.jsonl'), JSON.stringify({state, width, heights, ...info}) + '\n');
      if (info.textLength < 100000 || info.fontStatus !== 'loaded' || info.imageFailures) throw Error('Incomplete render');
      if (state === 'after' && info.scrollWidth > width) throw Error('Overflow remains at ' + width);
      const screenshotPaths = [];
      if ([390, 1400].includes(width)) {
        for (const target of ['image', 'link']) {
          const top = info[target].top;
          await page.evaluate(y => window.scrollTo({ top: Math.max(0, y - 90), behavior: 'instant' }), top);
          await page.waitForTimeout(150);
          const shot = path.join(out, `${final ? 'final-' : ''}${state}-${width}-${target}.png`);
          await page.screenshot({ path: shot });
          screenshotPaths.push(shot);
        }
      }
      reports.push({ state, width, heights, ...info, screenshots: screenshotPaths });
      console.log(state, width, JSON.stringify({ scrollWidth: info.scrollWidth, image: info.image.width, wrapper: info.wrapper.width, linkRight: info.link.right, table: info.table.width, overflow: info.overflow.length }));
      await page.close();
    }
  }
  const before = reports.find(r => r.state === 'before' && r.width === 1400);
  const after = reports.find(r => r.state === 'after' && r.width === 1400);
  for (const key of ['heights', 'image', 'wrapper', 'link', 'table', 'allImages']) {
    if (JSON.stringify(before[key]) !== JSON.stringify(after[key])) throw Error('Desktop geometry changed: ' + key);
  }
  fs.writeFileSync(path.join(out, (final ? 'final-' : '') + 'measurements.json'), JSON.stringify({ sourceSha256: crypto.createHash('sha256').update(fs.readFileSync(path.join(root, 'momentum-monograph.html'))).digest('hex'), desktopGeometryUnchangedByCss: true, baselineIncludesAuthorizedLabelCleanup: final, reports }, null, 2));
  await browser.close();
})().catch(async e => { console.error(e); if (browser) await browser.close(); process.exit(1); });
