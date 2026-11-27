const fs = require('fs');
const path = require('path');
const { chromium } = require('/Users/raeez/.npm/_npx/e41f203b7505f1fb/node_modules/playwright');
const root = __dirname;
const out = path.join(root, 'QA-REPAIRS-RENDERS');
fs.mkdirSync(out, { recursive: true });

(async () => {
    const browser = await chromium.launch({ headless: true, executablePath: '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
    const reports = [];
    for (const file of ['archai.html', 'licc-blueprint.html', 'prefabricated-construction.html', 'mass.html']) {
        const page = await browser.newPage({ viewport: { width: 1440, height: 1000 }, deviceScaleFactor: 1 });
        await page.route('**/*', route => /googletagmanager|google-analytics/.test(route.request().url()) ? route.abort() : route.continue());
        await page.goto('file://' + path.join(root, file), { waitUntil: 'load', timeout: 60000 });
        await page.evaluate(() => document.fonts.ready);
        await page.waitForTimeout(2000);
        for (const width of [1440, 1024, 768, 480, 390, 375]) {
            const height = width > 680 ? 1000 : 844;
            await page.setViewportSize({ width, height });
            await page.evaluate(() => window.scrollTo(0, 0));
            const heights = [];
            for (let i = 0; i < 3; i++) {
                heights.push(await page.evaluate(() => document.documentElement.scrollHeight));
                await page.waitForTimeout(200);
            }
            const info = await page.evaluate(() => {
                const rgb = color => color.match(/[\d.]+/g).slice(0, 3).map(Number);
                const lum = c => c.map(v => v / 255).map(v => v <= .04045 ? v / 12.92 : ((v + .055) / 1.055) ** 2.4).reduce((sum, v, i) => sum + v * [.2126, .7152, .0722][i], 0);
                const contrast = (a, b) => { const x = lum(rgb(a)), y = lum(rgb(b)); return (Math.max(x, y) + .05) / (Math.min(x, y) + .05); };
                const background = getComputedStyle(document.body).backgroundColor;
                const tables = [...document.querySelectorAll('.article-body table')].map(el => ({ width: el.getBoundingClientRect().width, clientWidth: el.clientWidth, scrollWidth: el.scrollWidth, overflowX: getComputedStyle(el).overflowX }));
                const images = [...document.images].map(el => { const r = el.getBoundingClientRect(); return { left: r.left, right: r.right, width: r.width, height: r.height, naturalWidth: el.naturalWidth, naturalHeight: el.naturalHeight, ratioError: Math.abs((r.width / r.height) / (el.naturalWidth / el.naturalHeight) - 1), complete: el.complete }; });
                const labels = [...document.querySelectorAll('.section-title,.stat-label')].map(el => { const c = getComputedStyle(el); return { className: el.className, color: c.color, fontSize: c.fontSize, contrast: contrast(c.color, background) }; });
                return { width: document.documentElement.clientWidth, scrollWidth: document.documentElement.scrollWidth, textLength: document.body.innerText.length, fontStatus: document.fonts.status, tables, images, labels };
            });
            if (new Set(heights).size !== 1 || info.textLength < 200 || info.fontStatus !== 'loaded') throw new Error(file + ': unstable or empty render');
            if (info.scrollWidth > width) throw new Error(file + ': page overflow at ' + width + ': ' + info.scrollWidth);
            if (info.images.some(i => !i.complete || i.naturalWidth === 0)) throw new Error(file + ': failed image');
            if (file === 'prefabricated-construction.html' && width <= 680 && info.images.some(i => i.right > width || i.ratioError > .01)) throw new Error(file + ': image crop or distortion');
            if (info.labels.some(i => i.contrast < 4.5)) throw new Error(file + ': label contrast');
            reports.push({ file, viewport: width, heights, ...info });
            console.log(file, width, 'PASS', 'scrollWidth=' + info.scrollWidth);
            if (width === 1440 || width === 390) {
                const label = width === 1440 ? 'desktop' : 'narrow';
                const targetY = await page.evaluate(file => {
                    if (file === 'prefabricated-construction.html') {
                        const img = [...document.images].find(el => el.getAttribute('style').includes('564.50px'));
                        if (!img) throw new Error('Exterior image missing');
                        return img.getBoundingClientRect().top + window.scrollY - 70;
                    }
                    const text = file === 'archai.html' ? '6.5 Surplus allocation' : file === 'licc-blueprint.html' ? 'MIT Faculty Contacts (Priority Order)' : 'Jurisdictions as Nodes';
                    const el = [...document.querySelectorAll('h1,h2,h3,h4,p')].find(el => el.textContent.trim().toLowerCase() === text.toLowerCase());
                    if (!el) throw new Error('Target missing: ' + text);
                    return el.getBoundingClientRect().top + window.scrollY - 90;
                }, file);
                await page.evaluate(y => window.scrollTo(0, y), targetY);
                await page.waitForTimeout(200);
                await page.screenshot({ path: path.join(out, file.replace('.html', '') + '-' + label + '-target.png') });
                if (file === 'licc-blueprint.html' && width === 390) {
                    await page.evaluate(() => {
                        const table = [...document.querySelectorAll('table')].find(el => el.textContent.startsWith('FacultyDepartmentEmail/WebApproach Strategy'));
                        if (!table) throw new Error('Faculty table missing');
                        table.scrollLeft = table.scrollWidth;
                    });
                    await page.waitForTimeout(100);
                    await page.screenshot({ path: path.join(out, 'licc-blueprint-narrow-scrolled.png') });
                }
            }
        }
        await page.close();
    }
    fs.writeFileSync(path.join(out, 'checks.json'), JSON.stringify(reports, null, 2));
    await browser.close();
})().catch(error => { console.error(error); process.exit(1); });
