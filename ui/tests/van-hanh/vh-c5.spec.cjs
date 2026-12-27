const kb = require('./lib/kb.cjs');
const D = '/tmp/kb/d/', O = '/tmp/kb/out/';
const SEL = { docx: '.body-ed', xlsx: 'td[data-a]', pptx: '.slide-stage .slide' };
const cnt = (t) => t.page.evaluate((H) => ({ pages: document.querySelectorAll(H + ' .body-sec .sheet').length, len: document.querySelector(H + ' .body-ed')?.textContent.length, tabs: [...document.querySelectorAll(H + ' .sheet-tabs button')].map((x) => x.textContent.trim()).join('|'), th: document.querySelectorAll(H + ' .thumbs .thumb').length }), t.H);
const contrast = (page, root) => page.evaluate((root) => {
  const P = (c) => { const m = c.match(/[\d.]+/g).map(Number); return c.startsWith('color(') ? [m[0] * 255, m[1] * 255, m[2] * 255, m[3] ?? 1] : [m[0], m[1], m[2], m[3] ?? 1]; }; const L = ([r, g, b]) => { const f = (v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }; return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b); };
  const bg = (e) => { let st = []; for (let x = e; x; x = x.parentElement) { const c = getComputedStyle(x); if (c.backgroundImage !== 'none') return null; const b = P(c.backgroundColor); if (b[3] > 0) { st.push(b); if (b[3] >= 1) break; } } let o = [255, 255, 255]; for (const b of st.reverse()) o = o.map((v, i) => v * (1 - b[3]) + b[i] * b[3]); return o; };
  const out = new Map(); const tw = document.createTreeWalker(document.querySelector(root), 4);
  for (let n; (n = tw.nextNode());) { const t = n.data.trim(); if (!t) continue; const e = n.parentElement, r = e.getBoundingClientRect(); if (!r.width || r.bottom < 0 || r.top > innerHeight) continue; if (e.closest('.slide, .body-ed, .sheet, .sheet-ov, option, .wm-prev, .shape-ic, [disabled], .disabled, .thumb, svg, .gal-item, .style-gal, td[data-a], .cc-swatch')) continue; const c = getComputedStyle(e); if (c.visibility === 'hidden' || +c.opacity < 0.5) continue; const b = bg(e); if (!b) continue; const f = P(c.color); if (f[3] < 0.1) continue; const a = L(f), z = L(b); const k = (Math.max(a, z) + 0.05) / (Math.min(a, z) + 0.05); if (k < 4) out.set(t.slice(0, 24) + '|' + e.className, +k.toFixed(2)); }
  return [...out].slice(0, 12);
}, root);
module.exports = kb({
  '069': async (t) => {
    const { page, H } = t;
    for (const [f, ext, ed] of [['old/bao-cao.doc', 'docx'], ['old/dutoan.xls', 'xlsx'], ['old/chieu40.ppt', 'pptx']]) {
      const s0 = Date.now(); await t.open(D + f, SEL[ext], 300); await page.waitForFunction((H) => !document.querySelector(H + ' .work-loading'), H, { timeout: 30000 }); await t.wait(2500); const a = await cnt(t); t.note([f, Date.now() - s0, a, await t.toast()]); await t.shot('-' + ext);
      if (ext === 'docx') { await page.locator(H + ' .body-ed').click({ position: { x: 200, y: 200 } }); await page.keyboard.press('Control+Home'); await page.keyboard.type('X'); }
      if (ext === 'xlsx') { await page.locator(H + ' .namebox').first().fill('J5'); await page.locator(H + ' .namebox').first().press('Enter'); await page.keyboard.type('77'); await page.keyboard.press('Enter'); }
      if (ext === 'pptx') { await page.locator(H + ' .thumbs .thumb').nth(3).click(); await page.keyboard.press('Delete'); }
      await t.wait(300); const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); t.ok(d.suggestedFilename().endsWith('.' + ext), 'lưu ra định dạng mới', d.suggestedFilename()); const out = O + '069.' + ext; await d.saveAs(out);
      await t.open(out, SEL[ext], 300); const t1 = Date.now(); await page.waitForFunction((H) => !document.querySelector(H + ' .work-loading'), H, { timeout: 30000 }); t.note('mở lại ' + (Date.now() - t1)); await t.wait(2500); const b = await cnt(t); if (ext === 'pptx') t.ok(b.th === a.th - 1, 'số trang chiếu', [a, b]); else t.ok(a.pages === b.pages && a.tabs === b.tabs, 'mở lại giữ số trang/trang tính', [a, b]);
      t.sh('soffice', ['-env:UserInstallation=file:///tmp/lo' + (process.env.E2E_PORT || 1), '--headless', '--convert-to', 'pdf', '--outdir', '/tmp/kb/lo', out]); t.ok(require('node:fs').existsSync('/tmp/kb/lo/069.pdf'), 'LibreOffice đọc được');
    }
  },
  '053': async (t) => {
    const { page, H } = t;
    for (const [f, ext] of [['m.docm', 'docx'], ['m.xlsm', 'xlsx'], ['m.pptm', 'pptx']]) {
      await t.open(D + f, SEL[ext], 800); t.note(await page.$$eval(H + ' .unsup, ' + H + ' .banner, ' + H + ' .notice', (l) => l.map((e) => e.innerText)));
      if (ext === 'xlsx') { await page.locator(H + ' .namebox').first().fill('C5'); await page.locator(H + ' .namebox').first().press('Enter'); await page.keyboard.type('7'); await page.keyboard.press('Enter'); } else if (ext === 'docx') { await page.locator(H + ' .body-ed p').first().click(); await page.keyboard.type('X'); }
      const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); t.ok(d.suggestedFilename() === f, 'giữ đuôi macro', d.suggestedFilename()); await d.saveAs(O + f);
      t.ok(t.py("import sys,zipfile;z=zipfile.ZipFile(sys.argv[1]);print(any(n.endswith('vbaProject.bin') for n in z.namelist()) and b'macroEnabled' in z.read('[Content_Types].xml') and any(b'vbaProject.bin' in z.read(n) for n in z.namelist() if n.endswith('.rels')))", O + f) === 'True', f + ': giữ phần macro');
    }
  },
  '080': async (t) => {
    const { page, H } = t; await t.go('writer');
    for (const [q, w] of [['in dam', /Đậm|đậm/], ['canh giua', /giữa/i], ['muc luc', /Mục lục/i], ['mục lục', /Mục lục/]]) { await page.keyboard.press('Alt+q'); await page.keyboard.type(q); await t.wait(250); await t.shot('-q'); const r = await page.$$eval(H + ' .search-pop button, ' + H + ' .search-results button, ' + H + ' [class*="search"] button', (l) => l.map((e) => e.innerText.replace(/\s+/g, ' '))); t.ok(r.some((x) => w.test(x)), 'Alt+Q: ' + q, r); t.note(r.slice(0, 5)); for (let i = 0; i < 20; i++) await page.keyboard.press('Backspace'); await page.keyboard.press('Escape'); }
  },
  '060': async (t) => {
    const { page, H } = t; const seen = new Set();
    for (const [app, tabs] of [['writer', ['Trang đầu', 'Chèn', 'Thiết kế', 'Bố cục', 'Tham chiếu', 'Thư tín', 'Xem lại', 'Xem']], ['sheet', null], ['slide', null]]) {
      await t.go(app); await page.evaluate(() => localStorage.setItem('po-theme', 'dark')); await page.locator(H + ' button[title*="ối"][title*="iao diện"], ' + H + ' button[aria-label*="tối"]').first().click().catch(() => t.note('không thấy nút tối')); await t.wait(200); t.note(await page.evaluate(() => document.documentElement.dataset.theme + '|' + document.documentElement.className + '|' + document.body.className));
      const T = await page.$$eval(H + ' nav.tabs button.tab', (l) => l.map((e) => e.textContent.trim()));
      for (const x of T) { await t.tab(x); await t.wait(120); const c = await contrast(page, H); for (const k of c) seen.add(app + ' ' + k.join(' ')); if (x === 'Tệp') { for (const b of ['Thông tin', 'In', 'Tùy chọn']) { await page.locator(`${H} button`).filter({ hasText: new RegExp('^\\s*' + b + '\\s*$') }).first().click(); await t.wait(150); const c2 = await contrast(page, H); for (const k of c2) seen.add(app + ' ' + k.join(' ')); } await page.keyboard.press('Escape'); } }
      await t.shot('-' + app); await page.evaluate(() => localStorage.setItem('po-theme', 'light')); await page.reload();
    } t.ok(!seen.size, 'chữ đọc rõ ở giao diện tối', [...seen]);
  },
});
