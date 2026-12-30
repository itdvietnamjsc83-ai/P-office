/* 30/12/2026 – người dùng báo chế độ người thuyết trình ở màn trong máy gập bị mất nửa phải của trang tiếp theo và ô ghi chú.
   Mọi thứ phải nằm gọn trong màn hình ở mọi cỡ máy, mọi cỡ cửa sổ máy tính; nhãn đọc được; ghi chú dài cuộn trong ô. */
const path = require('path');
const { touch } = require('./lib/touch.cjs');
module.exports = async ({ browser, baseURL, expect, step }) => {
  if (browser.browserType().name() !== 'chromium') { step('Cần CDP'); return; }
  const L = (s) => path.join(__dirname, '../fixtures/compat', s);
  const run = async (ff, sizes, file) => {
    const m = ff !== 'desktop', cx = await browser.newContext({ viewport: { width: sizes[0][0], height: sizes[0][1] }, hasTouch: m, isMobile: m }), p = await cx.newPage(), errs = [];
    p.on('pageerror', (e) => errs.push(e.message)); await p.addInitScript((mb) => { window.__poMobile = mb; Element.prototype.requestFullscreen = () => Promise.reject(new Error('thử')); }, m);
    if (file) {
      await p.goto(baseURL + '?ff=' + ff); const [fc] = await Promise.all([p.waitForEvent('filechooser'), p.locator('button.launch.open:visible').first().click()]); await fc.setFiles(L(file));
    } else await p.goto(baseURL + '?ff=' + ff + '#slide');
    await p.waitForSelector('.doc-host:not([hidden]) .slide-stage .slide');
    const V = '.doc-host:not([hidden]) ';
    if (!(await p.locator(V + '.notes-pane .notes').count())) { const b = p.locator(V + '.st-view[title^="Ghi chú"]'); if (await b.count()) await b.first().evaluate((e) => e.click()); await p.waitForTimeout(200); }
    await p.evaluate(([q]) => { const t = document.querySelector(q + '.notes-pane .notes'); if (!t) return; const v = 'Nói chậm, nhấn vào ba ý chính của trang này. '.repeat(40); Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(t, v); t.dispatchEvent(new Event('input', { bubbles: true })); }, [V]);
    const { cmd } = await touch({ cx, p, baseURL, expect, step, ff, who: ff }); await cmd('Trình chiếu', 'Chế độ người thuyết trình'); await p.waitForSelector('.show.presenter .pv-notes');
    for (const [w, h, name] of sizes) {
      await p.setViewportSize({ width: w, height: h }); await p.waitForTimeout(250);
      const r = await p.evaluate(([w, h]) => {
        const bad = [], box = (q) => { const e = document.querySelector('.show.presenter ' + q); if (!e) { bad.push('thiếu ' + q); return null; } const b = e.getBoundingClientRect(); if (b.left < -0.5 || b.top < -0.5 || b.right > w + 0.5 || b.bottom > h + 0.5) bad.push(`${q} [${[b.left, b.top, b.right, b.bottom].map(Math.round)}]`); return b; };
        const main = box('.pv-stage .show-slide'), next = box('.pv-next > :last-child'), note = box('.pv-notes'); box('.pv-clock'); box('.pv-tools'); box('.pv-nh button:last-of-type');
        const lum = (c) => { const v = c.match(/[\d.]+/g).slice(0, 3).map((x) => { x /= 255; return x <= 0.03928 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4; }); return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]; };
        const bg = lum(getComputedStyle(document.querySelector('.show.presenter')).backgroundColor), ct = [...document.querySelectorAll('.show.presenter .muted')].map((e) => (lum(getComputedStyle(e).color) + 0.05) / (bg + 0.05));
        const hit = (a, b) => a && b && a.left < b.right - 1 && b.left < a.right - 1 && a.top < b.bottom - 1 && b.top < a.bottom - 1;
        const tools = document.querySelector('.show.presenter .pv-tools').getBoundingClientRect();
        if (hit(main, next) || hit(main, note) || hit(next, note) || hit(tools, note) || hit(tools, next) || hit(tools, main)) bad.push('đè nhau');
        return { bad, main: [main.width, main.height].map(Math.round), next: [next.width, next.height].map(Math.round), note: [note.width, note.height].map(Math.round), ct: Math.min(...ct) };
      }, [w, h]);
      if (process.env.PV_SHOT) await p.screenshot({ path: `${process.env.PV_SHOT}/${ff}-${w}x${h}${file ? '-43' : ''}.png` });
      const who = `${name} ${w}×${h}${file ? ' (trang 4:3)' : ''}`;
      expect.equal(r.bad.join('; '), '', who + ': tràn hoặc đè');
      if (file) expect.ok(Math.abs(r.main[0] / r.main[1] - 4 / 3) < 0.02, who + ': phải là trang 4:3 ' + r.main);
      expect.ok(r.ct >= 7, `${who}: nhãn phải rõ trên nền tối, tương phản ${r.ct.toFixed(1)}`);
      expect.ok(r.note[0] >= 150 && r.note[1] >= 70, `${who}: ô ghi chú quá nhỏ ${r.note}`);
      expect.ok(r.main[0] > r.next[0] * 1.3, `${who}: trang đang chiếu phải lớn hơn trang tiếp theo ${r.main} / ${r.next}`);
      if (!file) for (const t of ['Bút và con trỏ laser', 'Thêm']) {
        await p.locator(`.pv-tools button[title="${t}"]`).click(); const m = await p.locator('.pv-tools .show-menu').boundingBox();
        expect.ok(m.x >= 0 && m.y >= 0 && m.x + m.width <= w && m.y + m.height <= h, `${who}: bảng chọn "${t}" tràn màn hình ${JSON.stringify(m)}`); await p.locator(`.pv-tools button[title="${t}"]`).click();
      }
      step(`${who}: trang ${r.main.join('×')}, tiếp theo ${r.next.join('×')}, ghi chú ${r.note.join('×')}`);
    }
    if (!file) expect.ok(await p.evaluate(() => { const e = document.querySelector('.pv-notes'); return e.scrollHeight > e.clientHeight + 10; }), 'ghi chú dài phải cuộn trong ô');
    expect.equal(errs.join('|'), ''); await cx.close();
  };
  const P = [[384, 832, 'Điện thoại dọc'], [360, 640, 'Điện thoại nhỏ']];
  const T = [[712, 829, 'Màn trong máy gập'], [829, 712, 'Màn trong, xoay ngang'], [816, 906, 'Màn trong'], [906, 816, 'Màn trong, xoay ngang'], [832, 384, 'Điện thoại ngang'], [1280, 800, 'Máy tính bảng'], [712, 415, 'Gập nửa']];
  const D = [[1920, 1040, 'Máy tính'], [2560, 1300, 'Màn lớn'], [1366, 700, 'Máy tính'], [1024, 700, 'Cửa sổ nhỏ, DeX'], [900, 600, 'Cửa sổ nhỏ, DeX'], [700, 900, 'Cửa sổ dọc']];
  // nhánh máy tính không có bố cục di động: thử cả các cỡ đó như cửa sổ máy tính thu nhỏ
  if (!require('fs').existsSync(path.join(__dirname, '../../src/shell/formfactor.ts'))) { await run('desktop', [...D, ...T, ...P]); await run('desktop', [...D, ...T], 'p06_4x3_nhieu_trang.pptx'); return; }
  await run('phone', P); await run('tablet', T); await run('desktop', D);
  await run('phone', P, 'p06_4x3_nhieu_trang.pptx'); await run('tablet', T, 'p06_4x3_nhieu_trang.pptx'); await run('desktop', D, 'p06_4x3_nhieu_trang.pptx');
};
