/* 27/12/2026 (tệp BCKTKT): bảng rộng 100 % ở trang dọc phải rộng bằng vùng chữ của trang dọc, không theo trang ngang ở section khác.
   Kiểm lúc mở, sau khi gõ trong bảng, ở máy tính, màn trong, điện thoại. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'pct-orient.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_pct_orient.py'), f]);
  const read = () => page.evaluate(() => {
    const H = document.querySelector('.doc-host:not([hidden])'), ps = [...H.querySelectorAll('.sheet-ov')].map((p) => p.getBoundingClientRect());
    return [...H.querySelectorAll('.body-ed > table')].map((t) => { const z = t.getBoundingClientRect().width / parseFloat(getComputedStyle(t).width); const over = [...t.rows].filter((r) => { const b = r.getBoundingClientRect(), y = b.top + b.height / 2, p = ps.find((q) => y >= q.top && y <= q.bottom); return !p || b.right > p.right || b.left < p.left; }).length; return { n: t.textContent.slice(0, 6), w: t.getBoundingClientRect().width / z, over }; });
  });
  const check = (l, where) => {
    expect.equal(l.length, 3);
    const doc = (11906 - 2835) / 15, ngang = (16838 - 2835) / 15;
    l.forEach((t, i) => expect.ok(Math.abs(t.w - (i < 2 ? doc : ngang)) < 1.5 && !t.over, `${where}: bảng ${i + 1} rộng đúng vùng chữ của trang ${JSON.stringify(t)}`));
  };
  for (const [ten, url, w, h] of [['máy tính', baseURL, 1366, 900], ['màn trong', baseURL + '?ff=tablet', 712, 829], ['điện thoại', baseURL + '?ff=phone', 390, 800]]) {
    step(ten + ': lúc mở và sau khi gõ trong bảng');
    await page.setViewportSize({ width: w, height: h }); await page.goto('about:blank');
    await W.openDocx(page, url, f, /BNGANG/); await W.settle(page, 600);
    check(await read(), ten);
    const c = page.locator('.doc-host:not([hidden]) .body-ed td', { hasText: 'BDOC 3.1' }).first(); await c.scrollIntoViewIfNeeded(); await c.click(); await page.keyboard.type(' thêm'); await W.settle(page, 600);
    check(await read(), ten + ' sau khi gõ');
  }
};
