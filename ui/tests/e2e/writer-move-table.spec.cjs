/* W145 (28/12/2026): nắm ô vuông góc bảng kéo bảng tới chỗ bất kỳ trong trang – bảng hẹp thì chữ chạy bên cạnh, bảng rộng xen giữa hai đoạn, thả xuống giấy
   trắng thì nằm đúng chỗ thả; kéo sang trang khác; Esc bỏ; Hoàn tác một bước; lưu DOCX mở lại đúng chỗ. */
const { join } = require('path'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1300, height: 1000 }); await page.goto(baseURL + '#writer'); const H = '.doc-host:not([hidden]) '; await page.waitForSelector(H + '.body-ed'); await page.keyboard.press('Control+n'); await page.waitForTimeout(500);
  const T = H + '.body-ed table', fill = async (w) => { await page.evaluate(([H, w]) => {
    const e = document.querySelector(H + '.body-ed'), P = (i) => `<p>Đoạn ${i}: ${'chữ chạy quanh bảng để xem dòng có tránh bảng không, '.repeat(4)}</p>`, c = '<td style="border:0.5pt solid #000"><p>ô</p></td>';
    e.innerHTML = P(1) + `<table style="width:${w}pt;border-collapse:collapse"><tbody><tr>${c + c}</tr><tr>${c + c}</tr></tbody></table>` + [2, 3, 4, 5].map(P).join(''); e.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector(H + '.writer-scroll').scrollTop = 0;
  }, [H, w]); await W.settle(page, 400); };
  const box = () => page.$eval(T, (t) => { const r = t.getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height }; });
  const paper = () => page.$eval(H + '.sheet', (t) => { const r = t.getBoundingClientRect(); return { x: r.left, y: r.top, r: r.right }; });
  const grab = async () => { const b = await box(); await page.mouse.move(b.x + 30, b.y + 12); await page.waitForSelector(H + '.tt-handle'); const h = await page.locator(H + '.tt-handle').boundingBox(); await page.mouse.move(h.x + 7, h.y + 7); await page.mouse.down(); return { h, b }; };
  /** kéo sao cho góc trên trái bảng tới (x, y) */
  const to = async (x, y, up = true) => { const { h, b } = await grab(); await page.mouse.move(h.x + 7 + (x - b.x) / 2, h.y + 7 + (y - b.y) / 2, { steps: 3 }); await page.mouse.move(h.x + 7 + x - b.x, h.y + 7 + y - b.y, { steps: 3 }); if (!up) return; await page.mouse.up(); await W.settle(page, 450); };
  /** không dòng chữ nào đè lên bảng */
  const clash = () => page.evaluate((H) => { const e = document.querySelector(H + '.body-ed'), q = e.querySelector('table').getBoundingClientRect(); return [...e.querySelectorAll(':scope > p')].flatMap((p) => { const r = document.createRange(); r.selectNodeContents(p); return [...r.getClientRects()]; }).filter((r) => r.width > 2 && r.left < q.right - 1 && r.right > q.left + 1 && r.top + 4 < q.bottom && r.bottom - 4 > q.top).length; }, H);
  const near = (b, x, y, t = 4) => expect.ok(Math.abs(b.x - x) <= t && Math.abs(b.y - y) <= t, `bảng ở ${b.x.toFixed(1)}, ${b.y.toFixed(1)}; thả ${x.toFixed(1)}, ${y.toFixed(1)}`);

  step('Bảng hẹp: khung nét đứt theo chuột; thả giữa trang nằm đúng chỗ, chữ chạy bên cạnh, không đè');
  await fill(140); const p = await paper(), b0 = await box(); await to(p.x + 200, p.y + 300, false); expect.equal(await page.locator('.tt-ghost').count(), 1); await page.mouse.up(); await W.settle(page, 450);
  expect.equal(await page.locator('.tt-ghost').count(), 0); near(await box(), p.x + 200, p.y + 300); expect.equal(await clash(), 0, 'chữ đè bảng');
  step('Kéo tiếp sang phải, lên trên; Hoàn tác từng bước');
  await to(p.x + 480, p.y + 190); near(await box(), p.x + 480, p.y + 190); expect.equal(await clash(), 0);
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 400); near(await box(), p.x + 200, p.y + 300); await page.keyboard.press('ControlOrMeta+y'); await W.settle(page, 400); near(await box(), p.x + 480, p.y + 190);
  step('Thả xuống phần giấy trắng cuối trang; lưu DOCX mở lại: đúng chỗ cũ');
  await to(p.x + 300, p.y + 700); near(await box(), p.x + 300, p.y + 700); await to(p.x + 260, p.y + 330); const s1 = await box(); near(s1, p.x + 260, p.y + 330);
  const f = await W.saveDocx(page, join(out, 'mv.docx')); await W.openDocx(page, baseURL, f, /Đoạn 1/); await W.settle(page, 500); let q = await paper(), r = await box(); near({ x: r.x - q.x, y: r.y - q.y }, s1.x - p.x, s1.y - p.y, 6); expect.equal(await clash(), 0, 'mở lại không đè');
  step('Esc khi đang kéo: bảng ở nguyên chỗ');
  await to(q.x + 150, q.y + 600, false); await page.keyboard.press('Escape'); await page.mouse.up(); await W.settle(page, 300); near(await box(), r.x, r.y, 1);

  step('Bảng rộng: thả giữa hai đoạn thì xen vào giữa, lệch ngang theo tay; thả xuống giấy trắng thì đúng độ cao');
  await page.goto(baseURL + '#writer'); await page.reload(); await page.waitForSelector(H + '.body-ed'); await page.keyboard.press('Control+n'); await page.waitForTimeout(500); await fill(420); q = await paper();
  const p4 = await page.$$eval(H + '.body-ed > p', (l) => l[3].getBoundingClientRect().top); const h0 = (await box()).h; await to(q.x + 100, p4 - h0 + 4);
  expect.equal(await page.$eval(T, (t) => t.nextElementSibling.textContent.slice(0, 6)), 'Đoạn 4'); expect.ok(Math.abs((await box()).x - q.x - 100) < 3); expect.equal(await clash(), 0);
  await to(q.x + 90, q.y + 850); near(await box(), q.x + 90, q.y + 850); expect.equal(await clash(), 0);
};
