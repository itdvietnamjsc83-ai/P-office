/* Góp ý 27/12/2026 09:48: "vận hành thử lại toàn bộ các nút chức năng tránh tình trạng bị treo máy". Bấm mọi nút trên tệp 152 trang (nhân của bản Mac) thấy:
   - Đậm, Nghiêng, gõ chữ chia trang lại CẢ tài liệu (dấu vết chỗ sửa ghi theo nút chữ, WebKit thay nút chữ sau mỗi lệnh) – đứng 1,3 giây mỗi lần;
   - đổi Lề, Khổ giấy, Hướng ở tài liệu có trang ngang: đọc lề rồi ghi lề từng đoạn, trình duyệt dàn lại cả tài liệu hàng trăm lần – đứng 13 giây.
   Đếm số lần đo thay vì đo giây để kết quả không phụ thuộc máy nhanh hay chậm. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.addInitScript(() => {
    const c = (window.__cnt = { rect: 0, mix: 0 }); let wrote = false;
    const g = Element.prototype.getBoundingClientRect; Element.prototype.getBoundingClientRect = function () { c.rect++; return g.call(this); };
    const s = CSSStyleDeclaration.prototype.setProperty; CSSStyleDeclaration.prototype.setProperty = function (k, ...a) { if (k === '--sw') wrote = true; return s.call(this, k, ...a); };
    const cs = window.getComputedStyle; window.getComputedStyle = function (...a) { if (wrote) { c.mix++; wrote = false; } return cs.apply(window, a); };
  });
  const errs = []; page.on('pageerror', (e) => errs.push(String(e)));
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = join(out, 'long-commands.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_big_doc.py'), f, '10'], { timeout: 200000 });
  await W.openDocx(page, baseURL, f, /./); await W.settle(page, 1500);
  const pages = () => page.evaluate(() => document.querySelectorAll('.body-sec > .sheet').length);
  const n = await pages();
  const btn = (t) => page.locator(`.doc-host:not([hidden]) .ribbon button[title^="${t}"]`).first();
  const count = async (fn) => { await page.evaluate(() => { __cnt.rect = 0; __cnt.mix = 0; }); await fn(); await W.settle(page, 700); return page.evaluate(() => ({ ...__cnt })); };
  /** chọn 8 ký tự ở đoạn thân bài (hoặc đề mục) giữa tài liệu */
  const pick = (sel) => page.evaluate((sel) => {
    const L = [...document.querySelectorAll(sel)].filter((e) => !e.closest('table, .toc') && e.textContent.trim().length > 20), el = L[L.length >> 1]; el.closest('[contenteditable="true"]').focus({ preventScroll: true });
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); let t; while ((t = w.nextNode()) && t.length < 10); const r = document.createRange(); r.setStart(t, 0); r.setEnd(t, 8); getSelection().removeAllRanges(); getSelection().addRange(r);
  }, sel);

  step('Đậm, Nghiêng ở giữa tài liệu dài chỉ chia lại vài trang');
  await pick('.body-ed p'); await W.settle(page, 500);
  await page.evaluate(() => { window.__pgFull = true; }); const full = await count(() => btn('Đậm').click());
  await page.evaluate(() => { window.__pgFull = false; }); await count(() => btn('Đậm').click());
  for (const [sel, t] of [['.body-ed p', 'Đậm'], ['.body-ed p', 'Nghiêng'], ['.body-ed p', 'Nghiêng'], ['.body-ed h2, .body-ed h1', 'Đậm']]) {
    await pick(sel); await W.settle(page, 400); const c = await count(() => btn(t).click());
    expect.ok(c.rect < full.rect / 2, `${t} (${sel}): đo ${c.rect} lần, chia lại cả tài liệu là ${full.rect}`);
  }

  step('Trang ngang từ đây trở đi, đổi Lề: đọc hết rồi mới ghi; hoàn tác về như cũ');
  await page.locator('.doc-host:not([hidden]) nav.tabs button.tab:text-is("Bố cục")').click();
  for (const [b, item] of [['Hướng', 'Trang ngang từ đây'], ['Lề', 'Hẹp']]) {
    await pick('.body-ed p'); await btn(b).click();
    const c = await count(() => page.locator('[role="menu"] [role="menuitem"]', { hasText: item }).first().click());
    expect.ok(c.mix <= 6, `${b} › ${item}: đọc xen ghi ${c.mix} lần`); // trước khi sửa: mỗi đoạn một lần
    expect.ok((await pages()) !== n, 'số trang đổi theo khổ trang');
    await page.locator('.doc-host:not([hidden]) .qat button[title^="Hoàn tác"]').click(); await W.settle(page, 1200);
    expect.equal(await pages(), n, `hoàn tác ${b}: số trang như lúc mở`);
  }
  expect.deepEqual(errs, []);
};
