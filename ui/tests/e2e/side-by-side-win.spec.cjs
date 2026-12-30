/* C22 (31/12/2026): Xem song song giữa các CỬA SỔ khác nhau: bảng chọn liệt kê tài liệu của mọi cửa sổ; các cửa sổ được xếp cạnh nhau, cuộn cùng nhau,
   tắt ở cửa sổ nào cũng được; đóng một cửa sổ thì tự tắt; Đưa vào cửa sổ này giữ nội dung chưa lưu. Bản cài đặt: gọi đúng lệnh xếp cửa sổ của vỏ. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const A = '.doc-host.act', D = '.dlg[aria-label="Chia màn hình"]';
  const btn = (l) => `${A} .ribbon button:has(.rb-label:text-is("${l}"))`;
  const view = async (p) => { await p.click(`${A} nav.tabs button.tab:text-is("Xem")`); };
  const lit = (p) => p.$eval(btn('Xem song song'), (b) => b.classList.contains('on') || b.classList.contains('active') || b.getAttribute('aria-pressed') === 'true');
  const open = async (label, app, sel) => {
    const p = label ? await page.context().newPage() : page; p.on('pageerror', (e) => { throw e; });
    // giả vỏ máy tính: ghi lại lệnh xếp cửa sổ
    await p.addInitScript((label) => { if (window.top !== window) return; window.__calls = []; window.__fakeLabel = label; const t = { core: { invoke: async (c, a) => { if (c.includes('place_window')) window.__calls.push([c, ...(a ? [a.x, a.y, a.w, a.h, a.lead] : [])]); if (c === 'tile_area') return [0, 25, 1920, 1000]; return null; } }, webview: { getCurrentWebview: () => ({ onDragDropEvent: async () => () => {}, setZoom: async () => {} }) }, window: { getCurrentWindow: () => ({ label, setTitle: async () => {}, close: async () => {}, setFocus: async () => {}, onCloseRequested: async () => () => {} }) } }; window.__setShell = () => { window.__TAURI__ = t; }; }, label || 'main');
    await p.goto(baseURL + '#' + app); await p.waitForSelector(`${A} ${sel}`); await p.evaluate(() => window.__setShell()); return p;
  };
  const p1 = await open('', 'writer', '.body-ed'), p2 = await open('w1', 'writer', '.body-ed'), p3 = await open('w2', 'sheet', '.sheet-scroll');
  const fill = (p, k) => p.evaluate((k) => { const ed = document.querySelector('.doc-host.act .body-ed'); ed.innerHTML = Array.from({ length: 150 }, (_, i) => `<p>${k} dòng ${i + 1}</p>`).join(''); ed.dispatchEvent(new Event('input', { bubbles: true })); }, k);
  await fill(p1, 'Một'); await fill(p2, 'Hai'); await p1.waitForTimeout(600);

  step('Bảng chọn liệt kê tài liệu của hai cửa sổ kia, chọn được nhiều cửa sổ');
  await p1.bringToFront(); await view(p1); await p1.click(btn('Xem song song')); await p1.waitForFunction((D) => document.querySelectorAll(D + ' section[aria-label^="Cửa sổ "] input').length === 2, D);
  expect.ok(/Cửa sổ 2.*Cửa sổ 3/s.test(await p1.$eval(D, (e) => e.textContent))); expect.equal(await p1.locator(`${D} .sbs-doc input:checked`).count(), 0);
  await p1.locator(`${D} section[aria-label^="Cửa sổ "] .sbs-doc`).nth(0).click(); await p1.locator(`${D} section[aria-label^="Cửa sổ "] .sbs-doc`).nth(1).click(); expect.equal(await p1.locator(`${D} .sbs-doc input:checked`).count(), 2);
  await p1.screenshot({ path: join(out, 'sbs-chon-cua-so.png') });
  await p1.click(`${D} .btn.primary`); await p1.waitForSelector(D, { state: 'detached' });
  await p1.waitForTimeout(600); const calls = (p) => p.evaluate(() => window.__calls);
  expect.deepEqual(await calls(p1), [['place_window', 0, 25, 640, 1000, true]]); expect.deepEqual(await calls(p2), [['place_window', 640, 25, 640, 1000, false]]); expect.deepEqual(await calls(p3), [['place_window', 1280, 25, 640, 1000, false]]);
  await p2.bringToFront(); await view(p2); await p3.bringToFront(); await view(p3); expect.ok((await lit(p1)) && (await lit(p2)) && (await lit(p3)), 'nút sáng ở cả ba cửa sổ');

  step('Cuộn một cửa sổ: các cửa sổ kia cuộn cùng lượng; tắt Cuộn đồng bộ có hiệu lực ở mọi cửa sổ');
  const W = `${A} .writer-scroll`, S = `${A} .sheet-scroll:not(.idle)`; const top = (p, s) => p.$eval(s, (e) => e.scrollTop); await p1.waitForTimeout(500);
  await p1.bringToFront(); await p1.$eval(W, (e) => { e.scrollTop += 400; }); await p1.waitForTimeout(400); expect.equal(await top(p2, W), 400); expect.equal(await top(p3, S), 400);
  await p2.bringToFront(); await p2.$eval(W, (e) => { e.scrollTop -= 150; }); await p2.waitForTimeout(400); expect.equal(await top(p1, W), 250); expect.equal(await top(p2, W), 250);
  await p2.click(btn('Cuộn đồng bộ')); await p2.$eval(W, (e) => { e.scrollTop += 100; }); await p2.waitForTimeout(300); expect.equal(await top(p1, W), 250); await p1.bringToFront(); await p1.$eval(W, (e) => { e.scrollTop += 50; }); await p1.waitForTimeout(300); expect.equal(await top(p2, W), 350);

  step('Đặt lại vị trí cửa sổ: xếp lại; tắt ở cửa sổ khác: cả ba cùng tắt, cửa sổ về vị trí cũ');
  await p1.click(btn('Đặt lại vị trí cửa sổ')); await p1.waitForTimeout(600); for (const p of [p1, p2, p3]) expect.equal((await calls(p)).length, 2);
  await p2.bringToFront(); await p2.click(btn('Xem song song')); await p2.waitForTimeout(300); expect.ok(!(await lit(p1)) && !(await lit(p2)) && !(await lit(p3)));
  for (const p of [p1, p2, p3]) expect.deepEqual((await calls(p)).slice(2), [['unplace_window']]);

  step('Đóng một cửa sổ khi đang xem hai cửa sổ: cửa sổ còn lại tự tắt và báo');
  await p1.bringToFront(); await p1.click(btn('Xem song song')); await p1.waitForFunction((D) => document.querySelectorAll(D + ' section[aria-label^="Cửa sổ "] input').length === 2, D); await p1.locator(`${D} section[aria-label^="Cửa sổ "] .sbs-doc`).nth(1).dblclick(); await p1.waitForTimeout(300); expect.ok(await lit(p1));
  await p3.close(); await p1.waitForFunction(() => [...document.querySelectorAll('.toast')].some((t) => t.textContent.includes('Đã tắt Xem song song'))); expect.ok(!(await lit(p1)));

  step('Đưa vào cửa sổ này: tài liệu kia (chưa lưu) sang đây, hiện cạnh nhau, cửa sổ kia bỏ tab');
  await p1.click(btn('Xem song song')); await p1.waitForSelector(`${D} .sbs-doc input:checked`); await p1.click(`${D} button:has-text("Đưa vào cửa sổ này")`); await p1.click(`${D} .btn.primary`);
  await p1.waitForSelector('.doc-host.vis.sbs-r .body-ed', { timeout: 15000 }); expect.equal(await p1.locator('.doc-tab:not(.home)').count(), 2);
  await p1.waitForFunction(() => document.querySelector('.doc-host.sbs-r .body-ed')?.textContent.includes('Hai dòng 150') && document.querySelector('.doc-host.sbs-l .body-ed')?.textContent.includes('Một dòng 150')); expect.ok((await p1.$$eval('.doc-tab:not(.home) .dt-name', (e) => e.map((x) => x.textContent))).every((n) => n.includes('•')), 'vẫn là chưa lưu');
  await p1.screenshot({ path: join(out, 'sbs-dua-vao.png') });
  await p2.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length === 0);
};
