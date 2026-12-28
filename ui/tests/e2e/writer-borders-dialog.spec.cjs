/* W144 (28/12/2026): hộp Viền và tô nền có phần cho bảng, ô, đoạn văn – Không, Hộp, Tất cả, Lưới, Tùy chỉnh; bấm từng cạnh trong hình xem trước (cả đường trong,
   đường chéo); kiểu nét, màu, độ dày; tô nền; chỉ phần đã đổi mới áp; lưu DOCX mở lại không đổi. */
const { join } = require('path'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  await W.openDocx(page, baseURL, W.makeAdminDoc(out, 'bd.docx', 6));
  const H = '.doc-host:not([hidden])', B = '.dlg[aria-label="Viền và tô nền"]';
  const cell = (r, i) => page.locator(`${H} .body-ed table:has(tr:nth-child(5))`).first().locator('tr').nth(r).locator('td,th').nth(i);
  const open = async () => { await page.click(`${H} nav.tabs button.tab:text-is("Thiết kế bảng")`); await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Viền và tô nền"))`); await page.waitForSelector(B); };
  const set = (n) => page.click(`${B} .bd-set:has-text("${n}")`), edge = (n) => page.click(`${B} .ob-e[aria-label="${n}"]`), wid = (n) => page.click(`${B} .bd-widths button[title="${n} pt"]`), sty = (n) => page.click(`${B} .ob-styles button[title="${n}"]`);
  const scope = (v) => page.selectOption(`${B} label.field:has-text("Áp dụng cho") select`, v), ok = async () => { await page.click(`${B} .btn.primary`); await page.waitForSelector(B, { state: 'detached' }); await W.settle(page); };
  const color = async (lab, sw) => { await page.click(`${B} .color-field[aria-label="${lab}"]`); await page.click(`.pm-sw[title^="${sw}"]`); };
  const bd = (r, i) => cell(r, i).evaluate((c) => Object.fromEntries(['top', 'right', 'bottom', 'left'].map((k) => [k[0], c.style.getPropertyValue('border-' + k)])));
  const drag = async (a, b) => { const q = await cell(...a).boundingBox(), w = await cell(...b).boundingBox(); await page.mouse.move(q.x + 8, q.y + 8); await page.mouse.down(); await page.mouse.move(w.x + w.width - 8, w.y + w.height - 6, { steps: 5 }); await page.mouse.up(); };
  await cell(0, 0).evaluate((c) => c.closest('table').scrollIntoView({ block: 'center' })); await W.settle(page);

  step('Con trỏ trong bảng: mở ở thẻ Viền, đủ bốn thẻ, áp cho Bảng; mặc định nét đen');
  await cell(1, 1).click(); await open();
  expect.deepEqual(await page.$$eval(`${B} [role=tab]`, (l) => l.map((e) => e.textContent)), ['Viền', 'Viền trang', 'Khung mẫu', 'Tô nền']);
  expect.equal(await page.$eval(`${B} .color-field`, (e) => e.dataset.color), '#000000');
  step('Lưới: khung ngoài đậm, đường trong mảnh; OK không đụng viền trang');
  const fr0 = await page.$$eval(`${H} .frame-svg`, (l) => l.length); await set('Lưới'); await ok();
  let a = await bd(0, 0); expect.ok(/^1\.5pt solid/.test(a.t) && /^1\.5pt solid/.test(a.l) && /^0\.5pt solid/.test(a.r) && /^0\.5pt solid/.test(a.b), JSON.stringify(a)); expect.equal(await page.$$eval(`${H} .frame-svg`, (l) => l.length), fr0, 'viền trang giữ nguyên');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page); expect.ok((await bd(0, 0)).t !== a.t, 'Hoàn tác một bước'); await page.keyboard.press('ControlOrMeta+y'); await W.settle(page);

  step('Chọn 2×2 ô: tùy chỉnh – chỉ bỏ đường trong dọc, đường trong ngang nét đôi đỏ; ô ngoài vùng giữ nguyên');
  const keep = await bd(3, 0); await drag([1, 1], [2, 2]); await open(); expect.ok(/Các ô đang chọn \(4\)/.test(await page.textContent(`${B} label.field:has-text("Áp dụng cho") select`)));
  await edge('Viền trong dọc'); if (await page.locator(`${B} .ob-e.on[aria-label="Viền trong dọc"]`).count()) await edge('Viền trong dọc');
  await sty('Nét đôi'); await wid('1,5'); await color('Màu nét', 'Đỏ (#FF0000'); { const q = await page.$eval(`${B} [data-edge=h]`, (e) => { const r = e.getBoundingClientRect(); return [r.left + 30, r.top + r.height / 2]; }); await page.mouse.click(...q); }
  expect.ok(await page.locator(`${B} .ob-e.on[aria-label="Viền trong ngang"]`).count(), 'bấm vào đường trong hình'); await ok();
  a = await bd(1, 1); const b2 = await bd(2, 1); expect.ok(/4\.5pt double/.test(a.b) && /4\.5pt double/.test(b2.t), 'ngang (nét đôi 1,5 pt như Word: hai nét và khe, mỗi phần 1,5 pt): ' + a.b); { const st = [await cell(1, 1).evaluate((c) => getComputedStyle(c).borderRightStyle), await cell(1, 2).evaluate((c) => getComputedStyle(c).borderLeftStyle)]; expect.deepEqual(st, ['none', 'none'], 'dọc bỏ'); }; expect.ok(/solid/.test(a.l) && /solid/.test(a.t), 'khung ngoài vùng giữ: ' + JSON.stringify(a)); expect.deepEqual(await bd(3, 0), keep);

  step('Một ô: đường chéo hai chiều màu xanh 1 pt; tô nền vàng ở thẻ Tô nền, cùng một lần OK');
  await cell(3, 1).click(); await open(); await scope('cell'); await wid('1'); await color('Màu nét', 'Xanh dương (#0070C0'); await edge('Viền chéo xuống'); await edge('Viền chéo lên');
  await page.click(`${B} [role=tab]:text-is("Tô nền")`); await color('Màu tô nền', 'Vàng (#FFFF00'); await ok();
  const d = () => cell(3, 1).evaluate((c) => [c.dataset.diag, c.style.getPropertyValue('--dgc'), c.style.getPropertyValue('--dgw'), getComputedStyle(c).backgroundColor, (getComputedStyle(c).backgroundImage.match(/linear-gradient/g) || []).length]);
  expect.deepEqual(await d(), ['both', '#0070C0', '1pt', 'rgb(255, 255, 0)', 2]);

  step('Đoạn văn ngoài bảng: Hộp 1 pt nét gạch; Không thì bỏ');
  const para = page.locator(`${H} .body-ed > p`).filter({ hasText: /\S/ }).first(); await para.click();
  const pmenu = async () => { await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`); await page.locator(`${H} .ribbon .rb-btn[title^="Viền"], ${H} .ribbon .rb-caret[title^="Viền"]`).first().click(); await page.locator('.pop-menu button:has-text("Viền và tô nền…")').click(); await page.waitForSelector(B); };
  await pmenu(); expect.equal(await page.$eval(`${B} label.field select`, (e) => e.value), 'para'); await sty('Nét gạch'); await wid('1'); await set('Hộp'); await ok();
  const pb = () => para.evaluate((p) => ['top', 'right', 'bottom', 'left'].map((k) => getComputedStyle(p).getPropertyValue(`border-${k}-style`)).join()); expect.equal(await pb(), 'dashed,dashed,dashed,dashed');

  step('Lưu DOCX, mở lại: nét, màu, đường chéo, nền giữ nguyên');
  const sig = async () => JSON.stringify([await cell(1, 1).evaluate((c) => ['top', 'right', 'bottom', 'left'].map((k) => { const s = getComputedStyle(c); return s.getPropertyValue(`border-${k}-style`) + s.getPropertyValue(`border-${k}-color`); })), await d(), await pb()]);
  const s0 = await sig(), f = await W.saveDocx(page, join(out, 'bd2.docx')); await W.openDocx(page, baseURL, f); expect.equal(await sig(), s0);
  step('Viền trang: chỉ đổi viền trang thì bảng giữ nguyên; nét mặc định màu đen');
  await cell(1, 1).click(); const t0 = await bd(1, 1); await page.click(`${H} nav.tabs button.tab:text-is("Thiết kế")`); await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Viền trang"))`); await set('Hộp'); await ok();
  expect.deepEqual(await bd(1, 1), t0); expect.equal(await page.$eval(`${H} .frame-svg line`, (e) => e.getAttribute('stroke')), '#000000');
};
