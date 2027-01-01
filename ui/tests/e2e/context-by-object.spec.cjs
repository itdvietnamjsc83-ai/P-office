/* 31/12/2026 – "tất cả các đối tượng khác khi mà chỉnh sửa liên quan đến đối tượng đấy thì chỉ các lệnh liên quan đến đối tượng đấy hiện ra thôi".
   Mở menu chuột phải trên từng loại đối tượng của Writer, Slide, Sheet và kiểm: có lệnh của nó, không có lệnh của loại khác. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden])', bad = [];
  const items = async (l, o = {}) => { await l.click({ button: 'right', ...o }); await page.waitForSelector('.pop-menu'); const x = await page.$$eval('.pop-menu .pm-item', (b) => b.map((e) => (e.querySelector('.pm-label')?.textContent ?? e.textContent).trim())); await page.keyboard.press('Escape'); await page.waitForTimeout(60); return x; };
  const chk = (name, x, want, not) => { for (const w of want) if (!x.some((i) => i.startsWith(w))) bad.push(`${name}: thiếu “${w}” (${x.join(' | ')})`); const e = x.filter((i) => not.test(i)); if (e.length) bad.push(`${name}: thừa ${e.join(', ')}`); };
  const TEXT = /^(Phông chữ|Đoạn văn|Liên kết…|Nhận xét mới|Dán)/, TABLE = /(hàng|cột|Gộp ô|Tách ô|Thuộc tính bảng|Viền và tô nền)/;
  const both = new RegExp(TEXT.source + '|' + TABLE.source);

  step('Writer: ảnh trong ô bảng, đường kẻ, chú thích, chữ, liên kết, bôi đen chữ trong ô');
  await page.goto(baseURL + '#writer'); await page.waitForSelector(`${H} .body-ed`);
  await page.evaluate((h) => { const c = document.createElement('canvas'); c.width = 90; c.height = 60; const g = c.getContext('2d'); g.fillStyle = '#c33'; g.fillRect(0, 0, 90, 60); const ed = document.querySelector(h + ' .body-ed');
    ed.innerHTML = `<p id="a">Đoạn thường <a href="https://vd.vn">liên kết</a></p><table class="tb" style="width:100%"><tbody><tr><td><p>Chữ ô một</p></td><td><p><img id="im" src="${c.toDataURL()}" style="width:90px;height:60px"></p></td></tr><tr><td><p>x</p></td><td><p>y</p></td></tr></tbody></table><hr><p>cuối</p>`; ed.dispatchEvent(new InputEvent('input', { bubbles: true })); }, H);
  await page.waitForTimeout(500);
  chk('ảnh trong ô', await items(page.locator(`${H} #im`)), ['Cắt', 'Sao chép', 'Thứ tự lớp', 'Chữ quanh ảnh', 'Bố trí và kích thước', 'Xóa ảnh'], both);
  chk('đường kẻ', await items(page.locator(`${H} .body-ed hr`), { force: true }), ['Xóa đường kẻ ngang'], both);
  chk('chữ', await items(page.locator(`${H} .body-ed > p`).last()), ['Phông chữ', 'Đoạn văn', 'Dán'], TABLE);
  chk('liên kết', await items(page.locator(`${H} .body-ed a[href]`)), ['Mở liên kết', 'Bỏ liên kết', 'Phông chữ'], new RegExp(TABLE.source + '|^Liên kết…'));
  chk('con trỏ trong ô', await items(page.locator(`${H} .body-ed td`).first()), ['Chèn hàng, cột', 'Tách ô', 'Thuộc tính bảng'], /^(Phông chữ|Gộp ô|Xóa ảnh|Thứ tự lớp)/);
  await page.evaluate((h) => { const p = document.querySelector(h + ' .body-ed td p'), r = document.createRange(); r.setStart(p.firstChild, 0); r.setEnd(p.firstChild, 6); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }, H);
  chk('bôi đen chữ trong ô', await items(page.locator(`${H} .body-ed td p`).first(), { position: { x: 15, y: 8 } }), ['Phông chữ', 'Đoạn văn', 'Bảng'], /^(Chèn hàng|Tách ô|Gộp ô|Xóa trong bảng)/);

  step('Slide: hình, ô tiêu đề, trang trống');
  await page.goto('about:blank'); await page.goto(baseURL + '#slide'); await page.waitForSelector('.slide-stage .slide');
  await page.click('.tabs button:text-is("Chèn")'); await page.click('.ribbon button:has-text("Hình khối")'); await page.click('.pm-item[title="Hình chữ nhật"]'); await page.keyboard.press('Enter'); await page.waitForTimeout(200);
  const SLD = /^(Bố cục|Đặt lại trang chiếu|Trang mới|Nhân bản trang|Xóa trang|Định dạng nền|Lưới)/, sh = page.locator('.slide-stage .slide > .sl-shape').last();
  chk('hình Slide', await items(sh), ['Tô màu hình', 'Độ trong suốt', 'Đường viền hình', 'Xoay, lật', 'Xóa hình'], SLD);
  await sh.click({ button: 'right' }); await page.click('.pop-menu .pm-item:has-text("Độ trong suốt")'); await page.locator('.pop-menu').last().locator('.pm-item:has-text("50 %")').click(); await page.waitForTimeout(200);
  expect.ok(/rgba\([^)]*0?\.5\)/.test(await sh.innerHTML()), 'hình Slide trong suốt 50 %');
  if (process.env.SHOT) { await sh.click({ button: 'right' }); await page.screenshot({ path: process.env.SHOT + '-slide.png' }); await page.keyboard.press('Escape'); }
  const b = await page.locator('.slide-stage .slide').boundingBox(); await page.mouse.click(b.x + 6, b.y + b.height - 6);
  await page.mouse.click(b.x + 6, b.y + b.height - 6, { button: 'right' }); const m = await page.$$eval('.pop-menu .pm-item', (x) => x.map((e) => (e.querySelector('.pm-label')?.textContent ?? e.textContent).trim())); await page.keyboard.press('Escape');
  chk('trang Slide', m, ['Dán', 'Bố cục', 'Trang mới', 'Định dạng nền'], /^(Cắt|Sao chép|Tô màu hình|Sửa văn bản|Xoay|Xóa hình)/);
  const ti = page.locator('.slide-stage .slide [class*="ph"], .slide-stage .slide .sl-title').first(); if (await ti.count()) { await ti.click(); chk('ô tiêu đề', await items(ti), ['Sửa văn bản'], SLD); }

  step('Sheet: ô không có liên kết, ghi chú thì không hiện lệnh gỡ; ảnh, biểu đồ có menu riêng');
  await page.goto('about:blank'); await page.goto(baseURL + '#sheet'); await page.waitForSelector('td[data-a="B2"]');
  chk('ô trống', await items(page.locator('td[data-a="B2"]')), ['Cắt', 'Dán', 'Định dạng ô', 'Liên kết…'], /^(Mở liên kết|Bỏ liên kết|Xóa ghi chú|Xóa nhận xét|Bảng$|Sparkline)/);
  chk('tiêu đề cột', await items(page.locator('.cells thead th, .cells th').nth(3)), ['Chèn cột', 'Độ rộng cột'], /^(Lọc|Liên kết|Nhận xét)/ /* Chiều cao hàng… có trong bản giao diện đã duyệt 31/12 (S86) */);
  expect.equal(bad.join('\n'), '');
};
