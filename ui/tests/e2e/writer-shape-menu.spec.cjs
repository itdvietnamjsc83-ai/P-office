/* 31/12/2026 – "tôi kích chuột phải lên trên hình chữ nhật này thì chỉ có những ngữ cảnh liên quan đến hình chữ nhật này", và "tất cả các đối tượng khác…
   chỉ các lệnh liên quan đến đối tượng đấy hiện ra thôi". Hình neo trong ô bảng (như ảnh người dùng gửi): menu chỉ có lệnh của hình; thêm chữ, màu chữ, tô, bỏ màu,
   chuyển màu, trong suốt, xóa chữ; lưu, mở lại DOCX. Ảnh, bảng, chữ, đường kẻ: mỗi loại một menu. */
const { join } = require('node:path'), { readFileSync } = require('node:fs'), JSZip = require('jszip'), W = require('./lib/wedit.cjs');
const { execFileSync } = require('node:child_process');
const xml = async (f) => (await JSZip.loadAsync(readFileSync(f))).file('word/document.xml').async('string');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden])', f = join(out, 'bang.docx');
  execFileSync('python3', ['-c', `
import docx,sys
d=docx.Document(); d.add_paragraph('Mở đầu tài liệu'); t=d.add_table(3,3); t.style='Table Grid'
for r in range(3):
  for c in range(3): t.cell(r,c).text='ô %d%d'%(r,c)
d.add_paragraph('Đoạn cuối tài liệu'); d.save(sys.argv[1])`, f]);
  await W.openDocx(page, baseURL, f, /Đoạn cuối/);
  const labels = () => page.$$eval('.pop-menu', (m) => [...m[m.length - 1].querySelectorAll('.pm-item, button')].map((b) => (b.querySelector('.pm-label')?.textContent ?? b.textContent).trim()));
  const top = (re) => page.locator('.pop-menu').first().locator('button').filter({ hasText: re }).first();
  const last = (re) => page.locator('.pop-menu').last().locator('button').filter({ hasText: re }).first();
  const ws = () => page.$eval(`${H} .body-ed .wsh`, (e) => JSON.parse(e.dataset.ws));
  const esc = async () => { for (let i = 0; i < 3 && await page.locator('.pop-menu').count(); i++) await page.keyboard.press('Escape'); };
  const ctx = async (dx = 8, dy = 8) => { await esc(); const b = await page.locator(`${H} .body-ed .wsh`).first().boundingBox(); await page.mouse.click(b.x + dx, b.y + dy, { button: 'right' }); await page.waitForSelector('.pop-menu'); };
  const sub = async (re, item) => { await top(re).click(); await page.waitForTimeout(150); await last(item).click(); await page.waitForTimeout(200); };
  const TBL = /Chèn hàng|Chèn cột|Xóa hàng|Gộp ô|Tách ô|Thuộc tính bảng|Phông chữ|Đoạn văn|Nhận xét|Liên kết/;

  step('Chèn hình chữ nhật trong ô bảng; chuột phải: chỉ lệnh của hình');
  await page.locator(`${H} .body-ed td`).nth(4).click();
  await page.locator(`${H} nav.tabs button`).filter({ hasText: /^Chèn$/ }).first().click();
  await page.locator('.ribbon button:visible').filter({ hasText: /^Hình khối/ }).first().click(); await page.waitForSelector('.pop-menu');
  await page.locator('.pop-menu button[title*="Hình chữ nhật"], .pop-menu button[aria-label*="hữ nhật"], .pop-menu button:has-text("Hình chữ nhật")').first().click(); await page.keyboard.press('Enter');
  await page.waitForSelector(`${H} .body-ed td .wsh`); await page.waitForTimeout(300);
  await ctx(); let l = await labels();
  expect.ok(!l.some((x) => TBL.test(x)), 'còn lệnh không thuộc hình: ' + l.join(' | '));
  for (const w of ['Thêm chữ vào hình', 'Tô màu hình', 'Tô chuyển màu', 'Độ trong suốt', 'Bỏ màu nền', 'Đường viền hình', 'Sao chép', 'Thứ tự lớp', 'Chữ quanh hình', 'Xóa hình']) expect.ok(l.some((x) => x.startsWith(w)), `thiếu ${w}: ${l.join(' | ')}`);
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '1.png' });

  step('Thêm chữ, gõ, đổi màu chữ, vị trí chữ');
  await top(/^Thêm chữ/).click(); await page.waitForTimeout(200); await page.keyboard.type('Phòng CNTT'); await page.waitForTimeout(300);
  expect.equal(await page.$eval(`${H} .wsh .wsh-tx`, (e) => e.textContent.trim()), 'Phòng CNTT');
  expect.equal(await page.$eval(`${H} .wsh .wsh-tx [data-b]`, (e) => getComputedStyle(e).color), 'rgb(255, 255, 255)', 'nền đậm: chữ trắng');
  await ctx(); await sub(/^Vị trí chữ/, /^Trên cùng/); expect.equal((await ws()).tx.va, undefined);
  await ctx(); await sub(/^Vị trí chữ/, /^Giữa hình/); expect.equal((await ws()).tx.va, 'ctr');
  await ctx(); await top(/^Màu chữ/).click(); await page.locator('.pop-menu').last().locator('[aria-label*="#C00000"], [title*="#C00000"]').first().click(); await page.waitForTimeout(200);
  expect.equal(await page.$eval(`${H} .wsh .wsh-tx [data-b]`, (e) => getComputedStyle(e).color), 'rgb(192, 0, 0)');

  step('Trong suốt giữ khi đổi màu; chuyển màu; bỏ màu nền; đường viền');
  await ctx(); await sub(/^Độ trong suốt/, /^50 %/); expect.ok(/0\.5\)/.test((await ws()).fill.c), JSON.stringify((await ws()).fill));
  await ctx(); await sub(/^Tô chuyển màu/, /^Nhạt ở trên/); let w = await ws(); expect.equal(w.fill.kind, 'grad'); expect.ok(w.fill.stops.every((s) => /0\.5\)/.test(s[1])));
  const f1 = await W.saveDocx(page, join(out, 'hinh1.docx')); const x1 = await xml(f1);
  expect.ok(/<a:gradFill/.test(x1) && /<a:alpha val="50000"/.test(x1) && /<wps:txbx>/.test(x1) && /anchor="ctr"/.test(x1), 'DOCX đủ chuyển màu, trong suốt, chữ'); expect.ok(/<w:color w:val="C00000"/.test(x1), 'màu chữ vào DOCX');
  await ctx(); await top(/^Bỏ màu nền/).click(); await page.waitForTimeout(200); expect.equal((await ws()).fill.kind, 'none');
  await page.keyboard.press('Control+z'); await page.waitForTimeout(400); expect.equal((await ws()).fill.kind, 'grad', 'Hoàn tác trả lại nền');

  step('Chuột phải trúng chữ trong hình: lệnh của chữ, lệnh của hình gom một mục');
  const tb = await page.evaluate((h) => { const t = document.querySelector(h + ' .wsh-tx [data-b]'), r = document.createRange(); r.selectNodeContents(t); const b = r.getBoundingClientRect(); return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; }, H);
  await page.mouse.click(tb.x, tb.y, { button: 'right' }); await page.waitForSelector('.pop-menu'); l = await labels();
  expect.ok(l.some((x) => /^Phông chữ/.test(x)) && l.some((x) => /^Hình chữ nhật/.test(x)) && !l.some((x) => /bảng|Gộp ô|Chèn hàng/i.test(x)), l.join(' | '));

  step('Mở lại tệp đã lưu: chữ, chuyển màu, trong suốt còn; thêm rồi xóa chữ trên hình của tệp');
  await W.openDocx(page, baseURL, f1, /Đoạn cuối/); w = await ws(); expect.equal(w.fill.kind, 'grad'); expect.equal(w.tx.va, 'ctr'); expect.ok(/0\.5\)/.test(w.fill.stops[0][1]), w.fill.stops[0][1]);
  expect.equal(await page.$eval(`${H} .wsh .wsh-tx`, (e) => e.textContent.trim()), 'Phòng CNTT');
  await ctx(); await top(/^Xóa chữ/).click(); await page.waitForTimeout(200); const f2 = await W.saveDocx(page, join(out, 'hinh2.docx')); expect.ok(!/<wps:txbx/.test(await xml(f2)), 'xóa chữ thì tệp không còn vùng chữ');
  await W.openDocx(page, baseURL, f2, /Đoạn cuối/); expect.equal(await page.locator(`${H} .wsh-tx`).count(), 0);
  await page.locator(`${H} .body-ed .wsh`).first().click(); await page.keyboard.type('Gõ thẳng'); await page.waitForTimeout(300); expect.equal(await page.$eval(`${H} .wsh .wsh-tx`, (e) => e.textContent.trim()), 'Gõ thẳng', 'chọn hình rồi gõ: chữ vào hình');
  const f3 = await W.saveDocx(page, join(out, 'hinh3.docx')); const x3 = await xml(f3); expect.ok(/<wps:txbx/.test(x3) && /Gõ thẳng/.test(x3) && /anchor="ctr"/.test(x3), 'hình của tệp được thêm chữ');
  expect.equal(W.loPages(f3, out), 1);

  step('Sao chép, dán hình; xóa hình');
  await ctx(); await top(/^Sao chép/).click(); await page.waitForTimeout(200);
  await page.locator(`${H} .body-ed > p`).last().click({ position: { x: 480, y: 8 } }); await page.keyboard.press('Control+v'); await page.waitForTimeout(500);
  expect.equal(await page.locator(`${H} .body-ed .wsh`).count(), 2, 'dán ra hình thứ hai'); expect.equal(await page.locator(`${H} .body-ed table`).count(), 1, 'chỉ chép hình, không kèm bảng');
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '3.png' });
  for (const n of [1, 0]) { await ctx(); await top(/^Xóa hình/).click(); await page.waitForTimeout(200); expect.equal(await page.locator(`${H} .body-ed .wsh`).count(), n); }

  step('Ô bảng: lệnh bảng gom nhóm, không có Phông chữ; vùng ô: chỉ lệnh bảng; chữ ngoài bảng: không có lệnh bảng');
  await esc(); const td = page.locator(`${H} .body-ed td`); await td.nth(0).click(); await td.nth(0).click({ button: 'right' }); l = await labels(); expect.ok(l.includes('Chèn hàng, cột') && l.some((x) => /^Tách ô/.test(x)) && !l.some((x) => /^Phông chữ|^Gộp ô/.test(x)), l.join(' | ')); expect.ok(l.length <= 18, `menu ô gọn (${l.length}): ${l.join(' | ')}`);
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '2.png' });
  await sub(/^Chèn hàng, cột/, /^Chèn hàng phía dưới/); expect.equal(await page.locator(`${H} .body-ed table tr:not(.pg-gap)`).count(), 4);
  await td.nth(0).dragTo(td.nth(1)); await td.nth(0).click({ button: 'right' }); l = await labels(); expect.ok(l.some((x) => /^Gộp ô/.test(x)) && !l.some((x) => /^Tách ô|^Phông|^Đoạn|^Nhận xét|^Liên kết/.test(x)), l.join(' | ')); await esc();
  await page.locator(`${H} .body-ed > p`).first().click({ button: 'right' }); l = await labels(); expect.ok(l.some((x) => /^Phông chữ/.test(x)) && !l.some((x) => /bảng|ô|hình/i.test(x) && /Chèn|Xóa|Gộp|Tách/.test(x)), l.join(' | '));
};
