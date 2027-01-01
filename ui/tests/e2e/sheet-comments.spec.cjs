/* L10 (P2): Nhận xét luồng như Excel 365 cho Windows.
   - Chuột phải › Nhận xét mới → thẻ nổi cạnh ô (ô soạn “Bắt đầu cuộc trò chuyện”, Ctrl+Enter gửi); ô có góc tím;
     trả lời trong luồng; bấm ra ngoài thì đóng, rê chuột lên ô thì hiện lại; “…” › Sửa nhận xét / Giải quyết luồng / Mở lại;
   - menu chuột phải theo ngữ cảnh (Trả lời nhận xét, Xóa nhận xét; Ghi chú mới mờ khi ô có nhận xét);
   - Xem lại › Nhận xét: Nhận xét mới/Trả lời (Ctrl+Alt+M), Xóa nhận xét, Nhận xét trước/tiếp (quay vòng), Hiện nhận xét (ngăn Nhận xét);
   - Ghi chú: ô có ghi chú không thêm nhận xét được; Ghi chú › Chuyển thành nhận xét; Đi tới đặc biệt › Nhận xét và ghi chú;
   - Sao chép/Dán mang nhận xét theo (mã mới); Xóa › Xóa nhận xét và ghi chú; Hoàn tác;
   - lưu XLSX: xl/threadedComments + xl/persons + comments.xml thay thế (tác giả tc=…) như Excel; openpyxl đọc được; mở lại đủ luồng. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet:Nhan_xet.xlsx');
  await page.waitForSelector('.cells td');
  const G = '.doc-host:not([hidden]) .sheet-scroll:not(.pane)';
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const td = (a) => page.locator(`${G} td[data-a="${a}"]`);
  const tab = (n) => page.locator(`.tabs button:text-is("${n}"):visible`).first().click();
  const rbBtn = (label) => page.locator(`.ribbon button:has(.rb-label:text-is("${label}")):visible`).first();
  const rb = (label) => rbBtn(label).click();
  const focusAddr = () => page.$eval(`${G} td.focus`, (e) => e.dataset.a);
  const card = page.locator('.cmt-card');
  const toast = (t) => page.waitForFunction((t) => [...document.querySelectorAll('.toast')].some((x) => x.textContent.includes(t)), t);
  const posts = (root) => root.locator('.cmt-post .cmt-text').allTextContents();
  const ctx = async (a) => { await td(a).click({ button: 'right' }); await page.waitForSelector('.pop-menu'); };
  const menuItem = (label) => page.locator(`.pop-menu button:has-text("${label}")`).first();
  const hasCls = (a, c) => td(a).evaluate((e, c) => e.classList.contains(c), c);

  step('Dữ liệu; chuột phải B2 › Nhận xét mới → thẻ nổi cạnh ô, ô soạn có tiêu điểm; Ctrl+Enter gửi → ô có góc tím');
  await page.locator(`${G} .grid`).focus();
  for (const [a, v] of [['A1', 'Mục'], ['B1', 'Số tiền'], ['A2', 'Điện'], ['B2', '1200000'], ['A3', 'Nước'], ['B3', '350000']]) { await go(a); await page.keyboard.type(v); await page.keyboard.press('Enter'); }
  await ctx('B2');
  await menuItem('Nhận xét mới').click();
  await card.waitFor();
  await page.waitForFunction(() => document.activeElement?.getAttribute('aria-label') === 'Nội dung nhận xét');
  await page.keyboard.type('Kiểm tra lại số tiền điện tháng này');
  await page.keyboard.press('ControlOrMeta+Enter');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) td[data-a="B2"]')?.classList.contains('has-cmt'));
  expect.deepEqual(await posts(card), ['Kiểm tra lại số tiền điện tháng này']);
  expect.match(await card.locator('.cmt-who b').first().textContent(), /\S/);
  expect.match(await card.locator('.cmt-who .muted').first().textContent(), /^\d\d\/\d\d\/\d{4} \d\d:\d\d$/, 'thời gian dd/mm/yyyy hh:mm');

  step('Trả lời trong luồng (nút Gửi); bấm ra ngoài thì thẻ đóng; rê chuột lên B2 hiện lại, rời ô thì ẩn');
  await card.locator('textarea[aria-label="Trả lời nhận xét"]').fill('Đã đối chiếu hóa đơn, đúng.');
  await card.locator('button[aria-label="Gửi"]').click();
  await page.waitForFunction(() => document.querySelectorAll('.cmt-card .cmt-post').length === 2);
  await td('A9').click();
  await card.waitFor({ state: 'detached' });
  await td('B2').hover();
  await card.waitFor();
  expect.deepEqual(await posts(card), ['Kiểm tra lại số tiền điện tháng này', 'Đã đối chiếu hóa đơn, đúng.']);
  await td('E8').hover();
  await card.waitFor({ state: 'detached' });

  step('Chuột phải ô có nhận xét: Trả lời nhận xét, Xóa nhận xét; Ghi chú mới bị mờ (một ô chỉ chứa ghi chú hoặc nhận xét)');
  await ctx('B2');
  expect.ok(await menuItem('Trả lời nhận xét').count() && await menuItem('Xóa nhận xét').count(), 'menu theo ngữ cảnh');
  expect.equal(await page.locator('.pop-menu button:has-text("Nhận xét mới")').count(), 0);
  expect.equal(await menuItem('Ghi chú mới').count(), 0, 'ô có nhận xét: không hiện Ghi chú mới');
  await menuItem('Trả lời nhận xét').click();
  await card.waitFor();
  await page.waitForFunction(() => document.activeElement?.getAttribute('aria-label') === 'Trả lời nhận xét');
  await page.keyboard.press('Escape');

  step('“…” › Sửa nhận xét → Lưu; Giải quyết luồng → “Đã giải quyết”, góc xám, không trả lời được; Mở lại');
  await card.locator('button[aria-label="Thao tác luồng nhận xét"]').click();
  await menuItem('Sửa nhận xét').click();
  const ed = card.locator('textarea[aria-label="Sửa nhận xét"]');
  // ô soạn tự đặt con trỏ về cuối ở khung hình kế tiếp: chờ xong mới điền, nếu không chữ mới nối vào chữ cũ
  await ed.evaluate((e) => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => r(e.selectionStart)))));
  await ed.fill('Kiểm tra lại số tiền điện tháng 12');
  await ed.press('ControlOrMeta+Enter');
  await page.waitForFunction(() => document.querySelector('.cmt-card .cmt-text')?.textContent === 'Kiểm tra lại số tiền điện tháng 12');
  await card.locator('button[aria-label="Thao tác luồng nhận xét"]').click();
  await menuItem('Giải quyết luồng nhận xét').click();
  await card.locator('.cmt-resolved:has-text("Đã giải quyết")').waitFor();
  expect.ok(await hasCls('B2', 'cmt-done'), 'góc xám khi đã giải quyết');
  expect.equal(await card.locator('textarea[aria-label="Trả lời nhận xét"]').count(), 0, 'luồng đã giải quyết không có ô trả lời');
  await card.locator('.cmt-resolved button:text-is("Mở lại")').click();
  await card.locator('textarea[aria-label="Trả lời nhận xét"]').waitFor();
  expect.ok(!(await hasCls('B2', 'cmt-done')));

  step('Ctrl+Alt+M ở B3 → nhận xét mới; Xem lại › Nhận xét tiếp/trước đi vòng B2 ↔ B3; nút đổi thành “Trả lời nhận xét” ở ô có nhận xét');
  await td('A9').click(); await card.waitFor({ state: 'detached' });
  await go('B3');
  await page.keyboard.press('ControlOrMeta+Alt+m');
  await card.waitFor();
  await page.waitForFunction(() => document.activeElement?.getAttribute('aria-label') === 'Nội dung nhận xét');
  await page.keyboard.type('Tiền nước tăng?');
  await page.keyboard.press('ControlOrMeta+Enter');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) td[data-a="B3"]')?.classList.contains('has-cmt'));
  await td('A1').click(); await card.waitFor({ state: 'detached' });
  await tab('Xem lại');
  await rbBtn('Nhận xét mới').waitFor();
  await rb('Nhận xét tiếp'); expect.equal(await focusAddr(), 'B2'); await card.waitFor();
  await rb('Nhận xét tiếp'); expect.equal(await focusAddr(), 'B3');
  await rb('Nhận xét tiếp'); expect.equal(await focusAddr(), 'B2', 'hết thì quay vòng như Excel');
  await rb('Nhận xét trước'); expect.equal(await focusAddr(), 'B3');
  expect.deepEqual(await posts(card), ['Tiền nước tăng?']);
  await rbBtn('Trả lời nhận xét').waitFor();

  step('Hiện nhận xét → ngăn Nhận xét liệt kê B2, B3; bấm mục B2 chọn ô; trả lời trong ngăn; Mới ở ô trống soạn ngay trong ngăn');
  await td('A9').click();
  await rb('Hiện nhận xét');
  const pane = page.locator('aside[aria-label="Ngăn Nhận xét"]');
  await pane.waitFor();
  expect.deepEqual(await pane.locator('.cmt-at').allTextContents(), ['B2', 'B3']);
  await pane.locator('.cmt-item:has(.cmt-at:text-is("B2")) .cmt-text').first().click();
  expect.equal(await focusAddr(), 'B2');
  const paneReply = pane.locator('.cmt-item:has(.cmt-at:text-is("B2")) textarea[aria-label="Trả lời nhận xét"]');
  await paneReply.fill('Ghi nhận.');
  await paneReply.press('ControlOrMeta+Enter');
  await page.waitForFunction(() => document.querySelectorAll('aside[aria-label="Ngăn Nhận xét"] .cmt-item')[0]?.querySelectorAll('.cmt-post').length === 3);
  await go('C2');
  await pane.locator('button:has-text("Mới")').click();
  await pane.locator('.cmt-item.on textarea[aria-label="Nội dung nhận xét"]').fill('Thêm cột ghi chú?');
  await pane.locator('.cmt-item.on textarea[aria-label="Nội dung nhận xét"]').press('ControlOrMeta+Enter');
  await page.waitForFunction(() => [...document.querySelectorAll('aside[aria-label="Ngăn Nhận xét"] .cmt-at')].map((e) => e.textContent).join() === 'B2,C2,B3');
  await rb('Hiện nhận xét');
  await pane.waitFor({ state: 'detached' });
  // nút Nhận xét góc phải trên (như Excel 365) cũng mở/đóng ngăn Nhận xét
  await page.click('button.pill:has-text("Nhận xét")'); await pane.waitFor();
  await page.click('button.pill:has-text("Nhận xét")'); await pane.waitFor({ state: 'detached' });

  step('Ghi chú (Shift+F2) ở A3: Ctrl+Alt+M không thêm nhận xét; Ghi chú › Chuyển thành nhận xét → A3 thành nhận xét');
  await go('A3');
  await page.keyboard.press('Shift+F2');
  await page.locator('.dlg textarea').fill('Ghi chú cũ: chờ hóa đơn');
  await page.locator('.dlg button:text-is("Lưu")').click();
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) td[data-a="A3"]')?.classList.contains('has-note'));
  await page.locator(`${G} .grid`).focus();
  await page.keyboard.press('ControlOrMeta+Alt+m');
  await toast('đã có ghi chú');
  expect.equal(await card.count(), 0);
  expect.ok(await rbBtn('Nhận xét mới').isDisabled(), 'ô có ghi chú → Nhận xét mới mờ');
  await rb('Ghi chú');
  await menuItem('Chuyển thành nhận xét').click();
  await page.locator('.dlg button:text-is("Chuyển tất cả ghi chú")').click();
  await page.waitForFunction(() => { const e = document.querySelector('.doc-host:not([hidden]) td[data-a="A3"]'); return e?.classList.contains('has-cmt') && !e.classList.contains('has-note'); });

  step('Sao chép B3 → dán E3: nhận xét đi theo (mã mới); Đi tới đặc biệt › Nhận xét và ghi chú chọn đủ 5 ô');
  await go('B3'); await page.keyboard.press('ControlOrMeta+c');
  await go('E3'); await page.keyboard.press('ControlOrMeta+v');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) td[data-a="E3"]')?.classList.contains('has-cmt'));
  await td('E3').hover(); await card.waitFor();
  expect.deepEqual(await posts(card), ['Tiền nước tăng?']);
  await td('H9').hover(); await card.waitFor({ state: 'detached' });
  await page.locator(`${G} .grid`).focus();
  await page.keyboard.press('Escape');

  step('Lưu XLSX → threadedComments + persons + comments.xml (tác giả tc=…), id không trùng; openpyxl đọc được ghi chú thay thế');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p1 = join(out, 'nhan-xet-e2e.xlsx'); await dl.saveAs(p1);
  const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, zipfile, re, openpyxl
wb = openpyxl.load_workbook(sys.argv[1]); ws = wb.active
z = zipfile.ZipFile(sys.argv[1]); names = z.namelist()
tc = [n for n in names if re.match(r'xl/threadedComments/.+\\.xml$', n)]
x = z.read(tc[0]).decode() if tc else ''
items = re.findall(r'<threadedComment ([^>]*)><text>([^<]*)</text>', x)
ids = [re.search(r' id="([^"]+)"', a).group(1) for a, _ in items]
ppl = z.read('xl/persons/person.xml').decode() if 'xl/persons/person.xml' in names else ''
cm = [n for n in names if re.match(r'xl/comments\\d*\\.xml$', n)]
cx = z.read(cm[0]).decode() if cm else ''
ct = z.read('[Content_Types].xml').decode()
wbr = z.read('xl/_rels/workbook.xml.rels').decode()
print(json.dumps({'refs': [re.search(r'ref="([^"]+)"', a).group(1) for a, _ in items], 'texts': [t for _, t in items], 'uniq': len(set(ids)) == len(ids),
  'parents': sum(1 for a, _ in items if 'parentId=' in a), 'persons': re.findall(r'displayName="([^"]+)"', ppl), 'tcAuthors': len(re.findall(r'<author>tc=', cx)),
  'ctTc': 'threadedcomments+xml' in ct, 'ctPerson': 'person+xml' in ct, 'wbPerson': 'relationships/person' in wbr,
  'legacyB2': (ws['B2'].comment.text if ws['B2'].comment else '')}, ensure_ascii=False))`, p1]).toString());
  expect.deepEqual(info.refs.filter((r, i, a) => a.indexOf(r) === i).sort(), ['A3', 'B2', 'B3', 'C2', 'E3']);
  expect.ok(info.uniq, 'mã luồng/trả lời không trùng (E3 dán từ B3 có mã mới)');
  expect.equal(info.parents, 2, 'B2 có 2 trả lời');
  expect.ok(info.texts.includes('Ghi chú cũ: chờ hóa đơn'), 'ghi chú đã chuyển thành nhận xét');
  expect.equal(info.persons.length, 1);
  expect.equal(info.tcAuthors, 5, 'comments.xml thay thế có 5 tác giả tc=');
  expect.ok(info.ctTc && info.ctPerson && info.wbPerson, JSON.stringify(info));
  expect.match(info.legacyB2, /Kiểm tra lại số tiền điện tháng 12/);

  step('Mở lại tệp: đủ 5 luồng, B2 có 3 bài; Xem lại › Xóa nhận xét ở B2 rồi Ctrl+Z; Xóa › Xóa nhận xét và ghi chú ở E3');
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.keyboard.press('ControlOrMeta+o')]);
  await chooser.setFiles(p1);
  await page.waitForSelector('.doc-tab:has-text("nhan-xet-e2e.xlsx")');
  await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) td.has-cmt').length === 5);
  await td('B2').hover(); await card.waitFor();
  expect.deepEqual(await posts(card), ['Kiểm tra lại số tiền điện tháng 12', 'Đã đối chiếu hóa đơn, đúng.', 'Ghi nhận.']);
  await td('H9').hover(); await card.waitFor({ state: 'detached' });
  await go('B2');
  await tab('Xem lại');
  await rb('Xóa nhận xét');
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) td[data-a="B2"]').classList.contains('has-cmt'));
  await page.locator(`${G} .grid`).focus();
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) td[data-a="B2"]').classList.contains('has-cmt'));
  await go('E3');
  await tab('Trang đầu');
  await page.locator('.ribbon button:has(.rb-label:text-is("Xóa")):visible').last().click(); // nhóm Chỉnh sửa (sau nhóm Ô)
  await menuItem('Xóa nhận xét và ghi chú').click();
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) td[data-a="E3"]').classList.contains('has-cmt'));
  await td('B2').hover(); await card.waitFor();
  await page.screenshot({ path: join(out, 'sheet-comments.png') });
};
