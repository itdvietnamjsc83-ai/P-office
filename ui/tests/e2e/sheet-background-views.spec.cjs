/* L10 (P2): Ảnh nền trang tính và Dạng xem tùy chỉnh như Excel cho Windows.
   - Bố cục trang › Nền: chọn ảnh → lát nền lưới (không hiện ở Xem ngắt trang), nút đổi thành Xóa nền; Hoàn tác được;
     lưu XLSX: <picture r:id> + ảnh trong xl/media; mở lại vẫn có nền; Xóa nền → lưu không còn <picture>.
   - Xem › Dạng xem tùy chỉnh: Thêm… (Tên, Thiết đặt in, Hàng/cột ẩn) chụp thu phóng, cố định ngăn, cột ẩn, vùng chọn;
     đổi hết rồi Hiện → trở lại đúng; trùng tên hỏi thay thế; Xóa hỏi xác nhận; lưu XLSX: customWorkbookViews +
     customSheetView (scale, pane frozen, selection, hiddenColumns), openpyxl mở được; mở lại còn dạng xem;
     sổ có bảng (Định dạng như bảng) → lệnh bị mờ như Excel. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet:Nen_va_dang_xem.xlsx');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const tab = (n) => page.locator(`.tabs button:text-is("${n}"):visible`).first().click();
  const rbBtn = (label) => page.locator(`.ribbon button:has(.rb-label:text-is("${label}")):visible`).first();
  const rb = (label) => rbBtn(label).click();
  const focusAddr = () => page.$eval('.doc-host:not([hidden]) .sheet-scroll:not(.pane) td.focus', (e) => e.dataset.a);
  const gridBg = () => page.$eval('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid', (g) => g.style.backgroundImage);
  const save = async (name) => {
    const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
    const p = join(out, name); await dl.saveAs(p); return p;
  };
  const py = (code, ...args) => JSON.parse(execFileSync('python3', ['-I', '-c', code, ...args]).toString());
  const png = join(out, 'nen-e2e.png');
  execFileSync('python3', ['-I', '-c', `
import sys
from PIL import Image, ImageDraw
im = Image.new('RGB', (48, 24), (236, 244, 255)); d = ImageDraw.Draw(im); d.line((0, 0, 47, 23), fill=(120, 160, 220), width=2)
im.save(sys.argv[1])`, png]);

  step('Nhập dữ liệu; Bố cục trang › Nền → chọn ảnh: lưới có ảnh lát, nút thành “Xóa nền”');
  await page.locator('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid').focus();
  for (let r = 1; r <= 8; r++) { await go('A' + r); for (const v of [`Hàng ${r}`, String(r * 10), String(r * 3), 'x']) { await page.keyboard.type(v); await page.keyboard.press('Tab'); } }
  await tab('Bố cục trang');
  const [fc] = await Promise.all([page.waitForEvent('filechooser'), rb('Nền')]);
  await fc.setFiles(png);
  await page.waitForFunction(() => /url\("data:image\/png/.test(document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid').style.backgroundImage));
  await rbBtn('Xóa nền').waitFor();
  expect.match(await page.$eval('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid', (g) => g.style.backgroundSize), /48px 24px/);

  step('Xem ngắt trang không hiện ảnh nền (như Excel); về Thường hiện lại; Ctrl+Z bỏ nền, Ctrl+Y đặt lại');
  await tab('Xem'); await rb('Xem ngắt trang');
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid').style.backgroundImage);
  await rb('Thường');
  await page.waitForFunction(() => !!document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid').style.backgroundImage);
  await page.locator('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid').focus();
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid').style.backgroundImage);
  await page.keyboard.press('ControlOrMeta+y');
  await page.waitForFunction(() => !!document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid').style.backgroundImage);

  step('Dạng xem tùy chỉnh: cố định ngăn ở B2, ẩn cột C, thu phóng 120%, chọn A3:B4 → Thêm… “Xem rút gọn”');
  await go('B2');
  await tab('Xem');
  await rb('Cố định ngăn');
  await page.locator('.pop-menu button:has-text("Cố định ngăn")').first().click();
  await go('C1'); await page.keyboard.press('ControlOrMeta+0');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) td[data-a="C1"]')?.classList.contains('hidc') ?? true);
  await page.click('.statusbar button[title="Phóng to"]'); await page.click('.statusbar button[title="Phóng to"]');
  await go('A3:B4');
  await tab('Xem');
  expect.ok(!(await rbBtn('Dạng xem tùy chỉnh').isDisabled()), 'sổ chưa có bảng: lệnh dùng được');
  await rb('Dạng xem tùy chỉnh');
  const D = '.dlg[aria-label="Dạng xem tùy chỉnh"]';
  await page.waitForSelector(D);
  await page.click(`${D} button:text-is("Thêm…")`);
  const AD = '.dlg[aria-label="Thêm dạng xem"]';
  await page.waitForSelector(AD);
  expect.ok(await page.$eval(`${AD} label:has-text("Thiết đặt in") input`, (e) => e.checked) && await page.$eval(`${AD} label:has-text("Hàng, cột ẩn") input`, (e) => e.checked), 'mặc định chọn cả hai như Excel');
  await page.fill(`${AD} input[aria-label="Tên dạng xem"]`, 'Xem rút gọn');
  await page.click(`${AD} button:text-is("OK")`);
  await page.waitForSelector(AD, { state: 'detached' });

  step('Đổi hết: bỏ cố định ngăn, hiện cột C, thu phóng 100%, chọn F10 → Hiện “Xem rút gọn” trả lại đúng');
  await tab('Xem'); await rb('Cố định ngăn');
  await page.locator('.pop-menu button:has-text("Bỏ cố định ngăn")').first().click();
  await go('B1:D1'); await page.keyboard.press('ControlOrMeta+Shift+0');
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) td[data-a="C1"]')?.classList.contains('hidc'));
  await rb('100%');
  await go('F10');
  await rb('Dạng xem tùy chỉnh');
  await page.waitForSelector(D);
  await page.click(`${D} [role=option]:text-is("Xem rút gọn")`);
  await page.click(`${D} button:text-is("Hiện")`);
  await page.waitForSelector(D, { state: 'detached' });
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid').style.zoom === '1.2');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) td[data-a="C1"]')?.classList.contains('hidc') ?? true);
  expect.equal(await page.locator('.doc-host:not([hidden]) .sheet-scroll:not(.pane) td.frz').count() > 0, true, 'cố định ngăn trở lại');
  expect.equal(await focusAddr(), 'A3', 'ô hiện hành A3 của vùng chọn A3:B4 trở lại');
  expect.deepEqual(await page.$$eval('.doc-host:not([hidden]) .sheet-scroll:not(.pane) td.sel', (l) => l.map((e) => e.dataset.a).sort()), ['A3', 'A4', 'B3', 'B4']);

  step('Thêm trùng tên → hỏi thay thế (Không giữ nguyên); thêm “Toàn bộ”; Xóa “Toàn bộ” sau khi xác nhận');
  await rb('Dạng xem tùy chỉnh');
  await page.click(`${D} button:text-is("Thêm…")`);
  await page.fill(`${AD} input[aria-label="Tên dạng xem"]`, 'Xem rút gọn');
  await page.click(`${AD} button:text-is("OK")`);
  await page.locator('.dlg button:text-is("Không")').click();
  await page.fill(`${AD} input[aria-label="Tên dạng xem"]`, 'Toàn bộ');
  await page.click(`${AD} button:text-is("OK")`);
  await page.waitForSelector(AD, { state: 'detached' });
  await rb('Dạng xem tùy chỉnh');
  expect.deepEqual(await page.$$eval(`${D} [role=option]`, (l) => l.map((e) => e.textContent)), ['Toàn bộ', 'Xem rút gọn']);
  await page.click(`${D} [role=option]:text-is("Toàn bộ")`);
  await page.click(`${D} button:text-is("Xóa")`);
  await page.locator('.dlg button:text-is("Có")').click();
  await page.waitForFunction(() => [...document.querySelectorAll('.dlg [role=option]')].map((e) => e.textContent).join() === 'Xem rút gọn');
  await page.click(`${D} button:text-is("Đóng")`);

  step('Lưu XLSX: <picture> + ảnh trong xl/media; customWorkbookViews + customSheetView (scale 120, pane frozen, selection, hiddenColumns); openpyxl mở được');
  const p1 = await save('nen-dang-xem-e2e.xlsx');
  const info = py(`
import sys, json, zipfile, re, openpyxl
openpyxl.load_workbook(sys.argv[1])
z = zipfile.ZipFile(sys.argv[1])
wbx = z.read('xl/workbook.xml').decode()
sx = z.read('xl/worksheets/sheet1.xml').decode()
rels = z.read('xl/worksheets/_rels/sheet1.xml.rels').decode()
pic = re.search(r'<picture r:id="([^"]+)"', sx)
tgt = re.search(r'Id="%s"[^>]*Target="([^"]+)"' % pic.group(1), rels).group(1) if pic else ''
cv = re.search(r'<customSheetView ([^>]*)>(.*?)</customSheetView>', sx)
print(json.dumps({'pic': bool(pic), 'tgt': tgt, 'media': [n for n in z.namelist() if n.startswith('xl/media/') and not n.endswith('/')],
  'wbv': re.findall(r'<customWorkbookView [^>]*name="([^"]+)"', wbx), 'cv': cv.group(1) if cv else '', 'cvBody': cv.group(2) if cv else '',
  'order': [m for m in re.findall(r'<(sheetData|customSheetViews|picture|pageMargins)\\b', sx)]}, ensure_ascii=False))`, p1);
  expect.ok(info.pic && /media\/image\d+\.png$/.test(info.tgt), JSON.stringify(info));
  expect.equal(info.media.length, 1);
  expect.deepEqual(info.wbv, ['Xem rút gọn']);
  expect.match(info.cv, /scale="120"/);
  expect.match(info.cv, /hiddenColumns="1"/);
  expect.match(info.cvBody, /<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"\/>/);
  expect.match(info.cvBody, /<selection pane="bottomRight" activeCell="A3" sqref="A3:B4"\/>/);
  expect.deepEqual(info.order, ['sheetData', 'customSheetViews', 'pageMargins', 'pageMargins', 'picture'], 'thứ tự phần tử theo lược đồ (pageMargins đầu tiên nằm trong dạng xem có Thiết đặt in)');

  step('Mở lại tệp: ảnh nền còn, Dạng xem tùy chỉnh còn “Xem rút gọn”; Xóa nền → lưu không còn <picture>');
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.keyboard.press('ControlOrMeta+o')]);
  await chooser.setFiles(p1);
  await page.waitForSelector('.doc-tab:has-text("nen-dang-xem-e2e.xlsx")');
  await page.waitForFunction(() => /url\("data:image/.test(document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid')?.style.backgroundImage ?? ''));
  await tab('Xem'); await rb('Dạng xem tùy chỉnh');
  expect.deepEqual(await page.$$eval(`${D} [role=option]`, (l) => l.map((e) => e.textContent)), ['Xem rút gọn']);
  await page.click(`${D} button:text-is("Đóng")`);
  await tab('Bố cục trang'); await rb('Xóa nền');
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .grid').style.backgroundImage);
  await rbBtn('Nền').waitFor();
  const p2 = await save('khong-nen-e2e.xlsx');
  const info2 = py(`
import sys, json, zipfile
z = zipfile.ZipFile(sys.argv[1])
sx = z.read('xl/worksheets/sheet1.xml').decode()
print(json.dumps({'pic': '<picture' in sx, 'media': [n for n in z.namelist() if n.startswith('xl/media/') and not n.endswith('/')], 'cv': '<customSheetView ' in sx}))`, p2);
  expect.equal(info2.pic, false, 'Xóa nền: không còn <picture>');
  expect.deepEqual(info2.media, [], 'ảnh nền không còn trong tệp');
  expect.equal(info2.cv, true, 'dạng xem vẫn giữ');

  step('Sổ có bảng (Ctrl+T) → Dạng xem tùy chỉnh bị mờ như Excel');
  await go('A1:D8');
  await page.keyboard.press('ControlOrMeta+t');
  await page.locator('.dlg button:text-is("OK")').click();
  await page.waitForSelector('.tabs button:text-is("Thiết kế bảng")');
  await tab('Xem');
  expect.ok(await rbBtn('Dạng xem tùy chỉnh').isDisabled(), 'có bảng → mờ');
  await page.screenshot({ path: join(out, 'sheet-background-views.png') });
};
