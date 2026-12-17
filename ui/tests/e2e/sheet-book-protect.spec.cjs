/* L4 (P2): Bảo vệ sổ làm việc (cấu trúc) và Cho phép sửa vùng như Excel – Xem lại › Bảo vệ:
   sổ bảo vệ thì không chèn/xóa/đổi tên/ẩn trang tính (Shift+F11, nút +, bấm đúp tab, menu chuột phải); bỏ bảo vệ hỏi mật khẩu;
   Cho phép sửa vùng: Mới… (tiêu đề, tham chiếu, mật khẩu), Bảo vệ trang tính…, ô trong vùng sửa được, vùng có mật khẩu
   hỏi Mở khóa vùng một lần; nút mờ khi trang đang bảo vệ; lưu XLSX openpyxl đọc lockStructure và protectedRanges. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const txt = async (a) => (await page.locator(`td[data-a="${a}"]`).first().innerText()).trim();
  const tabs = () => page.locator('.sheet-tabs button:not(.add)').count();
  const review = () => page.click('.tabs button:text-is("Xem lại")');
  const lastToast = async () => { await page.waitForTimeout(80); return page.$$eval('.toast', (t) => (t.length ? t[t.length - 1].textContent : '')); };
  const typeIn = async (a, v) => { await go(a); await page.keyboard.type(v); await page.keyboard.press('Enter'); };

  step('Trang mới; Xem lại › Bảo vệ sổ làm việc với mật khẩu (nhập lại)');
  await page.locator('.cells').click({ position: { x: 5, y: 5 } }).catch(() => {});
  await page.keyboard.press('Shift+F11');
  const n0 = await tabs();
  await review();
  await page.click('.ribbon button[title^="Bảo vệ cấu trúc sổ làm việc"]');
  const bd = '.dlg[aria-label="Bảo vệ cấu trúc và cửa sổ"]';
  await page.fill(`${bd} input[aria-label="Mật khẩu bảo vệ sổ"]`, '123');
  await page.fill(`${bd} input[aria-label="Nhập lại mật khẩu"]`, '12');
  await page.click(`${bd} button:text-is("OK")`);
  expect.ok((await page.textContent(`${bd} [role=alert]`)).includes('không giống'));
  await page.fill(`${bd} input[aria-label="Nhập lại mật khẩu"]`, '123');
  await page.click(`${bd} button:text-is("OK")`);
  expect.ok(await page.$eval('.ribbon button[title^="Bỏ bảo vệ cấu trúc"]', (b) => b.className.includes('active')), 'nút Bảo vệ sổ làm việc phải sáng');

  step('Sổ được bảo vệ: Shift+F11, nút +, bấm đúp tab, chuột phải › Đổi tên/Ẩn đều bị chặn');
  await page.locator('.cells td[data-a="C3"]').click();
  await page.keyboard.press('Shift+F11');
  expect.equal(await tabs(), n0, 'không thêm được trang tính');
  expect.ok((await lastToast()).includes('bảo vệ cấu trúc'));
  expect.ok(await page.locator('.sheet-tabs button.add').isDisabled());
  await page.dblclick('.sheet-tabs button.on');
  expect.equal(await page.locator('.dlg[aria-label="Đổi tên trang tính"]').count(), 0);
  await page.click('.sheet-tabs button.on', { button: 'right' });
  await page.click('.pop-menu button:has-text("Ẩn")');
  expect.equal(await tabs(), n0, 'không ẩn được trang tính');

  step('Bỏ bảo vệ: sai mật khẩu báo lỗi, đúng thì thêm trang được');
  await review();
  await page.click('.ribbon button[title^="Bỏ bảo vệ cấu trúc"]');
  const ud = '.dlg[aria-label="Bỏ bảo vệ sổ làm việc"]';
  await page.fill(`${ud} input[type=password]`, 'x');
  await page.click(`${ud} button:text-is("OK")`);
  expect.ok((await page.textContent(`${ud} [role=alert]`)).includes('không đúng'));
  await page.fill(`${ud} input[type=password]`, '123');
  await page.click(`${ud} button:text-is("OK")`);
  await page.locator('.cells td[data-a="C3"]').click();
  await page.keyboard.press('Shift+F11');
  expect.equal(await tabs(), n0 + 1);

  step('Cho phép sửa vùng: Mới… B2:C3 không mật khẩu, D5 có mật khẩu; Bảo vệ trang tính… ngay trong hộp');
  await typeIn('A1', 'Tieu de'); await typeIn('B2', '10'); await typeIn('D5', '50');
  await go('B2:C3');
  await review();
  await page.click('.ribbon button[title^="Cho phép sửa vùng"]');
  const ar = '.dlg[aria-label="Cho phép người dùng sửa vùng"]';
  await page.click(`${ar} button:text-is("Mới…")`);
  const nr = '.dlg[aria-label="Vùng mới"]';
  expect.equal(await page.inputValue(`${nr} input[aria-label="Tiêu đề vùng"]`), 'Vùng1');
  expect.equal(await page.inputValue(`${nr} input[aria-label="Tham chiếu tới ô"]`), '=$B$2:$C$3');
  await page.click(`${nr} button:text-is("OK")`);
  await page.click(`${ar} button:text-is("Mới…")`);
  await page.fill(`${nr} input[aria-label="Tiêu đề vùng"]`, 'Duyet');
  await page.fill(`${nr} input[aria-label="Tham chiếu tới ô"]`, '=$D$5');
  await page.fill(`${nr} input[aria-label="Mật khẩu vùng"]`, 'pw');
  await page.fill(`${nr} input[aria-label="Nhập lại mật khẩu vùng"]`, 'pw');
  await page.click(`${nr} button:text-is("OK")`);
  expect.deepEqual(await page.$$eval(`${ar} tbody tr td:first-child`, (t) => t.map((x) => x.textContent)), ['Vùng1', 'Duyet (có mật khẩu)']);
  await page.click(`${ar} button:text-is("Bảo vệ trang tính…")`);
  await page.waitForSelector('.dlg[aria-label="Bảo vệ trang tính"]');
  await page.click('.dlg[aria-label="Bảo vệ trang tính"] button:text-is("OK")');
  expect.ok(await page.locator('.ribbon button[title^="Cho phép sửa vùng"]').isDisabled(), 'Cho phép sửa vùng mờ khi trang đang bảo vệ');

  step('Trang được bảo vệ: B2 (trong vùng) sửa được, A1 bị chặn, D5 hỏi Mở khóa vùng một lần');
  await typeIn('B2', '99');
  expect.equal(await txt('B2'), '99');
  await go('A1'); await page.keyboard.type('X');
  expect.ok((await lastToast()).includes('được bảo vệ'));
  await page.keyboard.press('Escape');
  expect.equal(await txt('A1'), 'Tieu de');
  await go('D5'); await page.keyboard.press('F2');
  const ul = '.dlg[aria-label="Mở khóa vùng"]';
  await page.waitForSelector(ul);
  await page.fill(`${ul} input`, 'sai');
  await page.click(`${ul} button:text-is("OK")`);
  expect.ok((await page.textContent(`${ul} [role=alert]`)).includes('không đúng'));
  await page.fill(`${ul} input`, 'pw');
  await page.click(`${ul} button:text-is("OK")`);
  await page.keyboard.press('ControlOrMeta+a'); await page.keyboard.type('77'); await page.keyboard.press('Enter');
  expect.equal(await txt('D5'), '77');
  await typeIn('D5', '78');
  expect.equal(await page.locator(ul).count(), 0, 'đã mở khóa thì không hỏi lại');
  expect.equal(await txt('D5'), '78');

  step('Bảo vệ sổ lại rồi lưu XLSX: openpyxl đọc lockStructure, sheet protection, protectedRanges');
  await review();
  await page.click('.ribbon button[title^="Bảo vệ cấu trúc sổ làm việc"]');
  await page.click(`${bd} button:text-is("OK")`);
  const dlP = page.waitForEvent('download');
  await page.keyboard.press('ControlOrMeta+s');
  const dl = await dlP;
  const p = join(out, 'sheet-book-protect.xlsx'); await dl.saveAs(p);
  const info = JSON.parse(execFileSync('python3', ['-I', '-W', 'ignore', '-c', `
import json, sys, re, zipfile, openpyxl
wb = openpyxl.load_workbook(sys.argv[1])
ws = wb.worksheets[-1]
z = zipfile.ZipFile(sys.argv[1])
x = z.read('xl/worksheets/sheet%d.xml' % len(wb.worksheets)).decode()
rg = [[m.group(1), m.group(2), 'hashValue' in m.group(0) or 'password=' in m.group(0)] for m in re.finditer(r'<protectedRange name="([^"]*)" sqref="([^"]*)"[^>]*>', x)]
print(json.dumps({'lock': bool(wb.security and wb.security.lockStructure), 'prot': bool(ws.protection.sheet), 'ranges': rg}, ensure_ascii=False))`, p]).toString());
  expect.ok(info.lock, 'lockStructure');
  expect.ok(info.prot, 'sheet protection');
  expect.deepEqual(info.ranges, [['Vùng1', 'B2:C3', false], ['Duyet', 'D5', true]]);
};
