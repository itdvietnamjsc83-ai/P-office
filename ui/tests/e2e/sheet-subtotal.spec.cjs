/* L2 (P2): Tổng phụ như Excel cho Windows – Dữ liệu › Phân cấp › Tổng phụ: hộp thoại (Tại mỗi thay đổi trong, Dùng hàm,
   Thêm tổng phụ vào, Thay tổng phụ hiện tại, Ngắt trang, Tổng ở dưới dữ liệu, Xóa tất cả), hàng tổng =SUBTOTAL, Tổng cộng,
   công thức ngoài danh sách tự điều chỉnh, nút mức 1-2-3, nút +/−, Ẩn/Hiện chi tiết, Shift+Alt+→/←, Xóa phân cấp,
   Hoàn tác/Làm lại, lưu XLSX đọc lại bằng openpyxl (outline_level, hidden, summaryBelow). */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const fx = page.locator('textarea.fx-input:visible').last();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const txt = async (a) => { const l = page.locator(`td[data-a="${a}"]`); return (await l.count()) ? (await l.first().innerText()).replace(/▾/g, '').trim() : null; };
  const typeRow = async (ref, vals) => { await go(ref); for (const v of vals) { await page.keyboard.type(v); await page.keyboard.press('Tab'); } };
  const dataTab = () => page.click('.tabs button:text-is("Dữ liệu")');
  const dlg = '.dlg[aria-label="Tổng phụ"]';
  const lvlBtns = () => page.locator('.cells th.corner .ol-lvl').count();
  const visible = async (a) => (await page.locator(`td[data-a="${a}"]`).count()) > 0;

  step('Trang mới: danh sách Mien/Tinh/DoanhThu (6 hàng) + công thức ngoài danh sách tham chiếu ô cuối');
  await page.locator('.cells').click({ position: { x: 5, y: 5 } }).catch(() => {});
  await page.keyboard.press('Shift+F11');
  const rows = [['Mien', 'Tinh', 'DoanhThu'], ['Bac', 'HN', '10'], ['Bac', 'HP', '20'], ['Trung', 'Hue', '5'], ['Nam', 'HCM', '30'], ['Nam', 'CT', '7'], ['Nam', 'VT', '3']];
  for (let i = 0; i < rows.length; i++) await typeRow('A' + (i + 1), rows[i]);
  await go('G1'); await page.keyboard.type('=C7'); await page.keyboard.press('Enter');
  expect.equal(await txt('G1'), '3');

  step('Dữ liệu › Tổng phụ: hộp thoại mặc định như Excel (cột đầu, Tổng, cột cuối, Thay, Ở dưới)');
  await go('B3');
  await dataTab();
  await page.click('.ribbon button:has(.rb-label:text-is("Tổng phụ"))');
  await page.waitForSelector(dlg);
  expect.equal(await page.$eval(`${dlg} select[aria-label="Tại mỗi thay đổi trong"]`, (e) => e.selectedOptions[0].textContent), 'Mien');
  expect.equal(await page.$eval(`${dlg} select[aria-label="Dùng hàm"]`, (e) => e.selectedOptions[0].textContent), 'Tổng');
  const checked = () => page.$$eval(`${dlg} [aria-label="Thêm tổng phụ vào"] label`, (ls) => ls.filter((l) => l.querySelector('input').checked).map((l) => l.textContent));
  expect.deepEqual(await checked(), ['DoanhThu']);
  expect.ok(await page.locator(`${dlg} label:has-text("Thay tổng phụ hiện tại") input`).isChecked());
  expect.ok(await page.locator(`${dlg} label:has-text("Tổng ở dưới dữ liệu") input`).isChecked());
  expect.ok(await page.locator(`${dlg} button:text-is("Xóa tất cả")`).isDisabled(), 'chưa có tổng phụ thì Xóa tất cả mờ');
  await page.click(`${dlg} button:text-is("Đồng ý")`);
  await page.waitForTimeout(250);

  step('Kết quả: hàng Tổng Bac/Trung/Nam + Tổng cộng, =SUBTOTAL(9,…), công thức ngoài danh sách dời theo, nút mức 1 2 3');
  const colA = []; for (let r = 1; r <= 11; r++) colA.push(await txt('A' + r));
  expect.deepEqual(colA, ['Mien', 'Bac', 'Bac', 'Tổng Bac', 'Trung', 'Tổng Trung', 'Nam', 'Nam', 'Nam', 'Tổng Nam', 'Tổng cộng']);
  expect.equal(await txt('C4'), '30'); expect.equal(await txt('C10'), '40'); expect.equal(await txt('C11'), '75');
  await go('C11'); expect.equal(await fx.inputValue(), '=SUBTOTAL(9,C2:C10)');
  await go('G1'); expect.equal(await fx.inputValue(), '=C9', 'công thức trỏ vào ô cuối của danh sách phải dời theo');
  expect.equal(await lvlBtns(), 3);
  expect.ok(await page.$eval('td[data-a="A4"]', (e) => getComputedStyle(e).fontWeight >= 700), 'hàng tổng chữ đậm');

  step('Ctrl+Z bỏ Tổng phụ (một bước), Ctrl+Y làm lại');
  await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(150);
  expect.equal(await txt('A4'), 'Trung'); expect.equal(await lvlBtns(), 0);
  await go('G1'); expect.equal(await fx.inputValue(), '=C7');
  await page.keyboard.press('ControlOrMeta+y'); await page.waitForTimeout(150);
  expect.equal(await txt('A11'), 'Tổng cộng'); expect.equal(await lvlBtns(), 3);

  step('Nút mức 2: chỉ còn hàng tổng; mức 1: chỉ tiêu đề và Tổng cộng; mức 3: hiện hết');
  await page.click('.cells th.corner .ol-lvl:text-is("2")');
  expect.ok(!(await visible('A2')) && !(await visible('A9')), 'mức 2 ẩn chi tiết');
  expect.ok((await visible('A4')) && (await visible('A10')) && (await visible('A11')));
  expect.equal(await txt('C11'), '75', 'SUBTOTAL mã 9 vẫn tính hàng thu gọn');
  await page.click('.cells th.corner .ol-lvl:text-is("1")');
  expect.ok(!(await visible('A4')) && (await visible('A11')) && (await visible('A1')));
  await page.click('.cells th.corner .ol-lvl:text-is("3")');
  expect.ok((await visible('A2')) && (await visible('A9')));

  step('Nút − ở hàng tổng thu gọn nhóm, + mở lại; Ẩn chi tiết/Hiện chi tiết theo vùng chọn');
  const rowBtn = (r) => page.locator('.cells tbody th').filter({ hasText: new RegExp('^' + r + '[−+]') }).locator('.ol-btn').last();
  await rowBtn(4).click();
  expect.ok(!(await visible('A2')) && (await visible('A5')), 'thu gọn nhóm Bac');
  await rowBtn(4).click();
  expect.ok(await visible('A2'));
  await go('B8'); await dataTab();
  await page.click('.ribbon button[title^="Ẩn chi tiết"]');
  expect.ok(!(await visible('A8')) && (await visible('A2')), 'Ẩn chi tiết thu gọn nhóm trong cùng (Nam)');
  await go('A10');
  await page.click('.ribbon button[title^="Hiện chi tiết"]');
  expect.ok(await visible('A8'), 'Hiện chi tiết ở hàng tổng mở nhóm');

  step('Tổng phụ lần hai: Trung bình, bỏ "Thay tổng phụ hiện tại" → hàng Trung bình chèn trên hàng Tổng');
  await go('A2');
  await page.click('.ribbon button:has(.rb-label:text-is("Tổng phụ"))');
  await page.waitForSelector(dlg);
  expect.ok(!(await page.locator(`${dlg} button:text-is("Xóa tất cả")`).isDisabled()));
  await page.selectOption(`${dlg} select[aria-label="Dùng hàm"]`, { label: 'Trung bình' });
  await page.locator(`${dlg} label:has-text("Thay tổng phụ hiện tại") input`).uncheck();
  await page.click(`${dlg} button:text-is("Đồng ý")`);
  await page.waitForTimeout(200);
  expect.equal(await txt('A4'), 'Trung bình Bac'); expect.equal(await txt('C4'), '15');
  expect.equal(await txt('A5'), 'Tổng Bac'); expect.equal(await txt('C5'), '30');
  expect.equal(await txt('A14'), 'Trung bình chung'); expect.equal(await txt('A15'), 'Tổng cộng'); expect.equal(await txt('C15'), '75');

  step('Xóa tất cả: bỏ mọi hàng tổng và phân cấp, danh sách về như cũ');
  await page.click('.ribbon button:has(.rb-label:text-is("Tổng phụ"))');
  await page.click(`${dlg} button:text-is("Xóa tất cả")`);
  await page.waitForTimeout(200);
  const back = []; for (let r = 1; r <= 8; r++) back.push(await txt('A' + r));
  expect.deepEqual(back, ['Mien', 'Bac', 'Bac', 'Trung', 'Nam', 'Nam', 'Nam', '']);
  expect.equal(await lvlBtns(), 0);
  await go('G1'); expect.equal(await fx.inputValue(), '=C7');

  step('Shift+Alt+→ nhóm hàng 2–3, nhóm lồng 2–2 (3 mức), Shift+Alt+← bỏ một mức; Bỏ nhóm › Xóa phân cấp');
  await go('A2:A3');
  await page.keyboard.press('Shift+Alt+ArrowRight'); await page.keyboard.press('Enter'); await page.waitForTimeout(80); // chọn vùng ô thì hỏi theo hàng hay cột
  expect.equal(await lvlBtns(), 2);
  await go('A2'); await page.keyboard.press('Shift+Alt+ArrowRight'); await page.keyboard.press('Enter'); await page.waitForTimeout(80); // chọn vùng ô thì hỏi theo hàng hay cột
  expect.equal(await lvlBtns(), 3);
  await page.keyboard.press('Shift+Alt+ArrowLeft'); await page.keyboard.press('Enter'); await page.waitForTimeout(80);
  expect.equal(await lvlBtns(), 2);
  await page.click('.ribbon .rb-split:has(.rb-label:text-is("Bỏ nhóm")) .rb-caret');
  await page.click('.pop-menu button:has-text("Xóa phân cấp")');
  expect.equal(await lvlBtns(), 0);

  step('Tổng ở trên dữ liệu + thu gọn mức 2, lưu XLSX: openpyxl đọc outline_level, hidden, summaryBelow=False');
  await go('A2'); await page.click('.ribbon button:has(.rb-label:text-is("Tổng phụ"))');
  expect.equal(await page.$eval(`${dlg} select[aria-label="Dùng hàm"]`, (e) => e.selectedOptions[0].textContent), 'Trung bình', 'Excel nhớ lựa chọn lần trước');
  await page.selectOption(`${dlg} select[aria-label="Dùng hàm"]`, { label: 'Tổng' });
  await page.locator(`${dlg} label:has-text("Thay tổng phụ hiện tại") input`).check();
  await page.locator(`${dlg} label:has-text("Tổng ở dưới dữ liệu") input`).uncheck();
  await page.click(`${dlg} button:text-is("Đồng ý")`);
  await page.waitForTimeout(200);
  expect.equal(await txt('A2'), 'Tổng cộng'); expect.equal(await txt('A3'), 'Tổng Bac');
  await page.click('.cells th.corner .ol-lvl:text-is("2")');
  const dlP = page.waitForEvent('download');
  await page.keyboard.press('ControlOrMeta+s');
  const dl = await dlP;
  const p = join(out, 'sheet-subtotal.xlsx'); await dl.saveAs(p);
  const info = JSON.parse(execFileSync('python3', ['-I', '-W', 'ignore', '-c', `
import json, sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1])
ws = wb.active
res = {'below': ws.sheet_properties.outlinePr.summaryBelow if ws.sheet_properties.outlinePr is not None else None,
       'lv': {r: ws.row_dimensions[r].outline_level for r in range(1, 13)},
       'hid': [r for r in range(1, 13) if ws.row_dimensions[r].hidden],
       'a': [ws.cell(r, 1).value for r in range(1, 12)], 'c3': ws['C3'].value}
print(json.dumps(res, ensure_ascii=False))`, p]).toString());
  expect.equal(info.below, false);
  expect.deepEqual(info.a, ['Mien', 'Tổng cộng', 'Tổng Bac', 'Bac', 'Bac', 'Tổng Trung', 'Trung', 'Tổng Nam', 'Nam', 'Nam', 'Nam']);
  expect.equal(info.c3, '=SUBTOTAL(9,C4:C5)');
  expect.deepEqual([info.lv['3'], info.lv['4'], info.lv['11']], [1, 2, 2]);
  expect.deepEqual(info.hid, [4, 5, 7, 9, 10, 11]);
};
