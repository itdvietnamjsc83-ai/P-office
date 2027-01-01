/* L6 (P2): PivotTable và Slicer như Excel cho Windows:
   Chèn › PivotTable (hộp Tạo PivotTable, trang tính mới, báo cáo ở A3), ngăn Trường PivotTable (hộp kiểm: số → Giá trị,
   chữ → Hàng; menu chuyển vùng), tab Phân tích PivotTable / Thiết kế PivotTable (tổng phụ, tổng cuối, bố cục, kiểu),
   Thiết đặt trường giá trị (Trung bình, % của Tổng Cuối), lọc mục, ô báo cáo chỉ đọc, Làm mới (Alt+F5) sau khi sửa nguồn,
   menu chuột phải, Chèn Slicer (lọc bằng nút, chọn nhiều, xóa bộ lọc), Slicer cho bảng, Xóa báo cáo; lưu XLSX: openpyxl đọc
   được PivotTable. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const txt = async (a) => { const l = page.locator(`td[data-a="${a}"]`); return (await l.count()) ? (await l.first().innerText()).replace(/▾/g, '').trim() : null; };
  const typeRow = async (ref, vals) => { await go(ref); for (const v of vals) { await page.keyboard.type(v); await page.keyboard.press('Tab'); } };
  const tab = (n) => page.click(`.tabs button:text-is("${n}")`);
  const rb = (label) => page.click(`.ribbon button:has(.rb-label:text-is("${label}"))`);
  const grid = async (r0, r1, cols) => { const out = []; for (let r = r0; r <= r1; r++) { const row = []; for (const c of cols) row.push(await txt(c + r)); out.push(row); } return out; };
  const toast = (t) => page.waitForFunction((t) => [...document.querySelectorAll('.toast')].some((x) => x.textContent.includes(t)), t);
  const pane = '.pv-pane';

  step('Dữ liệu bán hàng (Vùng/Mặt hàng/Năm/Doanh thu) → Chèn › PivotTable: hộp Tạo PivotTable lấy vùng hiện tại, Trang tính mới');
  await page.locator('.cells').click({ position: { x: 5, y: 5 } }).catch(() => {});
  await page.keyboard.press('Shift+F11');
  const SRC = (await page.$eval('.sheet-tabs button.on', (e) => e.textContent.trim()));
  const nTabs = await page.locator('.sheet-tabs button:not(.add)').count();
  const rows = [['Vùng', 'Mặt hàng', 'Năm', 'Doanh thu'], ['Bắc', 'Gạo', '2024', '100'], ['Bắc', 'Cà phê', '2025', '50'], ['Nam', 'Gạo', '2024', '70'], ['Nam', 'Gạo', '2025', '30'], ['Trung', 'Cà phê', '2025', '40'], ['Bắc', 'Gạo', '2025', '20']];
  for (let i = 0; i < rows.length; i++) await typeRow('A' + (i + 1), rows[i]);
  await go('B3');
  await tab('Chèn');
  await rb('PivotTable');
  const PD = '.dlg[aria-label="Tạo PivotTable"]';
  await page.waitForSelector(PD);
  expect.equal(await page.$eval(`${PD} input[aria-label="Bảng/Dải ô"]`, (e) => e.value), `'${SRC}'!$A$1:$D$7`);
  expect.ok(await page.$eval(`${PD} label:has-text("Trang tính mới") input`, (e) => e.checked));
  await page.click(`${PD} button:text-is("OK")`);
  await page.waitForSelector(pane);
  const PVS = await page.$eval('.sheet-tabs button.on', (e) => e.textContent.trim());
  expect.equal(await page.locator('.sheet-tabs button:not(.add)').count(), nTabs + 1);
  expect.equal(await page.$eval('.sheet-tabs button.on + button', (e) => e.textContent.trim()), SRC, 'trang tính mới chèn trước trang nguồn như Excel');
  expect.equal(await txt('A3'), 'PivotTable1');
  expect.ok(await page.$('.tabs button:text-is("Phân tích PivotTable")'), 'tab ngữ cảnh Phân tích PivotTable hiện');
  expect.ok(await page.$('.tabs button:text-is("Thiết kế PivotTable")'), 'tab ngữ cảnh Thiết kế PivotTable hiện');
  expect.deepEqual(await page.$$eval(`${pane} .pv-field label`, (l) => l.map((x) => x.textContent.trim())), ['Vùng', 'Mặt hàng', 'Năm', 'Doanh thu']);

  step('Bấm hộp kiểm: Vùng → Hàng, Doanh thu (số) → Giá trị (Tổng của); báo cáo thu gọn có Nhãn Hàng, Tổng Cuối');
  await page.click(`${pane} input[aria-label="Vùng"]`);
  await page.click(`${pane} input[aria-label="Doanh thu"]`);
  await page.waitForFunction(() => document.querySelector('td[data-a="B3"]')?.textContent.includes('Tổng của Doanh thu'));
  expect.deepEqual(await grid(3, 7, ['A', 'B']), [['Nhãn Hàng', 'Tổng của Doanh thu'], ['Bắc', '170'], ['Nam', '100'], ['Trung', '40'], ['Tổng Cuối', '310']]);
  expect.deepEqual(await page.$$eval(`${pane} .pv-area[data-area="rows"] .pv-chip`, (c) => c.map((x) => x.textContent.trim())), ['Vùng']);

  step('Ô báo cáo chỉ đọc: gõ vào B4 bị chặn với thông báo như Excel');
  await go('B4'); await page.keyboard.type('9');
  await toast('Không thể thay đổi phần này của báo cáo PivotTable');
  await page.keyboard.press('Escape');
  expect.equal(await txt('B4'), '170');

  step('Kéo Năm vào vùng Cột (menu trường › Thêm vào Cột): cột 2024, 2025, Tổng Cuối; Mặt hàng thêm vào Hàng (2 cấp, tổng phụ đầu nhóm)');
  await page.click(`${pane} button[aria-label="Tùy chọn trường Năm"]`);
  await page.click('.pop-menu button:has-text("Thêm vào Cột")');
  await page.waitForFunction(() => document.querySelector('td[data-a="B4"]')?.textContent.trim() === '2024');
  expect.deepEqual(await grid(3, 8, ['A', 'B', 'C', 'D']), [['Tổng của Doanh thu', 'Nhãn Cột', '', ''], ['Nhãn Hàng', '2024', '2025', 'Tổng Cuối'], ['Bắc', '100', '70', '170'], ['Nam', '70', '30', '100'], ['Trung', '', '40', '40'], ['Tổng Cuối', '170', '140', '310']]);
  await page.click(`${pane} input[aria-label="Mặt hàng"]`);
  await page.waitForFunction(() => document.querySelector('td[data-a="A6"]')?.textContent.trim() === 'Cà phê');
  expect.deepEqual(await grid(5, 8, ['A', 'D']), [['Bắc', '170'], ['Cà phê', '50'], ['Gạo', '120'], ['Nam', '100']]);

  step('Thiết kế PivotTable: Bố cục dạng bảng (tổng phụ cuối nhóm "Tổng Bắc"), Tổng phụ: Không hiện, Tổng cuối: Tắt, rồi trả lại thu gọn');
  await tab('Thiết kế PivotTable');
  await rb('Bố cục báo cáo'); await page.click('.pop-menu button:has-text("Hiện ở dạng bảng")');
  await page.waitForFunction(() => document.querySelector('td[data-a="B5"]')?.textContent.trim() === 'Cà phê');
  expect.deepEqual(await grid(4, 7, ['A', 'B', 'E']), [['Vùng', 'Mặt hàng', 'Tổng Cuối'], ['Bắc', 'Cà phê', '50'], ['', 'Gạo', '120'], ['Tổng Bắc', '', '170']]);
  await rb('Tổng phụ'); await page.click('.pop-menu button:has-text("Không hiện tổng phụ")');
  await page.waitForFunction(() => document.querySelector('td[data-a="A7"]')?.textContent.trim() === 'Nam');
  await rb('Tổng cuối'); await page.click('.pop-menu button:has-text("Tắt cho hàng và cột")');
  await page.waitForFunction(() => !document.querySelector('td[data-a="E4"]')?.textContent.trim());
  await rb('Bố cục báo cáo'); await page.click('.pop-menu button:has-text("Hiện ở dạng thu gọn")');
  await rb('Tổng cuối'); await page.click('.pop-menu button:has-text("Bật cho hàng và cột")');
  await page.waitForFunction(() => document.querySelector('td[data-a="D4"]')?.textContent.trim() === 'Tổng Cuối');
  expect.equal(await txt('A5'), 'Bắc');
  await page.click('.ribbon .gal-item[title="Trung bình 2 (xanh dương)"]');
  await page.waitForFunction(() => getComputedStyle(document.querySelector('td[data-a="A4"]')).backgroundColor === 'rgb(68, 114, 196)');

  step('Bỏ Mặt hàng; Thiết đặt trường giá trị: Trung bình, rồi chuột phải › Hiện giá trị dưới dạng › % của Tổng Cuối');
  await page.click(`${pane} input[aria-label="Mặt hàng"]`);
  await page.waitForFunction(() => document.querySelector('td[data-a="A6"]')?.textContent.trim() === 'Nam');
  await page.click(`${pane} .pv-area[data-area="vals"] .pv-chip`);
  await page.click('.pop-menu button:has-text("Thiết đặt trường giá trị…")');
  const VD = '.dlg[aria-label="Thiết đặt trường giá trị"]';
  await page.waitForSelector(VD);
  await page.selectOption(`${VD} select[aria-label="Tóm tắt giá trị theo"]`, 'average');
  expect.equal(await page.$eval(`${VD} input[aria-label="Tên tùy chỉnh"]`, (e) => e.value), 'Trung bình của Doanh thu');
  await page.click(`${VD} button:text-is("OK")`);
  await page.waitForFunction(() => document.querySelector('td[data-a="A3"]')?.textContent.includes('Trung bình của Doanh thu'));
  expect.equal(await txt('B5'), '100'); // Bắc 2024: một bản ghi 100
  expect.ok(/^56[,.]6/.test(await txt('D5')), 'Trung bình Bắc = 170/3');
  await page.click('td[data-a="B5"]', { button: 'right' });
  await page.click('.pop-menu button:has-text("Hiện giá trị dưới dạng")');
  await page.click('.pop-menu button:has-text("% của Tổng Cuối")');
  await page.waitForFunction(() => /%/.test(document.querySelector('td[data-a="B5"]')?.textContent ?? ''));
  await page.click('td[data-a="B5"]', { button: 'right' });
  await page.click('.pop-menu button:has-text("Tóm tắt giá trị theo")');
  await page.locator('.pop-menu button').filter({ hasText: /^\s*Tổng\s*$/ }).click();
  await page.click('td[data-a="B5"]', { button: 'right' });
  await page.click('.pop-menu button:has-text("Hiện giá trị dưới dạng")');
  await page.click('.pop-menu button:has-text("Không tính toán")');
  await page.waitForFunction(() => document.querySelector('td[data-a="B5"]')?.textContent.trim() === '100');

  step('Lọc mục: chuột phải nhãn hàng › Lọc mục của “Vùng”… bỏ Trung → báo cáo còn Bắc, Nam; tổng 280');
  await page.click('td[data-a="A7"]', { button: 'right' });
  await page.click('.pop-menu button:has-text("Lọc mục của “Vùng”…")');
  const FD = '.dlg[aria-label="Lọc và sắp xếp – Vùng"]';
  await page.waitForSelector(FD);
  await page.click(`${FD} label:has-text("Trung") input`);
  await page.click(`${FD} button:has-text("Sắp xếp Z → A")`);
  await page.click(`${FD} button:text-is("OK")`);
  await page.waitForFunction(() => document.querySelector('td[data-a="A7"]')?.textContent.trim() === 'Tổng Cuối');
  expect.deepEqual(await grid(5, 7, ['A', 'D']), [['Nam', '100'], ['Bắc', '170'], ['Tổng Cuối', '270']]);
  expect.ok(await page.$(`${pane} .pv-field:has-text("Vùng") [aria-label="Đang lọc"]`), 'trường đang lọc có biểu tượng phễu');

  step('Sửa nguồn (trang dữ liệu D2 = 200) → báo cáo chưa đổi như Excel; Alt+F5 Làm mới → Bắc 2024 = 200');
  await page.click(`.sheet-tabs button:text-is("${SRC}")`);
  await go('D2'); await page.keyboard.type('200'); await page.keyboard.press('Enter');
  await page.click(`.sheet-tabs button:text-is("${PVS}")`);
  await page.waitForFunction(() => document.querySelector('td[data-a="A3"]')?.textContent.includes('Doanh thu'));
  expect.equal(await txt('B6'), '100', 'chưa Làm mới thì báo cáo giữ số cũ');
  await go('A5');
  await page.keyboard.press('Alt+F5');
  await page.waitForFunction(() => document.querySelector('td[data-a="B6"]')?.textContent.trim() === '200');

  step('Chèn Slicer "Mặt hàng": bấm Gạo chỉ giữ Gạo; Chọn nhiều bật/tắt từng mục; Xóa bộ lọc');
  await tab('Phân tích PivotTable');
  await rb('Chèn Slicer');
  const SD = '.dlg[aria-label="Chèn Slicer"]';
  await page.waitForSelector(SD);
  await page.click(`${SD} label:has-text("Mặt hàng") input`);
  await page.click(`${SD} button:text-is("OK")`);
  const SL = '.slicer[aria-label="Slicer Mặt hàng"]';
  await page.waitForSelector(SL);
  expect.deepEqual(await page.$$eval(`${SL} .sl-item`, (b) => b.map((x) => x.textContent)), ['Cà phê', 'Gạo']);
  await page.click(`${SL} .sl-item:text-is("Gạo")`);
  await page.waitForFunction(() => document.querySelector('td[data-a="D7"]')?.textContent.trim() === '320');
  expect.ok(await page.$eval(`${SL} .sl-item:text-is("Cà phê")`, (b) => !b.classList.contains('on')));
  expect.ok(await page.$('.tabs button:text-is("Slicer")'), 'tab ngữ cảnh Slicer hiện khi chọn slicer');
  await page.click(`${SL} button[aria-label="Chọn nhiều"]`);
  await page.click(`${SL} .sl-item:text-is("Cà phê")`);
  await page.waitForFunction(() => document.querySelector('td[data-a="D7"]')?.textContent.trim() === '370');
  await page.click(`${SL} .sl-item:text-is("Gạo")`);
  await page.waitForFunction(() => document.querySelector('td[data-a="A6"]')?.textContent.trim() === 'Tổng Cuối');
  expect.deepEqual(await grid(4, 6, ['A', 'B', 'C']), [['Nhãn Hàng', '2025', 'Tổng Cuối'], ['Bắc', '50', '50'], ['Tổng Cuối', '50', '50']], 'cột/hàng không còn dữ liệu bị ẩn như Excel');
  await page.click(`${SL} button[aria-label="Xóa bộ lọc"]`);
  await page.waitForFunction(() => document.querySelector('td[data-a="D7"]')?.textContent.trim() === '370');

  step('Lưu XLSX → openpyxl đọc được PivotTable (vị trí, trường hàng/cột/giá trị) và bộ nhớ đệm');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p = join(out, 'pivot-e2e.xlsx'); await dl.saveAs(p);
  const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, openpyxl
wb = openpyxl.load_workbook(sys.argv[1])
ws = wb[sys.argv[2]]
pv = ws._pivots
out = []
for t in pv:
    c = t.cache
    out.append({'name': t.name, 'ref': t.location.ref, 'rows': [f.x for f in t.rowFields], 'cols': [f.x for f in t.colFields], 'data': [d.name for d in t.dataFields], 'fields': [f.name for f in c.cacheFields], 'src': c.cacheSource.worksheetSource.ref})
print(json.dumps({'sheets': wb.sheetnames, 'pivots': out}, ensure_ascii=False))`, p, PVS]).toString());
  expect.equal(info.pivots.length, 1);
  expect.equal(info.pivots[0].name, 'PivotTable1');
  expect.deepEqual(info.pivots[0].fields, ['Vùng', 'Mặt hàng', 'Năm', 'Doanh thu']);
  expect.deepEqual(info.pivots[0].rows, [0]); expect.deepEqual(info.pivots[0].cols, [2]);
  expect.deepEqual(info.pivots[0].data, ['Tổng của Doanh thu']);
  expect.equal(info.pivots[0].src, 'A1:D7');

  step('Chọn toàn bộ PivotTable rồi Delete → xóa báo cáo và slicer nối với nó');
  await go('A5');
  await tab('Phân tích PivotTable');
  await page.click('.ribbon button:has(.rb-label:text-is("Chọn toàn bộ PivotTable"))');
  await page.keyboard.press('Delete');
  await page.waitForFunction(() => !document.querySelector('.slicer'));
  expect.equal(await txt('A5'), '');
  expect.ok(!(await page.$('.tabs button:text-is("Phân tích PivotTable")')));

  step('Slicer cho bảng: trang dữ liệu Định dạng như bảng → Thiết kế bảng › Chèn Slicer "Vùng" → bấm Nam ẩn hàng khác');
  await page.click(`.sheet-tabs button:text-is("${SRC}")`);
  await go('A1');
  await page.keyboard.press('ControlOrMeta+t');
  await page.waitForSelector('.dlg');
  await page.keyboard.press('Enter');
  await page.waitForSelector('.tabs button:text-is("Thiết kế bảng")');
  await tab('Thiết kế bảng');
  await rb('Chèn Slicer');
  await page.waitForSelector(SD);
  await page.click(`${SD} label:has-text("Vùng") input`);
  await page.click(`${SD} button:text-is("OK")`);
  const TS = '.slicer[aria-label="Slicer Vùng"]';
  await page.waitForSelector(TS);
  await page.click(`${TS} .sl-item:text-is("Nam")`);
  await page.waitForFunction(() => !document.querySelector('td[data-a="A2"]') && !!document.querySelector('td[data-a="A4"]'));
  await page.click(`${TS} button[aria-label="Xóa bộ lọc"]`);
  await page.waitForFunction(() => !!document.querySelector('td[data-a="A2"]'));
  await page.screenshot({ path: join(out, 'sheet-pivot.png') });
};
