/* Nhóm ngày trong PivotTable và slicer theo chuẩn Excel:
   đưa trường ngày vào Hàng tự nhóm Năm, Quý, Tháng; hộp Nhóm trường (menu trường, Shift+Alt+→, Ribbon, chuột phải); Bỏ nhóm; Hoàn tác;
   slicer theo Năm và slicer của bảng còn vận hành được sau nhiều lần lưu, đóng, mở lại, kể cả khi tệp không còn phần riêng của P.Office. */
const { join } = require('node:path');
const { readFileSync, writeFileSync } = require('node:fs');
const JSZip = require('jszip');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(8000);
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const col = (c, r0, r1) => page.evaluate(([c, r0, r1]) => { const o = []; for (let r = r0; r <= r1; r++) o.push((document.querySelector(`td[data-a="${c}${r}"]`)?.innerText ?? '').replace(/▾/g, '').trim()); return o; }, [c, r0, r1]);
  const until = async (c, r0, want) => { try { await page.waitForFunction(([c, r0, w]) => w.every((t, i) => (document.querySelector(`td[data-a="${c}${r0 + i}"]`)?.innerText ?? '').replace(/▾/g, '').trim() === t), [c, r0, want], { timeout: 6000 }); } catch { expect.deepEqual(await col(c, r0, r0 + want.length - 1), want); } };
  const tab = (n) => page.click(`.tabs button:text-is("${n}")`);
  const rb = (label) => page.click(`.ribbon button:has(.rb-label:text-is("${label}"))`);
  const pane = '.pv-pane', GD = '.dlg[aria-label="Nhóm trường"]', SD = '.dlg[aria-label="Chèn Slicer"]';
  const sl = (n) => `.slicer[aria-label="Slicer ${n}"]`;

  step('Dữ liệu ngày bán qua hai năm → PivotTable; bấm Ngày bán: tự nhóm Năm, Quý, Tháng');
  await page.keyboard.press('Shift+F11');
  const SRC = await page.$eval('.sheet-tabs button.on', (e) => e.textContent.trim());
  const rows = [['Ngày bán', 'Vùng', 'Tiền'], ['05/01/2024', 'Bắc', '10'], ['20/01/2024', 'Nam', '20'], ['02/08/2024', 'Bắc', '30'], ['09/01/2025', 'Trung', '40'], ['31/12/2025', 'Nam', '50']];
  for (let i = 0; i < rows.length; i++) { await go('A' + (i + 1)); for (const v of rows[i]) { await page.keyboard.type(v); await page.keyboard.press('Tab'); } }
  await go('B3'); await tab('Chèn'); await rb('PivotTable');
  await page.waitForSelector('.dlg[aria-label="Tạo PivotTable"]'); await page.click('.dlg[aria-label="Tạo PivotTable"] button:text-is("OK")');
  await page.waitForSelector(pane);
  const PVS = await page.$eval('.sheet-tabs button.on', (e) => e.textContent.trim());
  await page.click(`${pane} input[aria-label="Tiền"]`);
  await page.click(`${pane} input[aria-label="Ngày bán"]`);
  await until('A', 4, ['2024', 'Quý 1', 'Tháng 1', 'Quý 3', 'Tháng 8', '2025', 'Quý 1', 'Tháng 1', 'Quý 4', 'Tháng 12', 'Tổng Cuối']);
  await until('B', 4, ['60', '30', '30', '30', '30', '90', '40', '40', '50', '50', '150']);
  expect.deepEqual(await page.$$eval(`${pane} .pv-area[data-area="rows"] .pv-chip`, (c) => c.map((x) => x.textContent.trim())), ['Năm (Ngày bán)', 'Quý (Ngày bán)', 'Ngày bán']);

  step('Hộp Nhóm trường: chỉ Tháng → tháng 1 của hai năm gộp lại; Hoàn tác trở về ba mức; Bỏ nhóm hiện từng ngày');
  await go('A4'); await page.keyboard.press('Shift+Alt+ArrowRight');
  await page.waitForSelector(GD); await page.screenshot({ path: join(out, 'sheet-pivot-nhom.png') });
  await page.click(`${GD} label:has-text("Quý") input`); await page.click(`${GD} label:has-text("Năm") input`); await page.click(`${GD} button:text-is("OK")`);
  await until('A', 4, ['Tháng 1', 'Tháng 8', 'Tháng 12', 'Tổng Cuối']); await until('B', 4, ['70', '30', '50', '150']);
  await page.keyboard.press('ControlOrMeta+z'); await until('A', 4, ['2024', 'Quý 1']);
  await go('A5'); await tab('Phân tích PivotTable'); await rb('Bỏ nhóm');
  await until('A', 4, ['05/01/2024', '20/01/2024', '02/08/2024', '09/01/2025', '31/12/2025', 'Tổng Cuối']);

  step('Chuột phải › Nhóm…: Ngày, 7 ngày mỗi nhóm, tự đặt mốc; rồi Ribbon › Nhóm trường đặt lại Năm và Tháng');
  await page.click('td[data-a="A4"]', { button: 'right' }); await page.click('.pop-menu button:has-text("Nhóm…")');
  await page.waitForSelector(GD); await page.click(`${GD} label:has-text("Tháng") input`); await page.click(`${GD} label:has-text("Ngày") input >> nth=0`);
  await page.fill(`${GD} input[aria-label="Số ngày mỗi nhóm"]`, '7'); await page.fill(`${GD} input[aria-label="Bắt đầu từ"]`, '01/01/2024'); await page.click(`${GD} button:text-is("OK")`);
  await until('A', 4, ['01/01/2024 - 07/01/2024', '15/01/2024 - 21/01/2024']);
  await go('A4'); await rb('Nhóm trường'); await page.waitForSelector(GD);
  await page.click(`${GD} label:has-text("Ngày") input >> nth=0`); await page.click(`${GD} label:has-text("Tháng") input`); await page.click(`${GD} label:has-text("Năm") input`); await page.click(`${GD} button:text-is("OK")`);
  await until('A', 4, ['2024', 'Tháng 1', 'Tháng 8', '2025', 'Tháng 1', 'Tháng 12', 'Tổng Cuối']);

  // slicer chèn cùng lúc xếp chồng lệch nhau: bấm ở mép trái còn nhìn thấy
  step('Slicer Năm và Vùng của báo cáo; bảng ở trang nguồn có slicer Vùng: bấm lọc');
  await go('A4'); await tab('Phân tích PivotTable'); await rb('Chèn Slicer'); await page.waitForSelector(SD);
  await page.click(`${SD} label:has-text("Năm (Ngày bán)") input`); await page.click(`${SD} label:has-text("Vùng") input`); await page.click(`${SD} button:text-is("OK")`);
  await page.click(`${sl('Năm (Ngày bán)')} .sl-item:text-is("2025")`, { position: { x: 6, y: 8 } });
  await until('A', 4, ['2025', 'Tháng 1', 'Tháng 12', 'Tổng Cuối']);
  await page.click(`.sheet-tabs button:text-is("${SRC}")`); await go('A1'); await page.keyboard.press('ControlOrMeta+t'); await page.waitForSelector('.dlg'); await page.keyboard.press('Enter');
  await tab('Thiết kế bảng'); await rb('Chèn Slicer'); await page.waitForSelector(SD); await page.click(`${SD} label:has-text("Vùng") input`); await page.click(`${SD} label:has-text("Ngày bán") input`); await page.click(`${SD} button:text-is("OK")`);
  const tblSl = (await page.$$eval('.slicer', (s) => s.map((x) => x.getAttribute('aria-label').slice(7)))).find((x) => x.startsWith('Vùng'));
  await page.click(`${sl(tblSl)} .sl-item:text-is("Nam")`, { position: { x: 6, y: 8 } });
  const shown = () => page.$$eval('td[data-a^="B"]', (l) => l.map((x) => x.innerText.trim()).filter((t) => /Bắc|Nam|Trung/.test(t)));
  await page.waitForFunction(() => !document.querySelector('td[data-a="A2"]')); expect.deepEqual(await shown(), ['Nam', 'Nam']);

  const save = async (n) => { const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]); const p = join(out, n); await d.saveAs(p); return p; };
  const open = async (p) => { await page.goto('about:blank'); await page.goto(baseURL); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(p); await page.waitForSelector(`.sheet-tabs button:text-is("${PVS}")`); };
  const geo = () => page.$$eval('.slicer', (s) => s.map((x) => [x.getAttribute('aria-label'), x.style.left, x.style.top, x.style.width, x.style.height, [...x.querySelectorAll('.sl-item')].map((b) => b.textContent + (b.classList.contains('on') ? '+' : '') + (b.classList.contains('nodata') ? '-' : '')).join('|')]));
  const both = async () => { await page.click(`.sheet-tabs button:text-is("${SRC}")`); await page.waitForSelector(sl(tblSl)); const a = await geo(); await page.click(`.sheet-tabs button:text-is("${PVS}")`); await page.waitForSelector(sl('Năm (Ngày bán)')); return [a, await geo()]; };

  step('Lưu, đóng, mở lại bốn lần: vị trí, kích thước, mục đang chọn của mọi slicer không đổi');
  const want = await both(); let p = '';
  for (let i = 0; i < 4; i++) { p = await save(`pivot-nhom-${i}.xlsx`); await open(p); expect.deepEqual(await both(), want, 'lần ' + (i + 1)); }
  await until('A', 4, ['2025', 'Tháng 1', 'Tháng 12', 'Tổng Cuối']);

  step('Sau khi mở lại: slicer Vùng của báo cáo và slicer của bảng vẫn lọc được');
  await page.click(`${sl('Vùng')} .sl-item:text-is("Nam")`, { position: { x: 6, y: 8 } }); await until('A', 4, ['2025', 'Tháng 12', 'Tổng Cuối']);
  await page.click(`.sheet-tabs button:text-is("${SRC}")`); await page.click(`${sl(tblSl)} .sl-item:text-is("Trung")`, { position: { x: 6, y: 8 } });
  await page.waitForFunction(() => !!document.querySelector('td[data-a="A5"]') && !document.querySelector('td[data-a="A3"]')); expect.deepEqual(await shown(), ['Trung']);

  step('Tệp không còn phần riêng của P.Office (như khi ứng dụng khác đã lưu): slicer của bảng đọc từ phần chuẩn, lọc được');
  const z = await JSZip.loadAsync(readFileSync(p)); z.remove('xl/poffice.json'); const q = join(out, 'pivot-chuan.xlsx'); writeFileSync(q, await z.generateAsync({ type: 'nodebuffer' }));
  await open(q); await page.click(`.sheet-tabs button:text-is("${SRC}")`); await page.waitForSelector(sl(tblSl));
  expect.deepEqual(await geo(), want[0]); await page.click(`${sl(tblSl)} .sl-item:text-is("Bắc")`, { position: { x: 6, y: 8 } }); await page.waitForFunction(() => !!document.querySelector('td[data-a="A4"]') && !document.querySelector('td[data-a="A3"]')); expect.deepEqual(await shown(), ['Bắc', 'Bắc']);
};
