/* Đợt 4a: ảnh, đối tượng giữ nguyên, chia cửa sổ, nhóm cột, hộp kiểm, sắp xếp nhiều cấp, tab Vẽ, lưu lại (openpyxl đọc) */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, fixtures, out }) => {
  await page.goto(baseURL);
  step('mở sample2.xlsx: ảnh hiện, biểu đồ Excel ở ô giữ chỗ, chia cửa sổ 4 ngăn, nhóm cột B:C');
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await chooser.setFiles(join(fixtures, 'sample2.xlsx'));
  await page.waitForSelector('.doc-tab:has-text("sample2.xlsx")');
  await page.waitForSelector('.split-wrap .sheet-scroll.main .sh-pic img', { timeout: 10000 });
  expect.ok(await page.$eval('.sheet-scroll.main .sh-pic img', (i) => i.naturalWidth > 0), 'ảnh chưa tải');
  expect.ok(await page.$('.sheet-scroll.main .sh-chart svg'), 'biểu đồ Excel phải hiện thành biểu đồ P.Office');
  expect.equal(await page.$$eval('.split-wrap .sheet-scroll', (els) => els.length), 4);
  expect.equal(await page.$eval('.sheet-scroll.main thead .ol-btn.col', (b) => b.textContent), '−');
  step('thu gọn nhóm cột → cột B, C rộng 0; mở lại');
  await page.click('.sp-cell[data-pane=tr] thead .ol-btn.col');
  const wB = await page.$eval('.sp-cell[data-pane=tl] thead th:nth-of-type(3)', (th) => th.getBoundingClientRect().width);
  expect.ok(wB < 4, 'cột B chưa ẩn: ' + wB);
  await page.click('.sp-cell[data-pane=tr] thead .ol-btn.col');
  expect.ok((await page.$eval('.sp-cell[data-pane=tl] thead th:nth-of-type(3)', (th) => th.getBoundingClientRect().width)) > 50, 'cột B chưa hiện lại');
  step('bỏ chia cửa sổ bằng Xem › Chia');
  await page.click('.tabs button:text-is("Xem")');
  await page.click('.ribbon button:has-text("Chia")');
  await page.waitForSelector('.split-wrap', { state: 'detached' });
  step('hộp kiểm: Chèn › Hộp kiểm trên G2, bấm để đổi TRUE/FALSE');
  await page.click('.cells tbody tr:nth-child(2) td:nth-of-type(7)');
  await page.click('.tabs button:text-is("Chèn")');
  await page.click('.ribbon button:has-text("Hộp kiểm")');
  await page.waitForSelector('.cells td .cb');
  expect.equal(await page.$eval('.cells td .cb', (e) => e.textContent), '☐');
  await page.click('.cells td .cb');
  expect.equal(await page.$eval('.cells td .cb', (e) => e.textContent), '☑');
  step('sắp xếp tùy chỉnh: theo Xong giảm dần rồi Q1 tăng dần');
  await page.click('.cells tbody tr:nth-child(2) td:nth-of-type(1)');
  await page.click('.tabs button:has-text("Dữ liệu")');
  await page.click('.ribbon .big:has-text("Sắp xếp"), .ribbon button:has-text("Sắp xếp")');
  await page.waitForSelector('.dlg:has-text("Sắp xếp")');
  await page.selectOption('.sort-row:nth-child(1) select >> nth=0', '5');
  await page.selectOption('.sort-row:nth-child(1) select >> nth=1', 'za');
  await page.click('.dlg button:has-text("Thêm cấp")');
  await page.selectOption('.sort-row:nth-child(2) select >> nth=0', '1');
  await page.check('.dlg input[type=checkbox]');
  await page.click('.dlg .btn.primary');
  const col = await page.$$eval('.cells tbody tr', (rows) => rows.slice(1, 5).map((r) => r.querySelectorAll('td')[0].textContent.trim()));
  expect.deepEqual(col, ['Slide', 'Writer', 'Center', 'Sheet']);
  step('tab Vẽ: vẽ một nét bằng bút rồi tẩy một phần');
  await page.click('.tabs button:text-is("Vẽ")');
  await page.click('.ribbon button:has-text("Bút") >> nth=0');
  const box = await page.$eval('.ink-layer.active', (e) => { const b = e.getBoundingClientRect(); return { x: b.left, y: b.top }; });
  await page.mouse.move(box.x + 300, box.y + 200); await page.mouse.down(); await page.mouse.move(box.x + 360, box.y + 240, { steps: 6 }); await page.mouse.move(box.x + 420, box.y + 200, { steps: 6 }); await page.mouse.up();
  await page.waitForSelector('.ink-layer polyline');
  expect.equal(await page.$$eval('.ink-layer polyline', (p) => p.length), 1);
  await page.click('.ribbon button:has-text("Chọn")');
  await page.waitForSelector('.ink-layer.active', { state: 'detached' });
  step('tăng cỡ chữ A1 hai bậc (11 → 12 → 14pt)');
  await page.click('.cells tbody tr:nth-child(1) td:nth-of-type(1)');
  await page.click('.tabs button:has-text("Trang đầu")');
  await page.click('.ribbon button[title^="Tăng cỡ chữ"]'); await page.click('.ribbon button[title^="Tăng cỡ chữ"]');
  expect.equal(await page.$eval('.cells tbody tr:nth-child(1) td:nth-of-type(1)', (td) => td.style.fontSize), '14pt');
  step('Ctrl+S → openpyxl: 2 ảnh (ảnh gốc + nét vẽ PNG), 1 biểu đồ, hộp kiểm theo hàng Writer (nay là G3) = TRUE, không còn chia cửa sổ');
  await page.click('.cells tbody tr:nth-child(1) td:nth-of-type(2)');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'sample2-e2e.xlsx'); await dl.saveAs(saved);
  const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, zipfile
from openpyxl import load_workbook
wb = load_workbook(sys.argv[1]); ws = wb['Báo cáo']; z = zipfile.ZipFile(sys.argv[1])
print(json.dumps({'images': len(ws._images), 'charts': len(ws._charts), 'g2': ws['G3'].value, 'pane': ws.sheet_view.pane.state if ws.sheet_view.pane else None,
  'a1size': ws['A1'].font.sz, 'col': [ws.cell(r, 1).value for r in range(2, 6)], 'meta': json.loads(z.read('xl/poffice.json'))['sheets']['Báo cáo']}))`, saved]).toString());
  expect.equal(j.images, 2); expect.equal(j.charts, 1); expect.equal(j.g2, true); expect.equal(j.pane, null); expect.equal(j.a1size, 14);
  expect.deepEqual(j.col, ['Slide', 'Writer', 'Center', 'Sheet']); expect.equal(j.meta.ink.length, 1); expect.deepEqual(j.meta.checks, ['G3']);
  await page.screenshot({ path: join(out, 'sheet-objects.png') });
};
