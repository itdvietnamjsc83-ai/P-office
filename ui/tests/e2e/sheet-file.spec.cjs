/* Mở tệp XLSX thật từ Trang chủ, sửa, lưu (tải xuống) và kiểm tra tệp lưu bằng openpyxl */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, fixtures, out }) => {
  await page.goto(baseURL);
  step('mở sample1.xlsx qua nút Mở tệp');
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await chooser.setFiles(join(fixtures, 'sample1.xlsx'));
  await page.waitForSelector('.doc-tab:has-text("sample1.xlsx")');
  await page.waitForFunction(() => document.querySelector('.cells td')?.textContent?.includes('Tháng'), null, { timeout: 10000 });
  step('tab hiện hành là trang "Tổng hợp" (activeTab trong tệp) và có thanh thông tin thành phần chưa hỗ trợ');
  expect.equal(await page.$eval('.sheet-tabs button.on', (b) => b.textContent.trim()), 'Tổng hợp');
  const bar = await page.$('.info-bar');
  if (bar) expect.doesNotMatch(await bar.textContent(), /Biểu đồ/, 'biểu đồ nay đọc được, không còn là thành phần chưa hỗ trợ');
  await page.screenshot({ path: join(out, 'sheet-open.png') });
  step('chuyển sang trang Dữ liệu và kiểm tra giá trị, định dạng, công thức');
  await page.click('.sheet-tabs button:has-text("Dữ liệu")');
  const texts = await page.$$eval('.cells tbody tr', (rows) => rows.slice(0, 8).map((r) => Array.from(r.querySelectorAll('td')).slice(0, 5).map((td) => td.textContent.replace(/▾/g, '').trim())));
  expect.deepEqual(texts[0].slice(0, 4), ['Hạng mục', 'Số lượng', 'Đơn giá', 'Thành tiền']);
  // =B2*C2 với #,##0.00 (13 ký tự) trong cột D rộng 8,7 ký tự: Excel hiện ######## – bấm đúp vạch cột D (Tự vừa) thì hiện số
  expect.match(texts[1][3], /^#+$/, 'số không vừa cột → #### như Excel: ' + texts[1][3]);
  expect.equal(texts[1][4], '12/12/2026');
  expect.equal(texts[6][3], '45.350.000'); // tổng
  step('tiêu đề cột A có nền và chữ trắng, hàng 1 cao 40px, cột G ẩn');
  const a1 = await page.$eval('.cells tbody tr:first-child td:nth-of-type(1)', (td) => ({ bg: getComputedStyle(td).backgroundColor, color: getComputedStyle(td).color, h: td.getBoundingClientRect().height }));
  expect.equal(a1.bg, 'rgb(15, 118, 110)'); expect.equal(a1.color, 'rgb(255, 255, 255)'); expect.ok(a1.h >= 38 && a1.h <= 42, 'chiều cao hàng 1: ' + a1.h);
  step('trang được bảo vệ: gõ không sửa được; bỏ bảo vệ qua menu chuột phải tab trang rồi sửa A2');
  await page.click('.cells tbody tr:nth-child(2) td:nth-of-type(1)');
  await page.keyboard.type('X'); await page.keyboard.press('Enter');
  expect.equal(await page.$eval('.cells tbody tr:nth-child(2) td:nth-of-type(1)', (td) => td.textContent.trim()), 'Máy tính');
  await page.click('.sheet-tabs button:has-text("Dữ liệu")', { button: 'right' });
  await page.click('.pm-item:has-text("Bỏ bảo vệ trang tính")');
  // trang hết bảo vệ: bấm đúp vạch cột D (Tự vừa) → cột rộng ra, số hiện đủ thay cho ########
  await page.locator('.cells thead th').nth(4).locator('.col-rsz').dblclick(); await page.waitForTimeout(200);
  expect.equal(await page.$eval('.cells tbody tr:nth-child(2) td:nth-of-type(4)', (td) => td.textContent.trim()), '30.000.000,00');
  await page.click('.cells tbody tr:nth-child(2) td:nth-of-type(1)');
  await page.keyboard.type('Laptop'); await page.keyboard.press('Enter');
  await page.waitForSelector('.doc-tab:has-text("•")');
  expect.match(await page.$eval('.save-state', (e) => e.textContent), /Chưa lưu/);
  step('Ctrl+S → tải xuống tệp đã lưu; openpyxl đọc lại được');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'sample1-e2e.xlsx'); await dl.saveAs(saved);
  const info = execFileSync('python3', ['-I', '-c', `
import sys, json
from openpyxl import load_workbook
wb = load_workbook(sys.argv[1]); ws = wb['Dữ liệu']
print(json.dumps({'A2': ws['A2'].value, 'D2': ws['D2'].value, 'sheets': wb.sheetnames, 'charts': len(wb['Tổng hợp']._charts), 'freeze': ws.freeze_panes}))`, saved]).toString();
  const j = JSON.parse(info);
  expect.equal(j.A2, 'Laptop'); expect.equal(j.D2, '=B2*C2'); expect.deepEqual(j.sheets, ['Dữ liệu', 'Tổng hợp', 'Ẩn']); expect.equal(j.charts, 1); expect.equal(j.freeze, 'B2');
  await page.waitForFunction(() => /Đã lưu/.test(document.querySelector('.save-state')?.textContent ?? ''));
  step('Gần đây trên Trang chủ có sample1.xlsx');
  await page.click('.doc-tab.home');
  expect.ok(await page.$('.po-center-main tr:has-text("sample1.xlsx")'), 'chưa có trong Gần đây');
  await page.screenshot({ path: join(out, 'sheet-file.png') });
};
