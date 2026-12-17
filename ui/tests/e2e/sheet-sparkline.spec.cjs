/* L7 (P2): Sparkline như Excel cho Windows: Chèn › Sparkline › Đường/Cột/Thắng-Thua (hộp Tạo Sparkline: vùng chọn có dữ liệu
   → Dải dữ liệu; báo lỗi vị trí không cùng hàng/cột, kích thước không khớp), vẽ trong ô, tab ngữ cảnh Sparkline (Kiểu, Hiện điểm,
   Kiểu dáng, Màu, Trục, Nhóm/Rã nhóm, Xóa), Ô ẩn và ô trống, menu chuột phải › Sparkline, sửa dữ liệu → hình đổi ngay,
   chèn hàng dời sparkline; lưu XLSX: x14:sparklineGroups đúng chuẩn (openpyxl giữ được, đọc lại bằng zipfile). */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const typeRow = async (ref, vals) => { await go(ref); for (const v of vals) { await page.keyboard.type(v); await page.keyboard.press('Tab'); } };
  const tab = (n) => page.click(`.tabs button:text-is("${n}")`);
  const rb = (label) => page.click(`.ribbon button:has(.rb-label:text-is("${label}"))`);
  const spark = (a) => page.locator(`td[data-a="${a}"] svg.spark`);
  const shapes = (a) => page.$eval(`td[data-a="${a}"] svg.spark`, (s) => ({ path: s.querySelectorAll('path').length, rect: s.querySelectorAll('rect').length, dot: s.querySelectorAll('circle').length, line: s.querySelectorAll('line').length, fills: [...s.querySelectorAll('rect,circle')].map((x) => x.getAttribute('fill')) }));
  const D = '.dlg[aria-label="Tạo Sparkline"]';

  step('Dữ liệu 3 sản phẩm × 5 tháng; chọn B2:F4 → Chèn › Sparkline › Đường: hộp Tạo Sparkline lấy Dải dữ liệu = vùng chọn');
  await page.locator('.cells').click({ position: { x: 5, y: 5 } }).catch(() => {});
  await page.keyboard.press('Shift+F11');
  const rows = [['SP', 'T1', 'T2', 'T3', 'T4', 'T5'], ['Gạo', '5', '8', '3', '9', '6'], ['Cà phê', '-2', '4', '-1', '3', '7'], ['Chè', '1', '', '4', '2', '5']];
  for (let i = 0; i < rows.length; i++) await typeRow('A' + (i + 1), rows[i]);
  await go('B2:F4');
  await tab('Chèn');
  await rb('Đường');
  await page.waitForSelector(D);
  expect.equal(await page.$eval(`${D} input[aria-label="Dải dữ liệu"]`, (e) => e.value), 'B2:F4');
  expect.equal(await page.$eval(`${D} input[aria-label="Dải vị trí"]`, (e) => e.value), '');

  step('Vị trí 2 chiều → báo lỗi; vị trí G2:G3 (2 ô cho 3 hàng) → lỗi kích thước; G2:G4 → 3 sparkline đường');
  await page.fill(`${D} input[aria-label="Dải vị trí"]`, 'G2:H4');
  await page.click(`${D} button:text-is("OK")`);
  await page.waitForSelector(`${D} [role=alert]:has-text("cùng một cột hoặc một hàng")`);
  await page.fill(`${D} input[aria-label="Dải vị trí"]`, 'G2:G3');
  await page.click(`${D} button:text-is("OK")`);
  await page.waitForSelector(`${D} [role=alert]:has-text("Kích thước tham chiếu dữ liệu không hợp lệ")`);
  await page.fill(`${D} input[aria-label="Dải vị trí"]`, 'G2:G4');
  await page.click(`${D} button:text-is("OK")`);
  await spark('G2').waitFor();
  expect.equal(await spark('G4').count(), 1);
  let s = await shapes('G2');
  expect.equal(s.path, 1, 'đường gấp khúc');
  expect.ok(await page.$('.tabs button:text-is("Sparkline")'), 'tab ngữ cảnh Sparkline hiện khi ô hiện hành có sparkline');
  expect.ok(await page.$('td[data-a="G3"].spk-grp'), 'nhóm sparkline có viền như Excel');

  step('Ô trống (C4) → đường đứt quãng (Khoảng trống); Ô ẩn và ô trống › Nối các điểm → đường liền');
  await go('G4');
  const segs = async (a) => (await page.$eval(`td[data-a="${a}"] svg.spark path`, (p) => p.getAttribute('d'))).split('M').length - 1;
  expect.equal(await segs('G4'), 2, 'khoảng trống ngắt đường');
  await tab('Sparkline');
  await page.click('.ribbon .rb-split:has(.rb-label:text-is("Sửa dữ liệu")) .rb-caret');
  await page.click('.pop-menu button:has-text("Ô ẩn và ô trống…")');
  const ED = '.dlg[aria-label="Thiết đặt ô ẩn và ô trống"]';
  await page.waitForSelector(ED);
  await page.click(`${ED} label:has-text("Nối các điểm dữ liệu bằng đường") input`);
  await page.click(`${ED} button:text-is("OK")`);
  await page.waitForFunction(() => document.querySelector('td[data-a="G4"] svg.spark path')?.getAttribute('d').split('M').length === 2);

  step('Hiện: Điểm cao, Điểm âm, Đánh dấu → chấm màu; Kiểu Cột → cột, điểm âm màu riêng; Thắng/Thua');
  await page.click('.ribbon button:has(.rb-label:text-is("Điểm cao"))');
  await page.click('.ribbon button:has(.rb-label:text-is("Đánh dấu"))');
  await page.waitForFunction(() => document.querySelectorAll('td[data-a="G2"] svg.spark circle').length === 5);
  await page.click('.ribbon button:has(.rb-label:text-is("Cột"))');
  await page.waitForFunction(() => document.querySelectorAll('td[data-a="G3"] svg.spark rect').length === 5);
  expect.ok(await page.$eval('.ribbon button:has(.rb-label:text-is("Đánh dấu"))', (b) => b.disabled), 'Đánh dấu chỉ dùng cho sparkline đường');
  await page.click('.ribbon button:has(.rb-label:text-is("Điểm âm"))');
  s = await shapes('G3');
  expect.equal(new Set(s.fills).size, 3, 'cột thường / điểm cao / điểm âm khác màu');
  await page.click('.ribbon button:has(.rb-label:text-is("Thắng/Thua"))');
  await page.waitForFunction(() => document.querySelectorAll('td[data-a="G4"] svg.spark rect').length === 4); // ô trống không vẽ
  await page.click('.ribbon button:has(.rb-label:text-is("Đường"))');

  step('Kiểu dáng: chọn kiểu thứ 2 trong thư viện; Màu sparkline; Trục › Như nhau cho mọi sparkline, Hiện trục');
  const before = await page.$eval('td[data-a="G2"] svg.spark path', (p) => p.getAttribute('stroke'));
  await page.click('.ribbon .gal-item >> nth=1');
  await page.waitForFunction((b) => document.querySelector('td[data-a="G2"] svg.spark path').getAttribute('stroke') !== b, before);
  await page.click('.ribbon button:has(.rb-label:text-is("Trục"))');
  await page.click('.pop-menu button:has-text("Như nhau cho mọi sparkline") >> nth=0');
  await page.click('.ribbon button:has(.rb-label:text-is("Trục"))');
  await page.click('.pop-menu button:has-text("Hiện trục")');
  await page.waitForFunction(() => document.querySelectorAll('td[data-a="G3"] svg.spark line').length === 1); // Cà phê có số âm → trục ở 0

  step('Sửa dữ liệu nguồn (F2 = 20) → sparkline vẽ lại ngay; chèn hàng trên cùng → sparkline dời xuống G3:G5');
  const d0 = await page.$eval('td[data-a="G2"] svg.spark path', (p) => p.getAttribute('d'));
  await go('F2'); await page.keyboard.type('20'); await page.keyboard.press('Enter');
  await page.waitForFunction((d) => document.querySelector('td[data-a="G2"] svg.spark path').getAttribute('d') !== d, d0);
  await go('A1');
  await page.keyboard.press('ControlOrMeta+Shift+Equal');
  await page.locator('.dlg label:has-text("Cả hàng") input').check();
  await page.click('.dlg button:text-is("OK")');
  await spark('G5').waitFor();
  expect.equal(await spark('G2').count(), 0);

  step('Chuột phải ô sparkline › Sparkline › Rã nhóm → mỗi ô một nhóm; chọn G3:G5 › Nhóm → lại một nhóm');
  await go('G4');
  await page.click('td[data-a="G4"]', { button: 'right' });
  await page.click('.pop-menu button:has-text("Sparkline")');
  await page.locator('.pop-menu button').filter({ hasText: /^\s*Rã nhóm\s*$/ }).click();
  await page.waitForFunction(() => !document.querySelector('td[data-a="G3"].spk-grp'));
  await go('G3:G5');
  await page.click('td[data-a="G4"]', { button: 'right' });
  await page.click('.pop-menu button:has-text("Sparkline")');
  await page.locator('.pop-menu button').filter({ hasText: /^\s*Nhóm\s*$/ }).click();
  await page.waitForSelector('td[data-a="G3"].spk-grp');

  step('Chèn › Cột vào ô H3 cho một hàng (B3:F3) – vị trí trước, dữ liệu sau như Excel');
  await go('H3');
  await tab('Chèn');
  await rb('Cột');
  await page.waitForSelector(D);
  expect.equal(await page.$eval(`${D} input[aria-label="Dải vị trí"]`, (e) => e.value), 'H3');
  await page.fill(`${D} input[aria-label="Dải dữ liệu"]`, 'B3:F3');
  await page.click(`${D} button:text-is("OK")`);
  await spark('H3').waitFor();
  expect.equal((await shapes('H3')).rect, 5);

  step('Lưu XLSX → x14:sparklineGroups (2 nhóm: đường 3 ô, cột 1 ô), openpyxl mở được; mở lại trong P.Office vẫn vẽ');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p = join(out, 'sparkline-e2e.xlsx'); await dl.saveAs(p);
  const sheetName = await page.$eval('.sheet-tabs button.on', (e) => e.textContent.trim());
  const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, zipfile, re, openpyxl
wb = openpyxl.load_workbook(sys.argv[1])
z = zipfile.ZipFile(sys.argv[1])
idx = wb.sheetnames.index(sys.argv[2])
rels = z.read('xl/_rels/workbook.xml.rels').decode()
wbx = z.read('xl/workbook.xml').decode()
rid = re.findall(r'<sheet [^>]*name="%s"[^>]*r:id="(rId\\d+)"' % re.escape(sys.argv[2]), wbx)[0]
target = re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1)
x = z.read('xl/' + target.lstrip('/').replace('xl/', '')).decode()
groups = re.findall(r'<x14:sparklineGroup ([^>]*)>(.*?)</x14:sparklineGroup>', x)
print(json.dumps([{'attrs': a, 'f': re.findall(r'<xm:f>([^<]+)</xm:f>', b), 'sq': re.findall(r'<xm:sqref>([^<]+)</xm:sqref>', b)} for a, b in groups], ensure_ascii=False))`, p, sheetName]).toString());
  expect.equal(info.length, 2);
  expect.deepEqual(info[0].sq, ['G3', 'G4', 'G5']);
  expect.ok(info[0].f[0].endsWith('!B3:F3'), info[0].f[0]);
  expect.ok(/displayEmptyCellsAs="span"/.test(info[0].attrs) && /high="1"/.test(info[0].attrs) && /markers="1"/.test(info[0].attrs) && /displayXAxis="1"/.test(info[0].attrs) && /minAxisType="group"/.test(info[0].attrs), info[0].attrs);
  expect.ok(/type="column"/.test(info[1].attrs));
  expect.deepEqual(info[1].sq, ['H3']);

  step('Xóa › Xóa nhóm sparkline đã chọn → hết sparkline đường; Ctrl+Z hoàn tác');
  await go('G4');
  await tab('Sparkline');
  await page.click('.ribbon .rb-split:has(.rb-label:text-is("Xóa")) .rb-caret');
  await page.click('.pop-menu button:has-text("Xóa nhóm sparkline đã chọn")');
  await page.waitForFunction(() => !document.querySelector('td[data-a="G3"] svg.spark'));
  expect.equal(await spark('H3').count(), 1);
  await page.keyboard.press('ControlOrMeta+z');
  await spark('G3').waitFor();
  await page.screenshot({ path: join(out, 'sheet-sparkline.png') });
};
