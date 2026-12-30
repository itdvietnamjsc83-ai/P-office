/* Hai lệnh trước đây ghi "(P2)": Đi tới đặc biệt › Mảng hiện hành (Ctrl+/) chọn trọn vùng của công thức mảng; Định dạng có điều kiện › Xóa quy tắc khỏi PivotTable này
   chỉ xóa phần quy tắc nằm trong báo cáo đang chọn, quy tắc ngoài báo cáo còn nguyên. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'mang.xlsx'), H = '.doc-host:not([hidden]) ';
  execFileSync('python3', ['-I', '-c', `import openpyxl,sys
from openpyxl.worksheet.formula import ArrayFormula
w=openpyxl.Workbook(); s=w.active; s.title='Nguon'
for r in [['Vùng','Tiền'],['Bắc',10],['Nam',20],['Trung',30]]: s.append(r)
s['F2']=ArrayFormula('F2:G3','=A2:B3')
w.save(sys.argv[1])`, f]);
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(f);
  await page.waitForFunction(() => [...document.querySelectorAll('td[data-a="A2"]')].some((e) => e.offsetParent && e.textContent.trim() === 'Bắc'));
  const nb = page.locator('.namebox:visible').first(), go = async (a) => { await nb.fill(a); await nb.press('Enter'); await page.waitForTimeout(120); };
  const box = () => page.evaluate((H) => { const v = [...document.querySelectorAll(H + 'td[data-a]')].filter((t) => /\b(sel|focus|in-sel)\b/.test(t.className)).map((t) => t.dataset.a); return v.join(); }, H);
  const tab = (n) => page.locator(H + `.tabs button:text-is("${n}")`).first().click(), rb = (l) => page.locator(H + `.ribbon button:has(.rb-label:text-is("${l}")):visible`).first().click();

  step('Ô giữa vùng mảng: Ctrl+/ chọn F2:G3; ô thường thì báo không có');
  await go('G3'); await page.keyboard.press('Control+/'); await page.waitForTimeout(200);
  const b = await box(); expect.ok(['F2', 'F3', 'G2', 'G3'].every((a) => b.split(',').includes(a)), b); expect.ok(!b.split(',').includes('A2'), b);
  await go('A2'); await page.keyboard.press('Control+/'); await page.waitForSelector('.toast:has-text("Không tìm thấy ô nào.")');

  step('Hộp Đi tới đặc biệt: mục Mảng hiện hành chọn được');
  await go('F3'); await tab('Trang đầu'); await page.keyboard.press('F5'); await page.locator('.dlg button:has-text("Đặc biệt")').first().click();
  await page.locator('.dlg label:has-text("Mảng hiện hành") input').check(); await page.locator('.dlg button:text-is("OK")').click(); await page.waitForTimeout(200);
  expect.ok((await box()).split(',').includes('G2'));

  step('PivotTable có thanh dữ liệu ở B4:B6 và một vùng ngoài báo cáo: xóa quy tắc khỏi PivotTable chỉ mất phần trong báo cáo');
  await go('A2'); await tab('Chèn'); await rb('PivotTable'); await page.click('.dlg[aria-label="Tạo PivotTable"] button:text-is("OK")'); await page.waitForSelector('.pv-pane');
  await page.click('.pv-pane input[aria-label="Vùng"]'); await page.click('.pv-pane input[aria-label="Tiền"]');
  await page.waitForFunction(() => [...document.querySelectorAll('td[data-a="B4"]')].some((e) => e.offsetParent && e.textContent.trim() === '10'));
  await go('H4'); await page.keyboard.type('5'); await page.keyboard.press('Enter'); await page.keyboard.type('9'); await page.keyboard.press('Enter');
  const cond = page.locator(H + '.ribbon button:has-text("Định dạng có điều kiện"):visible').first(), mi = (t) => page.locator('.pop-menu button', { hasText: t }).first();
  const bar = async (ref) => { await go(ref); await tab('Trang đầu'); await cond.click(); await mi('Thanh dữ liệu').hover(); await page.locator('.pop-menu .pm-item.compact[aria-label="Thanh dữ liệu đỏ – tô đặc"]').click(); await page.waitForTimeout(150); };
  const n = (c) => page.locator(H + `td[data-a^="${c}"][style*="linear-gradient"]`).count();
  await bar('B4:B6'); await bar('H4:H5'); expect.equal(await n('B'), 3); expect.equal(await n('H'), 2);
  const clear = () => mi('Xóa quy tắc khỏi PivotTable này');
  await go('H4'); await cond.click(); await mi('Xóa quy tắc').hover(); await clear().waitFor(); expect.ok(await clear().isDisabled(), 'ngoài báo cáo thì mờ'); await page.keyboard.press('Escape'); await page.keyboard.press('Escape');
  await go('A5'); await cond.click(); await mi('Xóa quy tắc').hover(); await clear().click(); await page.waitForTimeout(200);
  expect.equal(await n('B'), 0); expect.equal(await n('H'), 2);
};
