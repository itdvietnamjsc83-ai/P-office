/* 31/12/2026 15:45 (S90): Dữ liệu › Phân cấp – nhóm hàng, cột nhiều mức, hỏi theo hàng hay cột khi chọn một vùng ô, Thiết lập vị trí hàng, cột tổng,
   hiện, ẩn chi tiết cho cả cột; lưu XLSX rồi đọc lại vẫn đủ mức, đủ độ rộng cột. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) '; await page.goto(baseURL + '#sheet'); await page.waitForSelector(H + '.cells td');
  const nb = page.locator('.namebox:visible').first(), go = async (r) => { await nb.fill(r); await nb.press('Enter'); await page.waitForTimeout(60); }, tab = () => page.click(H + '.tabs button:text-is("Dữ liệu")'), rb = async (n) => { await tab(); await page.locator(H + '.ribbon button:visible').filter({ hasText: n }).first().click(); await page.waitForTimeout(100); };
  const ok = async () => { await page.getByRole('button', { name: 'OK', exact: true }).last().click(); await page.waitForTimeout(100); }, w = (a) => page.evaluate((x) => document.querySelector(`.doc-host:not([hidden]) td[data-a="${x}"]`)?.getBoundingClientRect().width ?? 0, a), lv = (n) => page.locator(H + '.ol-lvl.col').nth(n - 1).click();
  await page.keyboard.press('Shift+F11'); const w0 = await w('B1');
  step('Chọn vùng ô rồi Nhóm: hỏi theo hàng hay theo cột'); await go('B2:D3'); await rb('Nhóm'); await page.getByText('Theo cột').click(); await ok(); expect.equal(await page.locator(H + '.ol-btn.col').count(), 1); expect.equal(await page.locator(H + '.ol-btn:not(.col)').count(), 0);
  await go('C2:D3'); await rb('Nhóm'); await page.getByText('Theo cột').click(); await ok(); expect.equal(await page.locator(H + '.ol-lvl.col').count(), 3, 'hai mức cột thì có nút 1, 2, 3');
  await go('B2:D3'); await rb('Nhóm'); await ok(); expect.equal(await page.locator(H + '.ol-btn:not(.col)').count(), 1, 'nhóm hàng');
  await page.screenshot({ path: join(out, 'phan-cap.png') });
  step('Nút mức cột: 2 thu nhóm trong, 1 thu cả, 3 mở lại đúng độ rộng'); await lv(2); expect.ok((await w('B1')) > 20 && (await w('C1')) < 1 && (await w('D1')) < 1); await lv(1); expect.ok((await w('B1')) < 1); await lv(3); expect.equal(await w('B1'), w0); expect.equal(await w('D1'), w0);
  step('Ẩn, Hiện chi tiết theo cột đang chọn'); await page.locator(H + 'thead th').filter({ hasText: /^C$/ }).first().click(); await rb('Ẩn chi tiết'); expect.ok((await w('C1')) < 1 && (await w('B1')) > 20); await page.locator(H + 'thead th').filter({ hasText: /^E/ }).first().click(); await rb('Hiện chi tiết'); expect.equal(await w('C1'), w0);
  step('Thiết lập: cột tổng bên trái, hàng tổng ở trên'); await tab(); await page.locator(H + 'button.rb-launch[title*="Phân cấp"]').click(); await page.getByText('Hàng tổng nằm dưới').click(); await page.getByText('Cột tổng nằm bên phải').click(); await ok();
  const x = await page.locator(H + '.ol-btn.col').first().boundingBox(), a = await page.locator(H + 'td[data-a="A1"]').boundingBox(); expect.ok(x.x > a.x && x.x < a.x + a.width, 'nút của nhóm B:D nằm trên cột A');
  step('Lưu XLSX: đủ mức, vị trí tổng; đọc lại như cũ'); await lv(2); const dl = page.waitForEvent('download'); await page.evaluate(() => { delete window.showSaveFilePicker; }); await page.keyboard.press('ControlOrMeta+s'); const f = join(out, 'phan-cap.xlsx'); await (await dl).saveAs(f);
  const r = execFileSync('python3', ['-I', '-c', `import openpyxl,sys
s=[x for x in openpyxl.load_workbook(sys.argv[1]).worksheets if any(d.outlineLevel for d in x.column_dimensions.values())][0]; p=s.sheet_properties.outlinePr
print([(k,d.min,d.max,d.outlineLevel,bool(d.hidden),bool(d.collapsed)) for k,d in sorted(s.column_dimensions.items())], p.summaryBelow, p.summaryRight)`, f]).toString();
  expect.ok(/\('B', 2, 2, 1, False, True\)/.test(r) && /\('C', 3, 4, 2, True, False\)/.test(r) && /False False/.test(r), r);
  await page.goto('about:blank'); await page.goto(baseURL); const [c] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await c.setFiles(f); await page.waitForSelector(H + '.ol-lvl.col'); expect.equal(await page.locator(H + '.ol-lvl.col').count(), 3); expect.ok((await w('C1')) < 1); await lv(3); expect.ok(Math.abs((await w('C1')) - w0) < 1.5, 'mở nhóm trả về độ rộng cũ');
  step('Bỏ nhóm theo cột, Xóa phân cấp'); await go('C2:D3'); await rb('Bỏ nhóm'); await page.getByText('Theo cột').click(); await ok(); expect.equal(await page.locator(H + '.ol-lvl.col').count(), 2);
};
