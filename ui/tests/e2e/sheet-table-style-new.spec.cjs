/* 31/12/2026: Kiểu bảng mới…, Kiểu PivotTable mới… (trước đây ghi "P2"): đặt định dạng từng thành phần, xem trước, áp vào bảng thật, đặt mặc định, sửa, nhân bản, xóa, lưu và mở lại */
const { sheetKit } = require('./lib/sheet.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const K = sheetKit({ page, out }), { H, go, tab, rb, mi, cell } = K, SHOT = process.env.SHOT;
  const f = K.make('kieu-bang.xlsx', `s.title='Nguon'
for r in [['Vùng','Mặt hàng','Tiền'],['Bắc','A',10],['Bắc','B',20],['Nam','A',30],['Nam','B',40],['Trung','A',50]]: s.append(r)`);
  page.setDefaultTimeout(8000); await page.goto(baseURL); await K.open(f);
  const D = (t) => page.locator(`.dlg[aria-label="${t}"]`), css = (a, k) => cell(a).evaluate((e, k) => getComputedStyle(e)[k], k);
  const swatch = (c) => page.locator(`.dlg .fc-pal button[title="${c}"]`).first();
  const set = async (d, el, { fill, bold, border }) => {
    await d.locator(`[role=option]:text-is("${el}")`).click(); await d.locator('button:text-is("Định dạng…")').click(); const q = page.locator('.dlg[aria-label="Định dạng ô"]'); await q.waitFor();
    expect.deepEqual(await q.locator('[role=tablist] [role=tab]').allInnerTexts(), ['Phông', 'Viền', 'Tô màu']);
    if (bold) await q.locator('[role=listbox][aria-label="Danh sách kiểu phông"] span:text-is("Đậm")').click();
    if (border) { await q.locator('[role=tab]:text-is("Viền")').click(); await q.locator('button[aria-label="Viền ngoài"]').click(); }
    if (fill) { await q.locator('[role=tab]:text-is("Tô màu")').click(); await q.locator('.fc-pal button').nth(fill).click(); }
    await q.locator('button:text-is("OK")').click(); await q.waitFor({ state: 'detached' });
  };
  step('Kiểu bảng mới: hàng tiêu đề, sọc hai hàng, đặt mặc định');
  await go('A1'); await tab('Trang đầu'); await rb('Định dạng như bảng'); await mi('Kiểu bảng mới…').click(); let d = D('Kiểu bảng mới'); await d.waitFor();
  expect.equal(await d.locator('input[aria-label="Tên"]').inputValue(), 'Kiểu bảng 1'); await d.locator('input[aria-label="Tên"]').fill('Bảng công ty');
  await set(d, 'Hàng tiêu đề', { fill: 6, bold: true, border: true }); await set(d, 'Sọc hàng thứ nhất', { fill: 14 }); await d.locator('select[aria-label="Độ rộng sọc"]').selectOption('2');
  expect.equal(await d.locator('[role=option]:text-is("Hàng tiêu đề")').evaluate((e) => getComputedStyle(e).fontWeight), '700');
  await d.locator('label:has-text("mặc định của tệp này") input').check(); if (SHOT) await page.screenshot({ path: SHOT + '-ts.png' }); await d.locator('button:text-is("OK")').click();
  step('Tạo bảng mới (Ctrl+T) dùng ngay kiểu mặc định của tệp');
  await go('A1'); await page.keyboard.press('Control+t'); await page.locator('.dlg button:text-is("OK")').click(); await page.waitForTimeout(200);
  const hd = await css('A1', 'backgroundColor'), st = await css('A2', 'backgroundColor'); expect.ok(hd !== 'rgba(0, 0, 0, 0)' && st !== hd, hd + st); expect.equal(await css('A1', 'fontWeight'), '700');
  expect.equal(await css('B3', 'backgroundColor'), st); expect.equal(await css('A4', 'backgroundColor'), 'rgba(0, 0, 0, 0)'); expect.equal(await css('A6', 'backgroundColor'), st);
  step('Sửa kiểu từ thư viện (chuột phải): bảng đang dùng đổi theo; đổi tên vẫn giữ; Hoàn tác có lại');
  await tab('Trang đầu'); await rb('Định dạng như bảng'); await page.locator('.pop-menu .pm-item.compact[aria-label="Bảng công ty"]').click({ button: 'right' }); await mi('Sửa…').click(); d = D('Sửa kiểu bảng'); await d.waitFor();
  await d.locator('input[aria-label="Tên"]').fill('Bảng công ty 2026'); await d.locator('[role=option]:text-is("Sọc hàng thứ nhất")').click(); await d.locator('button:text-is("Xóa định dạng")').click(); await d.locator('button:text-is("OK")').click(); await page.waitForTimeout(200);
  expect.equal(await css('A2', 'backgroundColor'), 'rgba(0, 0, 0, 0)'); expect.equal(await css('A1', 'backgroundColor'), hd);
  await page.keyboard.press('Control+z'); await page.waitForTimeout(200); expect.equal(await css('A2', 'backgroundColor'), st);

  step('PivotTable: kiểu mới đặt mặc định rồi tạo báo cáo; tổng phụ, tổng cuối đúng thành phần');
  await go('A2'); await tab('Trang đầu'); await rb('Định dạng như bảng'); await mi('Kiểu PivotTable mới…').click(); d = D('Kiểu PivotTable mới'); await d.waitFor(); await d.locator('input[aria-label="Tên"]').fill('Báo cáo công ty');
  await set(d, 'Hàng tiêu đề', { fill: 5, bold: true }); await set(d, 'Hàng tổng cộng', { fill: 7, bold: true, border: true }); await set(d, 'Tiêu đề hàng phụ 1', { fill: 16 }); await d.locator('label:has-text("mặc định của tệp này") input').check(); if (SHOT) await page.screenshot({ path: SHOT + '-pv.png' }); await d.locator('button:text-is("OK")').click();
  await go('A2'); await tab('Chèn'); await rb('PivotTable'); await page.click('.dlg[aria-label="Tạo PivotTable"] button:text-is("OK")'); await page.waitForSelector('.pv-pane');
  for (const x of ['Vùng', 'Mặt hàng', 'Tiền']) await page.click(`.pv-pane input[aria-label="${x}"]`);
  await page.waitForFunction((H) => [...document.querySelectorAll(H + 'td[data-a="A12"]')].some((e) => e.textContent.trim() === 'Tổng Cuối'), H);
  const c = Object.fromEntries(await Promise.all(['A3', 'A4', 'A5', 'A12', 'B12'].map(async (x) => [x, await css(x, 'backgroundColor')])));
  expect.ok(c.A3 !== 'rgba(0, 0, 0, 0)' && c.A4 !== c.A3 && c.A4 !== 'rgba(0, 0, 0, 0)' && c.A5 === 'rgba(0, 0, 0, 0)' && c.A12 === c.B12 && c.A12 !== c.A3, JSON.stringify(c));
  if (SHOT) await page.screenshot({ path: SHOT + '-pv2.png' });

  step('Lưu, đọc lại bằng openpyxl; mở lại tệp thì bảng và thư viện vẫn có kiểu; lưu lần hai không phình thêm định dạng');
  const g = await K.save('kieu-bang-luu.xlsx');
  const look = (x) => JSON.parse(K.py(`import zipfile,re,json,sys
z=zipfile.ZipFile(sys.argv[1]); x=z.read('xl/styles.xml').decode(); t=re.search(r'<tableStyles.*</tableStyles>',x,re.S).group(0)
print(json.dumps([re.findall(r'<tableStyle name="([^"]+)"([^>]*?) count',t),re.search(r'defaultTableStyle="([^"]*)" defaultPivotStyle="([^"]*)"',t).groups(),re.findall(r'type="(\\w+)"(?: size="(\\d)")?',t),len(re.findall(r'<dxf>',x)),[re.search(r'tableStyleInfo name="([^"]+)"',z.read(n).decode()).group(1) for n in z.namelist() if 'tables/table' in n],[re.search(r'pivotTableStyleInfo name="([^"]+)"',z.read(n).decode()).group(1) for n in z.namelist() if 'pivotTables/pivotTable' in n and n.endswith('.xml')]]))`, x));
  const L = look(g);
  expect.deepEqual(L, [[['Bảng công ty', ' pivot="0"'], ['Báo cáo công ty', ' table="0"']], ['Bảng công ty', 'Báo cáo công ty'], [['headerRow', ''], ['firstRowStripe', '2'], ['headerRow', ''], ['totalRow', ''], ['firstRowSubheading', '']], 5, ['Bảng công ty'], ['Báo cáo công ty']]);
  K.read(g, `print(json.dumps(len(b.worksheets)))`);
  const p2 = await page.context().newPage(), K2 = sheetKit({ page: p2, out }); await p2.goto(baseURL); await K2.open(g); await p2.locator('.sheet-tabs:visible button:has-text("Nguon")').first().click(); await p2.waitForTimeout(300);
  expect.equal(await K2.cell('A1').evaluate((e) => getComputedStyle(e).backgroundColor), hd); expect.equal(await K2.cell('B3').evaluate((e) => getComputedStyle(e).backgroundColor), st);
  await K2.type('A2', 'Bắc Bộ'); const g2 = await K2.save('kieu-bang-luu2.xlsx'); expect.deepEqual(look(g2), L);
  step('Xóa kiểu: bảng về kiểu mặc định, kiểu không còn trong thư viện');
  await K2.go('A1'); await K2.tab('Trang đầu'); await K2.rb('Định dạng như bảng'); await p2.locator('.pop-menu .pm-item.compact[aria-label="Bảng công ty"]').click({ button: 'right' }); await p2.locator('.pop-menu button', { hasText: /^Xóa$/ }).last().click(); await p2.waitForTimeout(250); if (SHOT) await p2.screenshot({ path: SHOT + '-del.png' });
  expect.ok((await K2.cell('A1').evaluate((e) => getComputedStyle(e).backgroundColor)) !== hd); await p2.keyboard.press('Escape'); await p2.waitForTimeout(150); expect.equal(await p2.locator('.pop-menu').count(), 0); await K2.rb('Định dạng như bảng'); await p2.waitForSelector('.pop-menu .pm-item.compact'); expect.equal(await p2.locator('.pop-menu .pm-item.compact[aria-label="Bảng công ty"]').count(), 0);
};
