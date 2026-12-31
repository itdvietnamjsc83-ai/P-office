/* 31/12/2026 – "Duyệt, làm hết": Trình quản lý kịch bản và Bảng dữ liệu (Phân tích What-If).
   Vay 500 triệu, lãi, số tháng → tiền trả. Kịch bản: thêm, hiện, sửa, gộp từ cửa sổ khác, tóm tắt, lưu, mở lại. Bảng dữ liệu một chiều, hai chiều: tính, tính lại khi đổi
   dữ liệu, không cho sửa một phần, xóa cả bảng, lưu dạng dataTable của XLSX. */
const { sheetKit } = require('./lib/sheet.cjs'), { readFileSync } = require('node:fs'), JSZip = require('jszip');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const K = sheetKit({ page, out }), dlg = (t, p = page) => p.locator(`.dlg[aria-label="${t}"]`), num = async (a) => Number((await K.text(a)).replace(/\./g, '').replace(',', '.'));
  const goal = async (item) => { await K.tab('Dữ liệu'); await K.rb('Phân tích What-If'); await K.mi(item).click(); };
  const f = K.make('vay.xlsx', `
s.title='Vay'
s['A1']='Số tiền'; s['B1']=1000; s['A2']='Lãi'; s['B2']=0.1; s['A3']='Năm'; s['B3']=2; s['A4']='Phải trả'; s['B4']='=B1*(1+B2*B3)'
s['D1']='=B4'
for i,v in enumerate([0.05,0.1,0.2]): s.cell(2+i,4,v)
s['G1']='=B4'
for i,v in enumerate([1,2,3]): s.cell(1,8+i,v)
for i,v in enumerate([1000,2000]): s.cell(2+i,7,v)`);
  await page.goto(baseURL); await K.open(f);

  step('Kịch bản: thêm hai kịch bản, hiện, sửa');
  await K.go('B2'); await goal('Trình quản lý kịch bản'); await dlg('Quản lý kịch bản').waitFor();
  const add = async (name, ref, vals) => { await dlg('Quản lý kịch bản').locator('button:text-is("Thêm…")').click(); const d = dlg('Thêm kịch bản'); await d.locator('[aria-label="Tên kịch bản"]').fill(name); await d.locator('[aria-label="Ô thay đổi"]').fill(ref); await d.locator('button:text-is("OK")').click(); const v = dlg('Giá trị kịch bản'); await v.waitFor(); for (const [a, x] of Object.entries(vals)) await v.locator(`input[aria-label="${a}"]`).fill(x); await v.locator('button:text-is("OK")').click(); await dlg('Quản lý kịch bản').waitFor(); };
  await add('Lãi thấp', 'B2:B3', { B2: '0,05', B3: '1' }); await add('Lãi cao', 'B2:B3', { B2: '0,2', B3: '5' });
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-sc.png' });
  const row = (n) => dlg('Quản lý kịch bản').locator('[role=option]', { hasText: n });
  await row('Lãi thấp').click(); await dlg('Quản lý kịch bản').locator('button:text-is("Hiện")').click(); await page.waitForTimeout(200); expect.equal(await num('B4'), 1050);
  await row('Lãi cao').click(); await dlg('Quản lý kịch bản').locator('button:text-is("Hiện")').click(); await page.waitForTimeout(200); expect.equal(await num('B4'), 2000);
  await dlg('Quản lý kịch bản').locator('button:text-is("Thêm…")').click(); await dlg('Thêm kịch bản').locator('[aria-label="Tên kịch bản"]').fill('lãi THẤP'); await dlg('Thêm kịch bản').locator('button:text-is("OK")').click(); expect.match(await dlg('Thêm kịch bản').locator('[role=alert]').innerText(), /Đã có/); await dlg('Thêm kịch bản').locator('[aria-label="Tên kịch bản"]').fill('Sai'); await dlg('Thêm kịch bản').locator('[aria-label="Ô thay đổi"]').fill('B4'); await dlg('Thêm kịch bản').locator('button:text-is("OK")').click(); expect.match(await dlg('Thêm kịch bản').locator('[role=alert]').innerText(), /công thức/); await dlg('Thêm kịch bản').locator('button:text-is("Hủy")').click();
  await row('Lãi cao').click(); await dlg('Quản lý kịch bản').locator('button:text-is("Sửa…")').click(); await dlg('Sửa kịch bản').locator('button:text-is("OK")').click(); await dlg('Giá trị kịch bản').locator('input[aria-label="B3"]').fill('10'); await dlg('Giá trị kịch bản').locator('button:text-is("OK")').click(); await row('Lãi cao').dblclick(); await page.waitForTimeout(200); expect.equal(await num('B4'), 3000);

  step('Gộp kịch bản từ sổ mở ở cửa sổ khác');
  const p2 = await page.context().newPage(), K2 = sheetKit({ page: p2, out });
  const f2 = K.make('khac.xlsx', `
from openpyxl.worksheet.scenario import Scenario,ScenarioList,InputCells
s.title='Khác'; s['B2']=0.3
s.scenarios=ScenarioList(scenario=[Scenario(name='Lãi thấp',inputCells=[InputCells(r='B2',val='0.01')],count=1,user='An',comment='từ sổ khác')],current=0,show=0)`);
  await p2.goto(baseURL); await K2.open(f2); await page.bringToFront();
  await dlg('Quản lý kịch bản').locator('button:text-is("Gộp…")').click(); await dlg('Gộp kịch bản').locator('[role=option]').first().click(); await dlg('Gộp kịch bản').locator('button:text-is("OK")').click();
  expect.equal(await dlg('Quản lý kịch bản').locator('[role=option]').count(), 3); await row('Lãi thấp (2)').dblclick(); await page.waitForTimeout(200); expect.equal(await num('B2'), 0.01); await p2.close();

  step('Tóm tắt kịch bản ra trang mới; giá trị trang gốc giữ nguyên');
  const b4 = await num('B4'); await dlg('Quản lý kịch bản').locator('button:text-is("Tóm tắt…")').click(); await dlg('Tóm tắt kịch bản').locator('[aria-label="Ô kết quả"]').fill('B4'); await dlg('Tóm tắt kịch bản').locator('button:text-is("OK")').click(); await page.waitForTimeout(500);
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-sum.png' });
  const all = await page.$$eval(K.H + '.cells td[data-a]', (t) => t.map((x) => x.textContent.trim()).filter(Boolean)); expect.ok(['Lãi thấp', 'Lãi cao', '1.050', '3.000'].every((x) => all.some((y) => y === x || y === x.replace('.', ''))), all.join(' | '));
  await page.locator(K.H + '.sheet-tabs button:has-text("Vay")').click(); await page.waitForTimeout(200); expect.equal(await num('B4'), b4);
  await K.type('B2', '0,1'); await K.type('B3', '2'); expect.equal(await num('B4'), 1200);

  step('Bảng dữ liệu một chiều và hai chiều');
  await K.go('D1:E4'); await K.type('E1', '=B4'); await K.go('D1'); await K.type('D1', ''); await K.go('D1:E4'); await goal('Bảng dữ liệu'); await dlg('Bảng dữ liệu').locator('[aria-label="Ô nhập theo cột"]').fill('B2'); await dlg('Bảng dữ liệu').locator('button:text-is("OK")').click(); await page.waitForTimeout(300);
  expect.deepEqual([await num('E2'), await num('E3'), await num('E4')], [1100, 1200, 1400]);
  await K.go('G1:J3'); await goal('Bảng dữ liệu'); await dlg('Bảng dữ liệu').locator('[aria-label="Ô nhập theo hàng"]').fill('B3'); await dlg('Bảng dữ liệu').locator('[aria-label="Ô nhập theo cột"]').fill('B1'); await dlg('Bảng dữ liệu').locator('button:text-is("OK")').click(); await page.waitForTimeout(300);
  const two = async () => { const o = []; for (const a of ['H2', 'I2', 'J2', 'H3', 'I3', 'J3']) o.push(await num(a)); return o; }; expect.deepEqual(await two(), [1100, 1200, 1300, 2200, 2400, 2600]);
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-dt.png' });

  step('Đổi lãi và giá trị ở mép: bảng tính lại; không sửa được một ô giữa bảng');
  await K.type('B2', '0,2'); expect.deepEqual(await two(), [1200, 1400, 1600, 2400, 2800, 3200]); await K.type('G3', '3000'); expect.equal(await num('J3'), 4800); expect.equal(await num('B4'), 1400, 'ô thật không đổi theo giá trị thử');
  await K.type('H2', '9'); await page.waitForTimeout(150); expect.equal(await num('H2'), 1200, 'không sửa một phần bảng'); await page.keyboard.press('Escape');

  step('Lưu: tệp có dataTable, scenarios; mở lại còn đủ; xóa cả vùng kết quả được');
  const g = await K.save('vay-luu.xlsx'); const z = await JSZip.loadAsync(readFileSync(g)), xml = await z.file('xl/worksheets/sheet1.xml').async('string') + (z.file('xl/worksheets/sheet2.xml') ? await z.file('xl/worksheets/sheet2.xml').async('string') : '');
  expect.ok(/t="dataTable"[^>]*ref="H2:J3"|ref="H2:J3"[^>]*t="dataTable"/.test(xml), 'dataTable hai chiều'); expect.ok(/<scenario name="Lãi cao"/.test(xml) && !/TABLE\(/.test(xml), 'scenarios');
  const rd = K.read(g, `s=b['Vay']\nprint(json.dumps([[x.name for x in s.scenarios.scenario],s['H2'].value.t if hasattr(s['H2'].value,'t') else str(s['H2'].value)]))`); expect.deepEqual(rd, [['Lãi thấp', 'Lãi cao', 'Lãi thấp (2)'], 'dataTable']);
  await page.goto('about:blank'); await page.goto(baseURL); await K.open(g); if (!(await page.locator(K.H + '.sheet-tabs button.on').innerText()).includes('Vay')) await page.locator(K.H + '.sheet-tabs button:has-text("Vay")').click(); await page.waitForTimeout(200);
  expect.deepEqual(await two(), [1200, 1400, 1600, 3600, 4200, 4800]); await K.type('B2', '0,1'); expect.equal(await num('H2'), 1100, 'mở lại vẫn tính');
  await K.go('H2:J3'); await page.keyboard.press('Delete'); await page.waitForTimeout(150); expect.equal(await K.text('H2'), ''); await page.keyboard.press('Control+z'); await page.waitForTimeout(150); expect.equal(await num('H2'), 1100);
  await goal('Trình quản lý kịch bản'); expect.equal(await dlg('Quản lý kịch bản').locator('[role=option]').count(), 3); await row('Lãi thấp (2)').click(); await dlg('Quản lý kịch bản').locator('button:text-is("Xóa")').click(); expect.equal(await dlg('Quản lý kịch bản').locator('[role=option]').count(), 2);
};
