/* PivotChart: tạo từ dữ liệu kèm PivotTable, kéo trường thì biểu đồ đổi theo, lọc bằng nút trường ngay trên biểu đồ,
   đổi tên báo cáo vẫn nối, chuột phải chỉ có lệnh của biểu đồ, xem trước khi in giống màn hình, lưu rồi mở lại vẫn còn nối,
   xóa PivotTable thì biểu đồ giữ số liệu cuối như biểu đồ thường. */
const { execFileSync } = require('node:child_process');
const { sheetKit } = require('./lib/sheet.cjs');
const { pick } = require('./lib/menu.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const K = sheetKit({ page, out }), PANE = '.pv-pane', C = K.H + 'svg.pv-chart';
  const chips = () => page.$$eval(`${C} [data-pf]`, (l) => l.map((g) => [g.dataset.pf, g.dataset.pa]));
  const words = () => page.$$eval(`${C} text`, (l) => l.map((t) => t.textContent));
  const chk = (n) => page.click(`${PANE} input[aria-label="${n}"]`);
  const move = async (f, area) => { await page.click(`${PANE} button[aria-label="Tùy chọn trường ${f}"]`); await pick(page, new RegExp('^Thêm vào ' + area)); };
  await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td');
  const f = K.make('pc0.xlsx', `s.title='Ban hang'
for r in [['Quý','Sản phẩm','Khu vực','Doanh thu'],['Quý 1','Gạo','Bắc',100],['Quý 1','Chè','Nam',40],['Quý 2','Gạo','Nam',70],['Quý 2','Chè','Bắc',60],['Quý 3','Gạo','Bắc',90]]: s.append(r)`);
  await K.open(f); await page.waitForFunction(() => [...document.querySelectorAll('td[data-a="A1"]')].some((t) => t.textContent.includes('Quý')));

  step('Đứng trong dữ liệu, bấm PivotChart: hộp Tạo PivotChart, có cả báo cáo lẫn biểu đồ trống ở trang mới');
  await K.go('B2'); await K.tab('Chèn'); await K.rb('PivotChart');
  await page.waitForSelector('.dlg[aria-label="Tạo PivotChart"]'); await page.click('.dlg[aria-label="Tạo PivotChart"] button:text-is("OK")');
  await page.waitForSelector(C); await page.waitForSelector(PANE);
  expect.ok((await words()).some((t) => t.includes('Chọn trường')), 'biểu đồ trống có lời nhắc');

  step('Chọn trường ở ngăn: biểu đồ vẽ theo báo cáo, có nút trường đúng chỗ');
  await chk('Quý'); await chk('Doanh thu'); await move('Sản phẩm', 'Cột'); await move('Khu vực', 'Bộ lọc');
  await page.waitForFunction((c) => document.querySelectorAll(c + ' [data-pf]').length === 3, C);
  expect.deepEqual((await chips()).sort(), [['Khu vực', 'filters'], ['Quý', 'rows'], ['Sản phẩm', 'cols']].sort());
  let w = await words(); for (const t of ['Quý 1', 'Quý 2', 'Quý 3', 'Gạo', 'Chè']) expect.ok(w.includes(t), t);
  expect.ok(!w.some((t) => /Tổng Cuối/.test(t)), 'không vẽ Tổng Cuối');
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-1.png' });

  step('Bấm nút trường Quý trên biểu đồ, bỏ Quý 2: cả báo cáo và biểu đồ cùng lọc, nút đổi màu');
  await page.locator(`${C} [data-pf="Quý"]`).click();
  const FD = '.dlg[aria-label^="Lọc và sắp xếp"]'; await page.waitForSelector(FD);
  await page.locator(`${FD} label`, { hasText: 'Quý 2' }).locator('input').click(); await page.click(`${FD} button:text-is("OK")`);
  await page.waitForFunction((c) => ![...document.querySelectorAll(c + ' text')].some((t) => t.textContent === 'Quý 2'), C);
  expect.ok(!(await page.$$eval(K.H + '.cells td', (l) => l.map((t) => t.textContent))).some((t) => t.trim() === 'Quý 2'), 'báo cáo cũng lọc');
  expect.equal(await page.$eval(`${C} [data-pf="Quý"] rect`, (r) => r.getAttribute('fill')), '#dbeafe');

  step('Chuột phải: chỉ có lệnh của biểu đồ; đổi kiểu, ẩn rồi hiện nút trường');
  const box = await page.locator(C).boundingBox(), rc = () => page.mouse.click(box.x + box.width / 2, box.y + box.height / 2, { button: 'right' });
  await rc(); await page.waitForSelector('.pop-menu');
  const lb = await page.$$eval('.pop-menu .pm-label', (l) => l.map((x) => x.textContent.trim()));
  for (const t of ['Kiểu biểu đồ', 'Lọc mục', 'Làm mới số liệu', 'Ẩn các nút trường', 'Xóa biểu đồ']) expect.ok(lb.includes(t), t + ' | ' + lb.join(', '));
  expect.ok(!lb.some((t) => /Chèn hàng|Xóa hàng|Định dạng ô/.test(t)), lb.join(', '));
  await pick(page, 'Ẩn các nút trường'); await page.waitForFunction((c) => !document.querySelector(c + ' [data-pf]'), C);
  await rc(); await pick(page, 'Hiện các nút trường'); await page.waitForSelector(`${C} [data-pf]`);

  step('Nguồn đổi rồi Làm mới số liệu: biểu đồ có mục mới');
  await page.click(K.H + '.sheet-tabs button:text-is("Ban hang")'); await K.type('A6', 'Quý 4');
  await page.locator(K.H + '.sheet-tabs button:not(.add)').filter({ hasNotText: 'Ban hang' }).first().click(); await page.waitForSelector(C);
  await rc(); await pick(page, 'Làm mới số liệu');
  await page.waitForFunction((c) => [...document.querySelectorAll(c + ' text')].some((t) => t.textContent === 'Quý 4'), C);

  step('Lưu XLSX: tệp có pivotSource trỏ đúng báo cáo; mở lại vẫn nối và lọc được');
  const s1 = await K.save('pc1.xlsx');
  const xml = execFileSync('python3', ['-I', '-c', `import zipfile,sys,re
z=zipfile.ZipFile(sys.argv[1])
for n in z.namelist():
    if re.match(r'xl/charts/chart\\d+\\.xml$',n): print(z.read(n).decode())`, s1], { encoding: 'utf8' });
  expect.ok(/<c:pivotSource><c:name>\[[^\]]+\.xlsx\][^!]+!PivotTable1<\/c:name><c:fmtId val="0"\/><\/c:pivotSource>\s*<c:chart>/.test(xml), xml.slice(0, 900));
  expect.ok(/<c:cat><c:strRef><c:f>[^<]*\$A\$/.test(xml), 'nhóm nối ô của báo cáo: ' + xml.slice(0, 2500));
  await page.goto('about:blank'); await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td');
  await K.open(s1); await page.waitForSelector(`${C} [data-pf="Quý"]`);
  w = await words(); expect.ok(w.includes('Quý 4') && !w.includes('Quý 2'), w.join('|'));
  await page.locator(`${C} [data-pf="Sản phẩm"]`).click(); await page.waitForSelector(FD);
  await page.locator(`${FD} label`, { hasText: 'Chè' }).locator('input').click(); await page.click(`${FD} button:text-is("OK")`);
  await page.waitForFunction((c) => ![...document.querySelectorAll(c + ' text')].some((t) => t.textContent === 'Chè'), C);

  step('Hoàn tác trả lại cả báo cáo và biểu đồ');
  await K.go('G30'); await page.keyboard.press('Control+z');
  await page.waitForFunction((c) => [...document.querySelectorAll(c + ' text')].some((t) => t.textContent === 'Chè'), C);

  step('Xem trước khi in: biểu đồ có cùng nút trường, cùng nhóm');
  await page.keyboard.press('Control+p'); await page.waitForFunction(() => [...document.querySelectorAll('.po-obj svg.pv-chart, iframe')].length > 0);
  const inPrint = await page.evaluate(() => { const ds = [document, ...[...document.querySelectorAll('iframe')].map((f) => f.contentDocument).filter(Boolean)]; for (const d of ds) { const v = d.querySelector('.po-obj svg.pv-chart'); if (v) return [...v.querySelectorAll('text')].map((t) => t.textContent); } return null; });
  expect.ok(inPrint?.includes('Quý 4') && inPrint.includes('Khu vực'), String(inPrint));
  await page.keyboard.press('Escape');

  step('Xóa PivotTable: biểu đồ còn lại như biểu đồ thường với số liệu cuối, không còn nút trường');
  await page.waitForSelector(C); await K.go('A3'); await K.tab('Phân tích PivotTable'); await K.rb('Xóa PivotTable'); await pick(page, 'Xóa báo cáo PivotTable');
  await page.waitForFunction((c) => !document.querySelector(c), C);
  const svg = await page.$$eval(K.H + '.sh-chart svg text', (l) => l.map((t) => t.textContent)).catch(() => []);
  expect.ok(svg.includes('Quý 4'), svg.join('|'));
};
