/* 31/12/2026 20:07 (S97): bôi hàng 15 đến 18 rồi chuột phải phải thấy ngay Hiện hàng (trước nằm cuối bảng lệnh, khuất dưới mép màn hình);
   bấm đúp vạch đôi cũng hiện; hàng ẩn trong nhóm thu gọn mở ra; hàng bị Lọc ẩn thì báo cách hiện. Cột cũng vậy. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'unhide.xlsx');
  execFileSync('python3', ['-I', '-c', `
import openpyxl,sys
w=openpyxl.Workbook()
def fill(s):
  for r in range(1,31):
    for c in range(1,8): s.cell(r,c,f"{r}-{c}")
  for r in (16,17): s.row_dimensions[r].hidden=True
a=w.active; a.title='An'; fill(a); a.row_dimensions[20].hidden=True; a.row_dimensions[13].hidden=True
for c in 'CD': a.column_dimensions[c].width=9; a.column_dimensions[c].hidden=True
b=w.create_sheet('Nhom'); fill(b)
for r in (16,17): b.row_dimensions[r].outlineLevel=1
b.row_dimensions[18].collapsed=True
c=w.create_sheet('Loc'); fill(c); c.auto_filter.ref='A1:G30'; c.auto_filter.add_filter_column(0,[f"{r}-1" for r in range(2,31) if r not in (16,17)])
w.save(sys.argv[1])`, f]);
  await page.setViewportSize({ width: 1280, height: 720 }); await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(f); await page.waitForSelector('td[data-a="A15"]'); await page.waitForTimeout(500);
  const H = '.doc-host:not([hidden]) ', tab = async (t) => { await page.locator('.sheet-tabs:visible button').filter({ hasText: new RegExp(`^\\s*${t}\\s*$`) }).first().click(); await page.waitForTimeout(300); };
  const rowHd = (n) => page.locator(H + `tbody tr[data-r="${n - 1}"] > th`).boundingBox(), colHd = (k) => page.locator(H + 'thead tr').last().locator('th:not(.corner)').nth(k).boundingBox();
  const shown = (n) => page.locator(H + `tbody tr[data-r="${n - 1}"]`).count(), wid = async (k) => (await colHd(k))?.width ?? 0;
  const sweep = async (a, b) => { const p = (x) => [x.x + x.width - 14, x.y + x.height / 2]; await page.mouse.move(...p(a)); await page.mouse.down(); await page.mouse.move(...p(b), { steps: 5 }); await page.mouse.up(); await page.mouse.click(...p(b), { button: 'right' }); await page.waitForTimeout(250); };
  const pick = async (name) => { const m = page.locator('[role=menuitem]:visible, .menu:visible button').filter({ hasText: name }).first(), b = await m.boundingBox(); expect.ok(b && b.y + b.height < 716, `${name} phải thấy ngay, không khuất: ${JSON.stringify(b)}`); await page.mouse.click(b.x + 60, b.y + b.height / 2); await page.waitForTimeout(300); };

  step('Bôi hàng 15–18, chuột phải: thấy ngay Hiện hàng; chỉ hiện hàng trong vùng chọn');
  expect.equal(await shown(16), 0); await sweep(await rowHd(15), await rowHd(18)); await pick('Hiện hàng');
  expect.deepEqual([await shown(16), await shown(17), await shown(13), await shown(20)], [1, 1, 0, 0]);
  await page.keyboard.press('Control+z'); await page.waitForTimeout(250); expect.equal(await shown(16), 0, 'Hoàn tác ẩn lại');
  step('Bấm đúp vào vạch đôi dưới số 15');
  let b = await rowHd(15); await page.mouse.dblclick(b.x + 15, b.y + b.height - 2); await page.waitForTimeout(300); expect.deepEqual([await shown(16), await shown(17), await shown(20)], [1, 1, 0]);
  step('Cột ẩn: chuột phải và bấm đúp');
  expect.equal(await wid(2), 0); await sweep(await colHd(1), await colHd(4)); await pick('Hiện cột'); expect.ok((await wid(2)) > 20 && (await wid(3)) > 20, 'hiện cột C, D');
  await page.keyboard.press('Control+z'); await page.waitForTimeout(250); expect.equal(await wid(2), 0);
  b = await colHd(1); await page.mouse.dblclick(b.x + b.width - 2, b.y + b.height / 2); await page.waitForTimeout(300); expect.ok((await wid(2)) > 20 && (await wid(3)) > 20, 'bấm đúp hiện cột');
  step('Hàng ẩn trong nhóm đang thu gọn');
  await tab('Nhom'); expect.equal(await shown(16), 0); await sweep(await rowHd(15), await rowHd(18)); await pick('Hiện hàng'); expect.deepEqual([await shown(16), await shown(17)], [1, 1]);
  step('Hàng ẩn do Lọc: báo cách hiện');
  await tab('Loc'); expect.equal(await shown(16), 0); await sweep(await rowHd(15), await rowHd(18)); await pick('Hiện hàng'); expect.ok(await page.getByText('Hàng đang ẩn do Lọc').first().isVisible());
};
