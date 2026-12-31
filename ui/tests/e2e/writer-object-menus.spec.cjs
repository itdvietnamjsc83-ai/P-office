/* W171: chuột phải vào đề mục, đoạn văn, chú thích, ô bảng thì hiện và làm được các lệnh của chính nó; Hoàn tác và mở lại đều đúng. */
const { join } = require('path');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(6000); const H = '.doc-host:not([hidden])', M = require('./lib/omenu.cjs')(page), errs = []; page.on('pageerror', (e) => errs.push(e.message));
  const tags = () => page.$$eval(`${H} .body-ed > *`, (x) => x.map((e) => (e.dataset.outline === '4' ? 'H4' : e.tagName) + ':' + e.textContent.trim()).join(' '));
  await page.goto(baseURL); await page.click('button.launch.launch-writer'); await page.waitForSelector('.body-ed'); await page.waitForTimeout(400);

  step('Đề mục: xuống cấp, lên cấp, chuyển tới Heading 4, về đoạn thường; con trỏ đang ở chỗ khác vẫn đúng đề mục được bấm');
  await M.set('<h1>Alpha</h1><p>mot</p><h2>Beta</h2><p>hai</p><h2>Gamma</h2><p>ba</p>');
  await M.right('.body-ed h2', 0); expect.equal(await M.head(), 'Đề mục · Heading 2'); await page.screenshot({ path: join(out, 'om-head.png') });
  await M.cmd('Xuống Heading 3'); expect.equal(await tags(), 'H1:Alpha P:mot H3:Beta P:hai H2:Gamma P:bay');
  await M.undo(); expect.equal(await tags(), 'H1:Alpha P:mot H2:Beta P:hai H2:Gamma P:bay'); await M.redo();
  await M.right('.body-ed h3'); await M.cmd('Lên Heading 2'); await M.right('.body-ed h2', 1); await M.cmd('Chuyển tới', 'Heading 4'); expect.match(await tags(), /H2:Beta P:hai H4:Gamma/);
  await M.right('.body-ed [data-outline="4"]'); await M.cmd('Chuyển tới', 'Đoạn văn thường'); expect.match(await tags(), /H2:Beta P:hai P:Gamma/); await M.undo(); await M.undo();
  step('Số của đề mục: đặt số ngay từ đề mục, bỏ số một đề mục, hiện lại');
  await M.right('.body-ed h1'); await M.cmd('Số của đề mục', '1. – 1.1. – 1.1.1.'); const hn = () => page.$$eval(`${H} .body-ed :is(h1,h2)`, (x) => x.map((e) => (e.dataset.hn ?? '-') + e.textContent).join(' '));
  expect.equal(await hn(), '1.Alpha 1.1.Beta 1.2.Gamma');
  await M.right('.body-ed h2', 0); await M.cmd('Số của đề mục', 'Bỏ số của mục này'); expect.equal(await hn(), '1.Alpha -Beta 1.1.Gamma');
  await M.right('.body-ed h2', 0); await M.cmd('Số của đề mục', 'Hiện lại số của đề mục này'); expect.equal(await hn(), '1.Alpha 1.1.Beta 1.2.Gamma');
  await M.right('.body-ed h2', 0); await M.cmd('Chọn mọi đề mục cùng cấp'); await page.keyboard.press('Control+i'); await W.settle(page); expect.equal(await page.$$eval(`${H} .body-ed h2`, (x) => x.filter((e) => /italic/.test(getComputedStyle(e.querySelector('i,em,span') ?? e).fontStyle)).length), 2, 'cả hai đề mục cấp 2 nghiêng');
  await M.right('.body-ed h1'); await M.cmd('Sửa kiểu Heading 1…'); await page.waitForSelector('.sd-grid'); await page.keyboard.press('Escape'); await page.waitForTimeout(150);

  step('Đoạn văn: thêm ký tự đầu dòng, đánh số, đặt làm đề mục');
  await M.set('<p>mot</p><p>hai</p><p>ba</p>'); await M.right('.body-ed p', 0); await M.cmd('Thêm ký tự đầu dòng', '✓'); expect.match(await tags(), /^UL:mot P:hai/);
  await M.right('.body-ed p', 0); await M.cmd('Đánh số', 'a)'); expect.match(await tags(), /^UL:mot OL:hai P:ba/); await M.right('.body-ed > p', 0); await M.cmd('Đặt làm đề mục', 'Heading 2'); expect.match(await tags(), /H2:bay$/); await M.undo(); await M.undo(); await M.undo(); expect.equal(await tags(), 'P:mot P:hai P:bay');

  step('Ô bảng: màu nền, căn chữ, viền, lặp hàng tiêu đề; đổi nhãn, kiểu số, vị trí và xóa chú thích');
  await M.set('<p>dau</p><table data-w="100"><tbody><tr><td style="width:200px"><p>A</p></td><td style="width:200px"><p>B</p></td></tr><tr><td style="width:200px"><p>C</p></td><td style="width:200px"><p>D</p></td></tr></tbody></table><p>cuoi</p>');
  await M.right('.body-ed td', 1); await page.screenshot({ path: join(out, 'om-cell.png') });
  await page.locator('.pop-menu').first().locator('[role="menuitem"]:has-text("Màu nền ô")').click(); await page.waitForTimeout(150); await page.locator('.pop-menu').last().locator('[title*="#FFFF00"]').first().click(); await W.settle(page);
  await M.right('.body-ed td', 1); await M.cmd('Căn chữ trong ô', 'Căn giữa, phải');
  const cs = () => page.$$eval(`${H} .body-ed td`, (x) => x.map((e) => { const c = getComputedStyle(e); return [c.backgroundColor, c.verticalAlign, getComputedStyle(e.querySelector('p')).textAlign].join('|'); }));
  let c = await cs(); expect.equal(c[1], 'rgb(255, 255, 0)|middle|right'); expect.ok(!/255, 255, 0\)/.test(c[0] + c[2] + c[3]), 'chỉ ô được bấm');
  await M.right('.body-ed td', 0); await M.cmd('Lặp hàng tiêu đề ở mỗi trang');
  const bd = () => page.$$eval(`${H} .body-ed td`, (x) => x.map((e) => ['Top', 'Right', 'Bottom', 'Left'].map((s) => { const q = getComputedStyle(e); return q['border' + s + 'Style'][0] + Math.round(parseFloat(q['border' + s + 'Width'])); }).join('')).join(' '));
  await M.right('.body-ed td', 3); await M.cmd('Viền ô', 'Bỏ viền'); const b0 = await bd(); await M.right('.body-ed td', 3); await M.cmd('Viền ô', 'Viền ngoài'); expect.notEqual(await bd(), b0); 
  await page.locator(`${H} .body-ed td`).nth(0).click(); await page.click(`${H} nav.tabs button.tab:text-is("Tham chiếu")`); await page.click(`${H} .ribbon button:has-text("Chèn chú thích")`); await page.waitForTimeout(150);
  if (await page.locator('.pop-menu').count()) { await page.locator('.pop-menu [role="menuitem"]:has-text("Bảng")').first().click(); } await W.settle(page, 400);
  const cap = () => page.$$eval(`${H} .body-ed .caption`, (x) => x.map((e) => (e.nextElementSibling?.tagName === 'TABLE' ? 'tren ' : 'duoi ') + e.textContent.replace(/\s+/g, ' ').trim()).join('/'));
  expect.match(await cap(), /^tren Bảng 1/); await M.right('.body-ed .caption'); expect.equal(await M.head(), 'Chú thích bảng'); await page.screenshot({ path: join(out, 'om-cap.png') });
  await M.cmd('Vị trí', 'Dưới bảng'); expect.match(await cap(), /^duoi Bảng 1/);
  await M.right('.body-ed .caption'); await M.cmd('Kiểu số', 'I, II, III, …'); expect.match(await cap(), /Bảng I/);
  await M.right('.body-ed .caption'); await M.cmd('Đổi nhãn', 'Sơ đồ'); expect.match(await cap(), /Sơ đồ (I|1)/);
  const f = join(out, 'object-menus.docx'), was = [await cap(), (await cs())[1]]; await W.saveDocx(page, f); await W.openDocx(page, baseURL, f, /cuoi/); expect.equal(JSON.stringify([await cap(), (await cs())[1]]), JSON.stringify(was));
  await M.right('.body-ed .caption'); expect.match(await M.head(), /Chú thích/); await M.cmd('Xóa chú thích'); expect.equal(await cap(), ''); await M.undo(); expect.equal(await cap(), was[0]);
  expect.equal(errs.join('; '), '');
};
