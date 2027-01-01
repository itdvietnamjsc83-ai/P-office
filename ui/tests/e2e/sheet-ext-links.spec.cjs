/* 31/12/2026 16:09 (S92): liên kết số liệu giữa các tệp đang mở như Excel – gõ công thức rồi bấm sang ô của cửa sổ kia (hoặc tab kia),
   nguồn đổi thì đích đổi theo, chèn hàng ở nguồn thì công thức trỏ theo, Dán liên kết, lưu rồi mở lại, đóng nguồn, ngắt liên kết. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const H = '.doc-host.act ', cx = page.context(), M = 'ControlOrMeta+'; if (page.context().browser().browserType().name() === 'chromium') await cx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin }).catch(() => 0);
  const fa = join(out, 'Don gia 2026.xlsx'), fb = join(out, 'Du toan A.xlsx'); execFileSync('python3', ['-I', join(fixtures, 'make_ext_books.py'), fa, fb]);
  const open = async (p, f) => { const [c] = await Promise.all([p.waitForEvent('filechooser'), p.click(H + 'button.launch.open, button.launch.open:visible')]); await c.setFiles(f); await p.waitForSelector(H + 'td[data-a="C1"]'); await p.waitForTimeout(250); };
  const win = async (f) => { const p = await cx.newPage(); p.on('pageerror', (e) => { throw e; }); await p.goto(baseURL); await open(p, f); return p; };
  const go = async (p, a) => { await p.bringToFront(); const n = p.locator(H + 'input.namebox').first(); await n.click(); await n.fill(a); await n.press('Enter'); await p.waitForTimeout(80); };
  const td = (p, a) => p.locator(`${H}td[data-a="${a}"]`), txt = async (p, a) => (await td(p, a).innerText()).trim(), fx = async (p, a) => { await go(p, a); return p.locator(H + 'textarea.fx-input').last().inputValue(); };
  const type = async (p, a, v) => { await go(p, a); await p.keyboard.type(v); await p.keyboard.press('Enter'); await p.waitForTimeout(80); }, is = async (p, a, v, w) => { for (let i = 0; i < 40 && (await txt(p, a)) !== v; i++) await p.waitForTimeout(50); expect.equal(await txt(p, a), v, w ?? a); };
  const a = await win(fa), b = await win(fb), L = "'[Don gia 2026.xlsx]Bang gia'!";
  step('Hai cửa sổ: gõ =SUM( rồi kéo chọn ô ở cửa sổ kia, gõ tiếp, Enter ngay ở cửa sổ kia');
  await go(b, 'B1'); await b.keyboard.type('=SUM('); await a.bringToFront(); await a.waitForSelector(H + '.fx-far');
  const p1 = await td(a, 'B1').boundingBox(), p3 = await td(a, 'B3').boundingBox(); await a.mouse.move(p1.x + 20, p1.y + 8); await a.mouse.down(); await a.mouse.move(p3.x + 20, p3.y + 8, { steps: 4 }); await a.mouse.up(); await a.waitForTimeout(150);
  expect.equal(await a.locator(H + '.fx-far code').innerText(), `=SUM(${L}$B$1:$B$3`); await a.keyboard.type(')*2'); await a.keyboard.press('Enter'); await a.waitForTimeout(200);
  expect.equal(await a.locator(H + '.fx-far').count(), 0); await b.bringToFront(); await is(b, 'B1', '1200'); expect.equal(await fx(b, 'B1'), `=SUM(${L}$B$1:$B$3)*2`);
  step('Nguồn đổi số: đích đổi ngay; ô nguồn là công thức cũng lấy được kết quả');
  await type(b, 'B2', `=${L}C1+1`); await is(b, 'B2', '201'); await a.bringToFront(); await type(a, 'B1', '150'); await is(b, 'B1', '1300'); await is(b, 'B2', '301');
  step('Gõ tay kiểu [Tệp]Trang!A1, tham chiếu tương đối kéo điền được');
  await type(b, 'C1', "='[Don gia 2026]Bang gia'!B1"); await is(b, 'C1', '150'); await go(b, 'C1:C4'); await b.keyboard.press(M + 'd'); await is(b, 'C4', '400'); expect.equal(await fx(b, 'C4'), `=${L}B4`);
  step('Chèn hàng ở nguồn: công thức ở đích trỏ theo; Hoàn tác thì trỏ lại');
  await go(a, 'B2'); await a.locator(H + 'tbody th').filter({ hasText: /^2$/ }).first().click({ button: 'right' }); await a.getByText('Chèn hàng', { exact: true }).last().click(); await a.waitForTimeout(250);
  expect.equal(await fx(b, 'C4'), `=${L}B5`); expect.equal(await fx(b, 'B1'), `=SUM(${L}$B$1:$B$4)*2`); await is(b, 'C4', '400'); await a.bringToFront(); await a.keyboard.press(M + 'z'); await a.waitForTimeout(250); expect.equal(await fx(b, 'C4'), `=${L}B4`); await is(b, 'C4', '400');
  step('Đổi tên trang nguồn: công thức đổi theo'); await a.bringToFront(); await a.locator(H + '.sheet-tab, ' + H + '.sheet-tabs button').filter({ hasText: 'Bang gia' }).first().dblclick(); await a.keyboard.press(M + 'a'); await a.keyboard.type('Gia moi'); await a.keyboard.press('Enter'); await a.waitForTimeout(300);
  expect.equal(await fx(b, 'C4'), "='[Don gia 2026.xlsx]Gia moi'!B4"); await is(b, 'C4', '400');
  step('Chép ở nguồn, Dán liên kết ở đích'); await go(a, 'A1:B2'); await a.keyboard.press(M + 'c'); await a.waitForTimeout(250); await go(b, 'E1'); await td(b, 'E1').click({ button: 'right' }); await b.locator('.pop-menu .pm-bar button[title="Dán liên kết"]').click(); await b.waitForTimeout(250);
  await is(b, 'F2', '200'); expect.equal(await fx(b, 'F2'), "='[Don gia 2026.xlsx]Gia moi'!B2"); await a.bringToFront(); await type(a, 'B2', '222'); await is(b, 'F2', '222');
  step('Đóng nguồn: vẫn giữ giá trị; lưu, mở lại vẫn đủ công thức và giá trị');
  await a.close(); await b.bringToFront(); await b.waitForTimeout(200); await is(b, 'F2', '222'); const dl = b.waitForEvent('download'); await b.evaluate(() => { delete window.showSaveFilePicker; }); await b.keyboard.press(M + 's'); const fs = join(out, 'Du toan A luu.xlsx'); await (await dl).saveAs(fs);
  const chk = execFileSync('python3', ['-I', '-c', `import openpyxl,sys,zipfile
w=openpyxl.load_workbook(sys.argv[1]); print(w.active['F2'].value, len(w._external_links), w._external_links[0].file_link.Target)
z=zipfile.ZipFile(sys.argv[1]); print(z.read('xl/externalLinks/externalLink1.xml').decode())`, fs]).toString(); expect.ok(chk.startsWith("='[1]Gia moi'!B2 1 Don%20gia%202026.xlsx"), chk); expect.ok(/<v>222<\/v>/.test(chk), chk);
  await b.close(); const c = await win(fs); await is(c, 'F2', '222'); await is(c, 'B1', '1344'); expect.equal(await fx(c, 'F2'), "='[Don gia 2026.xlsx]Gia moi'!B2"); expect.equal(await c.locator('.doc-tab.on:has-text("•")').count(), 0, 'mở ra không thành tệp đã sửa');
  step('Hai tab trong một cửa sổ: mở lại nguồn thì nối lại, bấm sang tab kia lấy ô rồi Enter quay về');
  await c.close(); const d = await win(fb);
  const tabs = () => d.locator('.doc-tab'); await d.getByText('Trang chủ', { exact: true }).first().click(); await open(d, fa);
  await tabs().filter({ hasText: 'Du toan A' }).first().click(); await go(d, 'D1'); await d.keyboard.type('=A1*'); await tabs().filter({ hasText: 'Don gia' }).first().click(); await d.waitForTimeout(200); await td(d, 'B4').click(); await d.waitForTimeout(150); await d.keyboard.press('Enter'); await d.waitForTimeout(300);
  await is(d, 'D1', '2000'); expect.equal(await fx(d, 'D1'), `=A1*${L}$B$4`);
  step('Dữ liệu › Sửa liên kết › Ngắt liên kết: công thức thành giá trị');
  await d.click(H + '.tabs button:text-is("Dữ liệu")'); await d.locator(H + '.ribbon button:visible').filter({ hasText: 'Sửa liên kết' }).first().click(); await d.waitForSelector('.ext-links tr.on'); await d.screenshot({ path: join(out, 'ext-dialog.png') }); await d.getByRole('button', { name: 'Ngắt liên kết' }).click(); await d.getByRole('button', { name: 'Đóng', exact: true }).last().click(); expect.equal(await fx(d, 'D1'), '2000');
};
