/* Sheet – Chèn / Xóa như Excel (góp ý S18, S19 sau 1.0.2): hộp thoại Chèn/Xóa (Ctrl++ / Ctrl+-), nút Chèn/Xóa theo vùng chọn,
   công thức cùng trang và trang khác tự điều chỉnh (dời, giãn vùng, #REF!), dịch một phần chỉ trong dải cột, hàng/cột của bảng
   (cột tính toán tự điền công thức, tên cột mới), hoàn tác. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const fx = page.locator('textarea.fx-input:visible').last();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const txt = async (a) => (await page.locator(`td[data-a="${a}"]`).innerText()).replace(/▾/g, '').trim();
  const typeAt = async (ref, vals) => { await go(ref); for (const v of vals) { await page.keyboard.type(v); await page.keyboard.press('Enter'); } };
  const tabName = () => page.locator('.sheet-tabs .on').first().innerText();
  const home = () => page.click('.tabs button:text-is("Trang đầu")');
  const caret = (label) => page.locator(`.ribbon .rb-split:has(.rb-label:text-is("${label}")) .rb-caret`).first();
  const mainBtn = (label) => page.locator(`.ribbon .rb-split:has(.rb-label:text-is("${label}")) button:not(.rb-caret)`).first();
  const menuItem = (t) => page.locator(`.pop-menu button:has-text("${t}")`).first();

  step('trang tính mới: dữ liệu + công thức; trang thứ hai tham chiếu sang');
  await page.locator('.cells').click({ position: { x: 5, y: 5 } }).catch(() => {});
  await page.keyboard.press('Shift+F11');
  const s1 = (await tabName()).trim();
  await typeAt('A1', ['1', '2', '3', '4', '5']);
  await typeAt('B1', ['=SUM(A1:A5)', '=A3*10']);
  expect.equal(await txt('B1'), '15'); expect.equal(await txt('B2'), '30');
  await page.keyboard.press('Shift+F11');
  await typeAt('A1', [`='${s1}'!A5`]);
  expect.equal(await txt('A1'), '5');
  await page.keyboard.press('ControlOrMeta+PageDown');
  expect.equal((await tabName()).trim(), s1);

  step('Ctrl++ ở A3 → hộp thoại Chèn → Cả hàng: SUM giãn, A3*10 dời thành A4*10, công thức trang khác đổi theo');
  await go('A3');
  await page.keyboard.press('ControlOrMeta+Shift+Equal');
  await page.locator('.dlg label:has-text("Cả hàng") input').check();
  await page.locator('.dlg button:text-is("OK")').click();
  expect.equal(await txt('A3'), ''); expect.equal(await txt('A4'), '3');
  await go('B1'); expect.equal(await fx.inputValue(), '=SUM(A1:A6)');
  await go('B2'); expect.equal(await fx.inputValue(), '=A4*10'); expect.equal(await txt('B2'), '30');

  step('Ctrl+- ở A4 → Xóa cả hàng: tham chiếu tới ô bị xóa thành #REF!; Ctrl+Z hoàn tác');
  await go('A4');
  await page.keyboard.press('ControlOrMeta+Minus');
  expect.ok(await page.locator('.dlg label:has-text("Dịch ô lên trên") input').isChecked(), 'mặc định dịch lên');
  await page.locator('.dlg label:has-text("Cả hàng") input').check();
  await page.locator('.dlg button:text-is("OK")').click();
  await go('B2'); expect.equal(await fx.inputValue(), '=#REF!*10');
  await page.keyboard.press('ControlOrMeta+z');
  await go('B2'); expect.equal(await fx.inputValue(), '=A4*10');

  step('nút Chèn (Trang đầu) ở A2: chèn ô dịch xuống chỉ trong cột A; cột B đứng yên, công thức theo dữ liệu');
  await home();
  await go('A2');
  await mainBtn('Chèn').click();
  expect.equal(await txt('A2'), ''); expect.equal(await txt('A3'), '2'); expect.equal(await txt('A7'), '5');
  expect.equal(await txt('B2'), '30', 'B2 vẫn ở B2');
  await go('B1'); expect.equal(await fx.inputValue(), '=SUM(A1:A7)');
  await go('B2'); expect.equal(await fx.inputValue(), '=A5*10');
  await page.keyboard.press('ControlOrMeta+PageUp');
  await go('A1'); expect.equal(await fx.inputValue(), `='${s1}'!A7`); expect.equal(await txt('A1'), '5');
  await page.keyboard.press('ControlOrMeta+PageDown');

  step('bảng D1:F4 có cột tính toán =E*2 → Chèn ▾ › Chèn hàng bảng phía trên: chỉ dịch trong bảng, hàng mới có công thức');
  await go('D1');
  for (const r of [['Tên', 'SL', 'Gấp đôi'], ['An', '3', '=E2*2'], ['Bình', '4', '=E3*2'], ['Chi', '5', '=E4*2']]) for (let i = 0; i < 3; i++) { await page.keyboard.type(r[i]); await page.keyboard.press(i < 2 ? 'Tab' : 'Enter'); }
  await go('E3'); await page.keyboard.press('ControlOrMeta+t');
  await page.locator('.dlg button:text-is("OK")').click();
  await home();
  await go('E3');
  await caret('Chèn').click();
  await menuItem('Chèn hàng bảng phía trên').click();
  expect.equal(await txt('D3'), ''); expect.equal(await txt('D4'), 'Bình'); expect.equal(await txt('A3'), '2', 'cột A ngoài bảng không dịch');
  await go('F3'); expect.equal(await fx.inputValue(), '=E3*2', 'cột tính toán tự điền');
  await go('F4'); expect.equal(await fx.inputValue(), '=E4*2');
  await page.locator('.tabs button:text-is("Thiết kế bảng")').click();
  expect.equal(await page.locator('.ribbon input[aria-label="Tên bảng"]').count(), 1);
  await page.screenshot({ path: join(out, 'sheet-insdel.png') });

  step('Xóa ▾ › Xóa hàng bảng; chuột phải › Chèn › Cột bảng bên trái → tên cột Cột1');
  await home();
  await go('E3');
  await caret('Xóa').click();
  await menuItem('Xóa hàng bảng').click();
  expect.equal(await txt('D3'), 'Bình'); expect.equal(await txt('A3'), '2');
  await go('E2');
  await page.locator('td[data-a="E2"]').click({ button: 'right' });
  await page.locator('.pop-menu button.has-sub:has-text("Chèn")').first().hover();
  await menuItem('Cột bảng bên trái').click();
  expect.equal(await txt('E1'), 'Cột1'); expect.equal(await txt('F1'), 'SL'); expect.equal(await txt('G2'), '6');
  await go('G2'); expect.equal(await fx.inputValue(), '=F2*2');
};
