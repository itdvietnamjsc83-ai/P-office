/* L3 (P2): Tìm mục tiêu (Goal Seek) như Excel – Dữ liệu › Phân tích What-If › Tìm mục tiêu…: Đặt ô (mặc định ô hiện hành),
   Tới giá trị (nhập số kiểu VN), Bằng cách đổi ô (chọn trên trang tính), báo lỗi như Excel, hộp Trạng thái (OK giữ, Hủy trả lại),
   Ctrl+Z hoàn tác. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const txt = async (a) => (await page.locator(`td[data-a="${a}"]`).first().innerText()).trim();
  const raw = async (a) => { await go(a); return page.locator('textarea.fx-input:visible').last().inputValue(); };
  const dlg = '.dlg[aria-label="Tìm mục tiêu"]', st = '.dlg[aria-label="Trạng thái tìm mục tiêu"]';
  const open = async () => {
    await page.click('.tabs button:text-is("Dữ liệu")');
    await page.click('.ribbon button:has(.rb-label:text-is("Phân tích What-If"))');
    await page.click('.pop-menu button:has-text("Tìm mục tiêu (Goal Seek)…")');
    await page.waitForSelector(dlg);
  };

  step('Trang mới: khoản vay, lãi tháng, số kỳ, trả hằng tháng = công thức');
  await page.locator('.cells').click({ position: { x: 5, y: 5 } }).catch(() => {});
  await page.keyboard.press('Shift+F11');
  await go('B1'); for (const v of ['100000000', '0,01', '24', '=B1*B2/(1-(1+B2)^(-B3))']) { await page.keyboard.type(v); await page.keyboard.press('Enter'); }
  expect.ok((await txt('B4')).length > 0);

  step('Mở Tìm mục tiêu tại B4: Đặt ô = $B$4; báo lỗi khi đổi ô là công thức và khi giá trị đích trống');
  await go('B4');
  await open();
  expect.equal(await page.inputValue(`${dlg} input[aria-label="Đặt ô"]`), '$B$4');
  await page.fill(`${dlg} input[aria-label="Bằng cách đổi ô"]`, 'B4');
  await page.fill(`${dlg} input[aria-label="Tới giá trị"]`, '5000000');
  await page.click(`${dlg} button:text-is("OK")`);
  expect.ok((await page.textContent(`${dlg} [role=alert]`)).includes('phải chứa giá trị'), 'ô đổi là công thức phải báo lỗi');
  await page.fill(`${dlg} input[aria-label="Tới giá trị"]`, '');
  await page.fill(`${dlg} input[aria-label="Bằng cách đổi ô"]`, 'B2');
  await page.click(`${dlg} button:text-is("OK")`);
  expect.ok((await page.textContent(`${dlg} [role=alert]`)).includes('không hợp lệ'));

  step('Chọn ô bằng nút trên trang tính, Tới giá trị 5.000.000 (dấu chấm nghìn) → Trạng thái: đã tìm được lời giải');
  await page.click(`${dlg} button[aria-label="Chọn ô cho Bằng cách đổi ô"]`);
  await page.waitForSelector('.pick-bar');
  await page.click('td[data-a="B2"]');
  await page.click('.pick-bar button:has-text("Xong")');
  expect.equal(await page.inputValue(`${dlg} input[aria-label="Bằng cách đổi ô"]`), '$B$2');
  await page.fill(`${dlg} input[aria-label="Tới giá trị"]`, '5.000.000');
  await page.click(`${dlg} button:text-is("OK")`);
  await page.waitForSelector(st);
  expect.ok((await page.textContent(st)).includes('đã tìm được lời giải'));
  expect.equal(await page.textContent(`${st} [data-k=target]`), '5.000.000');
  const v = Number((await raw('B2')).replace(',', '.'));
  expect.ok(v > 0.01 && v < 0.03, 'lãi suất tìm được ' + v);

  step('Hủy ở Trạng thái: B2 trở về 0,01');
  await page.click(`${st} button:text-is("Hủy")`);
  expect.equal((await raw('B2')).replace('.', ','), '0,01');

  step('Làm lại, OK giữ kết quả; Ctrl+Z hoàn tác về 0,01');
  await go('B4'); await open();
  await page.fill(`${dlg} input[aria-label="Tới giá trị"]`, '5000000');
  await page.fill(`${dlg} input[aria-label="Bằng cách đổi ô"]`, 'B2');
  await page.press(`${dlg} input[aria-label="Bằng cách đổi ô"]`, 'Enter');
  await page.waitForSelector(st);
  await page.click(`${st} button:text-is("OK")`);
  const kept = Number((await raw('B2')).replace(',', '.'));
  expect.ok(kept > 0.01, 'giữ kết quả');
  const pmt = Number((await txt('B4')).replace(/\./g, '').replace(',', '.'));
  expect.ok(Math.abs(pmt - 5000000) < 1, 'B4 ≈ 5.000.000: ' + pmt);
  await page.click('.cells td[data-a="D8"]');
  await page.keyboard.press('ControlOrMeta+z');
  expect.equal((await raw('B2')).replace('.', ','), '0,01');
};
