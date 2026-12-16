/* Sheet – gõ công thức như Excel (góp ý sau 1.0.2): bấm chuột/phím mũi tên đưa ô, vùng vào công thức (chế độ Trỏ),
   tham chiếu tô màu + khung màu quanh ô, gợi ý hàm và chú thích cú pháp, trỏ sang trang khác, kết quả mang định dạng
   ngày/tiền của ô tham chiếu, chế độ Nhập/Sửa (F2), mỗi trang tính nhớ vị trí cuộn và ô chọn riêng. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const td = (a) => page.locator(`td[data-a="${a}"]:visible`).last();
  const editor = () => page.locator('textarea.cell-input').last();
  const fx = () => page.locator('textarea.fx-input:visible').last();
  const status = () => page.locator('.statusbar span, .status-bar span, footer span').first().innerText().catch(() => '');
  const tabBtn = (n) => page.locator('.sheet-tabs button:visible', { hasText: n }).last();

  step('Bấm ô để đưa vào công thức: =I9+I10, khung màu quanh ô, trạng thái "Trỏ"');
  await td('I9').click(); await page.keyboard.type('14/10/2026'); await page.keyboard.press('Enter');
  await page.keyboard.type('65'); await page.keyboard.press('Enter');
  await page.keyboard.type('=');
  await td('I9').click();
  expect.equal(await editor().inputValue(), '=I9', 'bấm I9 → =I9');
  expect.ok((await page.evaluate(() => document.body.innerText)).includes('Trỏ'), 'thanh trạng thái báo Trỏ');
  await page.keyboard.type('+');
  await td('I10').click();
  expect.equal(await editor().inputValue(), '=I9+I10');
  const sh9 = await td('I9').evaluate((e) => getComputedStyle(e).boxShadow);
  const sh10 = await td('I10').evaluate((e) => getComputedStyle(e).boxShadow);
  expect.ok(sh9.includes('inset') && sh10.includes('inset') && sh9 !== sh10, 'ô I9, I10 có khung màu khác nhau');
  expect.ok((await page.locator('.cell-input-hl span').count()) >= 2, 'tham chiếu trong ô sửa được tô màu');

  step('Kết quả mang định dạng ngày của ô tham chiếu (18/12/2026, không phải 46374)');
  await page.keyboard.press('Enter');
  expect.equal((await td('I11').innerText()).trim(), '18/12/2026');

  step('Phím mũi tên trỏ ô, Shift mở rộng thành vùng; tên hàm tự viết hoa');
  await page.keyboard.type('=sum(');
  await page.keyboard.press('ArrowUp'); await page.keyboard.press('ArrowUp'); await page.keyboard.press('Shift+ArrowUp');
  expect.equal(await editor().inputValue(), '=sum(I9:I10');
  await page.keyboard.type(')'); await page.keyboard.press('Enter');
  await td('I12').click();
  expect.equal(await fx().inputValue(), '=SUM(I9:I10)', 'công thức chuẩn hóa viết hoa');

  step('Gợi ý hàm khi gõ, Tab chọn, chú thích cú pháp tô đậm tham số đang nhập');
  await td('I13').click();
  await page.keyboard.type('=vlo');
  expect.ok((await page.locator('.fn-ac-it').allInnerTexts()).some((t) => t.includes('VLOOKUP')), 'danh sách có VLOOKUP');
  await page.keyboard.press('Tab');
  expect.equal(await editor().inputValue(), '=VLOOKUP(');
  await page.keyboard.type('I9,');
  expect.ok((await page.locator('.fn-tip .on').innerText()).length > 0, 'chú thích cú pháp có tham số tô đậm');
  await page.keyboard.press('Escape');

  step('Chế độ Nhập: mũi tên kết thúc nhập và sang ô bên; F2 (Sửa): mũi tên dời con trỏ chữ');
  await td('K2').click(); await page.keyboard.type('abc'); await page.keyboard.press('ArrowRight');
  expect.equal((await td('K2').innerText()).trim(), 'abc');
  await page.keyboard.press('ArrowLeft'); await page.keyboard.press('F2'); await page.keyboard.press('ArrowLeft'); await page.keyboard.type('X'); await page.keyboard.press('Enter');
  expect.equal((await td('K2').innerText()).trim(), 'abXc');

  step("Trỏ sang trang khác: bấm tab Tháng 2 rồi bấm ô → ='Tháng 2'!E3, Enter quay về trang gốc");
  await td('H2').click(); await page.keyboard.type('=');
  await tabBtn('Tháng 2').click();
  await td('E3').click();
  expect.equal(await fx().inputValue(), "='Tháng 2'!E3");
  await page.keyboard.type('*2'); await page.keyboard.press('Enter');
  expect.ok((await page.locator('.sheet-tabs button.on:visible').last().innerText()).includes('Tháng 1'), 'quay về Tháng 1');
  await td('H2').click();
  expect.equal(await fx().inputValue(), "='Tháng 2'!E3*2");
  expect.ok(/₫/.test(await td('H2').innerText()), 'kết quả mang định dạng tiền của ô tham chiếu');

  step('Mỗi trang tính nhớ vị trí cuộn riêng: cuộn xa ở Tháng 1, sang Tổng hợp vẫn thấy từ A1');
  await page.evaluate(() => { const g = [...document.querySelectorAll('.sheet-scroll')].filter((e) => e.offsetParent).pop(); g.scrollTop = 1200; });
  await page.waitForTimeout(150);
  await tabBtn('Tổng hợp').click(); await page.waitForTimeout(150);
  expect.ok(await td('A1').isVisible(), 'A1 của Tổng hợp nhìn thấy');
  await tabBtn('Tháng 1').click(); await page.waitForTimeout(150);
  const top = await page.evaluate(() => [...document.querySelectorAll('.sheet-scroll')].filter((e) => e.offsetParent).pop().scrollTop);
  expect.ok(top > 1000, `Tháng 1 trở lại đúng chỗ đã cuộn (${top})`);
};
