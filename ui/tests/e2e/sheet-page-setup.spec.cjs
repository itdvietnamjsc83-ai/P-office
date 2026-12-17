/* Sheet – Thiết lập trang như Excel (góp ý S24 sau 1.0.2): Bố cục trang có Lề/Hướng/Khổ giấy dạng nút lớn có menu,
   nhóm Co giãn vừa trang (Chiều rộng, Chiều cao, Tỉ lệ), hộp thoại 4 thẻ (Trang: % hoặc vừa n × m trang; Lề: sơ đồ có
   Đầu trang/Chân trang; Đầu trang/Chân trang: mẫu + tùy chỉnh trái/giữa/phải; Trang tính: đen trắng, nháp, ghi chú),
   nút Xem trước khi in mở Tệp › In với thiết lập vừa chọn. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const dlg = () => page.locator('.dlg').first();

  step('Bố cục trang › Lề › Rộng đặt lề 2,54 cm; Lề tùy chỉnh… mở thẻ Lề có Đầu trang/Chân trang');
  await page.click('.tabs button:text-is("Bố cục trang")');
  const big = (l) => page.locator('.ribbon button.rb-btn.big:visible', { hasText: l }).first();
  await big('Lề').click();
  await page.locator('[role=menu] >> text=Rộng').click();
  await big('Lề').click();
  await page.locator('[role=menu] >> text=Lề tùy chỉnh…').click();
  await page.waitForSelector('.dlg .ps-margins');
  expect.equal(await page.inputValue('.dlg input[aria-label="Lề Trên (cm)"]'), '2.54', 'lề trên 2,54');
  expect.equal(await page.inputValue('.dlg input[aria-label="Lề Đầu trang (cm)"]'), '1.27', 'đầu trang 1,27');
  await page.focus('.dlg input[aria-label="Lề Trái (cm)"]');
  expect.ok(await page.locator('.ps-msvg path[stroke="var(--acc)"]').count() >= 1, 'sơ đồ tô đường lề đang nhập');

  step('Thẻ Trang: vừa 1 trang rộng × tự động cao');
  await page.click('.dlg .ps-tabs button:text-is("Trang")');
  await page.locator('.dlg input[name="ps-scale"]').nth(1).check();
  await page.fill('.dlg input[aria-label="Số trang chiều rộng"]', '1');
  await page.fill('.dlg input[aria-label="Số trang chiều cao"]', '');

  step('Đầu trang/Chân trang: chọn mẫu, chân trang tùy chỉnh ba phần có định dạng; Esc chỉ đóng hộp thoại con');
  await page.click('.dlg .ps-tabs button:has-text("Đầu trang/Chân trang")');
  await page.selectOption('.dlg select[aria-label="Đầu trang"]', '&LLưu hành nội bộ&C&[Date]&RTrang &[Page]');
  expect.ok((await page.locator('.ps-hfbox').first().innerText()).includes('Lưu hành nội bộ'), 'khung xem trước đầu trang');
  await page.click('.dlg button:has-text("Chân trang tùy chỉnh…")');
  const d2 = page.locator('.dlg').nth(1);
  await d2.locator('textarea').nth(1).fill('');
  await d2.locator('textarea').nth(0).click(); await page.keyboard.type('R&D ');
  await d2.locator('button[aria-label="Chèn tên trang tính"]').click();
  await d2.locator('textarea').nth(2).click(); await page.keyboard.type('Trang ');
  await d2.locator('button[aria-label="Chèn số trang"]').click();
  await page.keyboard.type(' / ');
  await d2.locator('button[aria-label="Chèn tổng số trang"]').click();
  expect.equal(await d2.locator('textarea').nth(2).inputValue(), 'Trang &[Page] / &[Pages]', 'chèn mã tại con trỏ');
  // chờ khung hình của lệnh chèn mã trước (đặt con trỏ sau mã) rồi mới bôi đen – máy bận thì khung đó tới muộn
  const frames = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
  await frames();
  await d2.locator('textarea').nth(2).evaluate((t) => { t.focus(); t.setSelectionRange(0, 5); });
  await frames();
  expect.deepEqual(await d2.locator('textarea').nth(2).evaluate((t) => [t.selectionStart, t.selectionEnd]), [0, 5]);
  await d2.locator('button[aria-label="Định dạng chữ"]').click();
  await d2.locator('.hfc-fmt select').nth(1).selectOption('Bold');
  await d2.locator('.hfc-fmt button:has-text("Áp dụng")').click();
  await d2.locator('.hfc-prev').nth(2).locator('[style*="font-weight:bold"], [style*="font-weight: bold"]').first().waitFor({ timeout: 4000 }).catch(() => {});
  expect.ok((await d2.locator('.hfc-prev').nth(2).innerHTML()).includes('font-weight:bold'), 'xem trước phần phải có chữ đậm');
  await page.keyboard.press('Escape');
  expect.equal(await page.locator('.dlg').count(), 1, 'Esc đóng hộp thoại con, giữ Thiết lập trang');
  await page.click('.dlg button:has-text("Chân trang tùy chỉnh…")');
  await page.locator('.dlg').nth(1).locator('textarea').nth(1).fill('');
  await page.locator('.dlg').nth(1).locator('textarea').nth(0).fill('R&D &[Tab]');
  await page.locator('.dlg').nth(1).locator('button:has-text("OK")').click();
  expect.ok((await page.locator('.ps-hfbox').nth(1).innerText()).startsWith('R&D'), 'chữ & giữ nguyên ở chân trang');

  step('Trang tính: đen trắng; Xem trước khi in mở Tệp › In với thiết lập mới');
  await page.click('.dlg .ps-tabs button:has-text("Trang tính")');
  await page.locator('.dlg label:has-text("Đen trắng") input').check();
  await page.click('.dlg button:has-text("Xem trước khi in")');
  await page.waitForSelector('.backstage');
  await page.waitForTimeout(800);
  const prev = await page.evaluate(() => [...document.querySelectorAll('.backstage .po-page')].map((e) => (e.contentDocument ? e.contentDocument.body.innerHTML : e.innerHTML)).join('\n'));
  expect.ok(prev.includes('Lưu hành nội bộ'), 'đầu trang trong bản xem trước');
  expect.ok(prev.includes('R&amp;D'), 'chân trang trong bản xem trước');
  expect.ok(prev.includes('po-sheet bw'), 'in đen trắng');
  expect.equal(await page.locator('.backstage label.field:has-text("Co giãn") select').inputValue().catch(() => ''), 'fitCols', 'bảng In hiện Vừa tất cả cột trên một trang');
  await page.keyboard.press('Escape');

  step('Nhóm Co giãn vừa trang: Chiều rộng 1 trang, Tỉ lệ bị khóa khi đặt số trang');
  await page.click('.tabs button:text-is("Bố cục trang")');
  expect.equal(await page.inputValue('.ribbon select[aria-label="Chiều rộng"]'), '1 trang');
  expect.equal(await page.inputValue('.ribbon select[aria-label="Chiều cao"]'), 'Tự động');
  expect.ok(await page.locator('.ribbon select[aria-label="Tỉ lệ"]').isDisabled(), 'Tỉ lệ khóa khi co giãn theo số trang');
  await page.selectOption('.ribbon select[aria-label="Chiều rộng"]', 'Tự động');
  expect.ok(!(await page.locator('.ribbon select[aria-label="Tỉ lệ"]').isDisabled()), 'cả hai Tự động thì chỉnh được Tỉ lệ');

  step('Chèn › Đầu trang & Chân trang: sang Bố cục trang, sửa tại chỗ phần giữa đầu trang, tab ngữ cảnh chèn số trang/ngày');
  await page.click('.tabs button:text-is("Chèn")');
  await page.locator('.ribbon button:has-text("Đầu trang & Chân trang"):visible').click();
  await page.waitForSelector('.sp-hf-ed');
  expect.equal((await page.locator('nav.tabs button.on').innerText()).trim(), 'Đầu trang & Chân trang', 'tab ngữ cảnh mở');
  await page.locator('.sp-hf-ed').fill('');
  await page.keyboard.type('Báo cáo – trang ');
  await page.locator('.ribbon button:has-text("Số trang"):visible').first().click();
  expect.equal(await page.locator('.sp-hf-ed').inputValue(), 'Báo cáo – trang &[Page]', 'chèn mã số trang tại con trỏ');
  await page.locator('.sheet-page').first().locator('.sp-header .sp-hf-sec').last().click();
  await page.keyboard.type('Ngày ');
  await page.locator('.ribbon button:has-text("Ngày hiện tại"):visible').click();
  await page.locator('.ribbon button:has-text("Đi tới chân trang"):visible').click();
  await page.locator('.sp-hf-ed').fill('Chân R&D');
  await page.locator('.ribbon button:has-text("Đóng đầu trang & chân trang"):visible').click();
  const hdr = await page.locator('.sheet-page').first().locator('.sp-header').innerText();
  expect.ok(hdr.includes('Báo cáo – trang 1') && /Ngày \d\d\/\d\d\/\d{4}/.test(hdr), 'đầu trang trang 1 hiện giá trị trường: ' + hdr);
  expect.ok((await page.locator('.sheet-page').nth(0).locator('.sp-footer').innerText()).includes('Chân R&D'), 'chân trang giữ chữ &');
  expect.ok(!(await page.locator('nav.tabs button', { hasText: 'Đầu trang & Chân trang' }).count()), 'đóng thì tab ngữ cảnh ẩn');
  expect.ok(await page.locator('.sheet-page .po-grid').count() >= 1, 'trang trong Bố cục trang vẽ đúng như bản in');

  step('Xem ngắt trang: ngoài vùng in tô xám, kéo đường ngắt tự động thành ngắt thủ công, kéo cạnh vùng in, kéo ngắt thủ công ra ngoài để bỏ');
  await page.locator('button.st-view[title="Xem ngắt trang"]').first().click();
  await page.waitForSelector('.pb-area');
  const nb = page.locator('.namebox:visible').first();
  await nb.fill('A90'); await nb.press('Enter'); await page.keyboard.type('cuối'); await page.keyboard.press('Enter');
  await page.waitForSelector('.pb-line.row');
  expect.ok(await page.locator('td.outside').count() > 0, 'ô ngoài vùng in tô xám');
  const line = page.locator('.pb-line.row').first();
  expect.ok(!(await line.evaluate((e) => e.classList.contains('man'))), 'đường ngắt tự động (nét đứt)');
  await line.evaluate((e) => e.scrollIntoView({ block: 'center' }));
  const lb = await line.boundingBox();
  await page.mouse.move(lb.x + 120, lb.y + 3); await page.mouse.down();
  for (let i = 1; i <= 8; i++) await page.mouse.move(lb.x + 120, lb.y + 3 - i * 12);
  await page.mouse.up(); await page.waitForTimeout(150);
  expect.equal(await page.locator('.pb-line.row.man').count(), 1, 'thành ngắt trang thủ công (nét liền)');
  expect.ok(!(await page.locator('td.sel').count() > 1), 'kéo đường ngắt không chọn ô');
  const man = page.locator('.pb-line.row.man').first();
  await man.evaluate((e) => e.scrollIntoView({ block: 'center' }));
  const mb = await man.boundingBox();
  await page.mouse.move(mb.x + 120, mb.y + 3); await page.mouse.down();
  await page.evaluate(() => document.querySelectorAll('.sheet-scroll').forEach((e) => (e.scrollTop = 0)));
  const a1 = await page.locator('td[data-a="A1"]:visible').last().boundingBox();
  await page.mouse.move(a1.x + 30, a1.y + 2, { steps: 4 }); await page.mouse.up(); await page.waitForTimeout(150);
  expect.equal(await page.locator('.pb-line.row.man').count(), 0, 'kéo ra ngoài vùng in thì bỏ ngắt trang');
  const edge = page.locator('.pb-edge.r'); const eb = await edge.boundingBox();
  const cTd = await page.locator('td[data-a="C2"]:visible').last().boundingBox();
  await page.mouse.move(eb.x + 4, cTd.y + 5); await page.mouse.down();
  await page.mouse.move(cTd.x + cTd.width - 5, cTd.y + 5, { steps: 6 }); await page.mouse.up(); await page.waitForTimeout(150);
  await page.click('.tabs button:text-is("Bố cục trang")');
  await page.locator('.ribbon button.rb-btn.big:visible', { hasText: 'In tiêu đề' }).first().click();
  expect.equal(await page.inputValue('.dlg .ref-field:has-text("Vùng in") input'), 'A1:C90', 'kéo cạnh phải về cột C → vùng in A1:C90');
  await page.click('.dlg .btn:has-text("Hủy")');
};
