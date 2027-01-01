/* 29/12/2026 16:56–16:57 (S70, S71): đang chọn nhiều trang tính, bấm sang trang khác trang đang mở là thoát chế độ nhóm;
   đang chọn nhóm thì chỉnh thiết lập trang áp dụng cho mọi trang trong nhóm (chỉ mục vừa đổi, phần riêng của từng trang giữ nguyên). */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.setViewportSize({ width: 1700, height: 950 });
  await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td');
  const T = (k) => page.locator(`.sheet-tabs:visible button:not(.add) >> nth=${k}`);
  const st = async () => `${await page.$$eval('.sheet-tabs button:not(.add)', (x) => x.findIndex((e) => e.classList.contains('on')))}|${await page.$$eval('.sheet-tabs button.grouped', (x) => x.length)}`;
  const rb = (t) => page.locator(`.ribbon button:has(.rb-label:text-is("${t}")):visible`).first();
  const tab = async (t) => { await page.click(`.tabs button:text-is("${t}")`); await page.waitForTimeout(200); };
  const pick = async (b, item) => { await rb(b).click(); await page.waitForTimeout(150); await page.locator('[role=menu] [role^=menuitem]').filter({ hasText: item }).first().click(); await page.waitForTimeout(200); };
  const on = async (b, item) => { await rb(b).click(); await page.waitForTimeout(150); const v = await page.locator('[role=menu] [role^=menuitem]').filter({ hasText: item }).first().evaluate((e) => e.getAttribute('aria-checked') ?? String(/checked|on\b/.test(e.className) || !!e.querySelector('.chk, .mi-check, [data-check]'))); await page.keyboard.press('Escape'); await page.waitForTimeout(150); return v; };
  while (await page.$$eval('.sheet-tabs button:not(.add)', (x) => x.length) < 4) { await page.locator('.sheet-tabs:visible .add').click(); await page.waitForTimeout(200); }
  step('Chọn ba trang bằng Shift, bấm lại trang đang mở: giữ nhóm; bấm trang khác trong nhóm: thoát nhóm');
  await T(0).click(); await T(2).click({ modifiers: ['Shift'] }); expect.equal(await st(), '0|3');
  await T(0).click(); expect.equal(await st(), '0|3');
  await T(1).click(); expect.equal(await st(), '1|0');
  step('Bấm trang ngoài nhóm cũng thoát; nhóm chọn bằng Ctrl giống vậy');
  await T(2).click({ modifiers: ['Control'] }); expect.equal(await st(), '1|2'); await T(3).click(); expect.equal(await st(), '3|0');
  await T(1).click({ modifiers: ['Control'] }); await T(1).click(); expect.equal(await st(), '1|0');
  step('Thiết lập trang trên Ribbon áp dụng cho cả nhóm, trang ngoài nhóm giữ nguyên');
  await tab('Bố cục trang');
  await T(1).click(); await pick('Khổ giấy', 'A5'); // riêng trang 2
  await T(0).click(); await T(2).click({ modifiers: ['Shift'] });
  await pick('Hướng', 'Ngang'); await pick('Lề', 'Hẹp');
  for (const [k, v] of [[1, 'true'], [2, 'true'], [3, 'false']]) { await T(k).click(); await page.waitForTimeout(200); expect.equal(await on('Hướng', 'Ngang'), v, `trang ${k + 1} khổ ngang`); expect.equal(await on('Lề', 'Hẹp'), v, `trang ${k + 1} lề hẹp`); }
  step('Hộp Thiết lập trang: chỉ mục vừa đổi áp dụng cho nhóm, khổ giấy riêng của trang 2 giữ nguyên');
  await T(0).click(); await T(2).click({ modifiers: ['Shift'] });
  await rb('Lề').click(); await page.locator('[role=menu] [role^=menuitem]').filter({ hasText: 'Lề tùy chỉnh' }).click(); await page.waitForSelector('.group-note');
  await page.locator('label.check:has-text("Theo chiều ngang")').first().click(); await page.locator('.dialog button.primary:visible, [role=dialog] button.primary:visible').last().click(); await page.waitForTimeout(300);
  await T(1).click(); await page.waitForTimeout(200); expect.equal(await on('Khổ giấy', 'A5'), 'true', 'trang 2 vẫn A5');
  await rb('Lề').click(); await page.locator('[role=menu] [role^=menuitem]').filter({ hasText: 'Lề tùy chỉnh' }).click(); await page.waitForTimeout(250);
  expect.equal(await page.locator('label.check:has-text("Theo chiều ngang") input').first().isChecked(), true, 'trang 2 cũng căn giữa ngang'); await page.keyboard.press('Escape'); await page.waitForTimeout(200);
  step('Tắt Đường lưới khi chọn nhóm: mọi trang trong nhóm tắt, trang ngoài nhóm còn');
  await T(0).click(); await T(2).click({ modifiers: ['Shift'] }); await tab('Xem'); await rb('Đường lưới').click(); await page.waitForTimeout(200);
  const g = []; for (const k of [1, 2, 3, 0]) { await T(k).click(); await page.waitForTimeout(250); g.push(await page.locator('.grid.nogrid:visible').count() > 0); } expect.deepEqual(g, [true, true, false, true]);
  step('Chuyển trang rồi chọn nhóm không làm trang khác đổi cách xem');
  await T(3).click(); await T(0).click({ modifiers: ['Control'] }); await page.waitForTimeout(200); await T(0).click(); await T(3).click(); await page.waitForTimeout(200); expect.equal(await page.locator('.grid.nogrid:visible').count(), 0);
};
