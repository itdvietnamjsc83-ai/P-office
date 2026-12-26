/* 26/12/2026 – Nút Nhận xét trên thanh tiêu đề (góp ý trên Samsung DeX, lỗi chung với bản máy tính): bật/tắt ngăn Nhận xét ở cả ba ứng dụng,
   kể cả tài liệu chưa có nhận xét; đang mở ngăn khác thì đổi sang ngăn Nhận xét. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const btn = page.locator('.titlebar button[title="Nhận xét"]:visible, .pill[title="Nhận xét"]:visible').first();
  const pane = () => page.locator('aside.pane.right:visible').filter({ hasText: /^Nhận xét/ }).count();
  for (const app of ['writer', 'sheet', 'slide']) {
    step(app + ': bấm nút hiện rồi ẩn ngăn');
    await page.goto('about:blank'); await page.goto(baseURL + '#' + app); await btn.waitFor(); await page.waitForTimeout(500);
    const a = await pane(); await btn.click(); await page.waitForTimeout(250); expect.equal(await pane(), 1 - a, app + ' lần 1');
    await btn.click(); await page.waitForTimeout(250); expect.equal(await pane(), a, app + ' lần 2');
  }
  step('Writer, tài liệu trống: mở ngăn, thêm nhận xét từ ngăn');
  await page.goto('about:blank'); await page.goto(baseURL + '#writer'); await btn.waitFor();
  await page.locator('.doc-add').click(); await page.locator('[role=menu] >> text="Tài liệu Writer"').click(); await page.waitForTimeout(700);
  expect.equal(await pane(), 0); await btn.click(); await page.waitForTimeout(250); expect.equal(await pane(), 1);
  await page.locator('.doc-host:not([hidden]) .body-ed').click(); await page.keyboard.type('Dòng thử nhận xét'); await page.keyboard.press('Shift+Home');
  await page.locator('.cmt-pane:visible button[title^="Nhận xét mới"]').click(); await page.waitForTimeout(300);
  expect.ok((await page.locator('.cmt-pane:visible').innerText()).includes('Dòng thử nhận xét'));
  await page.locator('.cmt-pane:visible button[title^="Đóng"]').click(); await page.waitForTimeout(250); expect.equal(await pane(), 0);
  expect.equal(await page.locator('.cmt-ic:visible').count(), 1, 'ngăn đóng: biểu tượng nhận xét bên lề');
  await page.locator('.cmt-ic:visible').click(); await page.waitForTimeout(250); expect.equal(await pane(), 1);
};
