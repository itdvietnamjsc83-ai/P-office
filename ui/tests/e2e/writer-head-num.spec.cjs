/* Góp ý 10:44 18/12/2026: đánh số đề mục I. – I.1. – I.1.1.: sau đề mục cấp 1 mới, cấp 2 phải bắt đầu lại (II.1., không phải II.2.);
   ngăn Dẫn hướng hiện số đề mục như trên trang. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL);
  await page.click('button.launch.launch-writer');
  await page.waitForSelector('.body-ed');
  await page.waitForTimeout(500);
  const H = '.doc-host:not([hidden])';
  await page.click(`${H} .body-ed`);
  const seq = [[1, 'Mở đầu'], [2, 'Phạm vi'], [3, 'Chi tiết'], [1, 'Nội dung'], [2, 'Mục tiêu'], [3, 'Yêu cầu'], [2, 'Giải pháp']];
  step('Gõ đề mục 1-2-3-1-2-3-2, bật Danh sách nhiều cấp › I. – I.1. – I.1.1.');
  for (const [i, [l, t]] of seq.entries()) {
    await page.keyboard.press(`ControlOrMeta+Alt+${l}`);
    await page.keyboard.type(t);
    if (i < seq.length - 1) await page.keyboard.press('Enter');
  }
  await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`);
  await page.click(`${H} .ribbon button[title^="Danh sách nhiều cấp"]`);
  await page.click('.pop-menu button:has-text("I. – I.1. – I.1.1.")');
  await page.waitForTimeout(600);
  const nums = await page.$$eval(`${H} .body-ed :is(h1,h2,h3)`, (hs) => hs.map((h) => h.dataset.hn + ' ' + h.textContent));
  expect.deepEqual(nums, ['I. Mở đầu', 'I.1. Phạm vi', 'I.1.1. Chi tiết', 'II. Nội dung', 'II.1. Mục tiêu', 'II.1.1. Yêu cầu', 'II.2. Giải pháp']);
  expect.match(await page.$eval(`${H} .body-ed h2`, (h) => getComputedStyle(h, '::before').content), /attr\(data-hn\)|I\.1\./);
  step('Ngăn Dẫn hướng hiện cùng số đề mục');
  await page.click(`${H} nav.tabs button.tab:text-is("Xem")`);
  const navOpen = await page.$(`${H} .nav-list`);
  if (!navOpen) await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Ngăn dẫn hướng")), ${H} .ribbon .rb-btn:has(.rb-label:text-is("Dẫn hướng"))`);
  await page.waitForSelector(`${H} .nav-list button`);
  const nav = await page.$$eval(`${H} .nav-list button`, (bs) => bs.map((b) => b.textContent));
  await page.screenshot({ path: require("node:path").join(__dirname, "..", "out", "e2e", "head-num.png") });
  expect.deepEqual(nav, ['I.Mở đầu', 'I.1.Phạm vi', 'I.1.1.Chi tiết', 'II.Nội dung', 'II.1.Mục tiêu', 'II.1.1.Yêu cầu', 'II.2.Giải pháp']);
  step('Xóa đề mục "Phạm vi" → số tự đánh lại (Chi tiết thành I.1.)');
  await page.evaluate(() => { const h = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed h2')].find((x) => x.textContent === 'Phạm vi'); const r = document.createRange(); r.selectNode(h); const s = getSelection(); s.removeAllRanges(); s.addRange(r); });
  await page.keyboard.press('Delete');
  await page.waitForTimeout(700);
  const n2 = await page.$$eval(`${H} .body-ed :is(h1,h2,h3)`, (hs) => hs.map((h) => h.dataset.hn));
  expect.equal(n2[1], 'I.1.1.', 'đề mục cấp 3 ngay sau cấp 1 lấy số bắt đầu của cấp bị bỏ ' + n2.join(' '));
};
