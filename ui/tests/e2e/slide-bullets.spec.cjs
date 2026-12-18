/* Dấu đầu dòng / Đánh số của Slide giống Writer (góp ý P9): nút tách đôi có thư viện, nút sáng khi đoạn có dấu/số,
   Bắt đầu từ số…, Đánh số lại từ 1, bấm nút lần nữa thì bỏ */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#slide');
  await page.waitForSelector('.slide-stage .slide');
  const st = '.slide-stage .slide';
  const bus = () => page.$$eval(`${st} [data-ph="body"] .rt-p`, (els) => els.map((e) => e.getAttribute('data-bu')));
  const selAll = () => page.evaluate((st) => { const h = document.querySelector(`${st} [data-ph="body"]`); const ed = h.querySelector(".rt") ?? h; ed.focus(); const r = document.createRange(); r.selectNodeContents(ed); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }, st);
  const pick = async (btn, cap) => {
    await page.click(`.ribbon button.rb-caret[title^="${btn}"]`);
    await page.locator(`.pop-menu .pm-item:has(.pm-cap:text-is("${cap}")), .pop-menu .pm-item:has-text("${cap}")`).first().click();
    await page.waitForTimeout(150);
  };
  const active = (t) => page.$eval(`.ribbon .rb-split:has(button[title^="${t}"])`, (e) => e.classList.contains('active'));
  await page.click('.thumbs .thumb >> nth=1'); await page.waitForTimeout(150);
  await selAll(); await page.waitForTimeout(100);
  step('thư viện đánh số: I. II. III.; nút Đánh số sáng');
  await pick('Đánh số', 'I. II. III.');
  const n = (await bus()).length;
  expect.equal(n >= 2, true);
  expect.deepEqual((await bus()).slice(0, 3), ['I.', 'II.', 'III.'].slice(0, Math.min(3, n)));
  expect.equal(await active('Đánh số'), true);
  expect.equal(await active('Dấu đầu dòng'), false);
  step('Bắt đầu từ số… 4 → IV. V. …');
  await selAll(); await page.waitForTimeout(80);
  await pick('Đánh số', 'Bắt đầu từ số…');
  await page.fill('.dlg input[type=number]', '4');
  await page.click('.dlg button.primary'); await page.waitForTimeout(200);
  expect.equal((await bus())[0], 'IV.');
  expect.equal((await bus())[1], 'V.');
  step('Đánh số lại từ 1');
  await selAll(); await page.waitForTimeout(80);
  await pick('Đánh số', 'Đánh số lại từ 1');
  expect.equal((await bus())[0], 'I.');
  step('thư viện dấu đầu dòng ➢; nút Dấu đầu dòng sáng; bấm nút lần nữa → bỏ dấu');
  await selAll(); await page.waitForTimeout(80);
  await pick('Dấu đầu dòng', '➢');
  expect.deepEqual(await bus(), Array(n).fill('➢'));
  expect.equal(await active('Dấu đầu dòng'), true);
  await selAll(); await page.waitForTimeout(80);
  await page.click('.ribbon .rb-split button[title^="Dấu đầu dòng"]:not(.rb-caret)'); await page.waitForTimeout(150);
  expect.deepEqual(await bus(), Array(n).fill(null));
  step('bấm Dấu đầu dòng lần nữa → dùng dấu chọn gần nhất (➢)');
  await selAll(); await page.waitForTimeout(80);
  await page.click('.ribbon .rb-split button[title^="Dấu đầu dòng"]:not(.rb-caret)'); await page.waitForTimeout(150);
  expect.deepEqual(await bus(), Array(n).fill('➢'));
};
