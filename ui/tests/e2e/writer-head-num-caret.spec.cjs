/* Góp ý 10:27 19/12/2026: đề mục đánh số (I., II., III.) – Enter rồi chọn Heading tiếp: đề mục rỗng, con trỏ phải nháy SAU số
   như Word (trước đây nháy ở đầu số; bấm chuột sau số cũng không vào được). Số của đoạn rỗng thả nổi → dòng chữ bắt đầu sau số. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL);
  await page.click('button.launch.launch-writer');
  await page.waitForSelector('.body-ed');
  await page.waitForTimeout(500);
  const H = '.doc-host:not([hidden])';
  await page.click(`${H} .body-ed`);
  step('Hai đề mục cấp 1, bật I. – I.1. – I.1.1., Enter → Heading 1 rỗng');
  await page.keyboard.press('ControlOrMeta+Alt+1'); await page.keyboard.type('AAAA'); await page.keyboard.press('Enter');
  await page.keyboard.press('ControlOrMeta+Alt+1'); await page.keyboard.type('BBBB');
  await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`);
  await page.click(`${H} .ribbon button[title^="Danh sách nhiều cấp"]`);
  await page.click('.pop-menu button:has-text("I. – I.1. – I.1.1.")');
  await page.click(`${H} .body-ed h1:nth-of-type(2)`); await page.keyboard.press('End');
  await page.keyboard.press('Enter'); await page.keyboard.press('ControlOrMeta+Alt+1');
  await page.waitForTimeout(600);
  const h3 = `${H} .body-ed h1:nth-of-type(3)`;
  const st = await page.$eval(h3, (h) => [h.dataset.hn, h.hasAttribute('data-blank'), getComputedStyle(h, '::before').float]);
  expect.deepEqual(st, ['III.', true, 'left'], 'đề mục rỗng: số III., thả nổi');
  await page.screenshot({ path: require('node:path').join(__dirname, '..', 'out', 'e2e', 'head-num-caret.png') });
  step('Gõ chữ → chữ sau số, số không còn thả nổi');
  await page.keyboard.type('CCCC');
  await page.waitForTimeout(400);
  const after = await page.$eval(h3, (h) => [h.textContent, h.hasAttribute('data-blank'), getComputedStyle(h, '::before').float]);
  expect.deepEqual(after, ['CCCC', false, 'none']);
  step('Xóa hết chữ, bấm chuột ngay sau số rồi gõ → chữ vào đề mục III.');
  for (let i = 0; i < 4; i++) await page.keyboard.press('Backspace');
  await page.waitForTimeout(400);
  const r = await page.$eval(h3, (h) => { const b = h.getBoundingClientRect(); return { x: b.left + 80, y: b.top + b.height / 2 }; });
  await page.mouse.click(r.x, r.y);
  await page.keyboard.type('DD');
  expect.equal(await page.$eval(h3, (h) => h.textContent), 'DD');
};
