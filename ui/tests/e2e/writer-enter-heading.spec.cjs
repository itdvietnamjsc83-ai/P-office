/* Góp ý 10:39 18/12/2026: chọn Heading, gõ, Enter → dòng mới không đặt được Heading tiếp, chữ gõ đè lên vạch ranh giới.
   Nguyên nhân: trình duyệt tạo <div> sau đề mục thay vì đoạn văn. Như Word: Enter luôn tạo đoạn mới (Normal sau đề mục),
   đoạn đó đặt Heading khác được ngay và chữ nằm đúng chỗ (vạch ranh giới dưới chân chữ, không cắt qua chữ). */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL);
  await page.click('button.launch.launch-writer');
  await page.waitForSelector('.body-ed');
  await page.waitForTimeout(500);
  const H = '.doc-host:not([hidden])';
  await page.click(`${H} .body-ed`);
  step('Heading 1 → gõ → Enter → gõ hai đoạn → Enter → Heading 2 → gõ → Enter → gõ');
  await page.keyboard.press('ControlOrMeta+Alt+1');
  await page.keyboard.type('Mục lớn');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Đoạn một'); await page.keyboard.press('Enter');
  await page.keyboard.type('Đoạn hai'); await page.keyboard.press('Enter');
  await page.keyboard.press('ControlOrMeta+Alt+2');
  await page.keyboard.type('Mục nhỏ'); await page.keyboard.press('Enter');
  await page.keyboard.type('Đoạn ba');
  await page.waitForTimeout(600);
  const blocks = await page.$$eval(`${H} .body-ed > *`, (els) => els.map((e) => e.tagName.toLowerCase() + ':' + e.textContent));
  expect.deepEqual(blocks, ['h1:Mục lớn', 'p:Đoạn một', 'p:Đoạn hai', 'h2:Mục nhỏ', 'p:Đoạn ba']);
  step('Không có vạch ranh giới cắt qua chữ của đoạn nào');
  const cut = await page.evaluate(() => {
    const ls = [...document.querySelectorAll('.doc-host:not([hidden]) .bnd-ovl > i')].map((i) => i.getBoundingClientRect().top);
    return [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed > *')].filter((b) => { const r = b.getBoundingClientRect(); return ls.some((y) => y > r.top + 2 && y < r.bottom - 2); }).map((b) => b.textContent);
  });
  expect.deepEqual(cut, []);
};
