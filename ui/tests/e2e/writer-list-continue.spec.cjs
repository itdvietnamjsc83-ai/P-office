/* Góp ý 11:06 18/12/2026: "a. aaa", đoạn thường, rồi bật lại đánh số "a." → Word đánh tiếp b, c, d (trước: lại a, b, c).
   Gặp đề mục ở giữa thì bắt đầu lại từ a như số đề mục. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL);
  await page.click('button.launch.launch-writer');
  await page.waitForSelector('.body-ed');
  await page.waitForTimeout(400);
  const H = '.doc-host:not([hidden])';
  const P = `${H} .body-ed > *`;
  await page.click(`${H} .body-ed`);
  for (const [i, t] of ['aaaa', 'đoạn thường', 'bbbb', 'cccc', 'Đề mục', 'dddd'].entries()) { if (i) await page.keyboard.press('Enter'); await page.keyboard.type(t); }
  await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`);
  const caret = async (sel) => {
    await page.evaluate((s) => { const el = [...document.querySelectorAll(s.q)].find((x) => x.textContent === s.t); const r = document.createRange(); r.selectNodeContents(el); const g = getSelection(); g.removeAllRanges(); g.addRange(r); }, sel);
  };
  const numA = async () => {
    await page.click(`${H} .ribbon button.rb-caret[title^="Danh sách đánh số"]`);
    await page.locator('.pop-menu .pm-item:has(.pm-cap:text-is("a. b. …"))').last().click();
    await page.waitForTimeout(300);
  };
  // số hiển thị = counter-reset var(--start) + thứ tự mục (counter() không đọc được qua getComputedStyle)
  const marks = () => page.$$eval(`${H} .body-ed li`, (ls) => ls.map((li) => { const ol = li.parentElement; const st = +(getComputedStyle(ol).getPropertyValue('--start') || 0); const i = [...ol.children].indexOf(li); return li.textContent + '=' + String.fromCharCode(97 + st + i) + '.'; }));
  step('Đánh số "a." cho dòng đầu');
  await caret({ q: '.doc-host:not([hidden]) .body-ed p', t: 'aaaa' });
  await numA();
  step('Đánh số "a." cho hai dòng sau đoạn thường → chạy tiếp b, c');
  await page.evaluate(() => { const ps = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed p')]; const a = ps.find((x) => x.textContent === 'bbbb'), b = ps.find((x) => x.textContent === 'cccc'); const r = document.createRange(); r.setStart(a.firstChild, 0); r.setEnd(b.firstChild, 2); const g = getSelection(); g.removeAllRanges(); g.addRange(r); });
  await numA();
  let m = await marks();
  expect.equal(m.join(' '), 'aaaa=a. bbbb=b. cccc=c.');
  step('Đề mục ở giữa → danh sách sau đề mục bắt đầu lại từ a');
  await caret({ q: '.doc-host:not([hidden]) .body-ed p', t: 'Đề mục' });
  await page.keyboard.press('Control+Alt+2');
  await page.waitForTimeout(200);
  await caret({ q: '.doc-host:not([hidden]) .body-ed p', t: 'dddd' });
  await numA();
  m = await marks();
  expect.equal(m.join(' '), 'aaaa=a. bbbb=b. cccc=c. dddd=a.');
  step('Enter cuối mục "aaaa" → dòng mới là đoạn thường (không tự đánh số)');
  await caret({ q: '.doc-host:not([hidden]) .body-ed li', t: 'aaaa' });
  await page.evaluate(() => { const g = getSelection(); g.collapseToEnd(); });
  await page.keyboard.press('Enter');
  await page.keyboard.type('a2');
  await page.waitForTimeout(400);
  const tagOf = (t) => page.evaluate((t) => [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed p, .doc-host:not([hidden]) .body-ed li')].find((x) => x.textContent === t)?.tagName, t);
  expect.equal(await tagOf('a2'), 'P');
  m = await marks();
  expect.equal(m.join(' '), 'aaaa=a. bbbb=b. cccc=c. dddd=a.');
  step('Bấm Đánh số ở dòng đó → số chạy tiếp, danh sách dưới tự đổi số');
  await caret({ q: '.doc-host:not([hidden]) .body-ed p', t: 'a2' });
  await numA();
  m = await marks();
  expect.equal(m.join(' '), 'aaaa=a. a2=b. bbbb=c. cccc=d. dddd=a.');
  step('Chuột phải mục "cccc" › Đánh số lại từ đầu → cccc = a.');
  await page.click(`${H} .body-ed li:text-is("cccc")`, { button: 'right' });
  await page.click('.pop-menu button:has-text("Đánh số lại từ đầu")');
  await page.waitForTimeout(300);
  m = await marks();
  expect.equal(m.join(' '), 'aaaa=a. a2=b. bbbb=c. cccc=a. dddd=a.');
  step('Chuột phải mục "dddd" (sau đề mục) › Tiếp tục đánh số → dddd = b.');
  await page.click(`${H} .body-ed li:text-is("dddd")`, { button: 'right' });
  await page.click('.pop-menu button:has-text("Tiếp tục đánh số")');
  await page.waitForTimeout(300);
  m = await marks();
  expect.equal(m.join(' '), 'aaaa=a. a2=b. bbbb=c. cccc=a. dddd=b.');
  step('Enter giữa danh sách (sau "a2") → đoạn thường chen giữa, mục dưới vẫn đánh tiếp');
  await caret({ q: '.doc-host:not([hidden]) .body-ed li', t: 'a2' });
  await page.evaluate(() => getSelection().collapseToEnd());
  await page.keyboard.press('Enter');
  await page.keyboard.type('chen');
  await page.waitForTimeout(400);
  expect.equal(await tagOf('chen'), 'P');
  m = await marks();
  expect.equal(m.join(' '), 'aaaa=a. a2=b. bbbb=c. cccc=a. dddd=b.');
};
