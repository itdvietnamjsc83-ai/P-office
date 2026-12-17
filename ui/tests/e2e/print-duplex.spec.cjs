/* In hai mặt (góp ý chạy thử 1.0.0): trang có số 1 luôn in ở mặt trước tờ mới – tự chèn trang trắng sau trang bìa;
   phạm vi tùy chỉnh, chỉ trang lẻ, nhiều trang/tờ, in hai mặt thủ công (hai lượt), số bản theo bộ. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, browser, baseURL, expect, step, out }) => {
  const pick = async (aria, label) => {
    await page.click(`.print-opts .vsel[aria-label="${aria}"]`);
    await page.click(`.pop-menu .pm-item:has-text("${label}")`);
  };
  const doPrint = async () => {
    await page.evaluate(() => { window.__poPrint = undefined; });
    await page.click('.print-page .big-print');
    await page.waitForFunction(() => !!window.__poPrint);
    return page.evaluate(() => window.__poPrint);
  };
  const pdfPages = async (html, file) => {
    const ctx = await browser.newContext(); const p = await ctx.newPage();
    await p.setContent(html, { waitUntil: 'load' });
    const path = join(out, file);
    await p.pdf({ path, preferCSSPageSize: true, printBackground: true });
    await ctx.close();
    return { n: +(/Pages:\s+(\d+)/.exec(execFileSync('pdfinfo', [path]).toString())?.[1] ?? 0), text: execFileSync('pdftotext', ['-layout', path, '-']).toString() };
  };
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.writer-scroll .body-sec > .sheet');
  const body = await page.$$eval('.writer-scroll .body-sec > .sheet', (s) => s.length);
  const hasCover = await page.$('.writer-scroll .page.cover');
  expect.ok(hasCover && body >= 2, 'mẫu có trang bìa và nhiều trang nội dung');

  step('Tệp › In › Mặt in: In hai mặt – lật cạnh dài → tờ 1: bìa + trang trắng tự chèn, trang số 1 ở mặt trước tờ 2');
  await page.keyboard.press('ControlOrMeta+p');
  await page.waitForSelector('.print-page .print-opts');
  await pick('In một mặt hay hai mặt', 'lật theo cạnh dài');
  await page.waitForSelector('.pp-side.blank');
  const caps = await page.$$eval('.pp-side figcaption', (f) => f.map((x) => x.textContent));
  expect.match(caps[0], /Tờ 1 · mặt trước · Trang bìa/);
  expect.match(caps[1], /Tờ 1 · mặt sau · Trang trắng tự chèn/);
  expect.match(caps[2], /Tờ 2 · mặt trước · Trang 1$/);
  expect.match(await page.$eval('.pp-aligned', (e) => e.textContent), /Đã tự chèn 1 trang trắng/);
  await page.screenshot({ path: join(out, 'print-duplex.png') });
  const j = await doPrint();
  const total = 1 + 1 + body + ((1 + 1 + body) % 2);
  expect.equal(j.pages, total);
  const pdf = await pdfPages(j.html, 'print-duplex.pdf');
  expect.equal(pdf.n, total);

  step('Phạm vi tùy chỉnh "2-3" + 2 trang/tờ → một tờ ngang');
  await page.keyboard.press('ControlOrMeta+p');
  await page.waitForSelector('.print-page .print-opts');
  await pick('In một mặt hay hai mặt', 'In một mặt');
  await page.fill('.print-opts input[placeholder^="vd"]', '2-3');
  await pick('Số trang trên một tờ', '2 trang/tờ');
  await page.waitForFunction(() => /2 trang → 1 tờ/.test(document.querySelector('.pp-sum')?.textContent || ''));
  const j2 = await doPrint();
  expect.equal(j2.pages, 1);
  expect.ok(j2.wMm > j2.hMm, 'tờ xoay ngang khi in 2 trang/tờ: ' + j2.wMm + 'x' + j2.hMm);
  expect.equal((j2.html.match(/class="po-cell"/g) || []).length, 2);

  step('Phạm vi sai → báo lỗi, không in');
  await page.keyboard.press('ControlOrMeta+p');
  await page.waitForSelector('.print-page .print-opts');
  await page.fill('.print-opts input[placeholder^="vd"]', '99');
  await page.waitForSelector('.pp-err:has-text("Không có trang")');
  await pick('Số trang trên một tờ', '1 trang/tờ');

  step('In hai mặt thủ công, 2 bản theo bộ: lượt 1 mặt trước, hỏi lật giấy, lượt 2 mặt sau');
  await pick('Phạm vi in', 'In tất cả các trang');
  await pick('In một mặt hay hai mặt', 'thủ công');
  await page.fill('.print-opts input[type="number"]', '2');
  await page.evaluate(() => { window.__poPrint = undefined; });
  await page.click('.print-page .big-print');
  await page.waitForSelector('.dlg:has-text("In mặt sau")');
  const front = await page.evaluate(() => window.__poPrint);
  expect.equal(front.pages, total); // 2 bản × (tổng/2) mặt trước
  await page.click('.dlg button:has-text("In mặt sau")');
  await page.waitForFunction((f) => window.__poPrint && window.__poPrint.html !== f, front.html);
  const back = await page.evaluate(() => window.__poPrint);
  expect.equal(back.pages, total);
};
