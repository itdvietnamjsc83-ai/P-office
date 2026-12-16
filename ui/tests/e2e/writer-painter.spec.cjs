/* Chép định dạng như Word: chép đánh số, đề mục, thụt lề, định dạng chữ; bấm lại / Esc / phím bất kỳ để tắt; bấm đúp = hàng loạt */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<ol data-nf="dec"><li>Mục một</li><li id="src-li">Mục hai</li></ol>'
      + '<p id="t1">Đoạn đích một</p>'
      + '<h2 id="src-h">Đề mục mẫu</h2>'
      + '<p id="src-ind" style="margin-left: 36pt; text-indent: -18pt; line-height: 2">Đoạn thụt lề mẫu</p>'
      + '<p id="t2">Đoạn đích hai</p><p id="t3">Đoạn đích ba</p><p id="t4">Đoạn đích bốn</p>'
      + '<p id="src-c"><b><span style="color: rgb(255, 0, 0); font-size: 16pt;">Chữ đỏ đậm</span></b> thường</p>'
      + '<p id="t5">Chữ đích năm</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  const painter = '.ribbon button:has-text("Chép định dạng")';
  const on = () => page.$eval('.doc', (d) => d.classList.contains('painting'));
  const clickText = async (sel) => { await page.locator(sel).first().scrollIntoViewIfNeeded(); const b = await page.locator(sel).first().boundingBox(); await page.mouse.click(b.x + 20, b.y + b.height / 2); };

  step('chép đánh số: con trỏ trong mục danh sách → bấm vào đoạn thường → đoạn nhập vào danh sách');
  await clickText('#src-li');
  await page.click(painter);
  expect.ok(await on(), 'chưa bật chép định dạng');
  await clickText('#t1');
  await page.waitForFunction(() => document.querySelectorAll('.body-ed ol > li').length === 3);
  expect.equal(await page.$eval('.body-ed ol > li:nth-child(3)', (e) => e.textContent), 'Đoạn đích một');
  expect.ok(!(await on()), 'bấm một lần phải tự tắt sau khi áp dụng');

  step('chép đề mục (Heading 2) sang đoạn thường');
  await clickText('#src-h');
  await page.click(painter);
  await clickText('#t2');
  await page.waitForSelector('.body-ed h2:has-text("Đoạn đích hai")');

  step('chép thụt lề + giãn dòng');
  await clickText('#src-ind');
  await page.click(painter);
  await clickText('#t3');
  await page.waitForFunction(() => document.querySelector('#t3')?.style.marginLeft === '36pt');
  const st = await page.$eval('.body-ed p:has-text("Đoạn đích ba")', (e) => [e.style.marginLeft, e.style.textIndent, e.style.lineHeight]);
  expect.deepEqual(st, ['36pt', '-18pt', '2']);

  step('bấm lại nút để tắt; Esc để tắt; phím bất kỳ để tắt');
  await clickText('#t4');
  await page.click(painter);
  expect.ok(await on());
  await page.waitForTimeout(600);
  await page.click(painter);
  expect.ok(!(await on()), 'bấm lại nút chưa tắt');
  await page.click(painter);
  expect.ok(await on());
  await page.keyboard.press('Escape');
  expect.ok(!(await on()), 'Esc chưa tắt');
  await page.click(painter);
  await page.keyboard.press('ArrowRight');
  expect.ok(!(await on()), 'phím bất kỳ chưa tắt');
  expect.ok(await page.$('.body-ed p#t4'), 'đoạn t4 không được đổi khi tắt');

  step('chép định dạng chữ sang chữ được bôi đen');
  const w = page.locator('#src-c b span');
  await w.scrollIntoViewIfNeeded();
  const bb = await w.boundingBox();
  await page.mouse.click(bb.x + 8, bb.y + bb.height / 2);
  await page.click(painter);
  await page.locator('#t5').dblclick(); // bôi đen một từ
  await page.waitForFunction(() => !document.querySelector('.doc')?.classList.contains('painting'));
  const fmt = await page.evaluate(() => {
    const p = document.querySelector('#t5');
    const span = Array.from(p.querySelectorAll('span')).find((s) => s.style.color);
    const cs = span && getComputedStyle(span);
    return cs ? [cs.color, cs.fontWeight, span.style.fontSize] : null;
  });
  expect.ok(fmt && fmt[0] === 'rgb(255, 0, 0)' && +fmt[1] >= 600 && fmt[2] === '16pt', 'định dạng chữ: ' + JSON.stringify(fmt));

  step('bấm đúp = chép hàng loạt: áp dụng nhiều lần đến khi nhấn Esc');
  await clickText('#src-h');
  await page.dblclick(painter);
  expect.ok(await on());
  await clickText('#t4');
  await page.waitForSelector('.body-ed h2:has-text("Đoạn đích bốn")');
  expect.ok(await on(), 'chế độ hàng loạt phải còn bật');
  await clickText('.body-ed ol > li:nth-child(1)');
  await page.waitForSelector('.body-ed h2:has-text("Mục một")');
  await page.keyboard.press('Escape');
  expect.ok(!(await on()));
  expect.equal(await page.$$eval('.body-ed ol > li', (l) => l.length), 2, 'mục còn lại của danh sách');
};
