/* 28/12/2026 (W136, W137) – Hộp Đoạn văn, Phông chữ trên vùng chọn có nhiều định dạng khác nhau: chỉ đổi mục người dùng vừa sửa, mục khác của từng
   đoạn giữ nguyên. Hoàn tác, Làm lại: trang đang xem đứng yên, không nhảy về đầu tài liệu. */
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden]) ';
  await page.goto(baseURL + '#writer'); await page.waitForSelector(H + '.body-ed');
  await page.evaluate((H) => {
    const ed = document.querySelector(H + '.body-ed'), txt = (i) => `<p>Đoạn ${i}. ${'Nội dung dài để tài liệu có nhiều trang. '.repeat(8)}</p>`;
    const c = (h) => `<td style="border:1px solid #000">${h}</td>`;
    const tb = `<table id="t1" style="width:100%"><tbody><tr>${c('<p style="text-align:center"><b>Nội dung kiểm tra</b></p>')}${c('<p style="text-align:center">Kết quả</p>')}</tr>`
      + `<tr>${c('<p style="text-align:left"><b>1. Thủ tục</b></p>')}${c('<p style="text-align:center">X</p>')}</tr><tr>${c('<ul style="list-style-type:disc"><li style="text-align:left"><span style="color:#ff0000">Chỉ dẫn</span></li></ul>')}${c('<p style="text-align:right;margin-left:1cm;margin-top:9pt">5</p>')}</tr></tbody></table>`;
    ed.innerHTML = Array.from({ length: 60 }, (_, i) => txt(i)).join('') + tb + Array.from({ length: 40 }, (_, i) => txt(i + 60)).join('');
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  }, H);
  await W.settle(page, 1500);
  const read = () => page.evaluate((H) => [...document.querySelectorAll(H + '#t1 p,' + H + '#t1 li')].map((b) => { const c = getComputedStyle(b); return { al: c.textAlign, ml: c.marginLeft, ti: c.textIndent, mt: b.dataset.push === undefined ? c.marginTop : b.dataset.omt, x: b.style.getPropertyValue('--nh') }; }), H);
  const lhs = () => page.evaluate((H) => [...document.querySelectorAll(H + '#t1 p,' + H + '#t1 li')].map((b) => b.style.lineHeight), H);
  const top = () => page.evaluate((H) => Math.round(document.querySelector(H + '.writer-scroll').scrollTop), H);
  const show = async () => { await page.evaluate((H) => document.querySelector(H + '#t1').scrollIntoView({ block: 'center' }), H); await page.waitForTimeout(200); };
  const mid = async (sel) => { const b = await page.locator(H + sel).first().boundingBox(); return [b.x + b.width / 2, b.y + b.height / 2]; };
  const selAll = async () => { await page.mouse.move(...await mid('#t1 tr:first-child td:first-child')); await page.mouse.down(); await page.mouse.move(...await mid('#t1 tr:last-child td:last-child'), { steps: 6 }); await page.mouse.up(); await page.waitForTimeout(120); };
  const dlg = page.locator('[role=dialog]').last();
  const pick = async (label, opt) => { await dlg.locator('label.field', { hasText: label }).locator('.vsel').click(); await page.locator('.menu .menu-item, [role=menuitem], [role=menuitemradio], [role=menuitemcheckbox]').filter({ hasText: opt }).last().click(); };

  step('đặt con trỏ ở đoạn đầu, gõ chữ, rồi cuộn tới bảng ở trang khác và chọn cả bảng');
  await page.evaluate((H) => { document.querySelector(H + '.writer-scroll').scrollTop = 0; }, H); await page.click(H + '.body-ed > p'); await page.keyboard.type('a '); await W.settle(page, 1200);
  await show(); const y0 = await top(); expect.ok(y0 > 2000, 'bảng ở xa đầu tài liệu: ' + y0);
  await selAll(); const b0 = await read(), l0 = await lhs();

  step('hộp Đoạn văn: căn lề khác nhau thì để trống; chỉ đổi Giãn dòng thì căn lề, thụt lề, khoảng cách từng đoạn giữ nguyên');
  await page.locator('.rb-launch[title="Mở hộp thoại Đoạn văn"]').first().click();
  await page.waitForSelector('.pd-prev');
  expect.equal(await dlg.locator('label.field', { hasText: 'Căn lề' }).locator('.vsel-lab').innerText(), '');
  await pick('Giãn dòng', 'Hai dòng'); await dlg.getByRole('button', { name: 'OK', exact: true }).click(); await W.settle(page, 900);
  expect.deepEqual(await read(), b0); const l1 = await lhs(); expect.ok(l1.every((x) => x === l1[0] && x), 'giãn dòng đặt cho mọi đoạn: ' + l1);

  step('Hoàn tác, Làm lại lệnh của hộp Đoạn văn: trang đứng yên');
  const y1 = await top(); await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 900);
  expect.deepEqual([await lhs(), await read()], [l0, b0]); expect.ok(Math.abs(await top() - y1) <= 2, `hoàn tác: ${y1} → ${await top()}`);
  await page.keyboard.press('ControlOrMeta+y'); await W.settle(page, 900); expect.ok(Math.abs(await top() - y1) <= 2, `làm lại: ${y1} → ${await top()}`);
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 900);

  step('các nút trên thanh công cụ (Đậm, Căn giữa) trên đoạn ở giữa tài liệu: hoàn tác từng lệnh, trang đứng yên');
  await page.evaluate((H) => { document.querySelectorAll(H + '.body-ed > p')[80].scrollIntoView({ block: 'center' }); }, H); await page.waitForTimeout(200);
  await page.locator(H + '.body-ed > p').nth(80).click({ clickCount: 3 }); await page.waitForTimeout(120); const y2 = await top();
  for (const k of ['b', 'e']) { await page.keyboard.press('ControlOrMeta+' + k); await W.settle(page, 500); }
  for (const k of ['z', 'z']) { await page.keyboard.press('ControlOrMeta+' + k); await W.settle(page, 700); expect.ok(Math.abs(await top() - y2) <= 2, `${y2} → ${await top()}`); }

  step('chọn cả tài liệu rồi đổi định dạng: hoàn tác vẫn ở trang đang xem');
  await page.keyboard.press('ControlOrMeta+a'); await page.waitForTimeout(150); const y3 = await top(); await page.keyboard.press('ControlOrMeta+i'); await W.settle(page, 1500); const y4 = await top();
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 1500); expect.ok(Math.abs(await top() - y4) <= 2 || Math.abs(await top() - y3) <= 2, `${y3}, ${y4} → ${await top()}`);

  step('sửa ở một chỗ rồi cuộn đi xa: hoàn tác đưa chỗ vừa sửa vào khung nhìn');
  await show(); await page.click(H + '#t1 tr:nth-child(2) td:nth-child(2) p'); await page.keyboard.type('Y'); await W.settle(page, 1200);
  await page.evaluate((H) => { document.querySelector(H + '.writer-scroll').scrollTop = 0; }, H); await page.waitForTimeout(200); await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 900);
  const vis = await page.evaluate((H) => { const t = document.querySelector(H + '#t1 tr:nth-child(2)').getBoundingClientRect(), s = document.querySelector(H + '.writer-scroll').getBoundingClientRect(); return t.bottom > s.top && t.top < s.bottom; }, H);
  expect.equal(vis, true);

  step('gõ số vào ô Sau của hộp Đoạn văn: mọi ô đang chọn đều nhận, phần khác giữ nguyên');
  await show(); await selAll(); const b2 = await read(); await page.locator('.rb-launch[title="Mở hộp thoại Đoạn văn"]').first().click(); await page.waitForSelector('.pd-prev');
  await dlg.locator('label.field', { hasText: 'Sau (pt)' }).locator('input').fill('4'); await dlg.getByRole('button', { name: 'OK', exact: true }).click(); await W.settle(page, 700);
  expect.deepEqual(await read(), b2);
  expect.deepEqual(await page.evaluate((H) => [...document.querySelectorAll(H + '#t1 p,' + H + '#t1 li')].map((b) => b.style.marginBottom), H), Array(6).fill('4pt'));

  step('hộp Phông chữ: chỉ đổi cỡ thì màu, đậm của từng chữ giữ nguyên');
  await selAll(); await page.keyboard.press('ControlOrMeta+d'); await page.waitForSelector('.fd-prev'); await dlg.locator('.fd-col.sm input').fill('15'); await dlg.getByRole('button', { name: 'OK', exact: true }).click(); await W.settle(page, 700);
  const f = await page.evaluate((H) => { const q = (x) => { const w = document.createTreeWalker([...document.querySelectorAll(H + '#t1 td')][x], NodeFilter.SHOW_TEXT); let n; while ((n = w.nextNode()) && !n.data.trim()); const c = getComputedStyle(n.parentElement); return [c.fontSize, +c.fontWeight >= 600, c.color]; }; return [q(0), q(1), q(4)]; }, H);
  expect.deepEqual(f, [['20px', true, 'rgb(0, 0, 0)'], ['20px', false, 'rgb(0, 0, 0)'], ['20px', false, 'rgb(255, 0, 0)']]);
};
