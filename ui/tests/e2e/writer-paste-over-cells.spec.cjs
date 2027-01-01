/* 28/12/2026 (W134, W135) – Kéo bôi đen trong một cột chỉ tô đúng các ô của cột đó, kể cả LÚC ĐANG KÉO; chép cột/hàng/chữ rồi dán vào ô đã có
   dữ liệu thì dữ liệu cũ được thay, không ghép chung; Hoàn tác một bước. */
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden]) ';
  await page.context().grantPermissions(['clipboard-read', 'clipboard-write']).catch(() => undefined);
  await page.goto(baseURL + '#writer'); await page.waitForSelector(H + '.body-ed');
  const reset = async () => {
    await page.evaluate((H) => {
      const ed = document.querySelector(H + '.body-ed'), rows = [1, 2, 3, 4].map((r) => '<tr>' + [1, 2, 3, 4].map((c) => `<td style="border:1px solid #000"><p>r${r}c${c}</p></td>`).join('') + '</tr>').join('');
      ed.innerHTML = `<p>Đầu.</p><table style="width:100%"><tbody>${rows}</tbody></table><p>Cuối.</p>`; ed.dispatchEvent(new Event('input', { bubbles: true }));
    }, H);
    await page.click(H + '.body-ed > p'); await W.settle(page, 250);
  };
  const td = (r, c) => page.locator(`${H}.body-ed table`).first().locator(`tr:nth-child(${r}) > td:nth-child(${c})`);
  const mid = async (l) => { const b = await l.boundingBox(); return [b.x + b.width / 2, b.y + b.height / 2]; };
  const press = async (a, b) => { await page.mouse.move(...await mid(a)); await page.mouse.down(); await page.mouse.move(...await mid(b), { steps: 6 }); await page.waitForTimeout(80); };
  const drag = async (a, b) => { await press(a, b); await page.mouse.up(); await page.waitForTimeout(80); };
  const grid = () => page.evaluate((H) => [...document.querySelectorAll(H + '.body-ed table')].map((t) => [...t.rows].map((r) => [...r.cells].map((c) => c.innerText.trim().replace(/\s+/g, ' ')).join('|')).join(' ')).join(' ### '), H);
  const paste = async (html, text) => { await page.evaluate(([html, text]) => { const d = new DataTransfer(); if (html) d.setData('text/html', html); d.setData('text/plain', text); const n = getSelection().anchorNode; (n.nodeType === 1 ? n : n.parentElement).dispatchEvent(new ClipboardEvent('paste', { clipboardData: d, bubbles: true, cancelable: true })); }, [html, text]); await page.waitForTimeout(150); };
  const excel = (rows) => `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta name=ProgId content=Excel.Sheet></head><body><table>${rows.map((r) => '<tr>' + r.map((c) => `<td>${c}</td>`).join('') + '</tr>').join('')}</table></body></html>`;
  const word = (rows) => `<html xmlns:w="urn:schemas-microsoft-com:office:word"><head><meta name=ProgId content=Word.Document></head><body><table class=MsoTableGrid>${rows.map((r) => '<tr>' + r.map((c) => `<td><p class=MsoNormal>${c}</p></td>`).join('') + '</tr>').join('')}</table></body></html>`;
  const col3 = (v) => [1, 2, 3, 4].map((r) => `r${r}c1|r${r}c2|${v[r - 1]}|r${r}c4`).join(' ');

  step('đang kéo từ hàng 1 xuống hàng 4 của cột 2: chỉ 4 ô của cột 2 được tô, không dải nào ở ô khác');
  await reset(); await press(td(1, 2), td(4, 2));
  const s = await page.evaluate((H) => ({ on: [...document.querySelectorAll(H + '.tsel')].map((c) => c.innerText.trim()), bands: document.querySelectorAll(H + '.sel-bands > i').length, rows: document.querySelectorAll(H + '[data-rsel]').length }), H);
  await page.mouse.up();
  expect.deepEqual(s, { on: ['r1c2', 'r2c2', 'r3c2', 'r4c2'], bands: 0, rows: 0 });

  step('chép cột 1, dán vào cột 3 đang chọn; chép hàng 1, dán vào hàng 3 đang chọn');
  await reset(); await drag(td(1, 1), td(4, 1)); await page.keyboard.press('ControlOrMeta+c'); await drag(td(1, 3), td(4, 3)); await page.keyboard.press('ControlOrMeta+v'); await page.waitForTimeout(200);
  expect.equal(await grid(), col3(['r1c1', 'r2c1', 'r3c1', 'r4c1']));
  await reset(); await drag(td(1, 1), td(1, 4)); await page.keyboard.press('ControlOrMeta+c'); await drag(td(3, 1), td(3, 4)); await page.keyboard.press('ControlOrMeta+v'); await page.waitForTimeout(200);
  expect.equal((await grid()).split(' ')[2], 'r1c1|r1c2|r1c3|r1c4');

  for (const [name, mk] of [['Excel', excel], ['Word', word]]) {
    step(`cột, hàng chép từ ${name}: chỉ đặt con trỏ vào ô có dữ liệu cũng thay từng ô, không dồn vào một ô`);
    await reset(); await td(1, 3).click(); await paste(mk([['x1'], ['x2'], ['x3'], ['x4']]), 'x1\nx2\nx3\nx4');
    expect.equal(await grid(), col3(['x1', 'x2', 'x3', 'x4']));
    await reset(); await td(3, 1).click(); await paste(mk([['x1', 'x2', 'x3', 'x4']]), 'x1\tx2\tx3\tx4');
    expect.equal((await grid()).split(' ')[2], 'x1|x2|x3|x4');
    await reset(); await drag(td(1, 3), td(4, 3)); await paste(mk([['x1']]), 'x1');
    expect.equal(await grid(), col3(['x1', 'x1', 'x1', 'x1']), 'một ô dán vào cả cột');
  }
  step('chữ thường, chữ có định dạng, bốn dòng chữ dán vào cột đang chọn; Hoàn tác một bước');
  await reset(); await drag(td(1, 3), td(4, 3)); await paste('', 'chữ'); expect.equal(await grid(), col3(['chữ', 'chữ', 'chữ', 'chữ']));
  await reset(); await drag(td(1, 3), td(4, 3)); await paste('', 'a\nb\nc\nd'); expect.equal(await grid(), col3(['a', 'b', 'c', 'd']));
  await reset(); await drag(td(1, 3), td(4, 3)); await paste('<p>chữ <b>đậm</b></p>', 'chữ đậm'); expect.equal(await grid(), col3(Array(4).fill('chữ đậm')));
  await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(300);
  expect.equal(await grid(), col3(['r1c3', 'r2c3', 'r3c3', 'r4c3']), 'Hoàn tác một bước');
};
