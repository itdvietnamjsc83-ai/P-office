/* Giữ các góp ý của Sheet không bị hỏng lại (27/12/2026): S7 ô đã tô màu khi được chọn phải sẫm hơn; S11 Alt+Enter xuống dòng trong ô;
   S12 phông và cỡ mặc định 11; S26 phím đi nhanh Ctrl+Home/End, Ctrl+mũi tên; W71 tiêu đề hàng cột đen; chuột phải tác động đúng ô được bấm. */
const H = '.doc-host:not([hidden])';
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#sheet'); await page.waitForSelector(`${H} .cells td`);
  await page.click(`${H} .sheet-tabs .add`); await page.waitForTimeout(300);
  const td = (a) => `${H} td[data-a="${a}"]`;
  const cur = () => page.$eval(`${H} .cells td.focus`, (e) => e.dataset.a);
  const type = async (a, t) => { await page.click(td(a)); await page.keyboard.type(t); await page.keyboard.press('Enter'); };

  step('S12: trang tính mới dùng cỡ 11 như Excel');
  await type('B2', 'Đơn vị'); await page.click(td('B2'));
  expect.equal(await page.$$eval(`${H} .ribbon select, ${H} .ribbon input`, (l) => l.filter((e) => /^Cỡ/.test(e.getAttribute('aria-label') || e.title || ''))[0]?.value), '11');

  step('S11: Alt+Enter xuống dòng trong ô, hàng cao lên, Enter kết thúc nhập');
  const h0 = await page.$eval(td('C4'), (e) => e.getBoundingClientRect().height);
  await page.click(td('C4')); await page.keyboard.type('dòng một'); await page.keyboard.press('Alt+Enter'); await page.keyboard.type('dòng hai'); await page.keyboard.press('Enter'); await page.waitForTimeout(150);
  expect.match(await page.$eval(td('C4'), (e) => e.innerText), /dòng một\s*\n\s*dòng hai/);
  expect.ok((await page.$eval(td('C4'), (e) => e.getBoundingClientRect().height)) > h0 * 1.35, 'hàng tự cao theo hai dòng');
  expect.equal(await cur(), 'C5');

  step('S26: Ctrl+mũi tên tới mép vùng dữ liệu, Ctrl+Home về A1, Ctrl+End tới ô cuối có dữ liệu, Ctrl+Shift+End chọn tới cuối');
  for (let i = 6; i <= 10; i++) await type('B' + i, String(i));
  await type('E12', 'cuối');
  const go = async (a, ...k) => { await page.click(td(a)); for (const x of k) await page.keyboard.press(x); await page.waitForTimeout(80); return cur(); };
  expect.equal(await go('B6', 'ControlOrMeta+ArrowDown'), 'B10'); expect.equal(await go('B10', 'ControlOrMeta+ArrowUp'), 'B6');
  expect.equal(await go('E12', 'ControlOrMeta+Home'), 'A1'); expect.equal(await go('A1', 'ControlOrMeta+End'), 'E12');
  await go('D11', 'ControlOrMeta+Shift+End'); expect.equal(await page.locator(`${H} .cells td.sel`).count(), 4, 'D11:E12');

  step('S7: ô đã tô nền nằm trong vùng chọn hiện sẫm hơn ô cùng màu không được chọn');
  await page.click(td('B6')); await page.click(td('B10'), { modifiers: ['Shift'] });
  await page.locator(`${H} .ribbon button[title^="Màu tô"], ${H} .ribbon button[title^="Tô màu"], ${H} .ribbon button[title^="Màu nền"]`).first().click(); await page.waitForTimeout(150);
  await page.click(td('B6')); await page.click(td('B8'), { modifiers: ['Shift'] }); await page.waitForTimeout(100);
  const veil = (a) => page.$eval(td(a), (e) => [e.style.backgroundColor || e.style.background, getComputedStyle(e, '::before').content !== 'none' ? getComputedStyle(e, '::before').backgroundColor : '']);
  const s = await veil('B7'), o = await veil('B9');
  expect.ok(s[0] && s[0] === o[0], `hai ô cùng được tô ${s} ${o}`); expect.ok(/rgba\(.*0\.[1-9]/.test(s[1]), 'ô được chọn có lớp sẫm: ' + s[1]); expect.ok(!/0\.[1-9]/.test(o[1]), 'ô không chọn giữ màu gốc');

  step('Chuột phải lên ô ngoài vùng chọn thì lệnh áp cho đúng ô được bấm; trong vùng chọn thì giữ vùng');
  await page.click(td('B7'), { button: 'right' }); expect.equal(await page.locator(`${H} .cells td.sel`).count(), 3); await page.keyboard.press('Escape');
  await page.click(td('E12'), { button: 'right' }); expect.equal(await cur(), 'E12'); expect.equal(await page.locator(`${H} .cells td.sel`).count(), 1); await page.keyboard.press('Escape');

  step('Tiêu đề hàng, cột chữ đen');
  expect.deepEqual(await page.$$eval(`${H} .cells th:not(.hl):not(.corner)`, (l) => [...new Set(l.slice(0, 40).map((e) => getComputedStyle(e).color))]), ['rgb(0, 0, 0)']);
};
