/* 31/12/2026 16:07 (S91): chuột phải vào ô, hàng, cột có hàng nút Tùy chọn dán (dán, giá trị, công thức, chuyển vị, định dạng, liên kết),
   dùng được cả với vùng ô chép từ Excel; Chèn ô đã chép đẩy ô cũ đi. */
module.exports = async ({ page, baseURL, expect, step }) => {
  if (page.context().browser().browserType().name() === 'chromium') await page.context().grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin }); // WebKit không có quyền này
  await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first(), fx = page.locator('textarea.fx-input:visible').last(), key = (k) => page.keyboard.press(k), nap = (n = 150) => page.waitForTimeout(n);
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); }, td = (a) => page.locator(`td[data-a="${a}"]`);
  const type = async (a, v) => { await go(a); await page.keyboard.type(v); await key('Enter'); }, raws = async (...l) => { const o = []; for (const a of l) { await go(a); o.push(await fx.inputValue()); } return o; };
  const css = (a, p) => td(a).evaluate((e, q) => getComputedStyle(e)[q], p), bar = async (n) => { await page.locator(`.pop-menu .pm-bar button[title="${n}"]`).click(); await nap(250); expect.equal(await page.locator('.pop-menu').count(), 0, 'chọn xong bảng lệnh đóng lại'); };
  const th = (n, row) => page.locator(row ? 'tbody th:visible' : 'thead th:visible').filter({ hasText: new RegExp(`^${n}$`) }).first();
  await key('Shift+F11'); await type('A1', '5'); await type('B1', '7'); await type('C1', '=A1*B1'); await go('C1'); await key('Control+b');
  step('Ô: Dán giá trị, Dán công thức, Dán định dạng, Chuyển vị, Dán liên kết từ hàng nút');
  await go('A1:C1'); await key('Control+c');
  const at = async (a, n) => { await go(a); await td(a).click({ button: 'right' }); await bar(n); };
  await at('A3', 'Dán giá trị'); expect.deepEqual(await raws('A3', 'C3'), ['5', '35']); expect.ok(+(await css('C3', 'fontWeight')) < 600, 'chỉ giá trị, không đậm');
  await at('A4', 'Dán công thức'); expect.deepEqual(await raws('C4'), ['=A4*B4']); expect.ok(+(await css('C4', 'fontWeight')) < 600);
  await at('A5', 'Dán định dạng'); expect.deepEqual(await raws('C5'), ['']); expect.ok(+(await css('C5', 'fontWeight')) >= 600);
  await at('E1', 'Chuyển vị (hàng ↔ cột)'); expect.deepEqual(await raws('E1', 'E2'), ['5', '7']);
  await at('A7', 'Dán liên kết'); expect.deepEqual(await raws('A7', 'C7'), ['=A1', '=C1']);
  step('Cả hàng, cả cột: chuột phải lên số hàng, tên cột cũng có Tùy chọn dán');
  await th('1', true).click(); await key('Control+c'); await th('10', true).click(); await th('10', true).click({ button: 'right' }); await bar('Dán giá trị'); expect.deepEqual(await raws('A10', 'C10', 'E10'), ['5', '35', '5']);
  await th('A').click(); await key('Control+c'); await th('H').click(); await th('H').click({ button: 'right' }); await bar('Dán giá trị'); expect.deepEqual(await raws('H1', 'H4', 'H7'), ['5', '5', '5']);
  step('Chèn hàng đã chép: hàng cũ bị đẩy xuống, công thức theo đúng ô');
  await th('1', true).click(); await key('Control+c'); await th('3', true).click(); await th('3', true).click({ button: 'right' }); await page.getByText('Chèn ô đã chép…', { exact: true }).click(); await nap(300);
  expect.deepEqual(await raws('C3', 'C4', 'C5'), ['=A3*B3', '35', '=A5*B5']); await key('Control+z'); await nap(); expect.deepEqual(await raws('C3', 'C4'), ['35', '=A4*B4']);
  step('Chèn ô đã chép: hỏi hướng dịch ô');
  await go('A1:B1'); await key('Control+c'); await go('A3'); await td('A3').click({ button: 'right' }); await page.getByText('Chèn ô đã chép…', { exact: true }).click(); await page.getByText('Dịch ô xuống dưới').click(); await page.locator('.dlg .btn.primary, .modal .btn.primary').last().click(); await nap(300);
  expect.deepEqual(await raws('A3', 'A4', 'C3'), ['5', '5', '35']);
  if (page.context().browser().browserType().name() !== 'chromium') return; // WebKit không cho kịch bản ghi bảng tạm dạng HTML
  step('Chép từ Excel: chỉ giá trị, chỉ định dạng; dán thường xong đổi lại được ở nút cạnh vùng vừa dán');
  const excel = () => page.evaluate(async () => {
    const html = '<html xmlns:x="urn:schemas-microsoft-com:office:excel"><body><table><col width=120 style="width:90pt"><col width=64 style="width:48pt"><tr><td style="background:#FFFF00;font-weight:700">Hang</td><td style="background:#FFFF00" align=right>1200</td></tr><tr><td>Tien</td><td align=right>35</td></tr></table></body></html>';
    await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob(['Hang\t1200\r\nTien\t35\r\n'], { type: 'text/plain' }) })]);
  });
  await excel(); await at('K1', 'Dán giá trị'); expect.deepEqual(await raws('K1', 'L1', 'L2'), ['Hang', '1200', '35']); expect.equal(await css('K1', 'backgroundColor'), await css('M9', 'backgroundColor'), 'chỉ số, không kèm nền');
  await at('K5', 'Dán định dạng'); expect.deepEqual(await raws('K5'), ['']); expect.equal(await css('K5', 'backgroundColor'), 'rgb(255, 255, 0)');
  await at('N1', 'Chuyển vị (hàng ↔ cột)'); expect.deepEqual(await raws('N1', 'N2', 'O2'), ['Hang', '1200', '35']);
  await go('Q1'); await key('Control+v'); await nap(300); expect.equal(await css('Q1', 'backgroundColor'), 'rgb(255, 255, 0)');
  await page.locator('.after-btn').click(); await page.getByText('Dán giá trị', { exact: true }).last().click(); await nap(200);
  expect.deepEqual(await raws('Q1', 'R1'), ['Hang', '1200']); expect.equal(await css('Q1', 'backgroundColor'), await css('M9', 'backgroundColor'), 'đổi sang chỉ giá trị');
};
