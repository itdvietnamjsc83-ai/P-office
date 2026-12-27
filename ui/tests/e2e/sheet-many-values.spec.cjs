/* S58, S59: cột có 20.000 giá trị khác nhau – Tổng phụ (từng treo hơn 10 phút), Hoàn tác, Lọc chỉ giữ một giá trị,
   tìm trong hộp lọc, Chọn từ danh sách thả xuống: mỗi lệnh xong trong vài giây và kết quả đúng. */
const { join } = require('node:path');
const { writeFileSync } = require('node:fs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const N = 20000, file = join(out, 'nhieu-gia-tri.csv');
  writeFileSync(file, 'Ma,Tien\n' + Array.from({ length: N }, (_, i) => `K${String(i + 1).padStart(5, '0')},${i + 1}`).join('\n'));
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch.setFiles(file);
  await page.waitForSelector('td[data-a="B3"]');
  const txt = (a) => page.locator(`td[data-a="${a}"]`).first().innerText().then((t) => t.replace(/[▾⏷]/g, '').trim());
  const nb = page.locator('.namebox:visible').first(), go = async (a) => { await nb.fill(a); await nb.press('Enter'); };
  const btn = (l) => page.click(`.ribbon button:has(.rb-label:text-is("${l}"))`);
  /** làm việc `fn` rồi đợi `ok`; quá `ms` là treo */
  const timed = async (name, ms, fn, ok) => { const t = Date.now(); await fn(); await page.waitForFunction(ok, null, { timeout: ms * 2 }); const d = Date.now() - t; expect.ok(d < ms, `${name}: ${d} ms, tối đa ${ms} ms`); console.log(`      ${name}: ${d} ms`); };
  const has = (a, t) => `(document.querySelector('td[data-a="${a}"]')?.innerText ?? '').replace(/[▾⏷]/g, '').trim() === ${JSON.stringify(t)}`;

  await step('Tổng phụ: 20.000 nhóm, đúng nhãn, tổng và mức phân cấp', async () => {
    await page.click('.tabs button:text-is("Dữ liệu")'); await go('A2'); await btn('Tổng phụ');
    const d = '.dlg[aria-label="Tổng phụ"]'; await page.waitForSelector(d);
    await timed('Tổng phụ', 30000, () => page.click(`${d} button:text-is("Đồng ý")`), has('A3', 'Tổng K00001'));
    expect.equal(await txt('B5'), '2'); expect.equal(await page.locator('.cells th.corner .ol-lvl').count(), 3);
    await go(`B${2 * N + 2}`); await page.waitForFunction(has(`A${2 * N + 2}`, 'Tổng cộng'));
    expect.equal((await txt(`B${2 * N + 2}`)).replace(/\D/g, ''), String((N * (N + 1)) / 2));
    expect.equal(await page.locator('textarea.fx-input:visible').last().inputValue(), `=SUBTOTAL(9,B2:B${2 * N + 1})`);
    await go('A1');
    await timed('Hoàn tác', 15000, () => page.keyboard.press('ControlOrMeta+z'), has('A3', 'K00002'));
  });
  await step('Lọc: tìm một giá trị rồi OK chỉ còn đúng hàng đó; xóa điều kiện lọc hiện lại đủ', async () => {
    await go('A2'); await btn('Lọc'); await page.waitForSelector('.flt-btn');
    await timed('Mở hộp lọc', 15000, () => page.locator('td[data-a="A1"] .flt-btn').click(), `!!document.querySelector('.flt-pop')`);
    await page.fill('.flt-search', 'K15000');
    await timed('Lọc một giá trị', 10000, () => page.click('.flt-foot .btn.primary'), `!document.querySelector('td[data-a="A2"]') && !!document.querySelector('td[data-a="A15001"]')`);
    expect.match(await page.locator('.st-badge').first().innerText(), /hiện 1\/20000/);
    await go('A15001'); // làm việc tiếp khi đang lọc không bị chậm
    await timed('Gõ khi đang lọc', 6000, async () => { await go('B15001'); await page.keyboard.type('7'); await page.keyboard.press('Enter'); }, has('B15001', '7'));
    await timed('Xóa điều kiện lọc', 10000, () => page.click('.ribbon button[title*="Xóa điều kiện lọc"]'), `!!document.querySelector('td[data-a="A2"]') || !document.querySelector('.st-badge')`);
  });
  await step('Chọn từ danh sách thả xuống: mở nhanh, có dòng cho biết còn giá trị khác', async () => {
    await go('A3'); await page.locator('td[data-a="A3"]').click({ button: 'right' });
    await timed('Chọn từ danh sách', 10000, () => page.locator('.pop-menu .pm-item:has-text("Chọn từ danh sách")').click(), `[...document.querySelectorAll('.pop-menu .pm-item')].some((b) => /^Còn 18\\.\\d+ giá trị/.test(b.innerText.trim()))`);
    await page.keyboard.press('Escape');
  });
  await step('Xem ngắt trang: chọn ô khi đang hiện hàng trăm đường ngắt trang vẫn nhanh', async () => {
    await timed('Mở Xem ngắt trang', 8000, () => page.click('.st-view[title="Xem ngắt trang"]'), `!!document.querySelector('.pb-line.row')`);
    await page.evaluate(() => { const q = Element.prototype.querySelector; let k = 0; Element.prototype.querySelector = function (...a) { k++; return q.apply(this, a); }; window.__qs = () => { Element.prototype.querySelector = q; return k; }; });
    await go('B5');
    const k = await page.evaluate(() => window.__qs()); expect.ok(k < 3000, `một lần chọn ô dò DOM ${k} lượt`);
  });
};
