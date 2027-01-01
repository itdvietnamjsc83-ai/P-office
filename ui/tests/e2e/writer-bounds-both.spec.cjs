/* W143 (28/12/2026): Ranh giới văn bản – tích riêng khung vùng soạn thảo và khung từng đoạn văn, hiện được cả hai; nút tắt/bật giữ lựa chọn; mở lại vẫn nhớ. */
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden]) ';
  const go = async () => { await page.waitForSelector(H + '.body-ed'); await page.click(H + 'nav.tabs button.tab:text-is("Xem")'); await W.settle(page, 300); };
  await page.goto(baseURL + '#writer'); await go();
  const see = () => page.evaluate((H) => { const v = (q) => [...document.querySelectorAll(H + q)].filter((e) => getComputedStyle(e).display !== 'none' && (e.offsetParent || e.getClientRects().length)).length > 0; return { area: v('.bounds.area'), para: v('.bnd-ovl > i') }; }, H);
  const tick = async (n) => { await page.locator(H + '.rb-caret[title^="Ranh giới văn bản"]').click(); await page.locator(`.pop-menu button:has-text("${n}")`).click(); await W.settle(page, 350); };
  const A = 'Khung vùng soạn thảo của trang', P = 'Khung từng đoạn văn';
  step('Mặc định khung từng đoạn văn; tích thêm vùng soạn thảo: hiện cả hai');
  expect.deepEqual(await see(), { area: false, para: true }); await tick(A); expect.deepEqual(await see(), { area: true, para: true });
  step('Nút Ranh giới văn bản tắt rồi bật: vẫn đủ hai khung; mở lại phần mềm vẫn nhớ');
  const btn = page.locator(H + '.ribbon .rb-btn:has(.rb-label:text-is("Ranh giới văn bản"))'); await btn.click(); await W.settle(page, 300); expect.deepEqual(await see(), { area: false, para: false }); await btn.click(); await W.settle(page, 300); expect.deepEqual(await see(), { area: true, para: true });
  await page.reload(); await go(); expect.deepEqual(await see(), { area: true, para: true });
  step('Bỏ tích từng khung: khung kia giữ nguyên; bỏ cả hai thì tắt');
  await tick(P); expect.deepEqual(await see(), { area: true, para: false }); await tick(A); expect.deepEqual(await see(), { area: false, para: false }); await tick(P); expect.deepEqual(await see(), { area: false, para: true });
};
