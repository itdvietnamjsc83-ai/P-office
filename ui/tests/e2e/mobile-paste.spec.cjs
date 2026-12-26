/* 26/12/2026 – Nút Dán trên Android: WebView từ chối navigator.clipboard.read → đọc qua vỏ PoAndroid.readClipboard (MainActivity.kt, giả lập ở đây).
   Writer giữ định dạng và bỏ mã chạy được; Sheet dán bảng vào ô; Slide dán chữ vào chỗ con trỏ. */
module.exports = async ({ browser, baseURL, expect, step }) => {
  const ctx = await browser.newContext({ viewport: { width: 712, height: 829 }, hasTouch: true, isMobile: true });
  await ctx.addInitScript(() => {
    window.__clip = { html: '', text: '' };
    window.PoAndroid = { print() {}, takeIntentUri: () => null, isDesktopMode: () => false, readClipboard: () => JSON.stringify(window.__clip) };
    const no = () => Promise.reject(new DOMException('Read permission denied.', 'NotAllowedError'));
    Object.defineProperty(navigator, 'clipboard', { value: { read: no, readText: no, write: () => Promise.resolve(), writeText: () => Promise.resolve() } });
  });
  const p = await ctx.newPage(); const errs = []; p.on('pageerror', (e) => errs.push(String(e)));
  const open = async (h, sel) => { await p.goto('about:blank'); await p.goto(baseURL + '?ff=tablet' + h); await p.waitForSelector(sel); await p.waitForTimeout(600); };
  const paste = async () => { await p.locator('.t-more-btn').click(); await p.locator('.m-sheet.t-more button[title^="Dán"]').first().click(); await p.waitForTimeout(700); };
  step('Writer: dán HTML');
  await open('#writer', '.body-ed p');
  await p.evaluate(() => {
    window.__clip = { html: '<p>Chữ <b onclick="window.__bad=1">đậm ngoài</b><img src="x:y" onerror="window.__bad=1"></p>', text: 'Chữ đậm ngoài' };
    const l = [...document.querySelectorAll('.body-ed > p')].filter((x) => x.textContent.length > 20)[0], r = document.createRange(); r.selectNodeContents(l); r.collapse(false);
    document.querySelector('.body-ed').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  });
  await paste();
  expect.deepEqual(await p.evaluate(() => ({ bad: window.__bad ?? 0, on: document.querySelectorAll('.body-ed [onclick], .body-ed [onerror]').length, b: [...document.querySelectorAll('.body-ed b, .body-ed strong, .body-ed span')].some((e) => e.textContent === 'đậm ngoài' && +getComputedStyle(e).fontWeight >= 600) })), { bad: 0, on: 0, b: true });
  step('Sheet: dán hai cột hai hàng');
  await open('#sheet', 'td[data-a="C17"]'); await p.locator('td[data-a="B16"]').click();
  await p.evaluate(() => { window.__clip = { html: '', text: 'x1\ty1\nx2\ty2' }; }); await paste();
  expect.equal(await p.evaluate(() => ['B16', 'C16', 'B17', 'C17'].map((a) => document.querySelector(`td[data-a="${a}"]`).innerText.trim()).join()), 'x1,y1,x2,y2');
  step('Slide: dán chữ vào chỗ con trỏ');
  await open('#slide', '.slide-stage .sl-ph'); const q = await p.locator('.slide-stage .sl-ph').first().boundingBox();
  await p.mouse.dblclick(q.x + q.width / 2, q.y + q.height / 2); await p.keyboard.press('End');
  await p.evaluate(() => { window.__clip = { html: '', text: ' thêm' }; }); await paste();
  expect.ok((await p.locator('.slide-stage .sl-ph').first().innerText()).includes('thêm'));
  expect.equal(errs.join(), ''); await ctx.close();
};
