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
  step('Chạm giữ › Dán ở Writer, Sheet, Slide');
  const cdp = await ctx.newCDPSession(p);
  const hold = async (x, y) => {
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x, y }] }); await p.waitForTimeout(1700);
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] }); await p.waitForTimeout(300);
    await p.locator('.pop-menu [role=menuitem]').filter({ hasText: /^\s*Dán\s*(Ctrl\+V)?\s*$/ }).first().tap({ timeout: 4000 }); await p.waitForTimeout(700);
  };
  const clip = (text) => p.evaluate((t) => { window.__clip = { html: '', text: t }; }, text);
  await open('#writer', '.body-ed p'); await clip('CHUGIU');
  const w = await p.evaluate(() => { const l = [...document.querySelectorAll('.body-ed > p')].filter((x) => x.textContent.length > 40 && x.getBoundingClientRect().top > 150)[0], r = l.getBoundingClientRect(); return { x: r.x + r.width / 3, y: r.y + 8 }; });
  if (w.y > 700) await p.evaluate(() => [...document.querySelectorAll('.body-ed > p')].filter((x) => x.textContent.length > 40)[0].scrollIntoView({ block: 'center' }));
  const w2 = await p.evaluate(() => { const r = [...document.querySelectorAll('.body-ed > p')].filter((x) => { const t = x.getBoundingClientRect().top; return x.textContent.length > 40 && t > 150 && t < 700; })[0].getBoundingClientRect(); return { x: r.x + r.width / 3, y: r.y + 8 }; });
  await hold(w2.x, w2.y); expect.ok((await p.locator('.body-ed').first().innerText()).includes('CHUGIU'), 'Writer');
  await open('#sheet', 'td[data-a="C17"]'); await clip('O1'); const b = await p.locator('td[data-a="B16"]').boundingBox();
  await hold(b.x + b.width / 2, b.y + b.height / 2); expect.equal((await p.locator('td[data-a="B16"]').innerText()).trim(), 'O1');
  await open('#slide', '.slide-stage .sl-ph'); const q2 = await p.locator('.slide-stage .sl-ph').first().boundingBox();
  await p.mouse.dblclick(q2.x + q2.width / 2, q2.y + q2.height / 2); await clip('SLGIU'); await p.waitForTimeout(300);
  await hold(q2.x + q2.width / 2, q2.y + q2.height / 2); expect.ok((await p.locator('.slide-stage').first().innerText()).includes('SLGIU'), 'Slide');
  step('Chạm giữ vào ô nhập › Dán: ghi chú trang chiếu, ô tìm, thanh công thức');
  const field = async (sel, t) => {
    const f = p.locator(sel).first(); await f.click(); await p.waitForTimeout(250); await clip(t);
    const r = await f.boundingBox(); await hold(r.x + Math.min(60, r.width / 2), r.y + Math.min(14, r.height / 2));
    expect.ok((await f.evaluate((e) => e.value ?? e.innerText)).includes(t), sel);
  };
  await field('.notes textarea, textarea.notes, .notes [contenteditable="true"]', 'GHICHU');
  await p.locator('.dt-touch button[aria-label="Tìm"]').click(); await p.waitForTimeout(400); await field('.dlg input:not([type=checkbox]):not([type=radio])', 'TIMCHU');
  await open('#sheet', 'td[data-a="C17"]'); await p.locator('td[data-a="B16"]').click(); await field('.fx-bar textarea, .fbar textarea, .formula-bar textarea, .fbar input, .formula-bar input:not(.namebox)', 'CTHUC');
  expect.equal(errs.join(), ''); await ctx.close();
};
