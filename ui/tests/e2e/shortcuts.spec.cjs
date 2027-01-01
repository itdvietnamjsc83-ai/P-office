/* Phím tắt ghi trên Ribbon/menu đều chạy được – với Ctrl (Windows/Linux) và ⌘ (macOS) (góp ý chạy thử 1.0.0) */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  const reset = () => page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<p id="p1">Đoạn thử phím tắt alpha beta gamma.</p><p id="p2">Đoạn hai.</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  const caretIn = async (sel, word) => page.evaluate(([s, w]) => {
    const p = document.querySelector(s); const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let t = tw.nextNode(); if (w) while (t && !t.textContent.includes(w)) t = tw.nextNode();
    const i = w ? t.textContent.indexOf(w) : Math.min(2, t.textContent.length);
    const r = document.createRange(); r.setStart(t, i); r.setEnd(t, w ? i + w.length : i);
    const sl = getSelection(); sl.removeAllRanges(); sl.addRange(r); p.closest('[contenteditable="true"]').focus();
  }, [sel, word]);
  const align = () => page.$eval('#p1', (p) => getComputedStyle(p).textAlign);
  const closeDlg = async () => { await page.keyboard.press('Escape'); await page.waitForFunction(() => !document.querySelector('.dlg')).catch(() => {}); };
  for (const M of ['Control', 'Meta']) {
    step(`${M}: căn lề E/R/J/L`);
    await reset(); await page.waitForTimeout(150);
    await caretIn('#p1');
    await page.keyboard.press(`${M}+e`); await page.waitForTimeout(60); expect.equal(await align(), 'center', `${M}+E căn giữa`);
    await page.keyboard.press(`${M}+r`); await page.waitForTimeout(60); expect.equal(await align(), 'right', `${M}+R căn phải`);
    await page.keyboard.press(`${M}+j`); await page.waitForTimeout(60); expect.equal(await align(), 'justify', `${M}+J căn đều`);
    await page.keyboard.press(`${M}+l`); await page.waitForTimeout(60); expect.ok(['left', 'start'].includes(await align()), `${M}+L căn trái`);
    step(`${M}: đậm, chỉ số dưới/trên`);
    await caretIn('#p1', 'alpha');
    await page.keyboard.press(`${M}+b`); await page.waitForTimeout(60);
    expect.ok(await page.$eval('#p1', (p) => !!p.querySelector('b, strong') || /font-weight:\s*(bold|700)/.test(p.innerHTML)), `${M}+B in đậm`);
    await page.keyboard.press(`${M}+b`); await page.waitForTimeout(60);
    await caretIn('#p1', 'beta');
    await page.keyboard.press(`${M}+Equal`); await page.waitForTimeout(60);
    expect.ok(await page.$eval('#p1', (p) => !!p.querySelector('sub, [style*="vertical-align: sub"]')), `${M}+= chỉ số dưới`);
    await caretIn('#p1', 'gamma');
    await page.keyboard.press(`${M}+Shift+Equal`); await page.waitForTimeout(60);
    expect.ok(await page.$eval('#p1', (p) => !!p.querySelector('sup, [style*="vertical-align: super"]')), `${M}+Shift+= chỉ số trên`);
    step(`${M}: hộp thoại Phông chữ (D), Liên kết (K), Thay thế (H), Đi tới (G); Tìm (F) mở ô tìm ở ngăn Dẫn hướng như Word`);
    await caretIn('#p2');
    await page.keyboard.press(`${M}+f`); await page.waitForTimeout(100);
    expect.equal(await page.evaluate(() => document.activeElement?.className), 'pane-search', `${M}+F phải đưa con trỏ vào ô tìm của ngăn Dẫn hướng`);
    await page.keyboard.press('Escape');
    for (const [k, re] of [['d', /Phông chữ/], ['k', /liên kết/i], ['h', /Thay thế/], ['g', /Đi tới đâu/]]) {
      await caretIn('#p2');
      await page.keyboard.press(`${M}+${k}`);
      await page.waitForSelector('.dlg', { timeout: 3000 }).catch(() => {});
      const t = await page.$eval('.dlg', (d) => d.textContent).catch(() => '');
      expect.match(t, re, `${M}+${k.toUpperCase()} mở hộp thoại`);
      await closeDlg();
    }
    step(`${M}: ¶ (Ctrl+*), ngắt trang (Ctrl+Enter), chú thích cuối trang (Ctrl+Alt+F), nhận xét (Ctrl+Alt+M)`);
    await caretIn('#p2');
    const marks0 = await page.$eval('.writer-scroll .doc', (d) => d.classList.contains('show-marks'));
    await page.keyboard.press(`${M}+Shift+Digit8`); await page.waitForTimeout(80);
    expect.ok((await page.$eval('.writer-scroll .doc', (d) => d.classList.contains('show-marks'))) !== marks0, `${M}+* bật/tắt ký tự định dạng`);
    await page.keyboard.press(`${M}+Shift+Digit8`); await page.waitForTimeout(80);
    const brk0 = await page.$$eval('.body-ed .brk[data-brk="page"]', (b) => b.length);
    await caretIn('#p2'); await page.keyboard.press(`${M}+Enter`); await page.waitForTimeout(150);
    expect.equal(await page.$$eval('.body-ed .brk[data-brk="page"]', (b) => b.length), brk0 + 1, `${M}+Enter ngắt trang (đúng một lần)`);
    const fn0 = await page.$$eval('.body-ed .fnref', (b) => b.length);
    await caretIn('#p2'); await page.keyboard.press(`${M}+Alt+f`); await page.waitForTimeout(150);
    expect.equal(await page.$$eval('.body-ed .fnref', (b) => b.length), fn0 + 1, `${M}+Alt+F chú thích cuối trang`);
    const cm0 = await page.$$eval('.body-ed .cmt, .body-ed [data-cid]', (b) => b.length);
    await caretIn('#p1', 'alpha'); await page.keyboard.press(`${M}+Alt+m`); await page.waitForTimeout(200);
    expect.ok((await page.$$eval('.body-ed .cmt, .body-ed [data-cid]', (b) => b.length)) > cm0, `${M}+Alt+M nhận xét mới`);
    await page.keyboard.press('Escape');
    step(`${M}: theo dõi thay đổi (Ctrl+Shift+E), xem trước khi in (Ctrl+F2)`);
    await caretIn('#p2');
    await page.keyboard.press(`${M}+Shift+e`); await page.waitForTimeout(100);
    await page.click('.tabs button:text-is("Xem lại")');
    const trackOn = await page.$eval('.ribbon button:has-text("Theo dõi thay đổi")', (b) => b.classList.contains('on') || b.getAttribute('aria-pressed') === 'true' || b.className);
    expect.ok(trackOn === true || /\bon\b|active/.test(String(trackOn)), `${M}+Shift+E bật theo dõi thay đổi: ${trackOn}`);
    await caretIn('#p2'); await page.keyboard.press(`${M}+Shift+e`); await page.waitForTimeout(100);
    await page.keyboard.press(`${M}+F2`); await page.waitForSelector('.writer-scroll.pp-mode', { timeout: 3000 });
    await page.keyboard.press('Escape'); await page.waitForFunction(() => !document.querySelector('.writer-scroll.pp-mode'));
    await page.click('.tabs button:text-is("Trang đầu")');
  }

  // ---- Sheet ----
  for (const M of ['Control', 'Meta']) {
    step(`Sheet ${M}: Ctrl+1 Định dạng ô, Ctrl+K liên kết, Ctrl+B`);
    await page.goto(baseURL + '#sheet'); await page.reload();
    await page.waitForSelector('.cells td');
    await page.click('.cells tbody tr:nth-child(1) td:nth-of-type(1)');
    for (const [k, re] of [['1', /định dạng ô/i], ['k', /liên kết/i]]) {
      await page.keyboard.press(`${M}+${k}`);
      await page.waitForSelector('.dlg', { timeout: 3000 }).catch(() => {});
      expect.match(await page.$eval('.dlg', (d) => d.textContent).catch(() => ''), re, `Sheet ${M}+${k.toUpperCase()} mở hộp thoại`);
      await closeDlg();
    }
    const bold = () => page.$eval('.cells tbody tr:nth-child(1) td:nth-of-type(1)', (td) => +getComputedStyle(td).fontWeight >= 600);
    const b0 = await bold();
    await page.keyboard.press(`${M}+b`); await page.waitForTimeout(80);
    expect.ok((await bold()) !== b0, `Sheet ${M}+B đổi đậm ô (đúng một lần)`);
  }
  // ---- Slide ----
  for (const M of ['Control', 'Meta']) {
    step(`Slide ${M}: Ctrl+M trang mới, Ctrl+D nhân bản`);
    await page.goto(baseURL + '#slide'); await page.reload();
    await page.waitForSelector('.thumbs .thumb');
    await page.click('.thumbs .thumb >> nth=0');
    const n0 = await page.$$eval('.thumbs .thumb', (t) => t.length);
    await page.keyboard.press(`${M}+m`);
    await page.waitForFunction((n) => document.querySelectorAll('.thumbs .thumb').length === n + 1, n0, { timeout: 3000 }).catch(() => {});
    expect.equal(await page.$$eval('.thumbs .thumb', (t) => t.length), n0 + 1, `Slide ${M}+M thêm trang (đúng một lần)`);
    await page.keyboard.press(`${M}+d`);
    await page.waitForFunction((n) => document.querySelectorAll('.thumbs .thumb').length === n + 2, n0, { timeout: 3000 }).catch(() => {});
    expect.equal(await page.$$eval('.thumbs .thumb', (t) => t.length), n0 + 2, `Slide ${M}+D nhân bản (đúng một lần)`);
  }
};
