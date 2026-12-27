/* 27/12/2026 – In trên Android: trang in nằm ở WebView riêng, không đọc được tệp phông và ảnh blob: của ứng dụng, và một chuỗi quá dài làm đứng máy.
   Tài liệu phải tới vỏ từng phần, mang theo phông. Kèm nút Tìm trên thanh cảm ứng (bộ phím tắt từng bỏ qua sự kiện của nút này). */
module.exports = async ({ browser, baseURL, expect, step }) => {
  const ctx = await browser.newContext({ viewport: { width: 712, height: 829 }, hasTouch: true, isMobile: true });
  await ctx.addInitScript(() => {
    window.__pr = { begin: 0, parts: [], end: null, old: 0 };
    window.PoAndroid = {
      takeIntentUri: () => null, isDesktopMode: () => false, print() { window.__pr.old++; },
      printBegin() { window.__pr.begin++; window.__pr.parts = []; }, printChunk(s) { window.__pr.parts.push(s); }, printEnd(...a) { window.__pr.end = a; },
    };
  });
  const p = await ctx.newPage(); const errs = []; p.on('pageerror', (e) => errs.push(String(e)));
  await p.goto(baseURL + '?ff=tablet&compatFonts=1#writer'); await p.waitForSelector('.writer-scroll .body-sec > .sheet'); await p.waitForTimeout(800);

  step('In: chuyển từng phần, đúng khổ giấy, không gọi đường cũ');
  await p.keyboard.press('ControlOrMeta+p'); await p.waitForSelector('.pp-pages .po-page');
  await p.locator('.print-page .big-print').click();
  await p.waitForFunction(() => !!window.__pr.end, null, { timeout: 20000 });
  const r = await p.evaluate(() => ({ begin: window.__pr.begin, old: window.__pr.old, max: Math.max(...window.__pr.parts.map((s) => s.length)), n: window.__pr.parts.length, end: window.__pr.end, html: window.__pr.parts.join('') }));
  expect.equal(r.begin, 1); expect.equal(r.old, 0);
  expect.ok(r.n > 1 && r.max <= 512 * 1024, `chia ${r.n} phần, lớn nhất ${r.max}`);
  expect.ok(Math.abs(r.end[1] - 210) < 0.5 && Math.abs(r.end[2] - 297) < 0.5, 'khổ A4');
  expect.ok(/<\/html>\s*$/.test(r.html), 'tài liệu đủ tới cuối');
  expect.ok(!/["(]blob:/.test(r.html), 'không còn địa chỉ blob:');

  step('Tài liệu in tự đủ: mở ở nơi không có tệp nào của ứng dụng vẫn đúng phông');
  const c2 = await browser.newContext(); const q = await c2.newPage();
  await q.route('**/*', (x) => (x.request().url() === 'https://tauri.localhost/__po-print.html' ? x.fulfill({ contentType: 'text/html; charset=utf-8', headers: { 'Content-Security-Policy': "script-src 'none'" }, body: r.html }) : x.abort()));
  await q.goto('https://tauri.localhost/__po-print.html');
  const f = await q.evaluate(async () => {
    const l = await Promise.all([...document.fonts].map((x) => x.load().then(() => x, () => null)));
    return { ok: l.filter(Boolean).map((x) => x.family.replace(/"/g, '')), pages: document.querySelectorAll('.po-page').length, bad: [...document.images].filter((i) => !i.naturalWidth).length };
  });
  expect.ok(f.ok.includes('Times New Roman'), 'phông trong tài liệu in: ' + [...new Set(f.ok)].join());
  expect.ok(f.pages > 1); expect.equal(f.bad, 0, 'ảnh hỏng');
  await c2.close();

  step('Nút Tìm trên thanh cảm ứng mở ô tìm kiếm');
  await p.locator('.dt-touch button[aria-label="Tìm"]').tap();
  await p.waitForSelector('input[aria-label="Tìm trong tài liệu"]', { timeout: 4000 });
  step('Điện thoại: bản xem trước nằm dưới cài đặt, rộng gần hết màn hình, không tràn ngang');
  const c3 = await browser.newContext({ viewport: { width: 360, height: 800 }, hasTouch: true, isMobile: true }); const m = await c3.newPage();
  await m.goto(baseURL + '?ff=phone#writer'); await m.waitForSelector('.writer-scroll .body-sec > .sheet'); await m.waitForTimeout(500);
  await m.keyboard.press('ControlOrMeta+p'); await m.waitForSelector('.pp-pages .po-page');
  const g = await m.evaluate(() => { const b = (q) => document.querySelector(q).getBoundingClientRect(), s = b('.print-settings'), v = b('.print-preview'), o = b('.pp-pages .po-page'); return { under: v.top >= s.bottom, w: o.width, l: o.left, r: o.right }; });
  expect.ok(g.under && g.w > 280 && g.l >= 0 && g.r <= 360, JSON.stringify(g));
  await c3.close();
  expect.deepEqual(errs, []);
  await ctx.close();
};
