/* 01/01/2027 (L42-02 trên di động): lưu tệp thì vạch % phủ hết bề ngang; điện thoại nằm ngay trên thanh thẻ và nút bàn phím nhích lên khỏi vạch, máy gập mở nằm trong thanh trạng thái;
   nội dung không xê dịch, lưu xong vạch tắt, nút về chỗ cũ. */
const { join } = require('node:path'); const { readFileSync } = require('node:fs');
module.exports = async ({ page, baseURL, fixtures, expect, step }) => {
  const M = { docx: 'wordprocessingml.document', xlsx: 'spreadsheetml.sheet', pptx: 'presentationml.presentation' };
  for (const [w, h] of [[384, 832], [712, 829]]) {
    const cx = await page.context().browser().newContext({ hasTouch: true, viewport: { width: w, height: h } }), p = await cx.newPage(), phone = w < 600, errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.setDefaultTimeout(15000);
    await p.addInitScript(() => { Object.defineProperty(Navigator.prototype, 'webdriver', { get: () => !window.__real }); window.__poMobile = true; window.PoAndroid = { keyboard() {}, takeIntentUri: () => null, immersive() {} }; window.showSaveFilePicker = async (o) => ({ name: o.suggestedName, kind: 'file', createWritable: async () => ({ write: () => new Promise((r) => { window.__done = r; }), close: async () => {} }), getFile: async () => new File([''], o.suggestedName), queryPermission: async () => 'granted', requestPermission: async () => 'granted' }); });
    for (const x of ['docx', 'xlsx', 'pptx']) {
      step(`${phone ? 'màn ngoài' : 'màn trong'}, ${x}: vạch % khi lưu`);
      await p.goto('about:blank'); await p.goto(baseURL + '?ff=' + (phone ? 'phone' : 'tablet')); await p.waitForSelector('button.launch.open');
      const [fc] = await Promise.all([p.waitForEvent('filechooser'), p.locator('button.launch.open:visible').first().click()]); await fc.setFiles({ name: 'Báo cáo khối lượng thi công quý bốn năm 2026.' + x, mimeType: 'application/vnd.openxmlformats-officedocument.' + M[x], buffer: readFileSync(join(fixtures, 'sample1.' + x)) }); await p.waitForTimeout(2000);
      const geo = () => p.evaluate(() => { const H = '.doc-host:not([hidden]) ', r = (q) => { const e = document.querySelector(H + q); if (!e?.getClientRects().length) return null; const b = e.getBoundingClientRect(); return [b.left, b.top, b.right, b.bottom].map(Math.round); }; const s = document.querySelector(H + '.save-bar'), em = s?.querySelector('em'); return { bar: r('.save-bar'), n: document.querySelectorAll(H + '.save-bar').length, fits: s ? s.scrollWidth <= s.clientWidth && em.scrollWidth <= em.clientWidth : null, txt: s?.textContent, work: r('.work-center'), fab: r('.kb-fab > button'), nav: r('.m-bar'), st: r('.statusbar') }; });
      const a = await geo(); await p.evaluate(() => { window.__real = 1; window.__done = null; }); await p.keyboard.press('F12'); await p.waitForFunction(() => window.__done); await p.waitForTimeout(200); const b = await geo();
      expect.equal(b.n, 1, 'một vạch'); expect.ok(b.bar && b.bar[0] <= 0 && b.bar[2] >= w, 'phủ bề ngang ' + b.bar); expect.ok(b.fits && /Đang lưu.*\d+%$/.test(b.txt), 'không mất chữ ' + b.txt); expect.deepEqual(b.work, a.work, 'nội dung đứng yên');
      if (phone) { expect.ok(Math.abs(b.bar[3] - b.nav[1]) <= 1, `ngay trên thanh thẻ ${b.bar} ${b.nav}`); if (b.fab) expect.ok(b.fab[3] <= b.bar[1], `nút bàn phím không bị che ${b.fab} ${b.bar}`); } else expect.ok(b.bar[1] >= b.st[1] - 1 && b.bar[3] <= b.st[3] + 1, 'trong thanh trạng thái');
      await p.evaluate(() => window.__done()); await p.waitForFunction(() => !document.querySelector('.save-bar')); expect.deepEqual((await geo()).fab, a.fab, 'nút bàn phím về chỗ cũ');
    }
    expect.deepEqual(errs, []); await cx.close();
  }
};
