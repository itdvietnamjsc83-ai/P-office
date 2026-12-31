/* Sổ kịch bản vận hành thử (31/12/2026), ca P0 bản Mac chạy được trên WebKit: KB-134 chụm hai ngón trên bàn di chuột (Ctrl + con lăn bước nhỏ) tại D7 và tại J25: ô dưới con trỏ đứng yên khi thu phóng. */
const kb = require('./lib/kb.cjs'), ks = require('./lib/kbs.cjs');
const mac = (t) => t.page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel', configurable: true }));
module.exports = kb({
  KB134: async (t) => { for (const A of ['D7', 'J25']) await pinch(t, A); },
});
async function pinch(t, A) {
  {
    const { page, H } = t, s = ks(t); await mac(t); await t.go('sheet'); await s.put(A, 'mốc'); await s.go(A);
    const box = async () => { const b = await s.td(A).boundingBox(); return b && [b.x + b.width / 2, b.y + b.height / 2]; }, z = () => page.$eval(H + ' input[aria-label="Thu phóng"], ' + H + ' .zoom-pct', (e) => e.value || e.textContent).catch(() => '?');
    const [x, y] = await box(); await page.mouse.move(x, y); const view = await page.locator(s.G).boundingBox(); const out = [];
    for (const [dy, n] of [[-4, 40], [4, 25], [-6, 80]]) { const t0 = Date.now(); for (let i = 0; i < n; i++) { await page.evaluate(([x, y, dy]) => document.elementFromPoint(x, y)?.dispatchEvent(new WheelEvent('wheel', { deltaY: dy, deltaMode: 0, ctrlKey: true, clientX: x, clientY: y, bubbles: true, cancelable: true })), [x, y, dy]); await page.waitForTimeout(16); }
      await page.waitForTimeout(250); const b = await box(); out.push({ z: await z(), d: b ? Math.round(Math.hypot(b[0] - x, b[1] - y)) : -1, ms: Math.round((Date.now() - t0) / n), b }); }
    t.note(JSON.stringify(out)); t.ok(out[0].z !== '100%' && out[0].z !== out[1].z, 'chụm ngón có thu phóng', out.map((o) => o.z));
    t.ok(out.every((o) => o.b && o.b[0] > view.x && o.b[0] < view.x + view.width && o.b[1] > view.y && o.b[1] < view.y + view.height), A + ' không trôi khỏi vùng nhìn');
    t.ok(out.every((o) => o.d >= 0 && o.d <= 12), A + ' đứng yên dưới con trỏ (lệch ≤ 12 điểm ảnh)', out.map((o) => o.d));
    t.ok(out.every((o) => o.ms < 60), 'mỗi bước dưới 60 ms', out.map((o) => o.ms));
  }
}
