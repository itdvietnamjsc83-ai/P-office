/* 30/12/2026 – đầu trang, chân trang mới (W169) bằng ngón tay: chạm đúp là hiện ngay hàng lệnh và nút Đóng, kẻ và dời hình không bật bàn phím,
   chụm hai ngón khi đang cầm bút chỉ phóng trang chứ không vẽ, kẻ bảng rồi gõ vào ô. */
const { kit } = require('./lib/focus.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const { cx, p, errs, H, T, drag, pinch, shot } = await kit({ page, baseURL });
  for (const [n, w, h] of [['màn ngoài', 384, 832], ['màn trong', 816, 906]]) {
    await p.setViewportSize({ width: w, height: h }); await p.goto('about:blank'); await p.goto(baseURL + '?ff=' + (w < 600 ? 'phone' : 'tablet') + '#writer'); await p.waitForSelector('.body-ed'); await p.waitForTimeout(800);
    step(n + ': chạm đúp vào đầu trang');
    const show = async () => { await p.evaluate((H) => (document.querySelector(H + '.hf.editing') ?? document.querySelector(H + '.hf.hdr')).scrollIntoView({ block: 'center' }), H); await p.waitForTimeout(400); }; await show();
    const b = await p.locator(H + '.hf.hdr').first().boundingBox();
    for (let i = 0; i < 2; i++) { await T('touchStart', [[w / 2, b.y + b.height / 2]]); await T('touchEnd', []); await p.waitForTimeout(90); }
    await p.waitForSelector(H + '.hf.editing');
    const row = p.locator(w < 600 ? '.m-quick' : '.t-bar, .t-dock'), close = row.locator('button:visible', { hasText: /^Đóng$/ });
    const seen = async (l) => { const r = await l.boundingBox(); return r && r.x >= 0 && r.x + r.width <= w + 1 && r.height >= 36; }; expect.ok(await seen(close), n + ': nút Đóng thấy ngay');
    const cmd = async (t) => { const c = row.locator('button:visible', { hasText: t }).first(); await c.scrollIntoViewIfNeeded(); await c.tap(); await p.waitForTimeout(350); };
    const ids = () => p.evaluate((H) => new Set([...document.querySelectorAll(H + '.hf-shapes [data-hs]')].map((e) => e.dataset.hs)).size, H);
    const typing = () => p.evaluate(() => !!document.activeElement?.isContentEditable);
    step(n + ': kẻ đường thẳng, dời, vẽ bút, chụm phóng');
    await cmd(/^Đường thẳng$/); const e = await p.locator(H + '.hf.editing').boundingBox(), y = e.y - 6;
    await drag(e.x + 10, y, e.x + e.width * 0.6, y + 1); expect.equal(await ids(), 1); expect.equal(await typing(), false, n + ': vẽ hình không bật bàn phím');
    const at = () => p.locator(H + '.hf-shapes [data-hs]').first().boundingBox(), a0 = await at(); await drag(e.x + 60, y, e.x + 80, y - 10); expect.ok(Math.abs((await at()).x - a0.x - 20) < 4, n + ': dời hình'); expect.equal(await typing(), false);
    await cmd(/^Bút$/); await drag(e.x + 10, y - 14, e.x + 90, y - 4); await drag(e.x + 120, y - 14, e.x + 180, y - 4); expect.equal(await ids(), 3, n + ': vẽ hai nét liền');
    const z = await p.locator('.z-pct').first().innerText(); await pinch(w / 2, h / 2, 40, 80); expect.notEqual(await p.locator('.z-pct').first().innerText(), z, n + ': chụm thì phóng'); expect.equal(await ids(), 3, n + ': chụm hai ngón không được vẽ thêm nét');
    step(n + ': kẻ bảng 3 cột × 2 hàng, gõ vào ô, Đóng');
    await cmd(/^Chọn$/); await cmd(/^Kẻ bảng/); await p.locator('.pop-menu .hf-pick[data-r="1"][data-c="2"]').tap(); await p.waitForTimeout(400); expect.equal(await p.locator(H + '.hf.editing .hf-td').count(), 6);
    await show(); const t = p.locator(H + '.hf.editing .hf-td').nth(1), r = await t.boundingBox(); await p.touchscreen.tap(r.x + r.width / 2, r.y + r.height / 2); await p.waitForTimeout(300); expect.ok(await typing(), n + ': chạm ô thì gõ được'); await p.keyboard.type('abc'); expect.equal((await t.innerText()).trim(), 'abc');
    await shot('hf-' + w); await close.tap(); await p.waitForTimeout(400); expect.equal(await p.locator(H + '.hf.editing').count(), 0); expect.equal(await p.locator('.m-quick').count(), 0);
  }
  expect.equal(errs.join(), ''); await cx.close();
};
