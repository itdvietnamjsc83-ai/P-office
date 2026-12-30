/* 30/12/2026 – Thanh trượt chọn trang của chế độ tập trung ở Writer (kế hoạch 3.31), như Word trên điện thoại: ẩn khi không vuốt,
   kéo hiện số trang và chạy theo, thả ra dừng ở đầu trang đó. */
const { kit, SCR } = require('./lib/focus.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const { cx, p, errs, H, T, drag, shot, open, enter, btns, sld } = await kit({ page, baseURL });
  step('Writer: thanh trượt chọn trang – hiện khi vuốt, kéo hiện số trang, thả dừng ở đầu trang, để yên thì ẩn');
  for (const [name, w, h, q] of SCR) {
    await open(w, h, q, 'd07_van_ban_dai.docx'); { let n0 = -1; for (let i = 0; i < 20; i++) { await p.waitForTimeout(400); const n = await p.locator(H + '.writer-scroll .sheet').count(); if (n === n0) break; n0 = n; } }
    await enter(w); await p.waitForTimeout(400); expect.deepEqual(await btns(), ['Thoát'], name);
    await drag(w / 2, h * 0.7, w / 2, h * 0.4); let s = await sld(); expect.ok(s?.on, name + ': vuốt thì hiện'); await shot('writer-' + name);
    await drag(s.x, s.y, s.x, 56 + 24 + (h - 96) * 0.55, 14, false); await p.waitForTimeout(250); s = await sld(); const m = /^Trang (\d+) \/ (\d+)$/.exec(s.lab); expect.ok(m && +m[1] > 1 && +m[2] > 3, `${name}: kéo hiện số trang "${s.lab}"`); await shot('writer-keo-' + name);
    await T('touchEnd', []); await p.waitForTimeout(400);
    const at = await p.evaluate((k) => { const sc = [...document.querySelectorAll('.writer-scroll')].find((x) => x.offsetWidth), sh = [...sc.querySelectorAll('.sheet')][k - 1]; return sh ? Math.round(sh.getBoundingClientRect().top) : null; }, +m[1]);
    expect.ok(at === null || (at >= 0 && at <= 60), `${name}: thả ra phải dừng ở đầu trang ${m[1]}, mép trên ${at}`);
    await p.waitForTimeout(2300); expect.equal((await sld()).on, false, name + ': để yên thì ẩn');
    await p.locator(H + '.focus-bar button').tap(); await p.waitForTimeout(300); expect.equal(await p.locator('.pg-slider').count(), 0);
  }
  expect.equal(errs.join('|'), ''); await cx.close();
};
