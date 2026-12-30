/* 30/12/2026 – Chế độ tập trung để trình bày ở Slide (kế hoạch 3.31): chỉ trang chiếu và nút Thoát, vuốt trái/phải chuyển trang, chụm phóng,
   kéo khi đang phóng, thanh trượt hiện số trang rồi tự ẩn, bỏ qua trang ẩn, không phím hay chạm nào sửa được nội dung. */
const { kit, SCR } = require('./lib/focus.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const { cx, p, errs, H, T, drag, pinch, shot, open, enter, btns, sld } = await kit({ page, baseURL });
  const cur = () => p.evaluate(() => { const c = document.querySelector('.sf-page.cur .slide').getBoundingClientRect(), r = document.querySelector('.slide-focus'); return { x: Math.round(c.left), y: Math.round(c.top), w: Math.round(c.width), h: Math.round(c.height), z: +r.dataset.zoom, txt: document.querySelector('.sf-page.cur .slide').textContent.slice(0, 80) }; });
  for (const [name, w, h, q] of SCR) {
    step(`Slide ${name}: chỉ còn trang chiếu vừa màn hình và nút Thoát; vuốt, kéo thanh trượt chuyển trang`);
    await open(w, h, q, 'p01_co_ban.pptx'); const n = await p.locator(H + '.thumbs .thumb').count(), html0 = await p.evaluate((s) => [...document.querySelectorAll(s)].map((e) => e.textContent).join('|'), H + '.thumbs .thumb');
    await enter(w); expect.deepEqual(await btns(), ['Thoát'], name);
    const a = await cur(); expect.equal(await p.locator('.sf-page.cur .sf-notes').count(), 0, 'trang không có ghi chú'); expect.ok(Math.abs(Math.min(w / a.w, h / a.h) - 1) < 0.01 && Math.abs(a.x + a.w / 2 - w / 2) < 2 && Math.abs(a.y + a.h / 2 - h / 2) < 2, `${name}: vừa khít, giữa màn hình ${JSON.stringify(a)}`);
    expect.deepEqual(await p.evaluate(() => window.__im.at(-1)), [true, false], 'nền đen: chữ giờ, pin sáng');
    await shot('slide-' + name);
    await drag(w * 0.7, h / 2, w * 0.2, h / 2); const b = await cur(); expect.ok(b.txt !== a.txt, `${name}: vuốt sang trái ra trang sau`);
    let s = await sld(); expect.ok(s.on && s.right <= w && s.top > 60, name + ': đổi trang thì thanh trượt hiện ' + JSON.stringify(s));
    await drag(w * 0.3, h / 2, w * 0.8, h / 2); expect.equal((await cur()).txt, a.txt, name + ': vuốt sang phải về trang trước');
    await drag(w * 0.3, h / 2, w * 0.8, h / 2); expect.equal((await cur()).txt, a.txt, name + ': đầu bài không đi tiếp'); expect.ok(Math.abs((await cur()).x - a.x) < 2, 'trang về giữa');
    s = await sld(); await drag(s.x, s.y, s.x, h - 20, 12, false); const m = await sld(); expect.equal(m.lab, `Trang ${n} / ${n}`, name + ': kéo hiện số trang'); await shot('slide-keo-' + name); await T('touchEnd', []); await p.waitForTimeout(300);
    const l = await cur(); expect.ok(l.txt !== a.txt); expect.equal((await sld()).lab, '', 'thả ra thì hết số trang');
    if (name === 'ngoai-doc' || name === 'trong-doc') {
      const y = h / 2, z0 = await cur(); await pinch(w / 2, y, 40, 120); const z1 = await cur(); expect.ok(z1.w > z0.w * 2 && z1.txt === z0.txt, `${name}: phóng ${z0.w} → ${z1.w}`);
      await drag(w * 0.5, y, w * 0.8, y); const z2 = await cur(); expect.ok(z2.x > z1.x + 40 && z2.txt === z1.txt, `${name}: đang phóng thì kéo dời trang, không chuyển ${z1.x} → ${z2.x}`); await shot('slide-phong-' + name);
      await pinch(w / 2, y, 150, 20); const z3 = await cur(); expect.ok(Math.abs(z3.w - z0.w) < 2 && Math.abs(z3.x - z0.x) < 2, name + ': thu nhỏ nhất là vừa màn hình ' + JSON.stringify(z3));
      await p.waitForTimeout(2300); expect.equal((await sld()).on, false, name + ': để yên thì thanh trượt ẩn');
      await p.touchscreen.tap(w / 2, y); await p.waitForTimeout(500); expect.deepEqual(await btns(), ['Thoát']); expect.equal((await cur()).txt, z0.txt, 'chạm không chuyển trang');
      await p.keyboard.press('PageUp'); await p.waitForTimeout(350); expect.ok((await cur()).txt !== z0.txt, 'bút trình chiếu: PageUp'); await p.keyboard.press('PageDown'); await p.waitForTimeout(350); expect.equal((await cur()).txt, z0.txt);
      await p.keyboard.press('Delete'); await p.keyboard.press('Control+d'); await p.keyboard.type('zq'); await p.waitForTimeout(150);
    }
    await p.locator('.slide-focus .focus-bar button').last().tap(); await p.waitForTimeout(400);
    expect.equal(await p.locator('.slide-focus').count(), 0); expect.equal(await p.evaluate(() => document.documentElement.dataset.zen ?? ''), ''); expect.equal(await p.locator(H + '.thumbs .thumb').count(), n);
    expect.equal(await p.evaluate((s) => [...document.querySelectorAll(s)].map((e) => e.textContent).join('|'), H + '.thumbs .thumb'), html0, name + ': nội dung không đổi');
    expect.ok(await p.evaluate(([s, k]) => document.querySelectorAll(s)[k - 1].classList.contains('on'), [H + '.thumbs .thumb', n]), name + ': vùng soạn đứng ở trang vừa xem');
  }
  step('Slide có ghi chú: ghi chú hiện dưới (dọc, màn trong) hoặc bên phải (xoay ngang), không đè trang chiếu, vuốt riêng, chụm đổi cỡ chữ; vuốt ngang trên ghi chú vẫn chuyển trang');
  for (const [name, w, h, q] of SCR) {
    await open(w, h, q, 'p05_ghi_chu_trang_an.pptx'); await enter(w); await shot('slide-ghi-chu-' + name);
    const f = () => p.evaluate(() => { const b = (q) => { const r = document.querySelector(q).getBoundingClientRect(); return { l: r.left, t: r.top, r: r.right, b: r.bottom, w: r.width, h: r.height }; }, n = document.querySelector('.sf-page.cur .sf-notes'); return { s: b('.sf-page.cur .slide'), n: b('.sf-page.cur .sf-notes'), x: b('.slide-focus .focus-bar'), txt: n.textContent, top: n.scrollTop, more: n.scrollHeight - n.clientHeight, fs: getComputedStyle(n).fontSize }; });
    const a = await f(), hit = (x, y) => x.l < y.r - 1 && y.l < x.r - 1 && x.t < y.b - 1 && y.t < x.b - 1; expect.match(a.txt, /Ghi chú người thuyết trình cho trang 1/);
    expect.ok(!hit(a.s, a.n) && !hit(a.s, a.x) && !hit(a.n, a.x), name + ': không đè nhau ' + JSON.stringify(a)); for (const k of ['s', 'n']) expect.ok(a[k].l >= -1 && a[k].t >= 23 && a[k].r <= w + 1 && a[k].b <= h - 15, `${name}: ${k} trong màn hình ${JSON.stringify(a[k])}`);
    expect.ok(a.s.w > w * (w / h < 1.25 ? 0.6 : 0.5) && a.n.h > 100 && a.n.w > 200, name + ': đủ lớn để đọc'); expect.ok(w / h < 1.25 ? a.n.t >= a.s.b : a.n.l >= a.s.r, name + ': đúng chỗ');
    const nx = (a.n.l + a.n.r) / 2, ny = (a.n.t + a.n.b) / 2; await pinch(nx, ny, 30, 75); const b = await f(); expect.ok(parseFloat(b.fs) > parseFloat(a.fs) * 1.6 && Math.abs(b.s.w - a.s.w) < 1, `${name}: chụm đổi cỡ chữ ghi chú ${a.fs} → ${b.fs}, trang chiếu giữ nguyên`);
    expect.ok(b.more > 20); await drag(nx, a.n.b - 15, nx, a.n.t + 15); const c = await f(); expect.ok(c.top > 10 && c.txt === a.txt, name + ': ghi chú cuộn riêng');
    await drag(a.n.r - 60, ny, a.n.l + 20, ny); expect.ok(!/trang 1\./.test((await f()).txt), name + ': sang trang thì đổi ghi chú'); await p.evaluate(() => localStorage.removeItem('poffice.pvNotesFs'));
    { // 30/12/2026 10:26: ẩn, hiện ghi chú ngay trong chế độ tập trung
      expect.deepEqual(await btns(), ['Ẩn ghi chú', 'Thoát'], name); const nb = p.locator('.slide-focus .fb-notes'), ex = p.locator('.slide-focus .focus-bar button').last(), e0 = await ex.boundingBox(); expect.ok((await nb.boundingBox()).x < e0.x && e0.x + e0.width > w - 14, name + ': Thoát ở góc ngoài cùng');
      await nb.tap(); await p.waitForTimeout(250); expect.equal(await p.locator('.sf-page.cur .sf-notes').count(), 0, name + ': ẩn ghi chú'); await shot('slide-an-ghi-chu-' + name);
      const z = await cur(), e1 = await ex.boundingBox(); expect.ok(Math.abs(Math.min(w / z.w, h / z.h) - 1) < 0.01 && Math.abs(z.x + z.w / 2 - w / 2) < 2, `${name}: ẩn thì trang chiếu vừa khít màn hình ${JSON.stringify(z)}`); expect.ok(Math.abs(e0.x - e1.x) < 1 && Math.abs(e0.y - e1.y) < 1, 'nút Thoát đứng yên');
      await drag(w * 0.3, h / 2, w * 0.8, h / 2); expect.equal(await p.locator('.sf-page.cur .sf-notes').count(), 0, name + ': sang trang khác vẫn ẩn');
      await ex.tap(); await p.waitForTimeout(300); await enter(w); expect.deepEqual(await btns(), ['Hiện ghi chú', 'Thoát'], name + ': vào lại vẫn nhớ');
      await drag(w * 0.3, h / 2, w * 0.8, h / 2); await nb.tap(); await p.waitForTimeout(250); const k = await f(); expect.ok(!hit(k.s, k.n) && !hit(k.n, k.x) && k.n.h > 100, name + ': hiện lại ghi chú');
    }
    await drag(a.s.l + a.s.w * 0.3, a.s.t + 40, a.s.l + a.s.w * 0.8, a.s.t + 40); await p.locator('.slide-focus .focus-bar button').last().tap(); await p.waitForTimeout(250); expect.equal(await p.locator('.slide-focus').count(), 0, name + ': vuốt xong chạm Thoát ngay vẫn ăn');
  }
  step('Slide: bỏ qua trang đang ẩn');
  await open(384, 832, '', 'p05_ghi_chu_trang_an.pptx'); const vis = await p.evaluate((s) => [...document.querySelectorAll(s)].map((e) => !e.matches('.hid, .hidden') && !e.querySelector('.hid, .hid-n')), H + '.thumbs .thumb');
  await enter(384); const seen = []; for (let i = 0; i < vis.length + 1; i++) { seen.push(await p.evaluate(() => document.querySelector('.pg-thumb').getAttribute('aria-valuetext'))); await drag(300, 200, 60, 200); }
  expect.ok(new Set(seen).size < vis.length && seen[0] === `Trang 1 / ${vis.length}`, 'có trang ẩn thì không hiện: ' + seen.join(', ')); await p.locator('.slide-focus .focus-bar button').last().tap();
  expect.equal(errs.join('|'), ''); await cx.close();
};
