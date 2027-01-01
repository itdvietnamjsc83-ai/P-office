/* L40-04…06 (01/01/2027), bấm chuột trên máy tính: sơ đồ SmartArt, hình khối ở từng kiểu chữ quanh hình thì hình con không rời khung, chữ không bị che;
   chọn cả hình hoặc bấm vào chữ trong sơ đồ rồi căn trái, giữa, phải thì cả hình dời, chữ trong hình giữ nguyên; kéo cỡ, Hoàn tác, lưu rồi mở lại. */
const { join } = require('path'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) ', wait = (n = 200) => page.waitForTimeout(n); await page.setViewportSize({ width: 1500, height: 1000 });
  const tab = async (n) => { await page.locator(`${H}.tabs button:text-is("${n}")`).first().click(); await wait(80); }, rb = (n) => page.locator(H + '.ribbon button:visible').filter({ hasText: n }).first().click();
  const S = { sma: '.obj-group', shape: '.wsh' };
  const mk = async (kind) => {
    await page.goto('about:blank'); await page.goto(baseURL + '#writer'); await page.waitForSelector(H + '.body-ed'); await page.keyboard.press('Control+n'); await wait(400);
    await page.evaluate((H) => { const e = document.querySelector(H + '.body-ed'); e.innerHTML = [1, 2, 3, 4].map((i) => `<p style="text-align:justify">Đoạn ${i}: ${'chữ chạy quanh hình để xem dòng có tránh hình hay không, '.repeat(7)}</p>`).join(''); e.dispatchEvent(new Event('input', { bubbles: true })); }, H); await W.settle(page, 300);
    await page.locator(H + '.body-ed p').nth(1).click({ position: { x: 4, y: 8 } }); await page.keyboard.press('Home'); await tab('Chèn');
    if (kind === 'sma') { await rb('SmartArt'); await page.waitForSelector('.sma'); await page.click('.sma-grid button[title="Sơ đồ tổ chức"]'); await page.fill('.sma-text', 'Giám đốc\n\tKỹ thuật\n\tKế toán'); await page.locator('.btn.primary:visible').last().click(); }
    else { await rb('Hình khối'); await page.locator('.pop-menu .pm-item[title="Đám mây"]').last().click(); await wait(60); await page.keyboard.press('Enter'); }
    await wait(500);
  };
  const st = (s) => page.evaluate(([H, s]) => {
    const ed = document.querySelector(H + '.body-ed'), e = [...ed.querySelectorAll(s)].filter((x) => !x.parentElement.closest('.obj-group')).pop(), b = ed.getBoundingClientRect(), z = b.width / ed.offsetWidth, r = e.getBoundingClientRect(), q = (r) => ({ x: (r.left - b.left) / z, y: (r.top - b.top) / z, w: r.width / z, h: r.height / z });
    const off = [...e.querySelectorAll('.wsh')].some((x) => { const k = x.getBoundingClientRect(); return k.left < r.left - 3 || k.right > r.right + 3 || k.top < r.top - 3 || k.bottom > r.bottom + 3; }); let hit = 0;
    // bao khít: chữ ôm theo viền, được vào góc trống của khung, không được chạm các ô (đám mây: lấy phần lõi)
    const tight = /tight|through/.test(e.dataset.wrap ?? ''), ks = tight ? [...e.querySelectorAll('.wsh')].filter((x) => x.querySelector('.wsh-tx')?.textContent.trim()).map((x) => x.getBoundingClientRect()) : [], core = { left: r.left + r.width * 0.15, right: r.right - r.width * 0.15, top: r.top + r.height * 0.15, bottom: r.bottom - r.height * 0.15 }, solid = tight ? (ks.length ? ks : [core]) : [r];
    const w = document.createTreeWalker(ed, 4), g = document.createRange(); for (let n; (n = w.nextNode());) { if (n.parentElement.closest('.wsh, .obj-group')) continue; g.selectNodeContents(n); for (const c of g.getClientRects()) if (c.width > 2 && solid.some((r) => c.left < r.right - 2 && c.right > r.left + 2 && c.top < r.bottom - 4 && c.bottom > r.top + 4)) hit++; }
    const over = [...e.querySelectorAll('.wsh-tx')].some((t) => t.scrollHeight > t.clientHeight + 3), fr = document.querySelector(H + '.obj-layer .obj-box')?.getBoundingClientRect();
    return { ...q(r), W: ed.clientWidth, wrap: e.dataset.wrap ?? 'inline', off, hit, over, fr: fr ? q(fr) : null, ta: [...new Set([...e.querySelectorAll('[data-b]')].map((x) => getComputedStyle(x).textAlign))].join(), on: [...document.querySelectorAll(H + '.ribbon button.active')].map((b) => b.title).filter((t) => /^Căn (trái|giữa|phải)/.test(t)).map((t) => t.slice(0, 8).trim()).join(), ps: [...ed.querySelectorAll(':scope > p')].map((p) => q(p.getBoundingClientRect()).y) };
  }, [H, s]);
  const near = (a, b, m, t = 3) => expect.ok(Math.abs(a - b) <= t, `${m}: ${a.toFixed(1)}, cần ${b.toFixed(1)}`);
  const al = async (n) => { await page.click(`${H}.ribbon button[title^="${n}"]`); await W.settle(page, 350); };
  const size = async (dx, dy) => { const b = await page.locator(H + '.obj-h.br').boundingBox(), x = b.x + b.width / 2, y = b.y + b.height / 2; await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 3 }); await page.mouse.move(x + dx, y + dy, { steps: 3 }); await page.mouse.up(); await W.settle(page, 350); };
  const wrap = async (t) => { await tab('Định dạng hình'); await page.locator(H + '.ribbon button:visible').filter({ hasText: /Chữ quanh/ }).first().click(); await page.locator('.pop-menu [role=menuitem]').filter({ hasText: t }).first().click(); await W.settle(page, 350); await tab('Trang đầu'); };
  const ok = (g, m, t) => { expect.ok(!g.off, m + ': hình con rời khung'); expect.ok(!g.over, m + ': chữ tràn ô'); expect.ok(g.fr, m + ': còn chọn hình'); for (const k of ['x', 'y', 'w', 'h']) near(g.fr[k], g[k], m + ': khung chọn ' + k); expect.equal(g.ta, t, m + ': chữ trong hình giữ nguyên'); };
  for (const kind of ['sma', 'shape']) {
    await mk(kind); if (kind === 'sma') { const g = await st(S.sma); await size(-g.w * 0.45, -g.h * 0.45); } const g0 = await st(S[kind]), t = g0.ta; ok(g0, kind + ' mới chèn', t);
    for (const [w, id] of [['Chữ bao quanh', 'square'], ['Chữ bao khít', 'tight'], ['Chữ ở trên', 'topBottom'], ['Ảnh nằm trước', 'front'], ['Ảnh nằm sau', 'behind'], ['Ảnh cùng', 'inline']]) {
      step(`${kind}, ${w}: căn phải, giữa, trái`); await wrap(w); let g = await st(S[kind]), fl = id === 'front' || id === 'behind'; ok(g, w, t); expect.equal(g.wrap, id); if (!fl) expect.equal(g.hit, 0, w + ': chữ đè hình'); const y = g.y;
      for (const a of ['Căn phải', 'Căn giữa', 'Căn trái']) {
        await al(a); g = await st(S[kind]); const m = `${kind}, ${w}, ${a}`; ok(g, m, t); expect.equal(g.on, a, m); near(g.y, y, m + ': độ cao', 24); if (!fl) { expect.equal(g.hit, 0, m + ': chữ đè hình'); expect.ok(!/front|behind/.test(g.wrap), m + ': ' + g.wrap); }
        if (id !== 'inline') near(a === 'Căn phải' ? g.x + g.w - g.W : a === 'Căn giữa' ? g.x + g.w / 2 - g.W / 2 : g.x, 0, m + ': chỗ đứng');
      }
    }
  }
  step('Bấm vào chữ trong sơ đồ rồi Căn phải: cả sơ đồ dời, Hoàn tác về chỗ cũ');
  await mk('sma'); await size(-300, -170); await wrap('Chữ bao quanh'); await page.locator(H + '.body-ed > p').first().click({ position: { x: 5, y: 8 } }); await wait(700);
  const c = await page.locator(H + '.obj-group .wsh-tx').first().boundingBox(); await page.mouse.click(c.x + c.width / 2, c.y + c.height / 2); await wait(500); const a = await st('.obj-group'); ok(a, 'bấm vào chữ', a.ta); await page.screenshot({ path: join(out, 'object-wrap-bam.png') }); await tab('Trang đầu'); await al('Căn phải'); let g = await st('.obj-group'); ok(g, 'căn phải', a.ta); near(g.x + g.w, g.W, 'sơ đồ sát lề phải'); expect.equal(g.hit, 0);
  await page.screenshot({ path: join(out, 'object-wrap.png') }); await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 400); near((await st('.obj-group')).x, 0, 'Hoàn tác'); await page.keyboard.press('ControlOrMeta+y'); await W.settle(page, 400); g = await st('.obj-group'); near(g.x + g.w, g.W, 'Làm lại');
  step('Lưu, mở lại: đúng chỗ, đúng cỡ, chữ vừa ô'); const f = await W.saveDocx(page, join(out, 'object-wrap.docx')); await W.openDocx(page, baseURL, f, /Đoạn 4/); const k = await st('.obj-group, .wsh[data-ws]'); for (const q of ['x', 'y', 'w', 'h']) near(k[q], g[q], 'mở lại ' + q, 6); expect.ok(!k.off && !k.over && !k.hit, JSON.stringify(k));
};
