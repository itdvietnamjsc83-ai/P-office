// S-134 Chia cửa sổ trang tính như Excel: chia theo phần đang nhìn thấy, ngăn đầy ô, cuộn riêng, kéo vạch, làm việc ở ngăn đang chạm
module.exports = async ({ page, baseURL, expect: assert }) => {
  const say = (v) => JSON.stringify(v), expect = (v) => ({ toBe: (x) => assert.strictEqual(v, x), toBeGreaterThan: (x) => assert.ok(v > x, `${v} phải lớn hơn ${x}`), toBeLessThan: (x) => assert.ok(v < x, `${v} phải nhỏ hơn ${x}`), toMatch: (x) => assert.ok(x.test(v), say(v)), toContain: (x) => assert.ok(v.includes(x), say(v)) });
  const H = '.doc-host:not([hidden]) ', p = page, SH = process.env.SHOT;
  for (const [ff, w, h] of [['desktop', 1280, 800], ['tablet', 1000, 900]]) {
    await p.setViewportSize({ width: w, height: h });
    await p.goto('about:blank'); await p.goto(baseURL + `?ff=${ff}#sheet`); await p.waitForSelector(H + '.cells'); await p.waitForTimeout(400);
    const go = async (a) => { await p.click(H + '.namebox'); await p.keyboard.type(a); await p.keyboard.press('Enter'); await p.waitForTimeout(250); };
    const tab = () => p.locator(H + '.tabs button:text-is("Xem")').first().click();
    const chia = async () => { await tab(); await p.locator(H + 'button.rb-btn').filter({ hasText: /^Chia$/ }).first().click(); await p.waitForTimeout(400); };
    const st = () => p.evaluate((H) => {
      const o = {}; for (const c of document.querySelectorAll(H + '.sp-cell')) {
        const b = c.getBoundingClientRect(), s = c.firstElementChild;
        let first = null; for (const td of c.querySelectorAll('td[data-a]')) { const r = td.getBoundingClientRect(), q = c.querySelector('th.corner').getBoundingClientRect(), hd = c.dataset.pane[0] === 't' ? q.height : 0, hw = c.dataset.pane[1] === 'l' ? q.width : 0; if (r.top >= b.top + hd - 2 && r.left >= b.left + hw - 2) { first = td.dataset.a; break; } }
        // mọi điểm trong ngăn đều có ô, không có khoảng trống
        const at = (x, y) => !!document.elementFromPoint(x, y)?.closest('td[data-a]'), full = at(b.left + 60, b.bottom - 25) && at(b.right - 25, b.top + 45);
        o[c.dataset.pane] = { w: Math.round(b.width), h: Math.round(b.height), top: Math.round(s.scrollTop), left: Math.round(s.scrollLeft), first, full };
      }
      const wr = document.querySelector(H + '.split-wrap')?.getBoundingClientRect(); return { o, bot: wr && Math.round(wr.bottom), W: wr && Math.round(wr.width), Hh: wr && Math.round(wr.height) };
    }, H);
    const ctr = async (k, dx = 120, dy = 60) => { const b = await p.locator(H + `.sp-cell[data-pane=${k}]`).boundingBox(); return [b.x + dx, b.y + dy]; };
    // 1. ô ở giữa màn hình: chia đúng tại ô, bốn ngăn
    await go('A1'); await go('C6'); await chia();
    let s = await st(); expect(Object.keys(s.o).sort().join()).toBe('bl,br,tl,tr');
    expect(s.o.tl.w + s.o.tr.w).toBeGreaterThan(s.W - 14); expect(s.o.tl.h + s.o.bl.h).toBeGreaterThan(s.Hh - 14);
    expect(s.o.br.first).toBe('C6'); expect(s.o.tl.first).toBe('A1'); for (const k in s.o) expect(s.o[k].full).toBe(true);
    if (SH) await p.screenshot({ path: `${SH}/ss-${ff}-1.png` });
    // 2. cuộn ngăn dưới: ngăn trên đứng yên, ngăn trái đi cùng; cuộn ngăn trên: ngăn dưới đứng yên
    await p.mouse.move(...(await ctr('br'))); await p.mouse.wheel(0, 2400); await p.waitForTimeout(500);
    s = await st(); expect(s.o.br.top).toBeGreaterThan(2000); expect(s.o.bl.top).toBe(s.o.br.top); expect(s.o.tr.top).toBe(0); expect(s.o.bl.full && s.o.br.full).toBe(true);
    const bt = s.o.br.top; await p.mouse.move(...(await ctr('tl', 100, 50))); await p.mouse.wheel(0, 3600); await p.waitForTimeout(500);
    s = await st(); expect(s.o.tl.top).toBeGreaterThan(3400); expect(s.o.tr.top).toBe(s.o.tl.top); expect(s.o.br.top).toBe(bt); expect(s.o.tl.full && s.o.tr.full).toBe(true);
    await p.mouse.move(...(await ctr('br'))); await p.mouse.wheel(1500, 0); await p.waitForTimeout(500);
    s = await st(); expect(s.o.tr.left).toBe(s.o.br.left); expect(s.o.br.left).toBeGreaterThan(1000); expect(s.o.tl.left).toBe(0); expect(s.o.br.full).toBe(true);
    await chia(); expect(await p.locator(H + '.split-wrap').count()).toBe(0);
    // 3. ô ở xa (D120): chia theo phần đang nhìn thấy, không đẩy ngăn dưới ra ngoài màn hình
    await go('D120'); await chia(); s = await st();
    expect(s.bot).toBeLessThan(h); expect(s.o.br.h).toBeGreaterThan(35); expect(s.o.br.first).toMatch(/\d{2,3}$/);
    if (SH) await p.screenshot({ path: `${SH}/ss-${ff}-2.png` }); await chia();
    // 4. A1: chia giữa cửa sổ; kéo vạch thấy ngay; gõ ở ngăn trên không kéo ngăn dưới
    await go('A1'); await chia(); s = await st(); expect(Object.keys(s.o).length).toBe(4); expect(Math.abs(s.o.tl.h - s.o.bl.h)).toBeLessThan(80);
    const bar = await p.locator(H + '.split-bar.h').boundingBox(), h0 = s.o.tl.h;
    await p.mouse.move(bar.x + 60, bar.y + bar.height / 2); await p.mouse.down(); await p.mouse.move(bar.x + 60, bar.y - 40, { steps: 4 }); await p.waitForTimeout(80);
    s = await st(); expect(s.o.tl.h).toBeLessThan(h0 - 30); await p.mouse.up(); await p.waitForTimeout(200); const h1 = (await st()).o.tl.h; expect(h1).toBeLessThan(h0 - 30);
    await p.mouse.move(...(await ctr('br'))); await p.mouse.wheel(0, 3000); await p.waitForTimeout(400); const b2 = (await st()).o.br.top;
    const tc = await ctr('tl', 100, 50); await p.mouse.click(...tc); await p.waitForTimeout(150); const cur = await p.locator(H + '.namebox').inputValue();
    await p.keyboard.type('Xin'); await p.waitForTimeout(100); expect(await p.locator(H + '.split-wrap td input, ' + H + '.split-wrap td textarea').count()).toBe(1); await p.keyboard.press('Enter'); await p.waitForTimeout(250);
    s = await st(); expect(s.o.br.top).toBe(b2); expect(await p.locator(H + `.sp-cell[data-pane=tl] td[data-a="${cur}"]`).innerText()).toContain('Xin');
    for (let i = 0; i < 20; i++) await p.keyboard.press('ArrowDown'); await p.waitForTimeout(300); s = await st(); expect(s.o.tl.top).toBeGreaterThan(50); expect(s.o.br.top).toBe(b2);
    if (SH) await p.screenshot({ path: `${SH}/ss-${ff}-3.png` });
    // chọn từ ngăn trên kéo xuống ngăn dưới (Shift + bấm): vùng chọn nối qua hai ngăn
    const bc = await ctr('br', 60, 40); await p.keyboard.down('Shift'); await p.mouse.click(...bc); await p.keyboard.up('Shift'); await p.waitForTimeout(200);
    expect((await st()).o.br.top).toBe(b2);
    // 5. phóng 150 %: các ngăn vẫn đầy; kéo vạch ra mép trên là bỏ vạch ngang, bấm đúp là bỏ vạch dọc
    const bh = await p.locator(H + '.split-bar.h').boundingBox(); await p.mouse.move(bh.x + 60, bh.y + bh.height / 2); await p.mouse.down(); await p.mouse.move(bh.x + 60, bh.y - 900, { steps: 5 }); await p.mouse.up(); await p.waitForTimeout(300);
    s = await st(); expect(Object.keys(s.o).sort().join()).toBe('bl,br'); expect(s.o.bl.full && s.o.br.full).toBe(true);
    await p.locator(H + '.split-bar.v').dblclick(); await p.waitForTimeout(300); expect(await p.locator(H + '.split-wrap').count()).toBe(0);
    // 6. sang trang khác rồi quay lại: còn chia, còn đúng chỗ xem
    await go('A1'); await chia(); await p.mouse.move(...(await ctr('br'))); await p.mouse.wheel(0, 2000); await p.waitForTimeout(400); const b3 = (await st()).o.br.top;
    await p.locator(H + '.sheet-tabs .add').click(); await p.waitForTimeout(400); expect(await p.locator(H + '.split-wrap').count()).toBe(0);
    await p.locator(H + '.sheet-tabs button:not(.add)').first().click(); await p.waitForTimeout(500); s = await st(); expect(Math.abs((s.o.br?.top ?? -99) - b3)).toBeLessThan(3); expect(s.o.tl.top).toBe(0);
  }
};
