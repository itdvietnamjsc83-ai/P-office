/* 30/12/2026 09:26 (S79): chỉ mở lên xem (phóng to, thu nhỏ, đổi cách xem, cuộn) thì trang tính, trang in, vạch ngắt trang và thiết lập
   phải giữ nguyên. Safari 27 từng vẽ cột rộng ra khi phóng to nên vạch xanh cắt ngang cột cuối. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'zoom-stable.xlsx'); execFileSync('python3', ['-I', join(fixtures, 'make_zoom_stable.py'), f]);
  const files = process.env.ZFILES ? process.env.ZFILES.split('|') : [f];
  await page.setViewportSize({ width: 1500, height: 950 });
  const G = '.doc-host:not([hidden]) .sheet-scroll:not(.pane) ';
  for (const x of files) {
    await page.goto('about:blank'); await page.goto(baseURL);
    const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(x);
    await page.waitForSelector(G + 'td[data-a]'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(400);
    const print = async () => {
      await page.keyboard.press('Control+p'); await page.waitForSelector('.print-page .big-print'); await page.waitForTimeout(250);
      await page.evaluate(() => { window.__poPrint = undefined; }); await page.click('.print-page .big-print'); await page.waitForFunction(() => !!window.__poPrint);
      const h = await page.evaluate(() => window.__poPrint.html); await page.keyboard.press('Escape'); await page.waitForSelector('.backstage', { state: 'detached' }); return h;
    };
    const setZoom = async (z) => { await page.evaluate(([G, z]) => { const r = [...document.querySelectorAll('.statusbar input[type=range], input[type=range]')].filter((e) => e.offsetWidth).pop(); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(r, String(z)); r.dispatchEvent(new Event('input', { bubbles: true })); r.dispatchEvent(new Event('change', { bubbles: true })); }, [G, z]); await page.waitForTimeout(350); };
    /** kích thước ở 100 %: cột, hàng, chỗ xuống dòng của từng ô đang thấy, khung vùng in so với mép ô */
    const look = () => page.evaluate((G) => {
      const g = document.querySelector(G + '.grid'), z = +g.style.zoom || 1, o = g.getBoundingClientRect(), q = (v) => v / z, R = (e) => e.getBoundingClientRect();
      const cols = [...document.querySelectorAll(G + 'table.cells > colgroup > col')].map((c) => parseFloat(c.style.width)), th = [...document.querySelectorAll(G + 'thead th')];
      const bad = th.map((t, i) => (Math.abs(q(R(t).width) - cols[i]) > 0.6 ? `cột ${i}: ${q(R(t).width).toFixed(1)}/${cols[i]}` : '')).filter(Boolean);
      const rows = {}, wraps = {};
      for (const tr of document.querySelectorAll(G + 'tbody tr[data-r]')) rows[tr.dataset.r] = q(R(tr).height);
      for (const td of document.querySelectorAll(G + 'td[data-a]')) { const s = td.textContent; if (s.length < 12) continue; const w = document.createTreeWalker(td, 4), r = document.createRange(); let y = null, l = []; for (let n; (n = w.nextNode());) for (let i = 0; i < n.length; i++) { r.setStart(n, i); r.setEnd(n, i + 1); const b = r.getClientRects()[0]; if (!b || !b.width || /\s/.test(n.data[i])) continue; const m = b.top + b.height / 2; if (y === null || Math.abs(m - y) > b.height * 0.5) { l.push(''); y = m; } l[l.length - 1] += n.data[i]; } wraps[td.dataset.a] = l.join('/'); }
      const a = document.querySelector(G + '.pb-area'), edges = th.map((t) => R(t).right), aR = a && R(a).right - 1, aB = a && R(a).bottom - 1; /* nét 2 điểm ảnh màn hình ở mọi mức phóng: điểm ảnh ngoài nằm quá mép ô */
      const off = a ? Math.min(...edges.map((e) => Math.abs(e - aR) / z)) : 0, wantR = a ? q(aR - o.left) : 0;
      const by = a ? Math.min(...[...document.querySelectorAll(G + 'tbody tr[data-r]')].map((t) => Math.abs(R(t).bottom - aB) / z)) : 0;
      const lines = [...document.querySelectorAll(G + '.pb-line.col')].map((l) => Math.min(...edges.map((e) => Math.abs(e - R(l).left - 3 * z) / z))).filter((v) => v > 1.6).length;
      return { bad, rows, wraps, off, wantR, by, seenB: a && R(a).bottom < R(document.querySelector(G)).bottom, lines, fields: document.querySelectorAll(G + '.page-wm').length };
    }, G.trim ? G : G);
    const tabs = await page.locator('.sheet-tabs:visible button:not(.add)').count();
    for (let t = 0; t < Math.min(tabs, +(process.env.ZTABS || 9)); t++) {
      if (t) { await page.locator('.sheet-tabs:visible button:not(.add)').nth(t).click(); await page.waitForTimeout(300); }
      const nm = x.split('/').pop().slice(0, 24) + ' #' + t;
      await page.locator('button.st-view[title="Xem ngắt trang"]:visible').first().click(); await page.waitForTimeout(300);
      await setZoom(100); const base = await look(), p0 = await print(); expect.equal(base.bad.join(), '', nm + ': 100 % cột đúng độ rộng');
      step(nm + ': phóng 25–400 %: cột, hàng, chỗ xuống dòng, vạch xanh giữ nguyên');
      for (const z of [25, 60, 90, 110, 125, 150, 190, 260, 400]) {
        await setZoom(z); const n = await look(), e = [];
        if (n.bad.length) e.push('độ rộng cột ' + n.bad.slice(0, 4).join(', '));
        if (n.off > 1.2) e.push('vạch xanh phải lệch mép cột ' + n.off.toFixed(1)); if (Math.abs(n.wantR - base.wantR) > 1.2) e.push(`vùng in ${base.wantR}→${n.wantR}`); if (n.lines) e.push('đường ngắt cột lệch');
        const px = 0.6 + 80 / z; if (n.seenB && n.by > px) e.push('vạch xanh dưới lệch ' + n.by.toFixed(1));
        const hs = Object.keys(n.rows).filter((r) => base.rows[r] !== undefined && Math.abs(n.rows[r] - base.rows[r]) > px); if (hs.length) e.push('chiều cao hàng ' + hs.slice(0, 4).map((r) => `${+r + 1}: ${base.rows[r].toFixed(1)}→${n.rows[r].toFixed(1)}`).join(', '));
        const ws = Object.keys(n.wraps).filter((a) => base.wraps[a] !== undefined && base.wraps[a] !== n.wraps[a]); if (ws.length) e.push(`xuống dòng ${ws.length} ô: ` + ws.slice(0, 3).map((a) => `${a} ${base.wraps[a].slice(0, 200)} → ${n.wraps[a].slice(0, 200)}`).join('; '));
        if (process.env.ZFILES) { if (e.length) console.log('ZZ', nm, z, e.join(' | ')); } else expect.equal(e.join(' | '), '', `${nm} ${z} %`);
      }
      step(nm + ': in ở mức phóng khác, sau khi đổi cách xem và cuộn vẫn đúng như lúc đầu');
      await setZoom(150); let p1 = await print(); if (process.env.ZFILES) { if (p1 !== p0) console.log('ZZ', nm, 'bản in đổi theo mức phóng'); } else expect.ok(p1 === p0, 'bản in không đổi theo mức phóng');
      for (const v of ['Bố cục trang', 'Bình thường', 'Xem ngắt trang']) { const b = page.locator(`button.st-view[title^="${v}"]:visible`); if (await b.count()) await b.first().click(); await page.waitForTimeout(200); }
      await page.evaluate((G) => { const s = document.querySelector(G); s.scrollTop = 900; s.scrollLeft = 300; }, G); await page.waitForTimeout(200);
      await setZoom(80); p1 = await print(); if (process.env.ZFILES) { if (p1 !== p0) console.log('ZZ', nm, 'bản in đổi sau khi đổi cách xem, cuộn'); } else expect.ok(p1 === p0, 'bản in không đổi sau khi đổi cách xem, cuộn');
    }
    if (process.env.ZFILES) continue;
    step('Bỏ gộp ô lúc đang thu nhỏ: chiều cao hàng ghi vào trang tính như khi làm ở 100 %');
    const H = () => page.evaluate((G) => document.querySelector(G + 'tr[data-r="27"]').style.height, G), un = async (z) => {
      await setZoom(z); const nb = page.locator('.namebox:visible').first(); await nb.fill('B28'); await nb.press('Enter'); await page.waitForTimeout(150);
      await page.click('.tabs button:text-is("Trang đầu")'); await page.locator('.ribbon button:visible', { hasText: 'Gộp & căn giữa' }).first().click(); await page.waitForTimeout(250); const h = await H(); await page.keyboard.press('Control+z'); await page.waitForTimeout(250); return h; };
    const h0 = await H(), h100 = await un(100); expect.ok(parseFloat(h100) > parseFloat(h0), 'hàng giữ chiều cao đang thấy ' + h100);
    for (const z of [40, 170]) { const h = await un(z); expect.ok(Math.abs(parseFloat(h) - parseFloat(h100)) <= 1, `bỏ gộp ở ${z} %: ${h} (100 %: ${h100})`); }
  }
};
