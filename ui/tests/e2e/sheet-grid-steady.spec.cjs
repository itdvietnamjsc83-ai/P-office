const { expect } = { expect: require('assert') };
/* S65 – lưới đứng yên và thẳng hàng như Excel: đường kẻ của tiêu đề và của ô nằm đúng một điểm ảnh; cuộn thì chỉ phần động chạy, khung vùng in đi cùng ô */
module.exports = async ({ page: P0, baseURL, step }) => {
  const SC = '.sheet-scroll';
  for (const dpr of [1, 1.25]) {
    // phóng màn hình thật (như Windows 125 %) phải đặt lúc mở trình duyệt: deviceScaleFactor chỉ phóng ảnh sau khi dàn trang, nét không được làm tròn như trên máy thật
    if (dpr !== 1 && P0.context().browser().browserType().name() !== 'chromium') continue;
    const br = dpr === 1 ? null : await P0.context().browser().browserType().launch({ executablePath: process.env.PW_CHROMIUM || undefined, args: [`--force-device-scale-factor=${dpr}`, '--window-size=1200,760'] });
    const ctx = await (br ?? P0.context().browser()).newContext(br ? { viewport: null } : { viewport: { width: 1200, height: 760 } });
    const page = await ctx.newPage(); await page.goto(baseURL + '#sheet'); await page.waitForSelector('td[data-a="A1"]');
    const go = async (a) => { await page.fill('.namebox', a); await page.press('.namebox', 'Enter'); };
    const set = async (a, t) => { await go(a); await page.keyboard.type(t); await page.keyboard.press('Enter'); };
    await set('B6', 'Chữ dài có xuống dòng nhiều lần cho hàng cao lên'); await set('B9', 'Chữ to'); await set('A1', 'Tiêu đề gộp vắt qua đường cố định của cả bảng'); await set('F70', '1');
    await go('B6'); await page.click('.ribbon button[title*="Xuống dòng"]');
    await go('A1:F60'); await page.click('.ribbon button.rb-caret[title="Viền ô – tùy chọn"]'); await page.click('.pop-menu .pm-item:has-text("Tất cả viền")');
    await go('C4'); await page.locator('.tabs button:text-is("Xem")').first().click(); await page.locator('.ribbon button:has-text("Cố định ngăn")').first().click(); await page.locator('.pop-menu button:has-text("Cố định ngăn")').first().click();
    await page.waitForSelector(`${SC} td.frz`); await go('H20'); await page.waitForTimeout(300);

    step(`Màn hình ${dpr * 100} %: đường kẻ của A B C và 1 2 3 thẳng một mạch với đường kẻ ô, mỗi nét đúng một điểm ảnh`);
    const scroll = async (x, y) => { await page.$eval(SC, (e, [x, y]) => e.scrollTo(x, y), [x, y]); await page.waitForTimeout(250); };
    for (const [x, y] of [[0, 0], [130, 333]]) {
      await scroll(x, y);
      const img = (await page.screenshot({ scale: 'device' })).toString('base64');
      const bad = await page.evaluate(async ({ img, SC, dpr }) => {
        const im = new Image(); im.src = 'data:image/png;base64,' + img; await im.decode(); const cv = document.createElement('canvas'); cv.width = im.width; cv.height = im.height; const g = cv.getContext('2d'); g.drawImage(im, 0, 0);
        const S = document.querySelector(SC), b = S.getBoundingClientRect(), out = [];
        // các điểm ảnh khác nền trong khoảng ±4 điểm quanh mép
        const run = (cx, cy, hz) => { const n = 4, w = 2 * n + 1, X = Math.round(cx * dpr), Y = Math.round(cy * dpr); const d = hz ? g.getImageData(X - n, Y, w, 1).data : g.getImageData(X, Y - n, 1, w).data; const p = [...Array(w)].map((_, i) => d[i * 4] * .3 + d[i * 4 + 1] * .6 + d[i * 4 + 2] * .1), bg = Math.max(...p); return p.map((v, i) => (bg - v > 8 ? i - n + (hz ? X : Y) : null)).filter((v) => v !== null); };
        const at = (a) => S.querySelector(`td[data-a="${a}"]`).getBoundingClientRect(), th = [...S.querySelectorAll('.cells thead th')], hb = th[0].getBoundingClientRect();
        for (const c of ['A', 'C', 'D', 'E']) { const h = th[' ABCDE'.indexOf(c)].getBoundingClientRect(); if (h.right < at('B2').right && c !== 'A') continue;
          const want = run(h.right, hb.top + 6, true).join(); for (const r of [2, 3, 12]) { const q = at(c + r); if (q.top < b.top + 90 && r > 3) continue; const got = run(q.right, q.top + 6, true).join(); if (got !== want || /,/.test(got)) out.push([c + r, want, got]); } }
        for (const r of [2, 9, 12]) { const tr = S.querySelector(`tr[data-r="${r - 1}"] > th`).getBoundingClientRect(); if (r > 3 && tr.top < at('A3').bottom) continue; const want = run(tr.left + 5, tr.bottom, false).join(); for (const c of ['A', 'E']) { const q = at(c + r), got = run(q.right - 8, q.bottom, false).join(); if (got !== want || /,/.test(got)) out.push([c + r + ' ngang', want, got]); } }
        return out;
      }, { img, SC, dpr });
      expect.deepEqual(bad, [], `cuộn (${x},${y}): nét lệch hoặc nhòe – ${JSON.stringify(bad.slice(0, 8))}`);
    }
    if (dpr !== 1) { await br.close(); continue; }

    step('Cuộn lên xuống, sang ngang: ô động chạy đúng bằng quãng cuộn, ô cố định đứng yên, khung vùng in đi cùng ô, thanh cuộn không đổi cỡ');
    await page.click('button.st-view[title="Xem ngắt trang"]'); await page.waitForSelector('.pb-area'); await scroll(0, 0);
    await page.evaluate((SC) => { const S = document.querySelector(SC); window.L = []; const f = () => { const m = {}; S.querySelectorAll('td[data-a]').forEach((t) => { if (!/^[A-H]\d+$/.test(t.dataset.a)) return; const q = t.getBoundingClientRect(); m[t.dataset.a] = [q.left, q.top, q.height]; }); const areas = [...S.querySelectorAll('.pb-area')].map((e) => { const q = e.getBoundingClientRect(); return [q.left, q.top]; }); L.push({ x: S.scrollLeft, y: S.scrollTop, h: S.scrollHeight, m, areas }); window.raf = requestAnimationFrame(f); }; f(); }, SC);
    const b = await page.locator(SC).boundingBox(); await page.mouse.move(b.x + 500, b.y + 300);
    for (const [dx, dy, n] of [[0, 120, 22], [0, -120, 24], [0, 700, 4], [0, -700, 5], [90, 0, 8], [-90, 0, 10]]) for (let i = 0; i < n; i++) { await page.mouse.wheel(dx, dy); await page.waitForTimeout(25); }
    await page.waitForTimeout(300);
    const r = await page.evaluate(() => { cancelAnimationFrame(raf); const bad = []; let moved = 0; for (let i = 1; i < L.length; i++) { const p = L[i - 1], q = L[i], dy = q.y - p.y, dx = q.x - p.x; if (dy || dx) moved++;
      for (const a in q.m) { if (!p.m[a]) continue; const fc = /^[AB]\d/.test(a), fr = +a.slice(1) <= 3, ex = q.m[a][0] - p.m[a][0] + (fc ? 0 : dx), ey = q.m[a][1] - p.m[a][1] + (fr ? 0 : dy); if (Math.abs(ex) > .6 || Math.abs(ey) > .6 || Math.abs(q.m[a][2] - p.m[a][2]) > .5) bad.push([a, ex, ey, q.y]); }
      const stay = [[0, 0], [1, 0], [0, 1], [1, 1]]; q.areas.forEach((o, k) => { const e = p.areas[k]; if (e && !stay.some(([sx, sy]) => Math.abs(o[0] - e[0] + (sx ? 0 : dx)) < .6 && Math.abs(o[1] - e[1] + (sy ? 0 : dy)) < .6)) bad.push(['khung', k, o, e, dx, dy]); }); }
      return { moved, bad: bad.length, ex: bad.slice(0, 5), hs: [...new Set(L.map((x) => x.h))] }; });
    expect.ok(r.moved > 40, 'có cuộn thật: ' + r.moved); expect.equal(r.bad, 0, 'ô nhảy: ' + JSON.stringify(r.ex)); expect.ok(r.hs.length <= 2, 'chiều cao cuộn ổn định: ' + r.hs);
    await ctx.close();
  }
};
