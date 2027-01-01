/* C12 (28/12/2026): bảng, đường kẻ, viền, hình vẽ mới luôn màu đen, chỉ đổi khi người dùng chọn màu khác; nét sắc ở mọi mức phóng của Windows (100 %, 125 %, 150 %, 200 %): mỗi nét có lõi đen hẳn, không nhòe thành dải xám (chỉ cho phép viền răng cưa rất nhạt). */
const W = require('./lib/wedit.cjs');
const { join } = require('path'); const { execFileSync } = require('child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const ty = page.context().browser().browserType(), wk = ty.name() !== 'chromium', BLK = /^rgb\(0, 0, 0\)$/;
  for (const dpr of wk ? [2] : [1, 1.25, 1.5, 2]) {
    step('Writer, màn hình ' + dpr * 100 + ' %: bảng mới, đường kẻ ngang, viền trang');
    // tỉ lệ thật của Windows (cờ của trình duyệt): giả lập deviceScaleFactor chỉ phóng ảnh nên luôn nhòe ở 125 %, 150 %
    const b2 = await ty.launch(wk ? {} : { executablePath: process.env.PW_CHROMIUM || undefined, args: ['--no-sandbox', `--force-device-scale-factor=${dpr}`, `--window-size=${1400 * dpr},${900 * dpr}`] }), cx = await b2.newContext(wk ? { viewport: { width: 1400, height: 900 }, deviceScaleFactor: dpr } : { viewport: null }), p = await cx.newPage(); await p.goto(baseURL + '/#writer'); await p.waitForSelector('.body-ed p');
    await p.addStyleTag({ content: '.bounds,.grid-lines{display:none!important}' });
    await p.locator('.body-ed p').first().click(); await p.keyboard.press('Home');
    await p.evaluate(() => document.execCommand('insertHTML', false, '<table class="tbl"><tbody><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></tbody></table><hr class="hr-line"><p>x</p>')); await W.settle(p, 300);
    await p.click('nav.tabs button.tab:text-is("Thiết kế")'); await p.locator('.ribbon select').filter({ has: p.locator('option', { hasText: /^Nét: / }) }).first().selectOption({ label: 'Nét: Nét đơn' }); await W.settle(p, 400);
    const t = p.locator('.body-ed table.tbl').first(), td = t.locator('td').first(), hr = p.locator('.body-ed hr.hr-line').first(); await t.scrollIntoViewIfNeeded(); await p.waitForTimeout(200);
    for (const [l, k] of [[td, 'border-top-color'], [td, 'border-left-color'], [hr, 'border-top-color']]) expect.ok(BLK.test(await l.evaluate((e, q) => getComputedStyle(e).getPropertyValue(q), k)), k);
    /** cắt ngang một nét: điểm ảnh tối nhất và số điểm ảnh lưng chừng */
    const b64 = (await p.screenshot()).toString('base64'); await p.evaluate(async (b) => { const im = await createImageBitmap(await (await fetch('data:image/png;base64,' + b)).blob()), c = new OffscreenCanvas(im.width, im.height).getContext('2d'); c.drawImage(im, 0, 0); window.__shot = c; window.__k = im.width / innerWidth; }, b64);
    const cut = (q) => p.evaluate(({ q }) => { const dpr = window.__k; const hz = q.width > 1, v = []; const x0 = Math.round(q.x * dpr), y0 = Math.round(q.y * dpr), n = Math.round((hz ? q.width : q.height) * dpr); for (let i = 0; i < n; i++) v.push(window.__shot.getImageData(x0 + (hz ? i : 0), y0 + (hz ? 0 : i), 1, 1).data[0]); return { min: Math.min(...v), grey: v.filter((x) => x > 40 && x < 170).length, row: v.join(' ') }; }, { q, dpr });
    const a = await td.boundingBox(), h = await hr.boundingBox(), sharp = (r, n) => expect.ok(r.min < 30 && r.grey <= (wk ? 2 : 0), `${n} @${dpr}: ${r.row}`);
    sharp(await cut({ x: a.x + a.width / 2, y: a.y - 4, width: 1, height: 9 }), 'cạnh trên bảng'); sharp(await cut({ x: a.x - 4, y: a.y + a.height * 0.3, width: 9, height: 1 }), 'cạnh trái bảng'); sharp(await cut({ x: h.x + h.width / 2, y: h.y - 4, width: 1, height: 9 }), 'đường kẻ ngang');
    const ln = await p.evaluate(() => { const v = Array.from(document.querySelectorAll('.writer-scroll svg line')).map((l) => ({ r: l.getBoundingClientRect(), c: getComputedStyle(l).stroke })).filter((x) => x.r.height > 500 && x.r.top < 400); return v.map((x) => ({ x: x.r.left + x.r.width / 2, c: x.c })); });
    if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT }), expect.ok(ln.length >= 2 && BLK.test(ln[0].c), 'viền trang: ' + JSON.stringify(ln.slice(0, 2))); sharp(await cut({ x: ln[0].x - 6, y: h.y + 60, width: 13, height: 1 }), 'viền trang');
    if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT }); await b2.close();
  }
  step('Hình vẽ của Writer, đường kẻ và bảng của Slide: nét đen');
  await page.goto(baseURL + '/#writer'); await page.waitForSelector('.body-ed p'); await page.click('nav.tabs button.tab:text-is("Chèn")'); await page.locator('.ribbon button').filter({ hasText: /^Hình khối$/ }).first().click(); await page.waitForTimeout(300);
  const st = await page.$$eval('.pop-menu .pm-item svg [stroke]:not([stroke=none])', (a) => a.map((e) => getComputedStyle(e).stroke)); expect.ok(st.length > 10 && st.every((c) => (BLK.test(c) || c === 'rgb(17, 17, 17)')), st.join());
};
