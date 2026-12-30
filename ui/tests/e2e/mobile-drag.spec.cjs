/* 26/12/2026 – vận hành thử bằng ngón tay ngoài Slide: mã kéo của Writer/Sheet/hộp thoại chỉ nghe chuột nên trước đây ngón tay không kéo được.
   Kiểm: Sheet – biểu đồ chưa chọn thì vuốt là cuộn, chạm chọn rồi kéo được; vạch kép đổi rộng cột/cao hàng; kéo hộp thoại. Writer – đổi cỡ,
   kéo ảnh, kéo xong màn hình không nhảy về con trỏ; đường cột kéo ngang được, vuốt dọc vẫn cuộn; đường hàng giữ rồi kéo; trang dọc nằm giữa
   màn khi tệp có trang ngang. Slide – vuốt chuyển trang và vẽ bút khi trình chiếu. Điện thoại – hộp thoại không phải cuộn ngang. */
const { execFileSync } = require('node:child_process'); const { join } = require('node:path'); const { mkdtempSync } = require('node:fs'); const { tmpdir } = require('node:os');
module.exports = async ({ browser, baseURL, expect, step }) => {
  const fx = join(__dirname, '..', 'fixtures'), dir = mkdtempSync(join(tmpdir(), 'mdrag-'));
  for (const m of ['excel', 'pptx', 'word']) execFileSync('python3', ['-I', join(fx, 'mau-thu', `make_mau_${m}.py`), dir]);
  const H = '.doc-host:not([hidden]) ';
  const open = async (ff, file) => {
    const ctx = await browser.newContext({ viewport: ff === 'phone' ? { width: 412, height: 892 } : { width: 712, height: 829 }, hasTouch: true, isMobile: true });
    const page = await ctx.newPage(); await page.goto(baseURL + '?ff=' + ff);
    const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(join(dir, file)); await page.waitForTimeout(2200);
    const cdp = await ctx.newCDPSession(page); const T = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts });
    const box = async (s, i = 0) => { const r = await page.locator(H + s).nth(i).boundingBox(); return { x: r.x + r.width / 2, y: r.y + r.height / 2, l: r.x, t: r.y, w: r.width, h: r.height }; };
    const tap = async (q) => { await page.touchscreen.tap(q.x, q.y); await page.waitForTimeout(350); };
    const drag = async (a, dx, dy, pre = 0) => { await T('touchStart', [{ x: a.x, y: a.y }]); if (pre) await page.waitForTimeout(pre); for (let i = 1; i <= 10; i++) { await T('touchMove', [{ x: a.x + (dx * i) / 10, y: a.y + (dy * i) / 10 }]); await page.waitForTimeout(16); } await T('touchEnd', []); await page.waitForTimeout(400); };
    const top = (s) => page.evaluate((q) => document.querySelector(q).scrollTop, H + s);
    const see = (s, i, y) => page.evaluate(([h, s, i, y]) => { const e = document.querySelectorAll(h + s)[i]; const c = document.querySelector(h + '.writer-scroll'); c.scrollTop += e.getBoundingClientRect().top - y; }, [H, s, i, y]).then(() => page.waitForTimeout(400));
    return { ctx, page, box, tap, drag, top, see };
  };
  const ok = (a, b, m, d = 3) => expect.ok(Math.abs(a - b) <= d, `${m}: ${a} (cần ${b})`);
  {
    const { ctx, page, box, tap, drag, top } = await open('tablet', '06-bang-tinh.xlsx');
    step('Sheet: chọn cột C, kéo vạch kép → rộng thêm 40; chọn hàng 7, kéo vạch → cao thêm 30');
    const th = await box('thead th', 3); await tap(th); await drag(await box('.tsel-h.rsz i'), 40, 0); ok((await box('thead th', 3)).w - th.w, 40, 'rộng cột');
    const rh = await box('tr[data-r="6"] > th'); await tap(rh); await drag(await box('.tsel-h.rsz i'), 0, 30); ok((await box('tr[data-r="6"] > th')).h - rh.h, 30, 'cao hàng');
    step('Sheet: biểu đồ chưa chọn – vuốt là cuộn; chạm chọn rồi kéo → dời; chạm hai lần → hộp Sửa biểu đồ, kéo hộp bằng thanh tiêu đề');
    await tap(await box('button:has-text("Biểu đồ")', 0).catch(() => box('.st-tab:has-text("Biểu đồ")')));
    let c = await box('.sh-chart'); await drag({ x: 550, y: 480 }, 0, -120); expect.ok((await top('.sheet-scroll')) > 60, 'vuốt trên biểu đồ chưa chọn vẫn cuộn');
    await page.evaluate((h) => document.querySelector(h + '.sheet-scroll').scrollTo(0, 0), H); await page.waitForTimeout(300);
    await tap({ x: 550, y: 450 }); await drag({ x: 550, y: 450 }, -40, 50); const d = await box('.sh-chart'); ok(d.l - c.l, -40, 'dời ngang'); ok(d.t - c.t, 50, 'dời dọc'); ok(await top('.sheet-scroll'), 0, 'không cuộn');
    await page.touchscreen.tap(540, 470); await page.waitForTimeout(80); await page.touchscreen.tap(540, 470); await page.waitForSelector('.dlg'); const hd = await page.locator('.dlg-head').boundingBox();
    await drag({ x: hd.x + 80, y: hd.y + 14 }, 0, 50); ok((await page.locator('.dlg-head').boundingBox()).y - hd.y, 50, 'kéo hộp thoại');
    await ctx.close();
  }
  for (const ff of ['phone', 'tablet']) {
    const who = ff === 'phone' ? 'Điện thoại' : 'Màn trong';
    step(`Writer, ${who}: kéo tay nắm đổi cỡ ảnh, kéo ảnh nổi đi, màn hình đứng yên`);
    const a = await open(ff, '03-hinh-ve.docx');
    await a.see('.body-ed img', 2, 300); let q = await a.box('.body-ed img', 2); await a.tap(q); const s0 = await a.top('.writer-scroll');
    await a.drag(await a.box('.obj-h.br'), 30, 20); let d = await a.box('.body-ed img', 2); ok(d.w - q.w, 30, who + ' rộng ảnh'); ok(d.h - q.h, 20, who + ' cao ảnh');
    q = d; await a.drag(await a.box('.obj-box'), 0, 40); ok(await a.top('.writer-scroll'), s0, who + ' không nhảy màn hình'); d = await a.box('.body-ed img', 2); ok(d.t - q.t, 40, who + ' dời ảnh', 14);
    await a.ctx.close();
    step(`Writer, ${who}: tệp có trang ngang – trang dọc nằm giữa màn; kéo ngang đường cột, vuốt dọc trên đường cột, giữ rồi kéo đường hàng`);
    const b = await open(ff, '02-bang-dai.docx'); const pg = await b.box('.body-sec > .sheet'); if (pg.w <= (ff === 'phone' ? 412 : 712)) ok(pg.x, (ff === 'phone' ? 412 : 712) / 2, who + ' trang giữa màn', 10);
    const cell = '.body-ed table tr:nth-child(3) td'; let c = await b.box(cell); await b.tap(c); const bar = await b.box('.tt-colresize', 1);
    await b.drag({ x: bar.x, y: c.y }, 24, 0); ok((await b.box(cell)).w - c.w, 24, who + ' rộng cột bảng');
    const t0 = await b.top('.writer-scroll'); await b.drag({ x: (await b.box('.tt-colresize', 1)).x, y: 500 }, 0, -100); expect.ok((await b.top('.writer-scroll')) - t0 > 60, who + ' vuốt dọc trên đường cột phải cuộn'); ok((await b.box(cell)).w - c.w, 24, who + ' vuốt dọc không đổi cột');
    await b.see('.body-ed table tr:nth-child(3)', 0, 260); c = await b.box(cell); await b.tap(c); c = await b.box(cell); await b.drag({ x: c.x, y: c.t + c.h }, 0, 40, 340); ok((await b.box(cell)).h - c.h, 40, who + ' cao hàng bảng');
    c = await b.box(cell); await b.tap(c); c = await b.box(cell); await b.drag({ x: c.x, y: c.t + c.h }, 0, 30, 800); ok((await b.box(cell)).h - c.h, 30, who + ' giữ lâu rồi kéo vẫn đổi cao hàng'); expect.equal(await b.page.locator('[role="menu"]').count(), 0, who + ' giữ rồi kéo không bật menu');
    await b.ctx.close();
  }
  step('Slide: vuốt trái/phải chuyển trang khi trình chiếu; cầm bút thì ngón tay vẽ, không chuyển trang; trang chiếu vừa màn trong');
  const s = await open('tablet', '07-trinh-chieu.pptx'); const st = await s.box('.slide:not(.thumb .slide)').catch(() => null);
  const big = await s.page.evaluate((h) => [...document.querySelectorAll(h + '.slide')].filter((e) => !e.closest('.thumb')).map((e) => e.getBoundingClientRect()).map((r) => [r.left, r.right])[0], H); expect.ok(big[0] >= 200 && big[1] <= 712, 'trang chiếu vừa màn: ' + big + (st ? '' : ''));
  await s.page.keyboard.press('F5'); await s.page.waitForSelector('.show'); await s.page.waitForTimeout(600); const txt = () => s.page.locator('.show .slide').first().innerText(); const t1 = await txt();
  await s.drag({ x: 560, y: 400 }, -350, 0); const t2 = await txt(); expect.ok(t2 !== t1, 'vuốt trái sang trang sau'); await s.drag({ x: 150, y: 400 }, 350, 0); expect.equal(await txt(), t1, 'vuốt phải về trang trước');
  await s.page.keyboard.press('Control+p'); await s.drag({ x: 200, y: 350 }, 250, 40); expect.equal(await txt(), t1, 'đang vẽ không chuyển trang'); expect.ok((await s.page.locator('.show svg :is(path, polyline)').count()) > 0, 'có nét bút');
  await s.ctx.close();
  step('Điện thoại: hộp Phông chữ, Đoạn văn không phải cuộn ngang, thẻ trong hộp hiện đủ');
  const p = await open('phone', '01-phong-chu.docx');
  for (const t of ['Mở hộp thoại Phông chữ', 'Mở hộp thoại Đoạn văn']) {
    await p.page.locator(H + '.m-bar button:has-text("Trang đầu")').first().click(); await p.page.waitForTimeout(200);
    if (!(await p.page.locator(`.m-sheet button[title^="${t}"]`).count())) { await p.page.locator('.t-more-btn').first().click(); await p.page.waitForTimeout(200); }
    await p.page.evaluate((t) => document.querySelector(`.m-sheet button[title^="${t}"]`).click(), t); await p.page.waitForSelector('.dlg');
    const r = await p.page.evaluate(() => { const b = document.querySelector('.dlg-body'); return [b.scrollWidth - b.clientWidth, document.querySelector('.dlg .seg').getBoundingClientRect().height]; });
    expect.ok(r[0] <= 2 && r[1] > 20, t + ' ' + r); await p.page.keyboard.press('Escape'); await p.page.waitForTimeout(200);
  }
  await p.ctx.close();
};
