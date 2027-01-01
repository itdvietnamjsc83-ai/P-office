/* Góp ý 31/12/2026 – Chia đôi: một phần mềm, một dải trạng thái; vạch chia kéo được; hai vùng độc lập như hai cửa sổ cùng một tệp.
   Chạm vùng nào thì thông tin ở dải dưới và mọi lệnh (độ rộng trang, mức phóng, bố cục…) áp dụng cho vùng đó. Chia trên dưới hoặc trái phải. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'chia-doi.docx');
  execFileSync('python3', ['-c', `import docx,sys
d=docx.Document()
for c in range(1,31):
    d.add_heading('Chương %d'%c,1)
    for k in range(10): d.add_paragraph('Đoạn %d.%d '%(c,k)+'nội dung thử chia đôi màn hình tài liệu dài nhiều trang. '*6)
d.save(sys.argv[1])`, f]);
  const b = page.context().browser(), errs = [];
  const run = async (name, w, h, touch) => {
    const cx = await b.newContext({ hasTouch: touch, isMobile: touch, viewport: { width: w, height: h }, acceptDownloads: true }), p = await cx.newPage(); p.setDefaultTimeout(15000); p.on('pageerror', (e) => errs.push(name + ': ' + e.message));
    if (touch) await p.addInitScript(() => { window.__poMobile = true; window.PoAndroid = { keyboard() {}, takeIntentUri: () => null, immersive() {} }; });
    await p.addInitScript(() => { delete window.showSaveFilePicker; });
    const ff = w < 600 ? 'phone' : touch ? 'tablet' : 'desktop'; await p.goto(baseURL + '?ff=' + ff); await p.waitForSelector('button.launch.open:visible');
    const [fc] = await Promise.all([p.waitForEvent('filechooser'), p.locator('button.launch.open:visible').first().click()]); await fc.setFiles(f); await p.waitForSelector('.body-ed'); await p.waitForFunction(() => document.querySelectorAll('.sheet').length > 20, null, { timeout: 30000 }); await p.waitForTimeout(700);
    const hit = (l) => (touch ? l.tap() : l.click());
    const view = async () => { if (ff === 'phone' && await p.locator('.m-sheet:visible').count()) return; await hit(p.locator(ff === 'phone' ? '.m-tabs button:visible' : ff === 'tablet' ? '.t-tabs button:visible' : 'nav.tabs button:visible', { hasText: /^Xem$/ })); await p.waitForTimeout(300); };
    const cmd = async (t) => { await view(); const l = p.locator('.m-sheet button:visible, .t-bar button:visible, .ribbon button:visible', { hasText: t }).first(); await l.scrollIntoViewIfNeeded(); await hit(l); await p.waitForTimeout(700); if (ff === 'phone' && await p.locator('.m-sheet:visible').count()) { await p.touchscreen.tap(w / 2, 90); await p.waitForTimeout(300); } };
    const st = () => p.evaluate(() => [...document.querySelectorAll('.writer-scroll')].map((s) => { const r = s.getBoundingClientRect(), g = [...s.querySelectorAll('.sheet')].find((x) => x.getBoundingClientRect().height > 100)?.getBoundingClientRect(); return { x: r.left, y: r.top, w: s.clientWidth, h: s.clientHeight, top: s.scrollTop, pg: g ? g.width : 0, n: s.querySelectorAll('.body-sec > .sheet').length, t: s.querySelector('.body-ed').textContent }; }));
    const bar = () => p.evaluate(() => document.querySelector('.statusbar .st-left')?.innerText.replace(/\s+/g, ' ') ?? '');
    const pageNo = async () => +(/Trang (\d+)/.exec(await bar())?.[1] ?? 0);
    const at = async (i) => { const s = (await st())[i]; if (touch) await p.touchscreen.tap(s.x + s.w * 0.45, s.y + s.h * 0.5); else await p.mouse.click(s.x + s.w * 0.45, s.y + s.h * 0.5); await p.waitForTimeout(450); };
    const near = (a, c, m) => expect.ok(Math.abs(a - c) < 1.5, `${name}: ${m} (${a} – ${c})`);

    step(name + ': chia đôi, chỉ một dải trạng thái, một thanh lệnh, hai vùng cùng số trang'); const n0 = (await st())[0].n; await cmd('Chia đôi');
    // bảng Chia màn hình mở với “Cùng tệp này” chọn sẵn
    const dl = p.locator('.dlg[aria-label="Chia màn hình"]'); await dl.waitFor(); expect.ok(await dl.locator('section[aria-label="Cùng tệp này"] input').isChecked()); await hit(dl.locator('.sbs-kind', { hasText: 'Chia ngang' })); await hit(dl.locator('.btn.primary')); await p.waitForTimeout(1500);
    let s = await st(); expect.equal(s.length, 2); expect.equal(s[0].n, n0); expect.equal(s[1].n, n0); expect.equal(await p.locator('.statusbar').count(), 1); expect.equal(await p.locator('iframe:visible').count(), 0); expect.equal(await p.locator('.ribbon:visible, .t-bar:visible, .m-tabs:visible').count(), 1);

    step(name + ': cuộn riêng; chạm vùng nào thì số trang theo vùng đó');
    await p.evaluate(() => { document.querySelectorAll('.writer-scroll')[1].scrollTop = 1e6; }); await p.waitForTimeout(500); s = await st(); expect.ok(s[0].top < 50 && s[1].top > 3000);
    await at(1); if (ff !== 'phone') expect.ok((await pageNo()) > n0 - 3, 'dưới: ' + (await bar())); await at(0); if (ff !== 'phone') expect.ok((await pageNo()) <= 2, 'trên: ' + (await bar()));
    s = await st(); expect.ok(s[1].top > 3000, 'vùng kia không nhảy');

    step(name + ': Độ rộng trang, mức phóng chỉ đổi ở vùng đang dùng');
    for (const i of [1, 0]) {
      await at(i); await cmd('100%').catch(() => {}); let a = await st(); await at(i); await cmd('Độ rộng trang'); const c = await st(), k = 1 - i;
      expect.ok(c[i].pg > c[i].w - 72 && c[i].pg <= c[i].w + 1, `${name}: vùng ${i} vừa bề ngang (${c[i].pg} / ${c[i].w})`); near(c[k].pg, a[k].pg, 'vùng kia giữ mức phóng'); near(c[k].top, a[k].top, 'vùng kia giữ chỗ cuộn');
    }

    step(name + ': Cuộn đồng bộ bật, tắt'); await at(0); const sync = async (i) => { const y = await st(); await p.evaluate((i) => { document.querySelectorAll('.writer-scroll')[i].scrollTop -= 0; }, i); await p.evaluate(([i, d]) => { document.querySelectorAll('.writer-scroll')[i].scrollTop += d; }, [i, i ? -300 : 300]); await p.waitForTimeout(400); const z = await st(); return z.map((v, k) => v.top - y[k].top); };
    let d = await sync(0); expect.ok(d[0] > 200 && Math.abs(d[1]) < 2, 'mặc định cuộn riêng ' + d); await p.evaluate(() => { document.querySelectorAll('.writer-scroll')[0].scrollTop = 3000; }); await p.waitForTimeout(300); await cmd('Cuộn đồng bộ'); d = await sync(1); expect.ok(d[0] < -100 && d[1] < -200, 'bật: cuộn theo ' + d); await cmd('Cuộn đồng bộ'); d = await sync(1); expect.ok(Math.abs(d[0]) < 2, 'tắt lại ' + d);

    step(name + ': gõ ở vùng dưới, vùng trên có theo, không đổi chỗ xem; Hoàn tác'); await at(1); const a1 = await st(); await p.keyboard.type('ZQVUNGDUOI'); await p.waitForTimeout(1500); s = await st(); expect.ok(s[0].t.includes('ZQVUNGDUOI') && s[1].t.includes('ZQVUNGDUOI')); near(s[0].top, a1[0].top, 'vùng trên đứng yên khi vùng dưới gõ'); expect.equal(s[0].n, s[1].n);
    await p.keyboard.press('ControlOrMeta+z'); await p.waitForTimeout(1300); s = await st(); expect.ok(!s[0].t.includes('ZQVUNGDUOI') && !s[1].t.includes('ZQVUNGDUOI'));
    step(name + ': gõ ở vùng trên, vùng dưới có theo'); await at(0); await p.keyboard.type('ZQTREN'); await p.waitForTimeout(1500); s = await st(); expect.ok(s[0].t.includes('ZQTREN') && s[1].t.includes('ZQTREN'));

    step(name + ': kéo vạch chia'); const g = () => p.locator('.writer-split-bar').boundingBox(); let q = await g(); const h0 = (await st()).map((x) => x.h);
    await p.mouse.move(q.x + q.width / 2, q.y + q.height / 2); await p.mouse.down(); await p.mouse.move(q.x + q.width / 2, q.y - 80, { steps: 5 }); await p.mouse.up(); await p.waitForTimeout(400); s = await st(); expect.ok(s[0].h < h0[0] - 60 && s[1].h > h0[1] + 60);

    step(name + ': chuyển sang trái và phải, vạch kéo ngang, hai vùng vẫn riêng');
    await view(); await p.evaluate(() => 0); const btn = p.locator('.m-sheet, .t-bar, .ribbon').locator('button:visible', { hasText: 'Bỏ chia' }).first(); await btn.scrollIntoViewIfNeeded();
    const caret = p.locator('.m-sheet:visible, .t-bar:visible, .ribbon:visible').locator('*:has(> button:has-text("Bỏ chia")) > button').last(); await hit(caret); await p.waitForTimeout(350); await hit(p.locator('button:visible, [role=menuitem]:visible, [role=menuitemradio]:visible', { hasText: 'Chia dọc' }).first()); await p.waitForTimeout(700);
    if (ff === 'phone' && await p.locator('.m-sheet:visible').count()) { await p.touchscreen.tap(w / 2, 90); await p.waitForTimeout(300); }
    s = await st(); expect.equal(s.length, 2); expect.ok(s[1].x > s[0].x + s[0].w && Math.abs(s[0].w - s[1].w) < 20, JSON.stringify(s.map((x) => [x.x, x.w]))); near(s[0].y, s[1].y, 'cùng hàng'); for (const v of s) expect.ok(v.pg <= v.w + 1, `${name}: chia dọc thì trang vừa bề ngang vùng (${v.pg} / ${v.w})`);
    if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}/chia-${ff}.png` });
    q = await g(); await p.mouse.move(q.x + q.width / 2, q.y + q.height / 2); await p.mouse.down(); await p.mouse.move(q.x + q.width / 2 + 60, q.y + q.height / 2, { steps: 5 }); await p.mouse.up(); await p.waitForTimeout(400); const s2 = await st(); expect.ok(s2[0].w > s[0].w + 40 && s2[1].w < s[1].w - 40);

    step(name + ': Tập trung chỉ một lần, cả hai vùng'); await at(1); await cmd('Tập trung'); expect.equal(await p.locator(touch ? '.statusbar:visible' : '.ribbon:visible').count(), 0); expect.equal((await st()).length, 2); await p.waitForTimeout(300);
    const ex = p.locator('button:visible', { hasText: 'Thoát' }).first(); if (await ex.count()) await hit(ex); else await p.keyboard.press('Escape'); await p.waitForTimeout(500); expect.equal(await p.locator(ff === 'phone' ? '.m-tabs:visible' : '.statusbar:visible').count(), 1);

    step(name + ': bỏ chia thì còn một vùng, chữ còn nguyên'); await cmd('Bỏ chia'); s = await st(); expect.equal(s.length, 1); expect.ok(s[0].t.includes('ZQTREN')); expect.ok(Math.abs(s[0].w - w) < (touch ? 30 : 700));
    await cx.close();
  };
  const only = process.env.ONLY; for (const a of [['máy tính', 1280, 800, false], ['màn trong', 816, 906, true], ['màn ngoài', 384, 832, true]]) if (!only || a[0] === only) await run(...a);
  expect.deepEqual(errs, []);
};
