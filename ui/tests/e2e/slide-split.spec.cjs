/* 31/12/2026 – Slide: Chia dọc, Chia ngang cùng một bài. Một khung chung (một dải xanh), hai vùng độc lập: trang đang xem, thu phóng, lệnh theo vùng vừa chạm;
   sửa ở vùng nào vùng kia đổi ngay, Hoàn tác chung; cuộn đồng bộ bật, tắt; thêm trang ở vùng này không làm vùng kia nhảy trang; bỏ chia về như cũ. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden]) ', A = H + '.work-center > .sl-center', B = H + '.writer-split .sl-center', br = page.context().browser();
  for (const [ten, w, h, q] of [['máy tính', 1360, 820, 'desktop'], ['màn trong', 906, 816, 'tablet']]) {
    if (process.env.ONLY && process.env.ONLY !== ten) continue;
    const touch = q !== 'desktop', cx = await br.newContext({ viewport: { width: w, height: h }, ...(touch ? { hasTouch: true, isMobile: true } : {}) }), p = await cx.newPage(), errs = [];
    p.setDefaultTimeout(9000); p.on('pageerror', (e) => errs.push(e.message)); if (touch) await p.addInitScript(() => { window.__poMobile = true; });
    const stat = () => p.$eval(H + '.statusbar', (e) => e.textContent), zoom = () => p.evaluate((H) => [...document.querySelectorAll(H + '.statusbar button')].map((b) => b.textContent).find((t) => /^\d+%$/.test(t)), H);
    const ttl = (R) => p.$eval(R + ' .slide [data-ph="title"]', (e) => e.innerText.trim()).catch(() => ''), wide = (R) => p.$eval(R + ' .slide', (e) => e.getBoundingClientRect().width);
    const tap = async (R) => { const b = await p.locator(R + ' .slide-stage').boundingBox(); await p.mouse.click(b.x + b.width / 2, b.y + 8); await p.waitForTimeout(150); };
    const split = async (t) => p.evaluate(async ([H, t]) => { // mở thẻ Xem › mũi tên của Chia đôi
      const s = (ms) => new Promise((r) => setTimeout(r, ms)), vis = (e) => e.getBoundingClientRect().width > 0;
      const tab = [...document.querySelectorAll(H + 'button')].filter((b) => vis(b) && b.textContent.trim() === 'Xem')[0]; tab.click(); await s(300);
      const b = [...document.querySelectorAll(H + 'button')].filter((x) => vis(x) && /^(Chia đôi|Bỏ chia)$/.test(x.textContent.trim()))[0]; const box = b.closest('.rb-split, .split, .big-split') ?? b.parentElement;
      const ar = [...box.querySelectorAll('button')].find((x) => x !== b) ?? b; ar.click(); await s(250);
      [...document.querySelectorAll('.pm-item')].find((x) => x.textContent.includes(t)).click(); await s(500);
    }, [H, t]);
    step(`${ten}: chia ngang rồi chia dọc, một dải xanh, trang vừa vùng`);
    await p.goto(baseURL + '?ff=' + q + '#slide'); await p.waitForSelector(A + ' .slide'); await p.waitForTimeout(500);
    const z0 = await zoom(), w0 = await wide(A);
    await split('Chia ngang'); await p.waitForSelector(B + ' .slide');
    expect.equal(await p.locator(H + '.statusbar').count(), 1, 'chỉ một dải trạng thái');
    let a = await p.locator(A).boundingBox(), b = await p.locator(B).boundingBox(); expect.ok(b.y > a.y + a.height - 1, 'vùng hai ở dưới');
    await split('Chia dọc'); a = await p.locator(A).boundingBox(); b = await p.locator(B).boundingBox();
    expect.ok(b.x > a.x + a.width - 1 && Math.abs(a.width - b.width) < 40, `hai vùng trái, phải bằng nhau: ${a.width} ${b.width}`);
    for (const [R, x] of [[A, a], [B, b]]) { const s = await p.locator(R + ' .slide').boundingBox(); expect.ok(s.width <= x.width && s.x >= x.x - 1, 'trang chiếu nằm gọn trong vùng'); }
    if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}/sl-${q}.png` });

    step('chạm vùng phải: sang trang, thu phóng chỉ ở vùng phải; dải xanh báo trang của vùng đang dùng');
    await tap(B); const t1 = await ttl(A); await p.keyboard.press('PageDown'); await p.keyboard.press('PageDown'); await p.waitForTimeout(200);
    expect.ok(/Trang chiếu 3\//.test(await stat()), await stat()); expect.equal(await ttl(A), t1, 'vùng trái giữ trang 1');
    const wa = await wide(A), wb = await wide(B); { const r = await p.locator(B + ' .slide-stage').boundingBox(); await p.mouse.move(r.x + r.width / 2, r.y + r.height / 2); await p.keyboard.down('Control'); await p.mouse.wheel(0, -100); await p.keyboard.up('Control'); } await p.waitForTimeout(200);
    expect.ok(await wide(B) > wb + 2, 'vùng phải phóng to'); expect.ok(Math.abs(await wide(A) - wa) < 1, 'vùng trái giữ mức phóng');
    await tap(A); expect.ok(/Trang chiếu 1\//.test(await stat()), 'chạm vùng trái thì báo trang 1');

    step('thêm trang ở vùng trái: vùng phải vẫn xem đúng trang đang xem; Hoàn tác ở vùng phải gỡ được');
    const n0 = +/\/(\d+)/.exec(await stat())[1], tb = await ttl(B);
    await p.keyboard.press('Control+m'); await p.waitForTimeout(250); expect.ok((await stat()).includes(`Trang chiếu 2/${n0 + 1}`), await stat()); expect.equal(await ttl(B), tb);
    await tap(B); expect.ok((await stat()).includes(`Trang chiếu 4/${n0 + 1}`), 'cùng trang, nay là trang 4: ' + await stat());
    await p.keyboard.press('Control+z'); await p.waitForTimeout(250); expect.ok((await stat()).includes(`/${n0}`), 'Hoàn tác chung: ' + await stat());
    await p.keyboard.press('Control+z'); await p.waitForTimeout(150); expect.ok((await stat()).includes(`/${n0}`), 'không có bước thừa');

    step('sửa chữ tiêu đề ở vùng phải: vùng trái cùng trang đổi theo');
    await tap(A); await p.keyboard.press('Home'); await tap(B); await p.keyboard.press('Home'); await p.waitForTimeout(200);
    const tb0 = await p.locator(B + ' .slide [data-ph="title"]').boundingBox(); await p.mouse.dblclick(tb0.x + tb0.width / 2, tb0.y + tb0.height / 2); await p.waitForTimeout(250);
    await p.keyboard.press('End'); await p.keyboard.type(' SỬA BÊN PHẢI'); await tap(B); await p.waitForTimeout(300);
    expect.ok(/SỬA BÊN PHẢI/.test((await ttl(A)).replace(/\s+/g, ' ')), 'vùng trái: ' + await ttl(A));

    step('cuộn đồng bộ: bật thì hai vùng sang trang cùng nhau, tắt thì riêng');
    const sync = () => p.evaluate((H) => [...document.querySelectorAll(H + 'button')].find((x) => x.getBoundingClientRect().width && x.textContent.trim() === 'Cuộn đồng bộ').click(), H);
    await sync(); await tap(B); const a1 = await ttl(A); await p.keyboard.press('PageDown'); await p.waitForTimeout(250); expect.ok(await ttl(A) !== a1, 'vùng trái sang trang theo'); await tap(A); expect.ok(/Trang chiếu 2\//.test(await stat()), await stat());
    await sync(); await tap(B); const a2 = await ttl(A); await p.keyboard.press('PageDown'); await p.waitForTimeout(250); expect.equal(await ttl(A), a2, 'tắt: vùng trái đứng yên');

    step('bỏ chia: còn một vùng, mức phóng về như cũ');
    await tap(A); await split('Bỏ chia'); expect.equal(await p.locator(B).count(), 0); expect.equal(await zoom(), z0); expect.ok(Math.abs(await wide(A) - w0) < 1);
    expect.deepEqual(errs, []); await cx.close();
  }
};
