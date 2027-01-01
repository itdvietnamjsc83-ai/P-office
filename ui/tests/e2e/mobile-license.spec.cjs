/* 27/12/2026 – Cấp phép dùng thử trên Android (kế hoạch Mục 7.12): chưa có mã thì chạm, chạm giữ, chạm đúp, kéo bằng ngón tay đều không sửa được
   và bàn phím không hiện; nhập mã xong thì gõ được, ghi tệp phải qua phần lõi (write_file) chứ không qua plugin fs. */
const { readFileSync } = require('node:fs'); const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, fixtures, out }) => {
  const files = {}; for (const f of ['sample1.docx', 'sample1.xlsx', 'sample1.pptx']) files[f] = readFileSync(join(fixtures, f)).toString('base64');
  for (const ff of ['phone', 'tablet']) {
    const cx = await page.context().browser().newContext({ hasTouch: true, isMobile: true, deviceScaleFactor: 2, viewport: ff === 'phone' ? { width: 384, height: 832 } : { width: 816, height: 906 } }); const p = await cx.newPage(); p.setDefaultTimeout(15000);
    const errs = []; p.on('pageerror', (e) => errs.push(e.message)); const asked = [];
    await cx.route('https://lic.test/**', (r) => { asked.push(JSON.parse(r.request().postData())); return r.fulfill({ status: 200, headers: { 'access-control-allow-origin': '*' }, contentType: 'application/json', body: '{"token":"a.b","devices":1,"maxDevices":2}' }); });
    await p.addInitScript((files) => {
      const base = { required: true, canWrite: false, state: 'none', name: '', expires: 0, stale: false, device: 'd'.repeat(32), deviceName: '', platform: 'android', url: 'https://lic.test', token: '' };
      const ok = { ...base, canWrite: true, state: 'ok', name: 'Nguyễn Văn Thử', expires: Math.floor(Date.now() / 1000) + 30 * 86400, token: 'a.b' };
      window.__lic = base; window.__calls = []; window.__kb = []; window.__poMobile = true;
      window.PoAndroid = { print() {}, takeIntentUri: () => null, keepAccess() {}, keyboard: (v) => window.__kb.push(v), deviceName: () => 'samsung SM-F956B', readClipboard: () => JSON.stringify({ text: 'DÁNVÀO' }) };
      const any = new Proxy({}, { get: () => async () => () => {} });
      window.__TAURI__ = { core: { invoke: async (k, a, o) => {
        window.__calls.push({ k, path: o?.headers?.['x-path'] });
        if (k === 'license_status') return window.__lic; if (k === 'license_install') return (window.__lic = ok);
        if (/take_pending/.test(k)) return []; if (/read_file/.test(k)) return Uint8Array.from(atob(files[decodeURIComponent(a.path).split('/').pop()]), (c) => c.charCodeAt(0)).buffer;
        return null;
      } }, dialog: { open: async () => null, save: async () => null }, event: { listen: async () => () => {} }, window: { getCurrentWindow: () => any }, webview: { getCurrentWebview: () => any } };
    }, files);
    const H = '.doc-host:not([hidden])', open = async (f, sel) => { await p.evaluate((u) => window.__poOpenPaths([u]), 'content://x/document/primary%3ADownload%2F' + f); await p.waitForSelector(`${H} ${sel}`); await p.waitForFunction(() => !document.querySelector('.work-loading')); await p.waitForTimeout(700); };
    const cdp = await cx.newCDPSession(p), touch = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts.map(([x, y]) => ({ x, y })) });
    const hold = async (x, y) => { await touch('touchStart', [[x, y]]); await p.waitForTimeout(1700); await touch('touchEnd', []); await p.waitForTimeout(250); };
    const drag = async (x, y, dx, dy) => { await touch('touchStart', [[x, y]]); await p.waitForTimeout(60); for (let i = 1; i <= 6; i++) await touch('touchMove', [[x + dx * i / 6, y + dy * i / 6]]); await touch('touchEnd', []); await p.waitForTimeout(250); };
    const menu = async (w) => { const l = await p.locator('.pop-menu .pm-item').allInnerTexts(); expect.deepEqual(l.filter((t) => /Dán|Cắt|Xóa|Chèn/.test(t)), [], w); await p.keyboard.press('Escape'); await p.waitForTimeout(150); };
    const quiet = async (w) => { expect.equal(await p.locator('.kb-fab').count(), 0, w + ': không có nút bàn phím'); expect.deepEqual(await p.evaluate(() => window.__kb), [], w); const a = await p.evaluate(() => { const e = document.activeElement; return (e.isContentEditable || e.tagName === 'TEXTAREA') && e.getAttribute('inputmode') !== 'none'; }); expect.equal(a, false, w + ': chạm vào không gọi bàn phím'); };
    const row = async () => p.locator(`${H} .t-row button:not([disabled]), #dt-touch button:not([disabled])`).evaluateAll((l) => l.map((b) => b.getAttribute('aria-label') || b.getAttribute('title') || b.textContent.trim()));

    step(ff + ': Writer chỉ xem – chạm, chạm giữ, thanh lệnh cảm ứng');
    await p.goto(baseURL + '?ff=' + ff); await p.waitForSelector('.lic-line'); await p.screenshot({ path: join(out, `mobile-lic-${ff}-home.png`) });
    await open('sample1.docx', '.body-ed'); await p.waitForSelector(`${H} .lic-bar`);
    const ed = p.locator(`${H} .body-ed`).first(), w0 = await ed.innerText(), para = ed.locator('p').filter({ hasText: /\S{3}/ }).first();
    await para.tap(); await quiet('Writer'); let b = await para.boundingBox(); await hold(b.x + 30, b.y + 8); await menu('Writer');
    const on = await row(); expect.deepEqual(on.filter((t) => /^(Dán|Cắt|Đậm|Nghiêng|Hoàn tác|Làm lại|Xóa)/.test(t)), [], on.join()); await p.screenshot({ path: join(out, `mobile-lic-${ff}-writer.png`) });
    expect.equal(await ed.innerText(), w0);

    step(ff + ': Sheet chỉ xem – chạm đúp, kéo');
    await open('sample1.xlsx', '.cells td'); const cells = p.locator(`${H} .cells`).first(), s0 = await cells.innerText(), td = p.locator(`${H} .cells td`).nth(3);
    await td.tap(); await td.tap(); await p.waitForTimeout(300); expect.equal(await p.locator(`${H} .cell-input`).count(), 0); await quiet('Sheet');
    b = await td.boundingBox(); await hold(b.x + 10, b.y + 8); await menu('Sheet'); expect.equal(await cells.innerText(), s0); await p.screenshot({ path: join(out, `mobile-lic-${ff}-sheet.png`) });

    step(ff + ': Slide chỉ xem – chạm đúp, kéo hình, chạm giữ');
    await open('sample1.pptx', '.slide-stage .sl-ph, .slide-stage .sl-shape'); const obj = p.locator(`${H} .slide-stage`).locator('.sl-ph, .sl-shape').first(), html = () => p.locator(`${H} .slide-stage`).locator('.sl-ph, .sl-shape').evaluateAll((l) => l.map((e) => [e.style.left, e.style.top, e.style.width, e.style.height, e.innerText].join('|')).join('\n')), p0 = await html(), o0 = await obj.boundingBox();
    await obj.tap(); await obj.tap(); await quiet('Slide'); await drag(o0.x + o0.width / 2, o0.y + o0.height / 2, 50, 30); await drag(o0.x + 3, o0.y + 3, 50, 30); await hold(o0.x + o0.width / 2, o0.y + o0.height / 2); await menu('Slide');
    const o1 = await obj.boundingBox(); expect.ok(Math.abs(o1.width - o0.width) < 1 && Math.abs(o1.height - o0.height) < 1, JSON.stringify([o0, o1])); expect.equal(await html(), p0);
    expect.equal(await p.locator('.doc-tab', { hasText: '•' }).count(), 0, 'không tệp nào bị đánh dấu đã sửa'); await p.screenshot({ path: join(out, `mobile-lic-${ff}-slide.png`) });
    expect.equal(await p.evaluate(() => window.__calls.filter((c) => /write/.test(c.k)).length), 0);

    step(ff + ': nhập mã – gửi tên máy; nút bàn phím hiện, gõ và lưu được qua phần lõi');
    await p.locator(`${H} .lic-bar button`).tap(); const box = await p.locator('.dlg').boundingBox(); expect.ok(box.x >= 0 && box.x + box.width <= (ff === 'phone' ? 384 : 816), JSON.stringify(box));
    await p.locator('.dlg input[aria-label="Mã kích hoạt"]').fill('ABCDE12345FGHJK67890'); await p.screenshot({ path: join(out, `mobile-lic-${ff}-dlg.png`) }); await p.locator('.dlg .btn.primary').tap(); await p.waitForSelector('.dlg', { state: 'detached' });
    expect.equal(asked[0].deviceName, 'samsung SM-F956B'); expect.equal(await p.locator('.lic-bar').count(), 0);
    await p.locator('.doc-tab', { hasText: 'sample1.docx' }).tap(); await p.waitForTimeout(400); await para.tap(); await p.locator(`${H} .kb-fab button`).tap(); await p.keyboard.type('zq'); expect.ok((await ed.innerText()).includes('zq'));
    await p.keyboard.press('Control+s'); await p.waitForFunction(() => window.__calls.some((c) => c.k === 'write_file' && /sample1\.docx/.test(decodeURIComponent(c.path))));
    expect.equal(await p.evaluate(() => window.__calls.filter((c) => /plugin:fs\|write/.test(c.k)).length), 0); expect.deepEqual(errs, []);
    await cx.close();
  }
};
