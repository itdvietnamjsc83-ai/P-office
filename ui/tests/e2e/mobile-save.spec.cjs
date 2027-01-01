/* 29/12/2026 – Android không lưu được tệp (1.0.27–1.0.33): WebView gửi lệnh sang phần lõi bằng JSON chứ không phải nhị phân, phần ghi tệp không nhận.
   Vỏ giả ở đây gửi đúng cách Tauri làm trên Android (scripts/ipc-protocol.js) và nhận đúng những dạng body_bytes trong lib.rs nhận. */
const { readFileSync } = require('node:fs'); const { join } = require('node:path'); const JSZip = require('jszip');
module.exports = async ({ page, baseURL, expect, step, fixtures }) => {
  const files = {}; for (const f of ['sample1.docx', 'sample1.xlsx', 'sample1.pptx']) files[f] = readFileSync(join(fixtures, f)).toString('base64');
  for (const ff of ['phone', 'tablet', 'desktop']) {
    const cx = await page.context().browser().newContext({ hasTouch: true, viewport: ff === 'phone' ? { width: 384, height: 832 } : ff === 'tablet' ? { width: 816, height: 906 } : { width: 1400, height: 850 } }), p = await cx.newPage(); p.setDefaultTimeout(15000);
    const errs = []; p.on('pageerror', (e) => errs.push(e.message));
    await p.addInitScript((files) => {
      window.__poMobile = true; window.__disk = {}; window.__saves = []; window.__ro = false;
      for (const k in files) window.__disk['content://x/document/primary%3ADownload%2F' + k] = files[k];
      window.PoAndroid = { print() {}, takeIntentUri: () => null, keepAccess() {}, keyboard() {}, deviceName: () => 'thử', readClipboard: () => '' };
      const any = new Proxy({}, { get: () => async () => () => {} });
      const wire = (v) => JSON.parse(JSON.stringify(v, (_k, x) => (x instanceof Uint8Array ? Array.from(x) : x instanceof ArrayBuffer ? Array.from(new Uint8Array(x)) : x)));
      window.__TAURI__ = { core: { invoke: async (k, a, o) => {
        const m = wire({ payload: a ?? {}, options: o ?? {} });
        if (k === 'write_file') {
          const path = decodeURIComponent(m.options.headers['x-path']); let b;
          if (Array.isArray(m.payload)) b = btoa(m.payload.map((c) => String.fromCharCode(c)).join('')); else if (typeof m.payload.b64 === 'string') b = m.payload.b64; else throw 'Thiếu dữ liệu tệp';
          if (window.__ro && !/moi/.test(path)) throw 'Permission denied'; window.__disk[path] = b; window.__saves.push(path); return null;
        }
        if (k === 'license_status') return { required: false, canWrite: true, state: 'ok' }; if (/take_pending/.test(k)) return [];
        if (/read_file/.test(k)) { const b = window.__disk[m.payload.path]; if (b === undefined) throw 'không có tệp'; return Uint8Array.from(atob(b), (c) => c.charCodeAt(0)).buffer; }
        return null;
      } }, dialog: { open: async () => null, save: async (o) => { window.__ask = o; return 'content://x/document/primary%3ADownload%2Fmoi-' + o.defaultPath; } }, event: { listen: async () => () => {} }, window: { getCurrentWindow: () => any }, webview: { getCurrentWebview: () => any } };
    }, files);
    await p.goto(`${baseURL}?ff=${ff}`); await p.waitForFunction(() => window.__poOpenPaths);
    const H = '.doc-host:not([hidden])', n = () => p.evaluate(() => window.__saves.length), last = () => p.evaluate(() => window.__saves.at(-1));
    const ok = async (path, part, text) => { const b = await p.evaluate((x) => window.__disk[x], path); const z = await JSZip.loadAsync(Buffer.from(b, 'base64')); const all = (await Promise.all(Object.keys(z.files).filter((x) => part.test(x)).map((x) => z.file(x).async('string')))).join(''); expect.ok(all.includes(text), `${path}: có chữ vừa gõ`); };
    for (const [f, sel, part] of [['sample1.docx', '.body-ed', /word\/document\.xml$/], ['sample1.xlsx', '.cells td', /xl\/(sharedStrings|worksheets\/.*)\.xml$/], ['sample1.pptx', '.slide-stage', /ppt\/(slides|notesSlides)\/[^/]*\.xml$/]]) {
      const uri = 'content://x/document/primary%3ADownload%2F' + f;
      step(`${ff}: ${f} – Lưu ghi đè đúng tệp`);
      await p.evaluate((u) => window.__poOpenPaths([u]), uri); await p.waitForSelector(`${H} ${sel}`); await p.waitForFunction(() => !document.querySelector('.work-loading')); await p.waitForTimeout(600);
      const kb = p.locator(`${H} .kb-fab button`).first(); if (await kb.count()) await kb.click(); let c0 = await n(), typed = '';
      if (f.endsWith('docx')) { await p.locator(`${H} .body-ed p`).filter({ hasText: /\S{3}/ }).first().click(); await p.keyboard.type('zqluu'); typed = 'zqluu'; }
      if (f.endsWith('xlsx')) { const td = p.locator(`${H} .cells td[data-a="B12"]`).first(); await td.scrollIntoViewIfNeeded(); await td.click(); await p.keyboard.type('zqluu'); await p.keyboard.press('Enter'); typed = 'zqluu'; }
      await p.locator('button[title="Lưu (Ctrl+S)"]:visible').first().click(); await p.waitForFunction((c) => window.__saves.length > c, c0);
      expect.equal(await last(), uri); if (typed) await ok(uri, part, typed); else await ok(uri, part, '<p:sld');
      await p.locator('.toast', { hasText: 'Đã lưu' }).last().waitFor(); expect.equal(await p.locator('.toast', { hasText: 'Không lưu được' }).count(), 0);

      step(`${ff}: ${f} – Lưu thành tệp mới`);
      c0 = await n(); await p.keyboard.press('F12'); await p.waitForFunction((c) => window.__saves.length > c, c0); expect.ok(/moi-sample1/.test(await last()), await last()); await ok(await last(), part, typed || '<p:sld');
    }
    step(ff + ': tệp gốc chỉ cho đọc – hỏi chỗ lưu mới');
    await p.evaluate(() => { window.__ro = true; window.__poOpenPaths(['content://x/document/primary%3ADownload%2Fsample1.docx']); }); await p.waitForTimeout(1500);
    await p.locator(`${H} .body-ed p`).filter({ hasText: /\S{3}/ }).first().click(); await p.keyboard.type('gg'); const c1 = await n(); await p.keyboard.press('Control+s'); await p.waitForFunction((c) => window.__saves.length > c, c1); expect.ok(/moi-/.test(await last()));
    expect.deepEqual(errs, []); await cx.close();
  }
};
