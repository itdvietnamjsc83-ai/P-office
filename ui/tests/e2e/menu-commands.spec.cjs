/* Menu của bản cài đặt (⌘S, ⇧⌘S, ⌘P trên Mac đi qua menu, tới giao diện bằng sendShortcut): Lưu, Lưu thành, In chạy đúng MỘT lần ở cả ba ứng dụng,
   kể cả khi con trỏ đang ở trong văn bản hay chưa bấm vào đâu. Giả lập vỏ ứng dụng (window.__TAURI__). */
const { join } = require('node:path');
const stub = () => {
  const calls = (window.__calls = []), ok = (v) => Promise.resolve(v);
  const win = { label: 'main', setTitle: () => ok(), close: () => ok(), destroy: () => ok(), isFullscreen: () => ok(false), setFullscreen: () => ok(), onCloseRequested: () => ok(() => {}) };
  window.__TAURI__ = {
    core: { invoke: (cmd) => { calls.push(cmd); return ok(cmd === 'list_printers' || cmd === 'take_pending_files' ? [] : null); } },
    dialog: { open: () => ok(null), save: () => { calls.push('dialog.save'); return ok(null); }, ask: () => ok(true), message: () => ok() },
    window: { getCurrentWindow: () => win },
    webview: { getCurrentWebview: () => ({ setZoom: () => ok(), onDragDropEvent: () => ok(() => {}) }) },
  };
};
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.addInitScript(stub);
  const errs = []; page.on('pageerror', (e) => errs.push(String(e)));
  for (const [app, name, target] of [['writer', 'Writer', '.body-ed p'], ['sheet', 'Sheet', 'td[data-a="B2"]'], ['slide', 'Slide', '.slide-stage']]) {
    for (const focus of [false, true]) {
      step(`${name}: menu Lưu, Lưu thành, In chạy đúng một lần (${focus ? 'đang đặt con trỏ' : 'vừa mở'})`);
      await page.goto('about:blank'); await page.goto(baseURL);
      await page.waitForFunction(() => typeof window.__poMenu === 'function');
      await page.evaluate((id) => window.__poMenu(id), 'new-' + app);
      await page.waitForSelector(`.doc-host:not([hidden]) ${target}`, { timeout: 15000 }); await page.waitForTimeout(500);
      if (focus) { await page.click(`.doc-host:not([hidden]) ${target}`); await page.waitForTimeout(150); }
      for (const id of ['save-as', 'save']) {
        await page.evaluate(() => { window.__calls.length = 0; });
        await page.evaluate((x) => window.__poMenu(x), id);
        await page.waitForTimeout(900);
        // tệp mới chưa có nơi lưu: cả hai lệnh đều hỏi nơi lưu, hoặc mở trang Lưu thành trong thẻ Tệp
        const got = await page.evaluate(() => ({ dlg: window.__calls.filter((c) => c === 'dialog.save').length, bs: document.querySelectorAll('.doc-host:not([hidden]) .backstage').length, back: document.querySelectorAll('.doc-host:not([hidden]) .dlg-backdrop').length }));
        expect.equal(got.dlg + got.bs + got.back, 1, `${name} ${id}: ${JSON.stringify(got)}`);
        for (let k = 0; k < 3; k++) { await page.keyboard.press('Escape'); await page.waitForTimeout(80); }
      }
      await page.evaluate(() => window.__poMenu('print'));
      await page.waitForSelector('.print-preview', { timeout: 8000 });
      expect.equal(await page.evaluate(() => document.querySelectorAll('.print-preview').length), 1);
    }
  }
  expect.deepEqual(errs, []);
};
