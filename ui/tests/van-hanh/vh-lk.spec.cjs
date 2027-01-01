const kb = require('./lib/kb.cjs'), fs = require('node:fs');
const D = '/tmp/kb/d/', O = '/tmp/kb/out/', J = JSON.stringify;
const stub = () => {
  const ok = (v) => Promise.resolve(v); const win = { label: 'main', setTitle: () => ok(), close: () => ok(), destroy: () => ok(), isFullscreen: () => ok(false), setFullscreen: () => ok(), onCloseRequested: () => ok(() => {}) };
  const toB64 = (u) => { let s = ''; for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode(...u.subarray(i, i + 8192)); return btoa(s); };
  window.__TAURI__ = { core: { invoke: async (cmd, args, opts) => {
    if (cmd === 'read_file') return Uint8Array.from(atob(await window.__read(args.path)), (c) => c.charCodeAt(0));
    if (cmd === 'write_file') { const r = await window.__write(decodeURIComponent(opts.headers['x-path']), toB64(args)); if (r) throw r; return null; }
    if (cmd === 'open_window') { window.open(args.url ?? '#' + (args.hash ?? ''), '_blank', 'popup=yes,width=1200,height=800'); return true; }
    return cmd === 'list_printers' || cmd === 'list_fonts' || cmd === 'take_pending_files' ? [] : null; } },
  dialog: { open: () => ok(window.__next), save: (o) => ok('/may/' + o.defaultPath), ask: () => ok(true), message: () => ok() }, window: { getCurrentWindow: () => win }, webview: { getCurrentWebview: () => ({ setZoom: () => ok(), onDragDropEvent: () => ok(() => {}) }) } };
};
const disk = async (t, files) => { const K = { m: {}, w: [], full: false }; for (const f of files) K.m['/may/' + f.split('/').pop()] = fs.readFileSync(f).toString('base64'); await t.ctx.exposeFunction('__read', (p) => { if (!K.m[p]) throw new Error('không có tệp ' + p); return K.m[p]; }); await t.ctx.exposeFunction('__write', (p, b) => { if (K.full) return 'Ổ đĩa đã đầy, hãy giải phóng chỗ trống hoặc lưu sang ổ khác. Tệp cũ còn nguyên: ' + p; K.w.push([p, b.length, Date.now()]); K.m[p] = b; return null; }); await t.ctx.addInitScript(stub); return K; };
const openT = async (t, name, sel) => { const { page, H } = t; await page.click('.doc-tab.home').catch(() => {}); await page.evaluate((n) => { window.__next = '/may/' + n; }, name); await page.click('button.launch.open'); await page.locator(H + ' ' + sel).first().waitFor({ timeout: 60000 }); await page.waitForFunction((H) => !document.querySelector(H + ' .work-loading'), H, { timeout: 60000 }); };
const mem = async (t, p = t.page) => { const c = await t.ctx.newCDPSession(p); for (let i = 0; i < 3; i++) await c.send('HeapProfiler.collectGarbage'); await c.send('Performance.enable'); const { metrics } = await c.send('Performance.getMetrics'); const g = (n) => metrics.find((m) => m.name === n).value; await c.detach(); return { heap: +(g('JSHeapUsedSize') / 1048576).toFixed(1), nodes: g('Nodes'), listeners: g('JSEventListeners') }; };
const A = { docx: '.body-ed', doc: '.body-ed', xlsx: 'td[data-a]', xls: 'td[data-a]', pptx: '.slide-stage .slide', ppt: '.slide-stage .slide' };
module.exports = kb({
  lk: async (t) => {
    const { page, H } = t; page.setDefaultTimeout(60000); const K = await disk(t, ['w1.docx','w4.docx','w5.docx','s3.xlsx','p2.pptx'].map((n) => '/tmp/kb/p4/' + n)); await page.goto(t.baseURL); await t.wait(800);
    const close = async (p = page) => { await p.locator('.doc-tab.on .dt-x').click(); await p.waitForTimeout(300); await p.locator('.dlg button').filter({ hasText: /^Không lưu|^Đóng không lưu/ }).first().click({ timeout: 800 }).catch(() => {}); await p.waitForTimeout(200); };
    t.note(await mem(t));
    for (const [f, e, d] of [['w1.docx',0,0],['w4.docx',1,0],['w5.docx',1,1],['w1.docx',0,0],['s3.xlsx',1,0],['p2.pptx',1,0]]) { await openT(t, f, A[f.split('.')[1]]); await t.wait(600);
      if (e) { if (f[0] === 'w') { await page.locator(H + ' .body-ed p').nth(3).click(); await page.keyboard.type('abc '); } else if (f[0] === 's') { await page.locator(H + ' .namebox').first().fill('H9'); await page.keyboard.press('Enter'); await page.keyboard.type('77'); await page.keyboard.press('Enter'); } else { await page.locator(H + ' .slide-stage .sl-ph').first().click(); await page.keyboard.type('y'); await page.keyboard.press('Escape'); } await t.wait(600); }
      if (d) { await page.locator('.doc-tab.on').click({ button: 'right' }); const [w] = await Promise.all([t.ctx.waitForEvent('page'), page.locator('.pop-menu .pm-item', { hasText: 'Mở trong cửa sổ riêng' }).click()]); await w.locator(H + ' .statusbar').first().waitFor({ timeout: 60000 }).catch(() => {}); await t.wait(1500); t.note(['tách', await mem(t)]); await w.close({ runBeforeUnload: false }); }
      else await close(); await t.wait(1500); t.note([f, e, d, await mem(t)]); }
  },
  sn: async (t) => {
    const { page, H } = t; page.setDefaultTimeout(60000); await disk(t, ['/tmp/kb/p4/w1.docx']); await page.goto(t.baseURL); await t.wait(800);
    for (let i = 0; i < 2; i++) { await openT(t, 'w1.docx', '.body-ed'); await t.wait(600); await page.locator(H + ' .body-ed p').nth(3).click(); await page.keyboard.type('abc '); await t.wait(500); await page.locator('.doc-tab.on .dt-x').click(); await t.wait(300); await page.locator('.dlg button').filter({ hasText: /^Không lưu|^Đóng không lưu/ }).first().click(); await t.wait(900); }
    t.note(await mem(t)); await require('./lib/snap.cjs').take(t.ctx, page, '/tmp/kb/leak.heapsnapshot');
  },
});
