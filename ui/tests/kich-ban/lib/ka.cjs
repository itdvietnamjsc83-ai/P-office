// Sổ vận hành thử 31/12/2026 của người dùng, phần Android (KB-028 … KB-474): mỗi ca một ngữ cảnh trình duyệt và tệp mẫu mới, thao tác bằng chạm thật.
// Chạy: SPEC_DIR=tests/kich-ban node tests/e2e/run.cjs [ka-1]; D=028+400 chọn ca. Kết quả từng ca: /tmp/kbd/res/KB-xxx.json
const fs = require('node:fs'), path = require('node:path'), JSZip = require('jszip');
const DATA = process.env.KA_DATA || '/mnt/project-files/poffice/kiem-thu/so-van-hanh-31-12/du-lieu', RES = '/tmp/kbd/res'; fs.mkdirSync(RES, { recursive: true });
const H = '.doc-host:not([hidden]) ', URI = 'content://x/document/';
exports.H = H; exports.URI = URI; exports.DATA = DATA;
const shell = () => { // vỏ Android giả: ổ tệp theo địa chỉ content://, tệp chỉ đọc, bộ chọn nơi lưu trả lời theo hàng đợi, lệnh gửi bằng JSON như Tauri trên Android
  if (window.__shell) return; window.__shell = 1; window.__poMobile = true; window.__saves = []; window.__asks = []; window.__clip = { html: '', text: '' };
  const g = (k, d) => { try { return JSON.parse(localStorage.getItem('t-' + k)) ?? d; } catch { return d; } }, put = (k, v) => localStorage.setItem('t-' + k, JSON.stringify(v));
  window.__disk = window.__disk0 ?? {}; window.__ro = []; window.__answers = [];
  const dex = () => localStorage.getItem('t-dex') === '1';
  window.PoAndroid = {
    print() {}, takeIntentUri: () => null, keepAccess() {}, deviceName: () => 'thử', density: () => devicePixelRatio, isDesktopMode: dex, fromPad: () => !!window.__pad, readClipboard: () => JSON.stringify(window.__clip),
    keyboard: (on) => { window.__kb = on; }, fileName: (u) => decodeURIComponent(decodeURIComponent(u).split('/').pop()).split(/[/:]/).pop(), immersive() {}, magnify() {}, magnifyEnd() {}, windowTitle() {},
    printBegin() { window.__print = ''; }, printChunk(s) { window.__print += s; }, printEnd(t, w, h) { window.__printed = [t, w, h]; },
    openWindow: (hash, t, w, h) => !!window.open(location.pathname + location.search + '#' + hash, '_blank', `popup=yes,width=${w},height=${h}`), closeWindow: () => { if (window.opener) window.close(); }, focusWindow() {}, windowCount: () => 1,
    tileArea: () => '0,0,1360,820', placeWindow: (x, y, w, h) => { window.__b = [x, y, w, h].join(); (window.__placed ??= []).push(window.__b); }, unplaceWindow() {}, windowBounds: () => window.__b || '', windowPos: () => `0,0,${innerWidth}`,
  };
  if (!window.__dex0) { delete window.PoAndroid.openWindow; }
  document.addEventListener('copy', (e) => setTimeout(() => { const d = e.clipboardData; void d; }, 0), true);
  const cp = (h, t) => { window.__clip = { html: h || '', text: t || '' }; };
  document.addEventListener('copy', (e) => { queueMicrotask(() => { const h = e.clipboardData?.getData('text/html'), t = e.clipboardData?.getData('text/plain'); if (h || t) cp(h, t); else cp('', String(getSelection())); }); });
  document.addEventListener('cut', (e) => { const s = String(getSelection()); queueMicrotask(() => { const h = e.clipboardData?.getData('text/html'), t = e.clipboardData?.getData('text/plain'); if (h || t) cp(h, t); else if (s) cp('', s); }); }, true);
  const no = () => Promise.reject(new DOMException('Read permission denied.', 'NotAllowedError'));
  Object.defineProperty(navigator, 'clipboard', { value: { read: no, readText: no, writeText: async (t) => cp('', t), write: async (l) => { const o = {}; for (const i of l) for (const k of i.types) o[k] = await (await i.getType(k)).text().catch(() => ''); cp(o['text/html'], o['text/plain']); } } });
  const any = new Proxy({}, { get: () => async () => () => {} }), wire = (v) => JSON.parse(JSON.stringify(v, (_k, x) => (x instanceof Uint8Array ? Array.from(x) : x instanceof ArrayBuffer ? Array.from(new Uint8Array(x)) : x)));
  window.__TAURI__ = { core: { invoke: async (k, a, o) => {
    const m = wire({ payload: a ?? {}, options: o ?? {} });
    if (k === 'write_file') {
      const f = decodeURIComponent(m.options.headers['x-path']); let b;
      if (Array.isArray(m.payload)) b = btoa(m.payload.map((c) => String.fromCharCode(c)).join('')); else if (typeof m.payload.b64 === 'string') b = m.payload.b64; else throw 'Thiếu dữ liệu tệp';
      if (window.__ro.includes(f)) throw 'Permission denied'; window.__disk[f] = b; window.__saves.push(f); return null;
    }
    if (k === 'license_status') return { required: false, canWrite: true, state: 'ok' }; if (/take_pending|^list_/.test(k)) return [];
    if (/read_file/.test(k)) { const b = window.__disk[m.payload.path]; if (b === undefined) throw 'không có tệp'; return Uint8Array.from(atob(b), (c) => c.charCodeAt(0)).buffer; }
    return null;
  } }, dialog: { open: async () => null, save: async (o) => { window.__asks.push(o); const r = window.__answers.shift(); return r === undefined ? null : r; } }, event: { listen: async () => () => {}, emit: async () => {} }, window: { getCurrentWindow: () => any }, webview: { getCurrentWebview: () => any, getCurrentWebviewWindow: () => any }, webviewWindow: { getCurrentWebviewWindow: () => any } };
  void g; void put;
};
exports.xml = async (b64, re) => { const z = await JSZip.loadAsync(Buffer.from(b64, 'base64')); const o = {}; for (const n of Object.keys(z.files).filter((x) => re.test(x)).sort()) o[n] = await z.file(n).async('string'); return o; };
exports.txt = async (b64, re) => Object.values(await exports.xml(b64, re)).map((x) => x.replace(/<\/(a|w):p>/g, '\n').replace(/<[^>]+>/g, '')).join('\n');
const SZ = { ngoai: [384, 832, 'phone'], ngang: [832, 384, 'phone'], trong: [816, 906, 'tablet'], dex: [1360, 820, 'desktop'] };
exports.suite = (defs) => async ({ browser, baseURL }) => {
  const want = (process.env.D || '').split('+').filter(Boolean), bad = [];
  for (const id of Object.keys(defs)) {
    if (want.length && !want.includes(id)) continue;
    const res = { id: 'KB-' + id, ok: [], bad: [], note: [], err: [], t0: Date.now() }, cxs = [];
    const t = { res, H, URI, browser, baseURL, fs, DATA, xml: exports.xml, txt: exports.txt,
      ok: (c, m, x) => { (c ? res.ok : res.bad).push(m + (x === undefined ? '' : ' ' + JSON.stringify(x).slice(0, 400))); return !!c; }, note: (m, x) => res.note.push(m + (x === undefined ? '' : ' ' + JSON.stringify(x).slice(0, 900))),
      file: (f) => fs.readFileSync(f.startsWith('/') ? f : path.join(DATA, f)).toString('base64'),
      // mở một máy: màn ngoai | ngang | trong | dex; files: { 'thư mục/tên': tệp mẫu }
      may: async (man, files = {}, o = {}) => {
        const [w, h, ff] = SZ[man], cx = await browser.newContext({ viewport: { width: w, height: h }, hasTouch: true, isMobile: ff !== 'desktop' && !o.nomob, deviceScaleFactor: o.dpr ?? (ff === 'desktop' ? 1 : 2) }); cxs.push(cx);
        const disk = {}; for (const [k, f] of Object.entries(files)) disk[t.u(k)] = t.file(f);
        await cx.addInitScript(([d, dex]) => { window.__disk0 = d; window.__dex0 = dex; if (dex) localStorage.setItem('t-dex', '1'); }, [disk, ff === 'desktop']); await cx.addInitScript(shell);
        const p = await cx.newPage(); p.setDefaultTimeout(o.timeout ?? 9000); p.on('pageerror', (e) => { if (!/localStorage/.test(e.message)) res.err.push(e.message + (process.env.STK ? ' ' + String(e.stack).split('\n').slice(1, 4).join(' ') : '')); }); p.on('dialog', (d) => void d.accept().catch(() => {}));
        const cdp = await cx.newCDPSession(p), T = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts.map(([x, y], i) => ({ x, y, id: i })) });
        const m = { p, cx, cdp, T, ff, man, w, h, wait: (ms) => p.waitForTimeout(ms) };
        t.last = m;
        m.size = async (mm) => { const [a, b, f] = SZ[mm]; m.man = mm; m.ff = f; m.w = a; m.h = b; await p.setViewportSize({ width: a, height: b }); await m.wait(700); };
        m.tapXY = async (x, y, n = 1) => { for (let i = 0; i < n; i++) { await T('touchStart', [[x, y]]); await m.wait(40); await T('touchEnd', []); await m.wait(70); } await m.wait(420); };
        m.hold = async (x, y, ms = 1700) => { await T('touchStart', [[x, y]]); await m.wait(ms); await T('touchEnd', []); await m.wait(400); };
        m.drag = async (x, y, x1, y1, n = 10, ms = 18, up = true) => { await T('touchStart', [[x, y]]); for (let i = 1; i <= n; i++) { await T('touchMove', [[x + ((x1 - x) * i) / n, y + ((y1 - y) * i) / n]]); await m.wait(ms); } if (up) { await T('touchEnd', []); await m.wait(450); } };
        m.pinch = async (x, y, a, b) => { await T('touchStart', [[x - a, y], [x + a, y]]); for (let i = 1; i <= 8; i++) { const d = a + ((b - a) * i) / 8; await T('touchMove', [[x - d, y], [x + d, y]]); await m.wait(25); } await T('touchEnd', []); await m.wait(500); };
        m.goto = async (hash = '') => { await p.goto('about:blank'); await p.goto(baseURL + '?ff=' + m.ff + hash); await p.waitForFunction(() => window.__poOpenPaths); await m.wait(300); };
        m.open = async (k, keep) => { if (!keep) await m.goto(); await p.evaluate((u) => window.__poOpenPaths([u]), t.u(k)); const e = k.split('.').pop(); await p.waitForSelector(H + (e[0] === 'd' ? '.body-ed' : e[0] === 'x' ? '.cells td' : '.slide-stage .sl-shape, ' + H + '.slide-stage .sl-ph'), { timeout: 60000 }); await p.waitForFunction(() => !document.querySelector('.work-loading'), undefined, { timeout: 60000 }); await m.wait(900); };
        m.unlock = async () => { const b = p.locator(H + '.kb-fab button:visible').first(); if (m.ff !== 'desktop' && (await b.count()) && await p.evaluate(() => /mở|bật/i.test((document.querySelector('.doc-host:not([hidden]) .kb-fab button')?.getAttribute('aria-label') || '')))) { await b.tap(); await m.wait(300); } };
        // vị trí chữ trên màn hình
        m.at = async (s, o2 = {}) => { const r = await p.evaluate(([H, s, sel, nth, sc, sub]) => { let n = 0; for (const root of document.querySelectorAll(H + sel)) { const k = document.createTreeWalker(root, 4); for (let x; (x = k.nextNode());) { if (x.parentElement.closest('.pg-gap, .thumb, .thumbs')) continue; const i = x.data.indexOf(s); if (i < 0 || n++ < nth) continue; if (sc) x.parentElement.scrollIntoView({ block: sc }); const g = document.createRange(); const j = i + (sub ? s.indexOf(sub) : 0); g.setStart(x, j); g.setEnd(x, j + (sub || s).length); const q = g.getClientRects()[0]; return q && { x: q.left + q.width / 2, y: q.top + q.height / 2, l: q.left, r: q.right, t: q.top, b: q.bottom, h: q.height }; } } return null; }, [H, s, o2.sel ?? '.body-ed', o2.nth ?? 0, o2.sc === undefined ? 'center' : o2.sc, o2.sub]); if (!r) throw new Error('không thấy chữ ' + s); if (o2.sc !== null) { await m.wait(250); if (!o2._2) return m.at(s, { ...o2, sc: null, _2: 1 }); } return r; };
        m.sel = () => p.evaluate(() => String(getSelection()));
        m.menu = () => p.evaluate(() => [...document.querySelectorAll('.pop-menu [role=menuitem], .pop-menu button')].filter((e) => e.getBoundingClientRect().width).map((e) => e.textContent.trim()));
        m.pick = async (re) => { const l = p.locator('.pop-menu [role=menuitem]:visible').filter({ hasText: re }).first(); await l.scrollIntoViewIfNeeded(); await l.tap(); await m.wait(450); };
        m.tab = async (n) => { const re = new RegExp('^' + n + '$'); if (m.ff === 'desktop') return p.click(`${H}.tabs button:text-is("${n}")`); const sh = p.locator('.m-sheet:visible'); const l = p.locator(m.ff === 'phone' ? '.m-tabs button:visible' : '.t-tabs button:visible', { hasText: re }).first(); await l.scrollIntoViewIfNeeded().catch(() => {}); if (m.ff === 'phone' && await sh.count()) { const q = p.locator('.m-sheet .m-sheet-tabs button:visible, .m-sheet [role=tab]:visible', { hasText: re }).first(); if (await q.count()) { await q.tap(); await m.wait(300); return; } } await l.tap(); await m.wait(350); };
        m.cmd = async (tab, lab) => { if (tab) await m.tab(tab); const re = lab instanceof RegExp ? lab : new RegExp('^\\s*' + lab + '\\s*$'); const S = m.ff === 'desktop' ? H + '.ribbon button:visible' : m.ff === 'phone' ? '.m-sheet button:visible' : '.t-bar button:visible'; let l = p.locator(S).filter({ hasText: re }).first(); if (!(await l.count())) l = p.locator(m.ff === 'desktop' ? H + '.ribbon' : m.ff === 'phone' ? '.m-sheet' : '.t-bar').locator(`button[title^="${lab instanceof RegExp ? lab.source.replace(/[\\^$]/g, '') : lab}"]:visible`).first(); if (!(await l.count()) && m.ff === 'tablet') { await p.locator('.t-more-btn:visible').first().tap(); await m.wait(300); l = p.locator('.m-sheet.t-more button:visible').filter({ hasText: re }).first(); if (!(await l.count())) l = p.locator(`.m-sheet.t-more button[title^="${lab instanceof RegExp ? lab.source.replace(/[\\^$]/g, '') : lab}"]:visible`).first(); } if (!(await l.count())) throw new Error('không thấy lệnh ' + lab); await l.scrollIntoViewIfNeeded(); if (m.ff === 'desktop') await l.click(); else await l.tap(); await m.wait(500); };
        m.closeSheet = async () => { if (await p.locator('.m-sheet:visible').count()) { await p.touchscreen.tap(m.w / 2, 90); await m.wait(350); } };
        m.saves = () => p.evaluate(() => window.__saves); m.disk = (k) => p.evaluate((u) => window.__disk[u], t.u(k)); m.keys = () => p.evaluate(() => Object.keys(window.__disk));
        m.save = async () => { const n = (await m.saves()).length; await p.locator('button[title="Lưu (Ctrl+S)"]:visible').first().tap(); await m.wait(1200); return (await m.saves()).slice(n); };
        m.saveAs = async (k) => { const n = (await m.saves()).length; await p.evaluate((u) => { window.__answers.push(u); }, k === null ? null : t.u(k)); await p.keyboard.press('F12'); await m.wait(1500); return (await m.saves()).slice(n); };
        m.dirty = () => p.evaluate(() => !!document.querySelector('.doc-tab.on')?.textContent.includes('•')); m.toasts = () => p.$$eval('.toast', (e) => e.map((x) => x.textContent));
        m.shot = async (n = '') => { const f = `${RES}/KB-${id}${n}.png`; await p.screenshot({ path: f }); return f; };
        m.undo = async () => { await p.locator('button[title^="Hoàn tác"]:visible, button[aria-label^="Hoàn tác"]:visible').first().tap(); await m.wait(500); };
        m.redo = async () => { await p.locator('button[title^="Làm lại"]:visible, button[aria-label^="Làm lại"]:visible').first().tap(); await m.wait(500); };
        m.box = (s) => p.locator(s).first().boundingBox();
        m.cell = async (a) => { const l = p.locator(`${H}td[data-a="${a}"]`).first(); await l.scrollIntoViewIfNeeded(); const b = await l.boundingBox(); return { x: b.x + b.width / 2, y: b.y + b.height / 2, l: b.x, t: b.y, r: b.x + b.width, b: b.y + b.height }; };
        m.val = (a) => p.evaluate(([H, a]) => document.querySelector(`${H}td[data-a="${a}"]`)?.innerText.trim(), [H, a]);
        m.csel = () => p.evaluate((H) => { const x = [...document.querySelectorAll(H + 'td.sel')].map((e) => e.dataset.a); return x.length ? x[0] + ':' + x.at(-1) + ' ' + x.length : ''; }, H);
        m.reopen = async (k, b64) => { const n = await t.may(m.man, {}); await n.p.addInitScript(() => {}); await n.goto(); await n.p.evaluate(([u, b]) => { window.__disk[u] = b; }, [t.u(k), b64]); await n.open(k, true); return n; };
        return m;
      },
      u: (k) => URI + encodeURIComponent('primary:' + k),
    };
    try { await defs[id](t); } catch (e) { const at = String(e.stack).split('\n').find((l) => /ka-\d/.test(l)); res.bad.push('DỪNG: ' + e.message.split('\n').slice(0, 3).join(' ¦ ').slice(0, 400) + (at ? ' @' + at.trim().split(':').slice(-2, -1) : '')); }
    if (res.err.length) res.bad.push('LỖI TRANG: ' + [...new Set(res.err)].slice(0, 3).join(' | '));
    if (t.last) await t.last.shot().catch(() => {}); res.ms = Date.now() - res.t0; fs.writeFileSync(`${RES}/KB-${id}.json`, JSON.stringify(res, null, 1));
    console.log(`ZZ ${res.bad.length ? '✗' : '✓'} KB-${id} đạt ${res.ok.length}, hỏng ${res.bad.length} (${res.ms} ms)`); res.bad.forEach((x) => console.log('ZZ    ✗ ' + x)); res.note.forEach((x) => console.log('ZZ    · ' + x)); if (res.bad.length) bad.push('KB-' + id);
    for (const c of cxs) await c.close().catch(() => {});
  }
  if (bad.length) throw new Error('chưa đạt: ' + bad.join(', '));
};
