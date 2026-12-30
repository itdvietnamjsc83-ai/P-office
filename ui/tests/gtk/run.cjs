/* Chạy trên WebKitGTK của hệ thống (nhân của bản Linux). Khác bản WebKit của Playwright, nhân này có luật cỡ chữ tối thiểu 9 px như
   Safari/WKWebView của bản Mac: chữ bị nâng cỡ khi trang thu nhỏ bằng CSS zoom (S80). Cần gói webkit2gtk-driver, xvfb.
   Dùng: npx vite build; node tests/gtk/run.cjs [tệp.xlsx …]   (không nêu tệp: dùng tệp mẫu tự dựng) */
const { spawn, execFileSync } = require('node:child_process'), fs = require('node:fs'), { join, basename } = require('node:path');
if (!process.env.DISPLAY) { const r = require('node:child_process').spawnSync('xvfb-run', ['-a', '-s', '-screen 0 1700x1100x24', process.execPath, __filename, ...process.argv.slice(2)], { stdio: 'inherit' }); process.exit(r.status ?? 1); }
const ui = join(__dirname, '..', '..'), out = join(ui, 'tests', 'out', 'gtk'); fs.mkdirSync(out, { recursive: true });
const P = +(process.env.E2E_PORT || 4471), W = P + 1, sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const env = { ...process.env, WEBKIT_DISABLE_COMPOSITING_MODE: '1', LIBGL_ALWAYS_SOFTWARE: '1', WEBKIT_DISABLE_SANDBOX_THIS_IS_DANGEROUS: '1' };
const q = async (m, u, b) => { const j = await (await fetch(`http://127.0.0.1:${W}${u}`, { method: m, body: b ? JSON.stringify(b) : undefined })).json(); if (j.value?.error) throw new Error(j.value.message.slice(0, 800)); return j.value; };
/* Chữ trên WebKitGTK canh theo điểm ảnh nên ở cỡ nhỏ rộng hẹp khác tới khoảng một phần mười; lỗi nâng cỡ chữ làm lệch từ 15 % trở lên */
/** đo trong trang: bề rộng chữ, cột, hàng (quy về 100 %) và vạch xanh */
const TX = `const tx = (td) => { const d = td.ownerDocument, w = d.createTreeWalker(td, 4), o = []; for (let n; (n = w.nextNode());) { if (!n.data.trim()) continue; const r = d.createRange(); r.selectNodeContents(n); o.push(...[...r.getClientRects()].map((x) => x.width)); } return Math.max(0, ...o); };`;
const LOOK = `() => { ${TX} const G = '.doc-host:not([hidden]) .sheet-scroll:not(.pane) ', g = document.querySelector(G + '.grid'), z = +g.style.zoom || 1, R = (e) => e.getBoundingClientRect();
  const cols = [...document.querySelectorAll(G + 'table.cells > colgroup > col')].map((c) => parseFloat(c.style.width)), th = [...document.querySelectorAll(G + 'thead th')];
  const o = { z, bad: th.map((t, i) => (Math.abs(R(t).width / z - cols[i]) > 0.8 ? i + ': ' + (R(t).width / z).toFixed(1) + '/' + cols[i] : '')).filter(Boolean), t: {}, r: {} };
  for (const td of document.querySelectorAll(G + 'td[data-a]')) { if (td.textContent.length < 3) continue; o.t[td.dataset.a] = [tx(td) / z]; }
  for (const tr of document.querySelectorAll(G + 'tbody tr[data-r]')) o.r[tr.dataset.r] = R(tr).height / z;
  const a = document.querySelector(G + '.pb-area'); if (a) o.off = Math.min(...th.map((t) => Math.abs(R(t).right - R(a).right))); return o; }`;
/** trang in: bề rộng chữ của từng ô so với bề rộng bảng; ô bị chữ tràn ra ngoài khung */
const PAGE = `(doc) => { ${TX} return [...doc.querySelectorAll('.po-grid')].map((g) => { const W = g.getBoundingClientRect().width / parseFloat(g.style.width); return [...g.querySelectorAll('td')].filter((t) => t.textContent.trim().length > 2).map((td) => [td.textContent.trim(), tx(td) / W]); }); }`;
(async () => {
  const files = process.argv.slice(2);
  if (!files.length) { const f = join(out, 'zoom-stable.xlsx'); execFileSync('python3', ['-I', join(ui, 'tests', 'fixtures', 'make_zoom_stable.py'), f]); files.push(f); }
  const srv = spawn('npx', ['vite', 'preview', '--port', String(P), '--strictPort', ...(process.env.DIST ? ['--outDir', process.env.DIST] : [])], { cwd: ui, stdio: 'ignore', detached: true }), drv = spawn('WebKitWebDriver', ['--port=' + W], { stdio: 'ignore', env });
  let s, bad = 0; const err = (m) => { bad++; console.log('✗ ' + m); };
  try {
    await sleep(2500);
    s = '/session/' + (await q('POST', '/session', { capabilities: { alwaysMatch: { browserName: 'MiniBrowser', 'webkitgtk:browserOptions': { binary: '/usr/lib/x86_64-linux-gnu/webkit2gtk-4.1/MiniBrowser', args: ['--automation'] } } } })).sessionId;
    await q('POST', s + '/window/rect', { width: 1650, height: 1050 }); await q('POST', s + '/timeouts', { script: 60000 });
    const ev = async (f, ...a) => { const v = await q('POST', s + '/execute/async', { script: `const cb = arguments[arguments.length - 1]; Promise.resolve().then(() => (${f})(...[].slice.call(arguments, 0, -1))).then(cb, (e) => cb({ ERR: String(e) + e.stack }))`, args: a }); if (v?.ERR) throw new Error(v.ERR); return v; };
    const key = (k, ctrl) => q('POST', s + '/actions', { actions: [{ type: 'key', id: 'k', actions: [...(ctrl ? [{ type: 'keyDown', value: '\uE009' }] : []), { type: 'keyDown', value: k }, { type: 'keyUp', value: k }, ...(ctrl ? [{ type: 'keyUp', value: '\uE009' }] : [])] }] });
    const shot = async (n) => fs.writeFileSync(join(out, n + '.png'), Buffer.from(await q('GET', s + '/screenshot'), 'base64'));
    for (const file of files) {
      const nm = basename(file).slice(0, 30); await q('POST', s + '/url', { url: `http://localhost:${P}/` }); await sleep(900);
      await ev(`async (b, n) => { const u = Uint8Array.from(atob(b), (c) => c.charCodeAt(0)), o = HTMLInputElement.prototype.click; HTMLInputElement.prototype.click = function () { if (this.type !== 'file') return o.call(this); const t = new DataTransfer(); t.items.add(new File([u], n)); this.files = t.files; this.dispatchEvent(new Event('change', { bubbles: true })); }; document.querySelector('button.launch.open').click(); for (let i = 0; i < 200 && !document.querySelector('.sheet-scroll td[data-a]'); i++) await new Promise((r) => setTimeout(r, 100)); await new Promise((r) => setTimeout(r, 800)); }`, fs.readFileSync(file).toString('base64'), nm + '.xlsx');
      const tabs = Math.min(+(process.env.TABS || 6), await ev(`() => document.querySelectorAll('.sheet-tabs button:not(.add)').length`));
      for (let t = 0; t < tabs; t++) {
        const at = `${nm} #${t + 1}`, zoom = (z) => ev(`async (z) => { const r = [...document.querySelectorAll('input[type=range]')].filter((e) => e.offsetWidth).pop(); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(r, z); r.dispatchEvent(new Event('input', { bubbles: true })); await new Promise((q) => setTimeout(q, 350)); }`, String(z));
        await ev(`async (t) => { document.querySelectorAll('.sheet-tabs button:not(.add)')[t].click(); await new Promise((q) => setTimeout(q, 300)); [...document.querySelectorAll('button.st-view[title="Xem ngắt trang"]')].find((b) => b.offsetWidth).click(); await new Promise((q) => setTimeout(q, 300)); }`, t);
        await zoom(100); const base = await ev(LOOK);
        for (const z of [25, 40, 55, 70, 85, 125, 170, 250]) {
          await zoom(z); const n = await ev(LOOK), e = []; if (z === 40) await shot(`${nm}-${t}-40`);
          if (n.bad.length) e.push('cột ' + n.bad.slice(0, 3)); if (n.off > 1.5) e.push('vạch xanh lệch ' + n.off.toFixed(1));
          const w = Object.keys(n.t).filter((a) => base.t[a] && base.t[a][0] > 12 && (Math.abs(n.t[a][0] / base.t[a][0] - 1) > (z < 50 ? 0.33 : z < 80 ? 0.22 : 0.18) && Math.abs(n.t[a][0] - base.t[a][0]) > 2 + 3 / (z / 100))); if (w.length) e.push(`chữ đổi bề rộng ${w.length} ô: ` + w.slice(0, 3).map((a) => `${a} ${base.t[a][0].toFixed(0)}→${n.t[a][0].toFixed(0)}`));
          const h = Object.keys(n.r).filter((r) => base.r[r] !== undefined && Math.abs(n.r[r] - base.r[r]) > 3 + 80 / z); if (h.length) e.push(`hàng ${h.length}: ` + h.slice(0, 3).map((r) => `${+r + 1} ${base.r[r].toFixed(1)}→${n.r[r].toFixed(1)}`));
          if (e.length) err(`${at} ${z} %: ${e.join(' | ')}`);
        }
        await zoom(100); await ev(`() => document.querySelector('.doc-host:not([hidden]) .grid').focus()`); await key('p', true); await sleep(1200); await shot(`${nm}-${t}-in`);
        const pv = await ev(`() => (${PAGE})(document.querySelector('.pp-pages'))`);
        await ev(`async () => { window.__poPrint = undefined; document.querySelector('.print-page .big-print').click(); for (let i = 0; i < 100 && !window.__poPrint; i++) await new Promise((r) => setTimeout(r, 50)); }`);
        const pr = await ev(`async () => { const f = document.createElement('iframe'); f.style.cssText = 'position:fixed;left:0;top:0;width:1600px;height:1000px;z-index:99999;background:#fff'; f.srcdoc = window.__poPrint.html; await new Promise((r) => { f.onload = r; document.body.append(f); }); await new Promise((r) => setTimeout(r, 300)); const v = (${PAGE})(f.contentDocument); f.remove(); return v; }`);
        await key('\uE00C'); await sleep(300);
        const byT = {}; for (const a in base.t) byT[a] = base.t[a][0];
        // chữ ở bản in và bản xem trước phải rộng như trên lưới ở 100 % (cùng nội dung, so theo chữ)
        const g = await ev(`() => Object.fromEntries([...document.querySelectorAll('.doc-host:not([hidden]) .sheet-scroll:not(.pane) td[data-a]')].map((t) => [t.dataset.a, t.textContent.trim()]))`), W100 = new Map(); for (const a in byT) if (!W100.has(g[a])) W100.set(g[a], byT[a]); else if (Math.abs(W100.get(g[a]) - byT[a]) > 1) W100.set(g[a], NaN);
        for (const [what, pages] of [['xem trước', pv], ['bản in', pr]]) { const o = []; pages.slice(0, 4).flat().forEach(([x, w]) => { const b = W100.get(x); if (b > 12 && Math.abs(w / b - 1) > 0.17 && Math.abs(w - b) > 10) o.push(`${x.slice(0, 24)} ${b.toFixed(0)}→${w.toFixed(0)}`); }); if (o.length) err(`${at} ${what}: chữ khác lưới ${o.length} ô: ${o.slice(0, 4).join('; ')}`); if (!pages.length) err(`${at} ${what}: không có trang`); }
        console.log(`  ${at}: xong, ${pr.length} trang in`);
      }
    }
  } catch (e) { err('lỗi chạy: ' + (e.stack || e)); } finally { if (s) await q('DELETE', s).catch(() => {}); drv.kill(); try { process.kill(-srv.pid); } catch { /* đã dừng */ } }
  console.log(bad ? `${bad} lỗi` : 'đạt'); process.exit(bad ? 1 : 0);
})();
