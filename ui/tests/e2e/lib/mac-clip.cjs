/* Giả lập vỏ macOS cho nút Dán: WebKit không cho trang tự đọc bộ nhớ tạm, bản cài đặt hỏi vỏ (lệnh clipboard_text, src-tauri/src/clipboard.rs).
   Lệnh giả trả lại đúng nội dung lần sao chép/cắt gần nhất trong trang. */
const stub = () => {
  const ok = (v) => Promise.resolve(v), clip = { html: '', text: '', png: false };
  window.__clip = clip; window.__clipReads = 0;
  const win = { label: 'main', setTitle: () => ok(), close: () => ok(), destroy: () => ok(), isFullscreen: () => ok(false), setFullscreen: () => ok(), onCloseRequested: () => ok(() => {}) };
  window.__TAURI__ = {
    core: { invoke: (cmd) => { if (cmd === 'clipboard_text') { window.__clipReads++; return ok({ ...clip }); } return ok(cmd === 'take_pending_files' || cmd === 'list_fonts' || cmd === 'list_printers' ? [] : null); } },
    dialog: { open: () => ok(null), save: () => ok(null), ask: () => ok(true), message: () => ok() },
    window: { getCurrentWindow: () => win },
    webview: { getCurrentWebview: () => ({ setZoom: () => ok(), onDragDropEvent: () => ok(() => {}) }) },
    event: { listen: () => ok(() => {}) },
  };
  Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' });
  // chép mặc định của trình duyệt: lấy chữ đang chọn; nơi gọi tự ghi (setData, có thể chặn lan sự kiện): ghi đè lên
  const rec = () => {
    const a = document.activeElement;
    clip.text = a && 'selectionStart' in a && a.selectionStart !== null ? a.value.slice(a.selectionStart, a.selectionEnd) : getSelection().toString(); clip.html = '';
  };
  window.addEventListener('copy', rec, true); window.addEventListener('cut', rec, true);
  const set = DataTransfer.prototype.setData;
  DataTransfer.prototype.setData = function (t, v) { if (/^(copy|cut)$/.test(window.event?.type ?? '')) { if (t === 'text/plain') clip.text = v; if (t === 'text/html') clip.html = v; } return set.call(this, t, v); };
  const wt = navigator.clipboard?.writeText?.bind(navigator.clipboard);
  if (wt) navigator.clipboard.writeText = async (v) => { clip.text = v; clip.html = ''; return wt(v).catch(() => undefined); };
  const w = navigator.clipboard?.write?.bind(navigator.clipboard);
  if (w) navigator.clipboard.write = async (items) => { for (const it of items) for (const [k, t] of [['html', 'text/html'], ['text', 'text/plain']]) clip[k] = it.types.includes(t) ? await (await it.getType(t)).text() : ''; return w(items).catch(() => undefined); };
};
/** ngữ cảnh trang cho kịch bản chép dán: Chromium xin quyền bộ nhớ tạm, WebKit (hoặc mac = true) dùng vỏ macOS giả lập */
exports.clipContext = async (browser, baseURL, mac = false) => {
  const ctx = await browser.newContext({ viewport: { width: 1300, height: 850 } }), chromium = browser.browserType().name() === 'chromium';
  if (chromium) await ctx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin });
  if (mac || !chromium) await ctx.addInitScript(stub);
  return ctx;
};
