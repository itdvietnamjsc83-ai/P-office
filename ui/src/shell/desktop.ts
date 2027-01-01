import { t as tr } from '../i18n/core';
import type { AndroidPrinter } from './android-print';
import { isCfb, readCfb } from '../apps/ooxml/cfb';
/* Điểm nối giữa giao diện và vỏ ứng dụng máy tính (Tauri 2, ui/src-tauri).
   Bản web không có window.__TAURI__ → mọi hàm ở đây rơi về cách làm của trình duyệt,
   nên cùng một mã giao diện chạy được cả trên web (đã kiểm thử ở Đợt 5) lẫn bản cài đặt. */

type Unlisten = () => void;
type TauriWindow = {
  label: string;
  setTitle: (t: string) => Promise<void>;
  close: () => Promise<void>;
  destroy: () => Promise<void>;
  isFullscreen: () => Promise<boolean>;
  setFullscreen: (v: boolean) => Promise<void>;
  onCloseRequested: (h: (e: { preventDefault: () => void }) => void | Promise<void>) => Promise<Unlisten>;
};
type DragDropEvent = { payload: { type: 'enter' | 'over' | 'drop' | 'leave'; paths?: string[] } };
export type TauriGlobal = {
  core: { invoke: <T = unknown>(cmd: string, args?: unknown, opts?: { headers?: Record<string, string> }) => Promise<T> };
  dialog: {
    open: (o: unknown) => Promise<string | string[] | null>;
    save: (o: unknown) => Promise<string | null>;
    ask: (msg: string, o?: unknown) => Promise<boolean>;
    message: (msg: string, o?: unknown) => Promise<unknown>;
  };
  opener?: { openUrl: (u: string) => Promise<void> };
  window: { getCurrentWindow: () => TauriWindow };
  webview: { getCurrentWebview: () => { setZoom: (z: number) => Promise<void>; onDragDropEvent: (h: (e: DragDropEvent) => void) => Promise<Unlisten> } };
};

export const tauri = (): TauriGlobal | null => ((window as unknown as { __TAURI__?: TauriGlobal }).__TAURI__ ?? null);
/** Bản di động (Android, iOS – vỏ Tauri 2 mobile đặt window.__poMobile): một cửa sổ, không cửa sổ in riêng, không menu ứng dụng */
export const isMobileApp = () => !!(window as unknown as { __poMobile?: boolean }).__poMobile;
/** Bản cài đặt trên máy tính (macOS, Windows, Linux) */
export const isDesktop = () => !!tauri() && !isMobileApp();
/** tên thật theo địa chỉ content:// (hỏi vỏ một lần cho mỗi địa chỉ) */
const realNames = new Map<string, string>();
/** Android: mục Tải xuống, Gần đây, Drive, Zalo… đưa địa chỉ chỉ có mã số (…/document/msf%3A1000012345) → hỏi hệ thống tên hiển thị của tệp */
export function contentName(p: string): string {
  if (!/^content:/i.test(p)) return '';
  let n = realNames.get(p);
  if (n === undefined) {
    try { n = (androidBridge()?.fileName?.(p) ?? '').split(/[\\/]/).pop()!.trim(); } catch { n = ''; }
    if (n) realNames.set(p, n);
  }
  return n;
}
export const baseName = (p: string) => {
  const real = contentName(p); if (real) return real;
  const last = p.split(/[\\/]/).pop() ?? p;
  if (!/^(content|file):/i.test(p)) return last;
  // Android trả về content://…/document/primary%3ADownload%2FBao_cao.docx → lấy phần cuối sau khi giải mã
  try { return decodeURIComponent(last).split(/[\\/:]/).pop() || last; } catch { return last; }
};
/** Tên tệp có đuôi đúng loại: trình chọn tệp của Android có khi trả về địa chỉ không có tên (…/document/1000) →
    nhận loại theo nội dung gói Office (word/, xl/, ppt/) như Office di động */
export function docName(path: string, data: ArrayBuffer): string {
  const n = baseName(path);
  if (/\.(docx|xlsx|xlsm|pptx|xls|doc|ppt)$/i.test(n)) return n;
  // tệp Office 97–2003 (tệp ghép CFB) từ content:// không có đuôi: nhận theo tên luồng bên trong
  const u8 = new Uint8Array(data);
  if (isCfb(u8)) {
    try {
      const names = readCfb(u8).entries.map((e) => e.name);
      const ext = names.includes('Workbook') || names.includes('Book') ? 'xls' : names.includes('WordDocument') ? 'doc' : names.includes('PowerPoint Document') ? 'ppt' : '';
      if (ext) return `${n.replace(/\.(bin|tmp|dat|zip|download)$/i, '') || 'Tai_lieu'}.${ext}`;
    } catch { /* không đọc được: giữ tên */ }
  }
  const head = new TextDecoder('latin1').decode(new Uint8Array(data, Math.max(0, data.byteLength - 65536)));
  const ext = head.includes('word/') ? 'docx' : head.includes('xl/') ? 'xlsx' : head.includes('ppt/') ? 'pptx' : '';
  return ext ? `${n.replace(/\.(bin|tmp|dat|zip|download)$/i, '') || 'Tai_lieu'}.${ext}` : n;
}

/* ---------- tệp theo đường dẫn ---------- */
/** vỏ ứng dụng báo lỗi bằng một chuỗi: đổi thành Error để nơi gọi đọc được e.message */
const asError = (e: unknown): never => { throw e instanceof Error ? e : new Error(typeof e === 'string' ? e : (e as { message?: string } | null)?.message ?? 'lỗi không rõ'); };
export async function readPath(path: string): Promise<ArrayBuffer> {
  const t = tauri();
  if (!t) throw new Error('Chỉ đọc theo đường dẫn ở bản cài đặt');
  // di động: plugin fs đọc được cả content:// (Android) và tệp ngoài hộp cát được cấp quyền (iOS)
  const r = isMobileApp()
    ? await t.core.invoke<ArrayBuffer | number[] | Uint8Array>('plugin:fs|read_file', { path, options: {} }).catch(asError)
    : await t.core.invoke<ArrayBuffer | number[] | Uint8Array>('read_file', { path }).catch(asError);
  if (r instanceof ArrayBuffer) return r;
  const u = r instanceof Uint8Array ? r : new Uint8Array(r);
  return u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
}
const toBase64 = (d: Uint8Array) => new Promise<string>((ok, no) => {
  const r = new FileReader(); r.onerror = () => no(r.error); r.onload = () => { const s = String(r.result); ok(s.slice(s.indexOf(',') + 1)); };
  r.readAsDataURL(new Blob([d as unknown as BlobPart]));
});
export async function writePath(path: string, data: Uint8Array): Promise<void> {
  const t = tauri();
  if (!t) throw new Error('Chỉ ghi theo đường dẫn ở bản cài đặt');
  // mọi bản đều ghi qua phần lõi (lib.rs write_file): phần lõi hỏi giấy phép trước khi ghi
  // Android chỉ gửi được JSON: gửi base64 thay vì để Tauri đổi từng byte thành một con số (gấp bốn lần dung lượng)
  const body = androidBridge() ? { b64: await toBase64(data) } : data;
  await t.core.invoke('write_file', body, { headers: { 'x-path': encodeURIComponent(path) } }).catch(asError);
}

/* ---------- cửa sổ ---------- */
/** Mở được nhiều cửa sổ P.Office hay không: máy tính, trình duyệt, Samsung DeX (vỏ Android mở WindowActivity); điện thoại, máy tính bảng thì không */
export const manyWindows = (): boolean => {
  if (!isMobileApp()) return true;
  try { const b = androidBridge(); return !!b?.openWindow && !!b.isDesktopMode?.(); } catch { return false; }
};
export type WinRect = { x: number; y: number; w: number; h: number };
const nums = (s?: string) => (s ? s.split(',').map(Number) : []);
/** Vùng trống của màn hình để xếp các cửa sổ (điểm ảnh thật) */
export async function tileArea(): Promise<number[]> {
  if (isMobileApp()) { const a = nums(androidBridge()?.tileArea?.()); if (a.length !== 4) throw new Error('Không xếp được cửa sổ trên máy này'); return a; }
  return tauri()!.core.invoke<number[]>('tile_area');
}
/** Dời cửa sổ này vào một ô của màn hình. Hệ thống không cho dời thì báo lỗi */
export async function placeWindow(r: WinRect, lead: boolean): Promise<void> {
  if (!isMobileApp()) { await tauri()!.core.invoke('place_window', { ...r, lead }); return; }
  const b = androidBridge(); if (!manyWindows() || !b?.placeWindow) throw new Error('Không xếp được cửa sổ trên máy này');
  const v = [r.x, r.y, r.w, r.h].map(Math.round); b.placeWindow(v[0], v[1], v[2], v[3]);
  if (!b.windowBounds?.()) return; // Android 10 trở về trước không cho hỏi lại
  for (let i = 0; i < 12; i++) { await new Promise((ok) => setTimeout(ok, 100)); const now = nums(b.windowBounds()); if (now.length === 4 && now.every((n, k) => Math.abs(n - v[k]) < 40)) return; }
  throw new Error('Hệ thống không cho dời cửa sổ');
}
export async function unplaceWindow(): Promise<void> {
  if (isMobileApp()) { androidBridge()?.unplaceWindow?.(); return; }
  await tauri()!.core.invoke('unplace_window');
}
/** Đưa cửa sổ này lên trên các cửa sổ khác */
export function focusWindow() {
  if (isMobileApp()) { try { androidBridge()?.focusWindow?.(); } catch { /* vỏ cũ */ } return; }
  void (tauri()?.window.getCurrentWindow() as unknown as { setFocus?: () => Promise<void> } | undefined)?.setFocus?.().catch(() => undefined);
}
/** Mở một cửa sổ mới của P.Office theo địa chỉ trong ứng dụng (vd. "#writer:Ten.docx;sync=ab12").
    Web: window.open; bản cài đặt: cửa sổ hệ điều hành thật. Trả về false nếu bị chặn. */
export function openAppWindow(url: string, title = 'P.Office', width = 1280, height = 820): boolean {
  if (isMobileApp()) {
    if (manyWindows() && androidBridge()?.openWindow?.(url.includes('#') ? url.slice(url.indexOf('#') + 1) : 'center', title, width, height)) return true;
    void import('./ui').then((m) => m.notify('Điện thoại, máy tính bảng chỉ có một cửa sổ P.Office: các tệp mở thành từng thẻ. Mở được nhiều cửa sổ khi dùng Samsung DeX.')); return false;
  }
  const t = tauri();
  if (!t) return !!window.open(url, '_blank', `popup=yes,width=${width},height=${height}`);
  const hash = url.includes('#') ? url.slice(url.indexOf('#') + 1) : 'center';
  void t.core.invoke('open_window', { hash, title, width, height }).catch((e) => console.error(e));
  return true;
}
/** Đóng cửa sổ này (bản web: chỉ đóng được cửa sổ do phần mềm mở) */
export function closeWindow() { if (isMobileApp()) { androidBridge()?.closeWindow?.(); return; } const t = tauri(); if (t) void t.window.getCurrentWindow().close().catch(() => undefined); else if (window.opener) window.close(); }
/** Đặt tiêu đề cửa sổ (bản cài đặt không tự theo document.title) */
export function setWindowTitle(title: string) {
  document.title = title;
  if (isMobileApp()) { try { androidBridge()?.windowTitle?.(title); } catch { /* vỏ cũ */ } return; }
  void tauri()?.window.getCurrentWindow().setTitle(title).catch(() => undefined);
}
/** Menu trên cùng của macOS do vỏ dựng: báo ngôn ngữ để dựng lại */
export function setMenuLang(en: boolean) { void tauri()?.core.invoke('ui_lang', { en }).catch(() => undefined); }
/** Mở liên kết ngoài (http, mailto) bằng trình duyệt/ứng dụng mặc định của hệ điều hành */
export function openExternalUrl(url: string) {
  const t = tauri();
  if (t?.opener) { void t.opener.openUrl(url).catch(() => {
    // Android/iOS: máy không có ứng dụng nhận liên kết (vd. chưa cài ứng dụng thư). Mở trong WebView sẽ thay luôn giao diện, mất tài liệu đang mở
    if (isMobileApp()) void import('./ui').then((m) => m.notify(`Máy chưa có ứng dụng để mở ${url.replace(/^(mailto:|https?:\/\/)/, '')}.`));
    else window.open(url, '_blank', 'noopener');
  }); return; }
  window.open(url, '_blank', 'noopener');
}
/** Hỏi xác nhận: hộp thoại hệ điều hành ở bản cài đặt, confirm() trên web */
export async function askConfirm(msg: string, okLabel = 'Đồng ý', cancelLabel = 'Hủy'): Promise<boolean> {
  const t = tauri();
  if (!t) return window.confirm(tr(msg));
  return t.dialog.ask(tr(msg), { title: 'P.Office', kind: 'warning', okLabel: tr(okLabel), cancelLabel: tr(cancelLabel) });
}

/* ---------- in ---------- */
/** Máy in của máy tính: name = tên hệ thống (gửi lệnh in), label = tên hiển thị */
export interface PrinterInfo { name: string; label?: string; isDefault?: boolean; /** cài đặt mặc định của máy in là in đen trắng (không rõ: undefined) */ mono?: boolean }
/** Bản cài đặt: danh sách máy in của máy tính (macOS/Linux: CUPS; Windows: máy in đã cài). Web: rỗng. */
export async function listPrinters(): Promise<PrinterInfo[]> {
  const t = tauri();
  if (!t) return [];
  try { const r = await t.core.invoke<PrinterInfo[]>('list_printers'); return Array.isArray(r) ? r : []; } catch { return []; }
}
/** Lệnh in trực tiếp / xuất PDF không qua hộp thoại in (vỏ ứng dụng, ui/src-tauri/src/native_print.rs) */
export interface NativeJob {
  mode: 'print' | 'pdf';
  /** chế độ pdf: đường dẫn tệp lưu */
  path?: string;
  /** chế độ print: tên máy in */
  printer?: string;
  duplex: 'one' | 'long' | 'short';
  wMm: number; hMm: number;
  title: string;
  /** in đen trắng (thang xám) */
  mono?: boolean;
}
/** Thông báo lỗi của vỏ khi người dùng tự đóng cửa sổ in giữa chừng */
export const NATIVE_CANCELLED = 'Đã đóng cửa sổ in trước khi xong';
/** Bản cài đặt: in thẳng tới máy in / lưu PDF ra tệp. Trả về đường dẫn PDF hoặc lời nhắn đã gửi máy in; lỗi → reject (cửa sổ in ở lại với nút “In…”). */
export async function nativePrint(html: string, job: NativeJob): Promise<string> {
  const t = tauri();
  if (!t) throw new Error('Chỉ có ở bản cài đặt');
  return t.core.invoke<string>('print_native', { html, job });
}
/** Hộp thoại chọn nơi lưu tệp PDF (bản cài đặt). Hủy → null. */
export async function pickPdfPath(title: string): Promise<string | null> {
  const t = tauri();
  if (!t) return null;
  const name = (title.trim() || 'Tai_lieu').replace(/[\\/:*?"<>|]+/g, '_') + '.pdf';
  const p = await t.dialog.save({ title: tr('Xuất PDF'), defaultPath: name, filters: [{ name: tr('Tài liệu PDF'), extensions: ['pdf'] }] });
  if (!p) return null;
  return /\.pdf$/i.test(p) ? p : p + '.pdf';
}
/** Bản cài đặt: gửi tài liệu in sang cửa sổ in riêng; auto = gọi hộp thoại in ngay */
export async function printInWindow(html: string, title: string, auto: boolean) {
  const t = tauri();
  if (!t) return false;
  await t.core.invoke('print_html', { html, title, auto });
  return true;
}

/** Chạy trong cửa sổ in (địa chỉ #__print:<mã>[;view|;native]): lấy tài liệu từ vỏ, hiển thị, rồi
    - mặc định: gọi hộp thoại in của hệ điều hành;
    - view: chỉ hiển thị (nút “In…”);
    - native: nhờ vỏ dựng PDF / gửi thẳng máy in từ chính WebView này (không hộp thoại);
      lỗi → vỏ gọi window.__poNativeFail(thông báo) và cửa sổ chuyển sang nút “In…”. */
export async function runPrintWindow(spec: string) {
  const t = tauri();
  if (!t) return;
  const [id, ...flags] = spec.split(';');
  const native = flags.includes('native');
  const invoke = t.core.invoke;
  const html = await invoke<string | null>('take_print', { id });
  if (!html) { document.body.textContent = tr('Tài liệu in không còn. Đóng cửa sổ này và in lại.'); return; }
  document.open(); document.write(html); document.close();
  const bar = document.createElement('div');
  bar.className = 'po-print-bar' + (native ? ' busy' : '');
  const hint = tr('Chọn máy in hoặc “Lưu thành PDF” trong hộp thoại in.');
  bar.innerHTML = `<button data-a="print">${tr('In…')}</button><button data-a="close">${tr(native ? 'Hủy' : 'Đóng')}</button><span class="msg"></span>`;
  const msg = bar.querySelector('.msg') as HTMLElement;
  msg.textContent = native ? tr('Đang chuẩn bị tài liệu…') : hint;
  const st = document.createElement('style');
  st.textContent = '.po-print-bar{position:sticky;top:0;z-index:9;display:flex;gap:8px;align-items:center;padding:8px 16px;margin:-16px 0 16px;background:#1f2937;color:#fff;font:13px system-ui,sans-serif}.po-print-bar button{font:inherit;padding:4px 14px;border-radius:4px;border:1px solid #9ca3af;background:#374151;color:#fff;cursor:pointer}.po-print-bar span{opacity:.85}.po-print-bar.busy button[data-a=print]{display:none}.po-print-bar.fail{background:#7f1d1d}@media print{.po-print-bar{display:none!important}}';
  document.head.appendChild(st);
  document.body.prepend(bar);
  const doPrint = () => invoke('print_window').catch((e) => alert(String(e)));
  bar.addEventListener('click', (e) => {
    const a = (e.target as HTMLElement).dataset.a;
    if (a === 'print') void doPrint();
    if (a === 'close') void t.window.getCurrentWindow().close();
  });
  (window as unknown as { __poNativeFail?: (m: string) => void }).__poNativeFail = (m: string) => {
    bar.classList.remove('busy'); bar.classList.add('fail');
    bar.querySelector('[data-a=close]')!.textContent = tr('Đóng');
    msg.textContent = tr(`Không in/xuất trực tiếp được (${tr(m)}). Bấm “In…” để dùng hộp thoại in của hệ điều hành – ${hint}`);
  };
  try { await (document as Document & { fonts?: { ready: Promise<unknown> } }).fonts?.ready; } catch { /* bỏ qua */ }
  await Promise.all(Array.from(document.images).filter((i) => !i.complete).map((i) => new Promise<void>((r) => { i.onload = i.onerror = () => r(); })));
  await new Promise((r) => setTimeout(r, 250));
  if (native) {
    msg.textContent = tr('Đang dựng tài liệu và gửi đi… Cửa sổ này tự đóng khi xong.');
    invoke('native_render', { id }).catch((e) => (window as unknown as { __poNativeFail: (m: string) => void }).__poNativeFail(String(e)));
    return;
  }
  if (!flags.includes('view')) void doPrint();
}

/* ---------- chụp màn hình ---------- */
/** Ảnh PNG của màn hình chính (data URL). Bản cài đặt dùng lệnh của vỏ (macOS/Windows);
    trình duyệt và Linux dùng getDisplayMedia (người dùng chọn màn hình/cửa sổ). */
export async function captureScreen(): Promise<string> {
  const t = tauri();
  if (t) {
    try {
      const r = await t.core.invoke<ArrayBuffer | number[]>('capture_screen');
      const u = r instanceof ArrayBuffer ? new Uint8Array(r) : new Uint8Array(r);
      return await new Promise<string>((res, rej) => { const fr = new FileReader(); fr.onload = () => res(String(fr.result)); fr.onerror = () => rej(fr.error); fr.readAsDataURL(new Blob([u], { type: 'image/png' })); });
    } catch (e) {
      if (!navigator.mediaDevices?.getDisplayMedia) throw e;
    }
  }
  if (!navigator.mediaDevices?.getDisplayMedia) throw new Error('Môi trường này không hỗ trợ chụp màn hình');
  const stream = await navigator.mediaDevices.getDisplayMedia({ video: true, audio: false });
  try {
    const v = document.createElement('video');
    v.muted = true; v.srcObject = stream;
    await v.play();
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    const c = document.createElement('canvas');
    c.width = v.videoWidth; c.height = v.videoHeight;
    c.getContext('2d')!.drawImage(v, 0, 0);
    return c.toDataURL('image/png');
  } finally {
    stream.getTracks().forEach((tr) => tr.stop());
  }
}

export type ShotWin = { id: number; title: string; app: string; thumb: string };
/** bản cài đặt chụp được từng cửa sổ, từng vùng (macOS, Windows); null: nơi này chỉ có cách của trình duyệt */
export async function shotWindows(): Promise<ShotWin[] | null> { try { return (await tauri()?.core.invoke<ShotWin[]>('shot_windows')) ?? null; } catch { return null; } }
const pngUrl = async (cmd: string, a?: Record<string, unknown>): Promise<string> => { const r = await tauri()!.core.invoke<ArrayBuffer | number[]>(cmd, a), u = r instanceof ArrayBuffer ? new Uint8Array(r) : new Uint8Array(r); return new Promise((ok, no) => { const f = new FileReader(); f.onload = () => ok(String(f.result)); f.onerror = () => no(f.error); f.readAsDataURL(new Blob([u], { type: 'image/png' })); }); };
export const shotWindow = (id: number) => pngUrl('shot_window', { id });
/** ẩn cửa sổ P.Office rồi chụp cả màn hình; nơi không có lệnh này thì trình duyệt cho chọn màn hình, cửa sổ */
export async function shotScreen(): Promise<string> { if (tauri()) { try { return await pngUrl('shot_screen'); } catch (e) { if (!navigator.mediaDevices?.getDisplayMedia) throw e; } } return captureScreen(); }

/* ---------- vỏ gọi giao diện ---------- */
export type MenuHandler = (id: string) => void;
type PoWin = { __poMenu?: MenuHandler; __poOpenPaths?: (paths: string[]) => void };
export const setMenuHandler = (h: MenuHandler | undefined) => { (window as unknown as PoWin).__poMenu = h; };
export const setOpenPathsHandler = (h: ((paths: string[]) => void) | undefined) => { (window as unknown as PoWin).__poOpenPaths = h; };
/** Lấy các tệp hệ điều hành yêu cầu mở trước khi giao diện sẵn sàng (bấm đúp tệp, "Mở bằng") */
export async function takePendingFiles(): Promise<string[]> {
  const t = tauri();
  if (!t) return [];
  let files: string[] = [];
  try { files = await t.core.invoke<string[]>('take_pending_files'); } catch { /* bỏ qua */ }
  // Android: tệp mở bằng "Mở bằng P.Office" / Chia sẻ (content://…) do MainActivity giữ lại
  const u = androidBridge()?.takeIntentUri();
  return u ? [...files, u] : files;
}
/** Gửi tổ hợp phím giả tới giao diện – dùng để mục menu ứng dụng chạy đúng như phím tắt đã kiểm thử */
export function sendShortcut(key: string, opt: { shift?: boolean } = {}) {
  const mac = /Mac|iPhone|iPad/.test(navigator.platform);
  const target = (document.activeElement as HTMLElement | null) ?? document.body;
  const ev = new KeyboardEvent('keydown', { key, code: key.length === 1 ? 'Key' + key.toUpperCase() : key, ctrlKey: !mac, metaKey: mac, shiftKey: !!opt.shift, bubbles: true, cancelable: true });
  target.dispatchEvent(Object.assign(ev, { poCmd: true }));
}
/* Cỡ giao diện (S34): phóng to/thu nhỏ CẢ phần mềm chỉ bằng lệnh riêng – Tệp › Tùy chọn › Cỡ giao diện hoặc menu Xem của bản cài đặt.
   Ctrl/⌘ + con lăn chỉ thu phóng nội dung tài liệu (Shell.tsx). Nhớ trong localStorage, mọi cửa sổ áp dụng khi mở. */
export const UI_SCALES = [75, 80, 90, 100, 110, 125, 150, 175, 200];
const UI_KEY = 'poffice.uiScale';
export function uiScale(): number {
  const v = Number(localStorage.getItem(UI_KEY) ?? 100);
  return UI_SCALES.includes(v) ? v : 100;
}
/** bản cài đặt mới đặt được cỡ giao diện (bản web dùng thu phóng của trình duyệt); điện thoại, máy tính bảng
    dùng biến CSS --ui trên khung app (Shell.tsx) – chỉ phóng thanh lệnh, không phóng tài liệu */
const touchUi = () => isMobileApp() || ['phone', 'tablet'].includes(document.documentElement.dataset.ff ?? '');
export const canUiScale = () => !!tauri() || touchUi();
/** Bản di động: đặt tỉ lệ của cả khung nhìn bằng thẻ viewport (không dùng CSS zoom: 100vh bị thu theo nên thanh trạng thái nằm lửng, menu lệch chỗ).
    - DeX / màn hình ngoài: cỡ giao diện phóng cả cửa sổ như bản Windows/Mac; cảm ứng dùng --ui (Shell.tsx).
    - Cắm/rút màn hình ngoài khi đang mở tệp: WebView giữ mật độ điểm ảnh của màn hình cũ (vd. 2,6 của điện thoại trên màn DeX mật độ 1)
      → giao diện phình to. Vỏ báo mật độ đúng (PoAndroid.density), bù phần lệch so với devicePixelRatio; tài liệu không phải mở lại. */
let viewport0: string | null = null;
function applyViewport() {
  const m = document.querySelector<HTMLMetaElement>('meta[name="viewport"]'); if (!m) return;
  viewport0 ??= m.content;
  let d = 0; try { d = androidBridge()?.density?.() ?? 0; } catch { /* vỏ cũ */ }
  const fix = d > 0 ? d / window.devicePixelRatio : 1, ui = document.documentElement.dataset.ff === 'desktop' ? uiScale() / 100 : 1, k = Math.round(fix * ui * 10000) / 10000;
  const c = Math.abs(k - 1) < 0.01 ? viewport0 : `initial-scale=${k}, minimum-scale=${k}, maximum-scale=${k}, user-scalable=no, viewport-fit=cover, interactive-widget=resizes-content`;
  if (m.content !== c) m.content = c;
}
export function applyUiScale() {
  const t = tauri();
  if (isMobileApp()) {
    applyViewport();
    return;
  }
  if (!t) return;
  void t.webview.getCurrentWebview().setZoom(uiScale() / 100).catch(() => undefined);
}
export function setUiScale(pct: number) {
  localStorage.setItem(UI_KEY, String(pct));
  applyUiScale();
  window.dispatchEvent(new CustomEvent('po-ui-scale', { detail: pct }));
}
/** menu Xem › Cỡ giao diện lớn hơn / nhỏ hơn / mặc định */
export function stepUiScale(d: 1 | -1 | 0) {
  const cur = uiScale(), i = UI_SCALES.indexOf(cur);
  setUiScale(d === 0 ? 100 : UI_SCALES[Math.max(0, Math.min(UI_SCALES.length - 1, i + d))]);
}
/** Toàn màn hình cho trình chiếu: trả về hàm trả lại trạng thái cũ. */
export function enterShowFullscreen(): () => void {
  const w = tauri()?.window.getCurrentWindow();
  let entered = false;
  if (w) {
    void w.isFullscreen().then((f) => { if (!f) { entered = true; void w.setFullscreen(true); } }).catch(() => undefined);
    return () => { if (entered) void w.setFullscreen(false).catch(() => undefined); };
  }
  const de = document.documentElement;
  if (!document.fullscreenElement && de.requestFullscreen) { entered = true; void de.requestFullscreen().catch(() => { entered = false; }); }
  return () => { if (entered && document.fullscreenElement) void document.exitFullscreen().catch(() => undefined); };
}
export async function toggleFullscreen() {
  const w = tauri()?.window.getCurrentWindow(); if (!w) return;
  await w.setFullscreen(!(await w.isFullscreen()));
}
/** Đóng cửa sổ: luôn chặn lại, hỏi bằng hộp thoại tự vẽ (Lưu / Không lưu / Hủy) rồi tự hủy cửa sổ nếu được phép. */
export function onCloseRequested(confirmClose: () => Promise<boolean>) {
  const w = tauri()?.window.getCurrentWindow();
  if (!w) return () => undefined;
  let un: Unlisten | undefined; let off = false;
  void w.onCloseRequested(async (e) => {
    e.preventDefault();
    let ok = true;
    try { ok = await confirmClose(); } catch { ok = true; }
    if (ok) await w.destroy().catch(() => undefined);
  }).then((u) => { if (off) u(); else un = u; });
  return () => { off = true; un?.(); };
}
export function onFileDrop(cb: (paths: string[]) => void) {
  const t = tauri();
  if (!t) return () => undefined;
  let un: Unlisten | undefined; let off = false;
  void t.webview.getCurrentWebview().onDragDropEvent((e) => { if (e.payload.type === 'drop' && e.payload.paths?.length) cb(e.payload.paths); })
    .then((u) => { if (off) u(); else un = u; }).catch(() => undefined);
  return () => { off = true; un?.(); };
}

/* ---------- Android (gen/android … MainActivity.kt) ---------- */
type PoAndroid = AndroidPrinter & { /** cửa sổ thứ hai trở đi trên Samsung DeX (WindowActivity) */ windowHash?: () => string; windowCount?: () => number; openWindow?: (hash: string, title: string, w: number, h: number) => boolean; closeWindow?: () => void; focusWindow?: () => void; windowTitle?: (t: string) => void; /** xếp cửa sổ, điểm ảnh "x,y,rộng,cao" */ tileArea?: () => string; placeWindow?: (x: number, y: number, w: number, h: number) => void; unplaceWindow?: () => void; windowBounds?: () => string; /** "x,y,rộng" của trang trên màn hình, điểm ảnh */ windowPos?: () => string; /** kính lúp của hệ thống tại một điểm của trang (0–1 theo bề rộng, chiều cao), zoom: độ phóng */ magnify?: (x: number, y: number, zoom: number) => void; magnifyEnd?: () => void; /** chia sẻ tệp: gửi nội dung từng phần (base64) rồi mở bảng chọn ứng dụng của hệ thống */ shareBegin?: () => void; shareChunk?: (b64: string) => void; shareEnd?: (name: string, mime: string) => void; /** chế độ tập trung: trang vẽ cả dưới vùng giờ, pin; light: nền trang sáng thì chữ giờ, pin màu tối */ immersive?: (on: boolean, light: boolean) => void; /** cú chạm vừa rồi đến từ bàn di chuột (không phải ngón tay trên màn hình) */ fromPad?: () => boolean; /** mật độ điểm ảnh của màn hình đang hiện ứng dụng (điện thoại ~2,6; DeX ~1) */ density?: () => number; /** hãng và kiểu máy, hiện ở trang quản lý giấy phép */ deviceName?: () => string; /** hiện/ẩn bàn phím ảo (nút khóa bàn phím) */ keyboard?: (show: boolean) => void; /** bộ nhớ tạm cho nút Dán: JSON {html, text, img, mime} hoặc chuỗi rỗng */ readClipboard?: () => string; takeIntentUri: () => string | null; /** tên hiển thị của tệp theo địa chỉ content://; rỗng: không biết */ fileName?: (uri: string) => string; /** trình chọn tệp của hệ thống, quyền đọc/ghi giữ được sau khi khởi động lại; kết quả về window.__poPicked(id, uri) – "!" là không mở được trình chọn */ pickFile?: (id: string) => void; /** xin giữ quyền với tệp vừa tạo bằng Lưu thành */ keepAccess?: (uri: string) => void; /** Samsung DeX, màn hình ngoài, chế độ máy tính của Android */ isDesktopMode?: () => boolean };
/** Cầu nối Android: in / Lưu thành PDF qua hộp in của Android, tệp mở từ ứng dụng khác. Không phải Android: null. */
export const androidBridge = (): PoAndroid | null => (window as unknown as { PoAndroid?: PoAndroid }).PoAndroid ?? null;

/** Chọn tệp trên Android bằng trình chọn của hệ thống. Trình chọn của plugin (GET_CONTENT) chỉ cho quyền tới khi app đóng: mở lại từ Gần đây
    báo không tìm thấy với mọi tệp. undefined: vỏ không có trình chọn này; null: người dùng bấm Hủy. */
const picking = new Map<string, (u: string | null) => void>();
export async function pickAndroid(): Promise<string | null | undefined> {
  const b = androidBridge(); if (!b?.pickFile) return undefined;
  (window as unknown as { __poPicked?: (id: string, u: string | null) => void }).__poPicked = (id, u) => {
    const f = picking.get(id); picking.delete(id);
    if (f) f(u); else if (u && u !== '!') (window as unknown as PoWin).__poOpenPaths?.([u]); // app vừa dựng lại trong lúc chọn tệp
  };
  picking.forEach((f) => f(null)); picking.clear(); // lần chọn trước chưa trả lời: bỏ, không để treo
  const id = String(Date.now());
  const u = await new Promise<string | null>((res) => { picking.set(id, res); b.pickFile!(id); });
  return u === '!' ? undefined : u;
}

/** C24 – bản Mac một hàng: cửa sổ không có thanh tiêu đề riêng, ba nút cửa sổ của macOS nằm ở đầu dải tab (lib.rs make_window).
    Dải tab chừa chỗ cho ba nút theo điểm thật của màn hình (cỡ giao diện phóng cả trang nên chia lại); toàn màn hình thì macOS giấu ba nút → bỏ chỗ chừa. */
export function setupMacTitle() {
  const t = tauri(); if (!t || isMobileApp() || !/Mac/i.test(navigator.platform)) return;
  const de = document.documentElement; de.classList.add('mac-tl');
  const size = () => de.style.setProperty('--mac-tl', `${Math.round(80 / (uiScale() / 100))}px`);
  const fs = () => { void t.window.getCurrentWindow().isFullscreen().then((f) => de.classList.toggle('mac-fs', f)).catch(() => undefined); };
  size(); fs(); window.addEventListener('po-ui-scale', size); window.addEventListener('resize', fs);
}
