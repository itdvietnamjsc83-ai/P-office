/* =====================================================================
   Giấy phép dùng thử (kế hoạch Mục 7.12): có giấy phép mới sửa và lưu được tệp,
   không có thì vẫn mở, đọc, in được (chế độ xem).
   Phần lõi (src-tauri/src/license.rs) kiểm chữ ký và quyết định; ở đây gọi máy chủ cấp phép,
   giữ trạng thái cho giao diện và chặn thao tác sửa. Bản web và bản dựng không đặt khóa cấp phép
   thì không đòi giấy phép.
   ===================================================================== */
import { useSyncExternalStore } from 'react';
import { androidBridge, tauri } from './desktop';
import type { MenuItem } from './Menu';
import type { Cmd, GroupItem, Tab } from './types';
import { notify } from './ui';

export type LicenseState = 'ok' | 'none' | 'invalid' | 'device' | 'expired' | 'offline' | 'clock';
export interface License {
  required: boolean; canWrite: boolean; state: LicenseState;
  name: string; /** giây Unix */ expires: number; stale: boolean;
  device: string; deviceName: string; platform: string; url: string; token: string;
}
const FREE: License = { required: false, canWrite: true, state: 'ok', name: '', expires: 0, stale: false, device: '', deviceName: '', platform: '', url: '', token: '' };

let cur: License = FREE;
const subs = new Set<() => void>();
const channel = typeof BroadcastChannel === 'undefined' ? null : new BroadcastChannel('poffice-license');
const apply = (l: License | null | undefined) => { if (l && typeof l.required === 'boolean') { cur = l; subs.forEach((f) => f()); } return cur; };
const invoke = async (cmd: string, args?: unknown) => apply(await tauri()?.core.invoke<License | null>(cmd, args));

const subscribe = (f: () => void) => { subs.add(f); return () => { subs.delete(f); }; };
export const useLicense = () => useSyncExternalStore(subscribe, () => cur);
export const viewOnly = () => cur.required && !cur.canWrite;
/** chế độ xem: khóa mọi thao tác sửa và lưu */
export const useViewOnly = () => useSyncExternalStore(subscribe, viewOnly);

/* ---------- máy chủ cấp phép ---------- */
const ERR: Record<string, string> = {
  unknown_code: 'Mã kích hoạt không đúng. Kiểm tra lại từng ký tự.',
  revoked: 'Mã này đã bị thu hồi. Liên hệ người cấp mã.',
  expired: 'Mã này đã hết hạn. Liên hệ người cấp mã để gia hạn.',
  device_limit: 'Mã này đã dùng đủ số thiết bị. Nhờ người cấp mã gỡ một thiết bị cũ.',
  device_removed: 'Thiết bị này đã bị gỡ khỏi mã. Nhập lại mã kích hoạt.',
  too_many: 'Nhập sai quá nhiều lần. Thử lại sau 15 phút.',
};
/** máy chủ trả lời dứt khoát là không còn quyền: bỏ giấy phép ở máy này */
const FINAL = new Set(['revoked', 'expired', 'device_removed', 'bad_token']);
class ServerError extends Error { constructor(public code: string) { super(ERR[code] ?? 'Máy chủ cấp phép đang lỗi. Thử lại sau.'); } }

async function ask(path: string, data: object): Promise<{ token: string; devices: number; maxDevices: number }> {
  const stop = new AbortController(), tm = setTimeout(() => stop.abort(), 15000);
  try {
    // text/plain: không cần hỏi trước (preflight) nên nhanh hơn trên mạng chậm
    const r = await fetch(cur.url.replace(/\/+$/, '') + path, { method: 'POST', body: JSON.stringify(data), signal: stop.signal });
    const j = await r.json().catch(() => null) as { error?: string; token: string; devices: number; maxDevices: number } | null;
    if (!r.ok || !j?.token) throw new ServerError(j?.error ?? '');
    return j;
  } catch (e) {
    if (e instanceof ServerError) throw e;
    throw new Error('Không kết nối được máy chủ cấp phép. Kiểm tra mạng rồi thử lại.');
  } finally { clearTimeout(tm); }
}
const REASON = 'poffice.lic.reason';
const setReason = (code: string) => { try { if (code) localStorage.setItem(REASON, code); else localStorage.removeItem(REASON); } catch { /* bỏ qua */ } };
const tell = () => channel?.postMessage('changed');

/** Kích hoạt bằng mã; lỗi → ném Error có câu báo tiếng Việt */
export async function activate(code: string): Promise<{ devices: number; maxDevices: number }> {
  const r = await ask('/api/activate', { code, device: cur.device, deviceName: cur.deviceName || androidBridge()?.deviceName?.() || '', platform: cur.platform, version: __APP_VERSION__ });
  try { await invoke('license_install', { token: r.token }); } catch (e) { throw new Error(typeof e === 'string' ? e : 'Không cất được giấy phép.'); }
  setReason(''); tell();
  return { devices: r.devices, maxDevices: r.maxDevices };
}
/** Hỏi lại máy chủ. Không có mạng thì giữ nguyên giấy phép đang có. Trả về câu báo lỗi (rỗng = xong) */
export async function recheck(): Promise<string> {
  if (!cur.token) return ERR.unknown_code;
  try {
    const r = await ask('/api/refresh', { token: cur.token, device: cur.device, version: __APP_VERSION__ });
    await invoke('license_install', { token: r.token }); setReason(''); tell();
    return '';
  } catch (e) {
    if (e instanceof ServerError && FINAL.has(e.code)) { setReason(e.code); await invoke('license_clear').catch(() => cur); tell(); }
    return typeof e === 'string' ? e : (e as Error).message;
  }
}
/** quá một ngày chưa hỏi lại, hoặc đang bị khóa vì hạn/ngoại tuyến (có thể đã được gia hạn): hỏi lại */
const due = () => cur.required && !!cur.token && (cur.stale || ['expired', 'offline'].includes(cur.state));
export async function startLicense() {
  if (!tauri()) return;
  await invoke('license_status').catch(() => cur);
  if (!cur.required) return;
  const tick = async () => { await invoke('license_status').catch(() => cur); if (due()) await recheck(); };
  if (due()) void recheck();
  setInterval(() => void tick(), 3600_000);
  window.addEventListener('online', () => void tick());
  // cửa sổ khác vừa kích hoạt hoặc mất giấy phép
  channel?.addEventListener('message', () => void invoke('license_status').catch(() => cur));
}

export const dateOf = (t: number) => new Date(t * 1000).toLocaleDateString('vi-VN', { day: '2-digit', month: '2-digit', year: 'numeric' });
/** Vì sao đang ở chế độ xem (câu trên dải thông báo và hộp nhập mã) */
export function whyLocked(l: License): string {
  let gone = ''; try { gone = localStorage.getItem(REASON) ?? ''; } catch { /* bỏ qua */ }
  switch (l.state) {
    case 'expired': return `Giấy phép đã hết hạn ngày ${dateOf(l.expires)}.`;
    case 'offline': return 'Đã quá lâu chưa kiểm tra giấy phép. Kết nối mạng rồi bấm Kiểm tra lại.';
    case 'clock': return 'Ngày giờ của máy không đúng. Chỉnh lại ngày giờ rồi bấm Kiểm tra lại.';
    case 'device': return 'Giấy phép này thuộc máy khác. Nhập mã kích hoạt cho máy này.';
    case 'invalid': return 'Giấy phép trên máy bị hỏng. Nhập lại mã kích hoạt.';
    default: return ERR[gone] ?? 'Bạn đọc và in được tệp. Nhập mã kích hoạt để sửa và lưu.';
  }
}

/* ---------- hộp nhập mã, nhắc khi thử sửa ---------- */
export const openActivation = () => { window.dispatchEvent(new Event('po-license')); };
/** true (và mở hộp nhập mã) khi đang ở chế độ xem: gọi đầu các lệnh Lưu, Mới */
export const needLicense = () => { if (!viewOnly()) return false; openActivation(); return true; };
let told = 0;
export const LOCKED_MSG = 'Đang ở chế độ xem. Nhập mã kích hoạt để sửa tệp.';
/** true (và nhắc, không quá một lần mỗi 3 giây) khi đang ở chế độ xem: gọi đầu các hàm sửa tài liệu */
export const lockedNow = () => { if (!viewOnly()) return false; if (Date.now() - told > 3000) { told = Date.now(); notify(LOCKED_MSG); } return true; };

/* ---------- thanh lệnh, menu ở chế độ xem ---------- */
const VIEW_CMDS: Record<string, Set<string>> = {
  writer: new Set(['copy', 'find', 'selall', 'wc', 'markup', 'showm', 'rpane', 'prevc', 'nextc', 'showc', 'prevch', 'nextch', 'marks',
    'read', 'print', 'web', 'outline', 'draft', 'ppmode', 'focus', 'ruler', 'grid', 'nav', 'bounds', 'crop', 'marks2', 'zoomdlg', 'z100', 'onepage', 'multipage', 'pw', 'neww', 'split', 'sbs', 'sbssync', 'sbsreset',
    'ppprint', 'ppprev', 'ppnext', 'ppcnt', 'ppz', 'pp1', 'ppw', 'pp100', 'ppruler', 'ppmark', 'ppcm', 'ppx', 'pprpane', 'ppread', 'ppedit', 'ppcur', 'ppruler2', 'ppnav2', 'ppcm2', 'ppz2', 'pp1002', 'pp12', 'ppw2']),
  sheet: new Set(['copy', 'find', 'scaleinfo', 'prevcmt', 'nextcmt', 'showcmt', 'normal', 'break', 'layout', 'fbar', 'z100', 'zsel', 'neww']),
  slide: new Set(['copy', 'find', 'trprev', 'play', 'begin', 'cur', 'presenter', 'usepv', 'cpane', 'normal', 'sorter', 'notesv', 'reading', 'grid', 'guides', 'notesp', 'mplay', 'cnt']),
};
const EDIT_ITEM = /thay thế|xóa|xoá|chèn|sửa|đổi|đặt|tạo|bỏ|thêm|dán|cắt/i;
const lockMenu = (m: Cmd['menu']): Cmd['menu'] => (!m ? m : () => (typeof m === 'function' ? m() : m).map((x) => (x.label && EDIT_ITEM.test(x.label) ? { ...x, disabled: true, sub: undefined } : x)));
/** Làm mờ mọi lệnh sửa trên thanh lệnh; phím tắt và ô tìm lệnh cũng theo danh sách này */
export function viewTabs(tabs: Tab[], app: string): Tab[] {
  const ok = VIEW_CMDS[app] ?? new Set<string>();
  const c1 = (c: Cmd): Cmd => (ok.has(c.id) ? { ...c, menu: lockMenu(c.menu) } : { ...c, disabled: true, lock: true, onClick: undefined, onChange: undefined, menu: c.menu && [] });
  const it = (i: GroupItem): GroupItem => (i.type === 'big' ? { ...i, cmd: c1(i.cmd) } : i.type === 'stack' ? { ...i, rows: i.rows.map((r) => r.map(c1)) }
    : { ...i, more: undefined, entries: i.entries.map((e) => ({ ...e, onClick: undefined, hover: undefined, onContext: undefined })) });
  return tabs.map((t) => ({ ...t, groups: t.groups.map((g) => ({ ...g, launcher: undefined, items: g.items.map(it) })) }));
}
const VIEW_ITEM = /^(sao chép|chép$|chọn|đi tới|mở liên kết|xem |hiện nhận xét|trình chiếu|thu phóng)/i;
/** Menu chuột phải ở chế độ xem: chỉ còn chép, chọn, đi tới, xem */
export const viewItems = (items: MenuItem[]): MenuItem[] => items.filter((x) => !x.sep && !x.header && !!x.label && VIEW_ITEM.test(x.label) && !/ (và|định dạng|sang|tới)( |$)/i.test(x.label)).map((x) => ({ ...x, sub: undefined }));

/* ---------- chặn gõ, dán, cắt, thả vào tài liệu ----------
   Nghe ở window từ lúc nạp mô-đun nên chạy trước mọi bộ phím của Writer, Sheet, Slide. */
/** phím chỉ để đi lại, chọn, xem; mọi phím khác trong tài liệu coi như sửa */
const MOVE = /^(Arrow|Page|Home$|End$|Escape$|Shift$|Control$|Alt|Meta$|CapsLock$|ContextMenu$|F1$|F3$|F5$|F6$|F8$|F10$|F11$|F12$)/;
const FREE_CTRL = /^(Key[ACFGNOPSW]|Digit0|Numpad0|Equal|Minus|NumpadAdd|NumpadSubtract|F4|Tab|Space|Period|Comma|Backslash|Enter)$/;
export function isViewKey(e: Pick<KeyboardEvent, 'key' | 'code' | 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey'>, sheet: boolean): boolean {
  if (e.altKey && !e.ctrlKey && !e.metaKey) return !/^(Arrow|Key[DKNFM]$|Equal$)/.test(e.code) || !e.shiftKey && !/^Arrow/.test(e.code);
  if (MOVE.test(e.key)) return true;
  if (e.ctrlKey || e.metaKey) return FREE_CTRL.test(e.code) && !(e.shiftKey && /^Key[CFGN]$/.test(e.code)) && !(sheet && e.code === 'Enter');
  return sheet && (e.key === 'Enter' || e.key === 'Tab' || e.code === 'Space' && e.shiftKey);
}
function gate(e: Event) {
  if (!viewOnly()) return;
  const t = e.target instanceof Element ? e.target : document.body;
  // ngoài tài liệu (Trang chủ, thẻ tệp, hộp thoại, trang Tệp, ô tìm lệnh, trình chiếu): dùng bình thường
  if (t.closest('.dlg, .pop-menu, .doc-tabs, .cmd-search, .statusbar, .backstage, .show, [data-doc="center"]') || document.querySelector('.show-slide, .show-end')) return;
  if (t instanceof HTMLInputElement && !t.closest('.work-center .slide-stage')) return; // ô tìm trong ngăn, Hộp tên: phần sửa bằng ô nhập đã bị khóa ở nơi ghi
  if (!document.querySelector('.doc-host:not([hidden]):not([data-doc="center"])')) return;
  if (e.type === 'drop' && (e as DragEvent).dataTransfer?.types.includes('Files')) return; // thả tệp vào cửa sổ để mở
  if (e.type === 'keydown' && isViewKey(e as KeyboardEvent, !!document.querySelector('.doc-host:not([hidden]) .sheet-scroll'))) return;
  e.preventDefault(); e.stopImmediatePropagation(); lockedNow();
}
if (typeof window !== 'undefined') for (const ty of ['keydown', 'beforeinput', 'paste', 'cut', 'drop']) window.addEventListener(ty, gate, { capture: true });
