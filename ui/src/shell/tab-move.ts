/* Kéo tab tệp từ cửa sổ này thả vào thanh tab của cửa sổ khác để ghép chung (28/12/2026).
   Không dùng kéo thả HTML5: vỏ bản Mac và Linux giữ kéo thả để nhận tệp từ hệ điều hành nên trang không nhận được. Cửa sổ đang kéo theo dõi
   con trỏ (cả khi đã ra ngoài cửa sổ) và báo qua BroadcastChannel; từng cửa sổ tự tính con trỏ có nằm trên thanh tab của mình không.
   Nội dung (kể cả phần chưa lưu) chuyển qua IndexedDB như lệnh Mở trong cửa sổ riêng; tab cũ chỉ đóng khi cửa sổ kia báo đã nhận. */
import { androidBridge, focusWindow, tauri } from './desktop';
import { SESSION_ID } from './recovery';

type At = { x: number; y: number };
type Msg =
  | ({ t: 'over'; from: string; seq: number } & At) | { t: 'out'; from: string }
  | ({ t: 'drop'; from: string; seq: number } & At)
  | { t: 'claim'; to: string; from: string; seq: number; focused: number; index: number }
  | { t: 'give'; to: string; from: string; seq: number; token: string; index: number }
  | { t: 'got'; to: string; seq: number; ok: boolean };
export type TabMoveHost = {
  /** vị trí thả trong thanh tab (tọa độ của trang); null: ngoài thanh tab */
  indexAt: (p: At) => number | null;
  /** báo/gỡ dấu chỗ sẽ thả */
  hint: (index: number | null) => void;
  /** nhận tài liệu theo mã chuyển giao; true khi đã mở được */
  take: (token: string, index: number) => Promise<boolean>;
};

const chan = typeof BroadcastChannel === 'undefined' ? null : new BroadcastChannel('poffice-tabs');
const send = (m: Msg) => chan?.postMessage(m);
const waits = new Map<string, (m: Msg) => void>();
let focused = 0, seq = 0;
if (typeof window !== 'undefined') { if (document.hasFocus()) focused = Date.now(); window.addEventListener('focus', () => { focused = Date.now(); }); }

/** Samsung DeX: WebView không biết cửa sổ nằm đâu trên màn hình (screenX luôn tính trong cửa sổ) → hỏi vỏ. k: điểm ảnh trên một đơn vị của trang */
function dexPos(): (At & { k: number }) | null {
  let s = ''; try { s = androidBridge()?.windowPos?.() ?? ''; } catch { return null; }
  const [x, y, w] = s.split(',').map(Number);
  return w ? { x, y, k: w / window.innerWidth || 1 } : null;
}
/** Tọa độ màn hình của con trỏ, gửi cho các cửa sổ khác */
export function screenAt(e: { clientX: number; clientY: number; screenX: number; screenY: number }): At {
  const a = dexPos();
  return a ? { x: a.x + e.clientX * a.k, y: a.y + e.clientY * a.k } : { x: e.screenX, y: e.screenY };
}

type Phys = { x: number; y: number };
type Win = { innerPosition: () => Promise<Phys>; innerSize: () => Promise<{ width: number }> };
/** Con trỏ đang ở đâu trong trang này. Bản cài đặt hỏi vỏ (đúng cả khi các màn hình có tỉ lệ khác nhau), bản web suy từ tọa độ màn hình */
async function here(p: At): Promise<At> {
  const a = dexPos(); if (a) return { x: (p.x - a.x) / a.k, y: (p.y - a.y) / a.k };
  const w = tauri()?.window as unknown as { getCurrentWindow: () => Win; cursorPosition?: () => Promise<Phys> } | undefined;
  if (w?.cursorPosition) {
    const [c, o, s] = await Promise.all([w.cursorPosition(), w.getCurrentWindow().innerPosition(), w.getCurrentWindow().innerSize()]);
    const k = s.width / window.innerWidth || 1;
    return { x: (c.x - o.x) / k, y: (c.y - o.y) / k };
  }
  return { x: p.x - window.screenX - (window.outerWidth - window.innerWidth) / 2, y: p.y - window.screenY - Math.max(0, window.outerHeight - window.innerHeight) };
}

/** Cửa sổ này nhận tab thả từ cửa sổ khác. Trả về hàm gỡ */
export function hostTabs(h: () => TabMoveHost): () => void {
  if (!chan) return () => undefined;
  let last = 0;
  const on = async (e: MessageEvent<Msg>) => {
    const m = e.data;
    if (m.t === 'out') { last = 0; h().hint(null); return; }
    if (m.t === 'over') { last = m.seq; const i = h().indexAt(await here(m)); if (last === m.seq) h().hint(i); return; }
    if (m.t === 'drop') { last = 0; const i = h().indexAt(await here(m)); h().hint(null); if (i !== null) send({ t: 'claim', to: m.from, from: SESSION_ID, seq: m.seq, focused, index: i }); return; }
    if (m.to !== SESSION_ID) return;
    if (m.t === 'give') {
      const ok = await h().take(m.token, m.index).catch(() => false);
      send({ t: 'got', to: m.from, seq: m.seq, ok });
      if (ok) focusWindow();
      return;
    }
    waits.get(m.t + m.seq)?.(m);
  };
  chan.addEventListener('message', on);
  return () => chan.removeEventListener('message', on);
}

export const dragOver = (p: At) => send({ t: 'over', from: SESSION_ID, seq: ++seq, ...p });
export const dragOut = () => send({ t: 'out', from: SESSION_ID });
/** Thả tab ở ngoài cửa sổ này: tìm cửa sổ P.Office nằm dưới con trỏ rồi chuyển nội dung.
    'none': không có thanh tab nào ở đó; 'fail': cửa sổ kia không nhận được (tab vẫn ở lại); 'ok': đã mở bên kia */
export async function dropTab(p: At, pack: () => Promise<string | null>): Promise<'none' | 'fail' | 'ok'> {
  const id = ++seq, claims: Extract<Msg, { t: 'claim' }>[] = [];
  waits.set('claim' + id, (m) => { if (m.t === 'claim') claims.push(m); });
  send({ t: 'drop', from: SESSION_ID, seq: id, ...p });
  await new Promise((r) => setTimeout(r, 250));
  waits.delete('claim' + id);
  // các cửa sổ chồng nhau: cửa sổ dùng gần nhất nằm trên
  const to = claims.sort((a, b) => b.focused - a.focused)[0]; if (!to) return 'none';
  const token = await pack(); if (!token) return 'fail';
  return new Promise((res) => {
    const end = (r: 'fail' | 'ok') => { clearTimeout(tm); waits.delete('got' + id); res(r); };
    const tm = setTimeout(() => end('fail'), 20000);
    waits.set('got' + id, (m) => end(m.t === 'got' && m.ok ? 'ok' : 'fail'));
    send({ t: 'give', to: to.from, from: SESSION_ID, seq: id, token, index: to.index });
  });
}
