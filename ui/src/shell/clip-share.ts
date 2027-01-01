/* Bản chép đầy đủ của Sheet (công thức, nhận xét, quy tắc…) và Slide (cả trang chiếu, hình còn sửa được) đi giữa các tab và các cửa sổ P.Office
   (31/12/2026). Bộ nhớ tạm của máy chỉ mang chữ và HTML; nơi dán so chữ với bản này, còn trùng thì dán bản đầy đủ, khác thì người dùng đã
   chép nội dung khác. Chỉ gửi đi khi có cửa sổ khác đang mở; cửa sổ mở sau thì hỏi lại. */
export type Shared<D = unknown> = { app: 'sheet' | 'slide'; /** mã của lần chép */ id: string; /** chữ đã đưa vào bộ nhớ tạm của máy; null: không đưa được */ text: string | null; data: D };
type Msg = { t: 'hi'; from: string } | { t: 'here'; to: string; from: string } | { t: 'bye'; from: string } | { t: 'put'; to?: string; s: Shared } | { t: 'moved'; id: string };
const ME = Math.random().toString(36).slice(2);
const chan = typeof BroadcastChannel === 'undefined' ? null : new BroadcastChannel('poffice-clip');
const peers = new Set<string>(), puts = new Set<(s: Shared) => void>(), moves = new Set<(id: string) => void>();
let last: Shared | null = null;
const send = (m: Msg) => { try { chan?.postMessage(m); } catch (e) { console.error(e); } };
const got = (s: Shared) => { last = s; puts.forEach((f) => f(s)); };
chan?.addEventListener('message', (e: MessageEvent<Msg>) => {
  const m = e.data;
  if (m.t === 'hi') { peers.add(m.from); send({ t: 'here', to: m.from, from: ME }); if (last) send({ t: 'put', to: m.from, s: last }); }
  else if (m.t === 'here') { if (m.to === ME) peers.add(m.from); }
  else if (m.t === 'bye') peers.delete(m.from);
  else if (m.t === 'put') { if ((!m.to || m.to === ME) && last?.id !== m.s.id) got(m.s); }
  else moves.forEach((f) => f(m.id));
});
send({ t: 'hi', from: ME });
if (typeof window !== 'undefined') window.addEventListener('pagehide', () => send({ t: 'bye', from: ME }));

export const newClipId = () => ME + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
/** đưa bản vừa chép cho các tab, cửa sổ khác */
export const putShared = (s: Shared) => { got(s); if (peers.size) send({ t: 'put', s }); };
export const lastShared = <D>(app: Shared['app']) => (last?.app === app ? (last as Shared<D>) : null);
export const onShared = (f: (s: Shared) => void) => { puts.add(f); return () => { puts.delete(f); }; };
/** Cắt ở tệp này, dán ở tệp kia: nơi dán báo để nơi cắt xóa vùng gốc như Excel */
export const tellMoved = (id: string) => { moves.forEach((f) => f(id)); send({ t: 'moved', id }); };
export const onMoved = (f: (id: string) => void) => { moves.add(f); return () => { moves.delete(f); }; };
