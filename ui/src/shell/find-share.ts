/* Hộp Tìm và Thay thế dùng chung cho mọi tệp đang mở (W54, W133): bấm sang tab khác hoặc cửa sổ P.Office khác thì hộp đi theo sang đó, giữ chữ
   cần tìm, chữ thay thế, tùy chọn và tìm trên tệp vừa chọn – không phải mở lại. Các cửa sổ báo nhau qua BroadcastChannel; trạng thái chỉ
   nằm trong bộ nhớ nên đóng hết phần mềm rồi mở lại thì hộp không tự hiện.
   Đóng hộp vẫn nhớ chữ tìm, chữ thay và danh sách những lần tìm (hist), dùng chung cho mọi tệp, mọi cửa sổ; chỉ quên khi mọi tệp ở mọi
   cửa sổ đã đóng. */
import { useContext, useEffect, useRef } from 'react';
import { ActiveDocCtx } from './docs';

export type ShareTab = 'find' | 'replace' | 'goto';
/** một lần đã tìm (r: chữ thay, chỉ có khi đã thay) */
export type FindPair = { f: string; r?: string };
type Share = { open: boolean; tab: ShareTab; text: string; rep: string; hist: FindPair[]; /** tùy chọn tìm của Writer */ opts?: unknown };
export const findShare: Share = { open: false, tab: 'find', text: '', rep: '', hist: [] };
/** hộp vừa sang từ cửa sổ khác: không giành con trỏ của tài liệu người dùng vừa bấm vào */
export const findCame = { quiet: false };

type Msg = { t: 'hello' } | { t: 'state'; s: Share } | { t: 'take' } | { t: 'any' } | { t: 'some' } | { t: 'clear' };
// ngăn Chia đôi/Xem song song nằm trong chính cửa sổ này: hộp ở cửa sổ mẹ, không tính là cửa sổ khác
const chan = typeof BroadcastChannel === 'undefined' || window.top !== window ? null : new BroadcastChannel('poffice-find');
const leave = new Set<() => void>();
/** số tệp đang mở ở cửa sổ này; việc cần làm thêm khi quên (Writer: chữ tìm của Shift+F4) */
let docs = 0, wipe = 0;
export const onForget = new Set<() => void>();
const forget = () => { Object.assign(findShare, { open: false, tab: 'find', text: '', rep: '', hist: [], opts: undefined } satisfies Share); onForget.forEach((f) => f()); };
chan?.addEventListener('message', (e: MessageEvent<Msg>) => {
  const m = e.data;
  if (m.t === 'state') Object.assign(findShare, m.s);
  else if (m.t === 'take') leave.forEach((f) => f());
  else if (m.t === 'any') { if (docs) chan.postMessage({ t: 'some' } satisfies Msg); }
  else if (m.t === 'some') clearTimeout(wipe);
  else if (m.t === 'clear') { if (!docs) forget(); }
  else if (findShare.open || findShare.text || findShare.rep || findShare.hist.length) chan.postMessage({ t: 'state', s: findShare } satisfies Msg);
});
chan?.postMessage({ t: 'hello' } satisfies Msg);
export const shareFind = (p: Partial<Share>) => {
  if (Object.entries(p).every(([k, v]) => findShare[k as keyof Share] === v)) return;
  Object.assign(findShare, p);
  chan?.postMessage({ t: 'state', s: findShare } satisfies Msg);
};

/** Ghi một lần tìm (r có mặt = lần thay) lên đầu danh sách; trùng thì đưa lên đầu */
export const rememberFind = (f: string, r?: string) => {
  if (!f) return;
  const h = findShare.hist, top = h[0];
  if (top?.f === f && (r === undefined || top.r === r)) return;
  const same = r === undefined ? h.find((x) => x.f === f) : undefined, now: FindPair = same ?? (r === undefined ? { f } : { f, r });
  shareFind({ hist: [now, ...h.filter((x) => x !== same && !(x.f === f && (x.r === undefined || x.r === r)))].slice(0, 25) });
};

/** Gọi cb(true) khi tài liệu thành hiện hành (chọn tab, hoặc cửa sổ của nó được bấm vào) và cb(false) khi rời đi */
export function useDocActivation(cb: (active: boolean) => void) {
  const active = useContext(ActiveDocCtx);
  const ref = useRef(cb); ref.current = cb;
  const first = useRef(true);
  // tệp cuối cùng đóng lại: hỏi các cửa sổ khác, không nơi nào còn tệp thì quên chữ tìm, chữ thay
  useEffect(() => {
    docs++; clearTimeout(wipe);
    return () => { if (--docs) return; clearTimeout(wipe); chan?.postMessage({ t: 'any' } satisfies Msg); wipe = window.setTimeout(() => { if (docs) return; forget(); chan?.postMessage({ t: 'clear' } satisfies Msg); }, 400); };
  }, []);
  useEffect(() => {
    if (first.current) { first.current = false; if (!active) return; }
    findCame.quiet = false;
    ref.current(active);
  }, [active]);
  useEffect(() => {
    if (!chan || !active) return;
    // bấm sang cửa sổ này: nhận hộp tìm, cửa sổ đang giữ hộp nhường lại. Sang phần mềm khác rồi quay lại thì hộp vẫn ở nguyên chỗ
    const onFocus = () => { if (!findShare.open) return; findCame.quiet = true; chan.postMessage({ t: 'take' } satisfies Msg); ref.current(true); };
    const off = () => ref.current(false);
    window.addEventListener('focus', onFocus); leave.add(off);
    return () => { window.removeEventListener('focus', onFocus); leave.delete(off); };
  }, [active]);
}
