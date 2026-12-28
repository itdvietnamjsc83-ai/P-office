/* Hộp Tìm và Thay thế dùng chung cho mọi tệp đang mở (W54, W133): bấm sang tab khác hoặc cửa sổ P.Office khác thì hộp đi theo sang đó, giữ chữ
   cần tìm, chữ thay thế, tùy chọn và tìm trên tệp vừa chọn – không phải mở lại. Các cửa sổ báo nhau qua BroadcastChannel; trạng thái chỉ
   nằm trong bộ nhớ nên đóng hết phần mềm rồi mở lại thì hộp không tự hiện. */
import { useContext, useEffect, useRef } from 'react';
import { ActiveDocCtx } from './docs';

export type ShareTab = 'find' | 'replace' | 'goto';
type Share = { open: boolean; tab: ShareTab; text: string; rep: string; /** tùy chọn tìm của Writer */ opts?: unknown };
export const findShare: Share = { open: false, tab: 'find', text: '', rep: '' };
/** hộp vừa sang từ cửa sổ khác: không giành con trỏ của tài liệu người dùng vừa bấm vào */
export const findCame = { quiet: false };

type Msg = { t: 'hello' } | { t: 'state'; s: Share } | { t: 'take' };
// ngăn Chia đôi/Xem song song nằm trong chính cửa sổ này: hộp ở cửa sổ mẹ, không tính là cửa sổ khác
const chan = typeof BroadcastChannel === 'undefined' || window.top !== window ? null : new BroadcastChannel('poffice-find');
const leave = new Set<() => void>();
chan?.addEventListener('message', (e: MessageEvent<Msg>) => {
  const m = e.data;
  if (m.t === 'state') Object.assign(findShare, m.s);
  else if (m.t === 'take') leave.forEach((f) => f());
  else if (findShare.open) chan.postMessage({ t: 'state', s: findShare } satisfies Msg);
});
chan?.postMessage({ t: 'hello' } satisfies Msg);
export const shareFind = (p: Partial<Share>) => {
  if (Object.entries(p).every(([k, v]) => findShare[k as keyof Share] === v)) return;
  Object.assign(findShare, p);
  chan?.postMessage({ t: 'state', s: findShare } satisfies Msg);
};

/** Gọi cb(true) khi tài liệu thành hiện hành (chọn tab, hoặc cửa sổ của nó được bấm vào) và cb(false) khi rời đi */
export function useDocActivation(cb: (active: boolean) => void) {
  const active = useContext(ActiveDocCtx);
  const ref = useRef(cb); ref.current = cb;
  const first = useRef(true);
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
