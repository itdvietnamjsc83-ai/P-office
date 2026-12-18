/* Hộp Tìm và Thay thế dùng chung cho các tệp đang mở (W54): bấm sang tab tệp khác (hoặc cửa sổ tệp khác) thì hộp vẫn mở,
   giữ chữ cần tìm/chữ thay thế và tìm trên tệp vừa chọn – không phải mở lại. */
import { useContext, useEffect, useRef } from 'react';
import { ActiveDocCtx, getWinMode } from './docs';

export type ShareTab = 'find' | 'replace' | 'goto';
type Share = { open: boolean; tab: ShareTab; text: string; rep: string };
const KEY = 'poffice.findShare';
export const findShare: Share = { open: false, tab: 'find', text: '', rep: '' };
// nhiều tab trong một cửa sổ: trạng thái trong bộ nhớ là đủ; mỗi tệp một cửa sổ: đọc trạng thái do cửa sổ khác ghi
const load = () => {
  if (getWinMode() !== 'windows') return;
  try { const v = JSON.parse(localStorage.getItem(KEY) ?? 'null'); if (v && typeof v === 'object') Object.assign(findShare, v); } catch { /* bỏ qua */ }
};
export const shareFind = (p: Partial<Share>) => {
  Object.assign(findShare, p);
  try { localStorage.setItem(KEY, JSON.stringify(findShare)); } catch { /* bỏ qua */ }
};

/** Gọi cb(true) khi tài liệu thành hiện hành (chọn tab, hoặc cửa sổ của nó được bấm vào) và cb(false) khi rời đi */
export function useDocActivation(cb: (active: boolean) => void) {
  const active = useContext(ActiveDocCtx);
  const ref = useRef(cb); ref.current = cb;
  const first = useRef(true);
  useEffect(() => {
    if (first.current) { first.current = false; if (!active) return; }
    if (active) load();
    ref.current(active);
  }, [active]);
  useEffect(() => {
    // chế độ mỗi tệp một cửa sổ: bấm sang cửa sổ khác thì cửa sổ này nhường hộp tìm, quay lại thì mở lại
    if (getWinMode() !== 'windows') return;
    const onFocus = () => { if (!active) return; load(); ref.current(true); };
    const onBlur = () => { if (!active || document.hasFocus()) return; setTimeout(() => { if (!document.hasFocus() && findShare.open) ref.current(false); }, 0); };
    window.addEventListener('focus', onFocus); window.addEventListener('blur', onBlur);
    return () => { window.removeEventListener('focus', onFocus); window.removeEventListener('blur', onBlur); };
  }, [active]);
}
