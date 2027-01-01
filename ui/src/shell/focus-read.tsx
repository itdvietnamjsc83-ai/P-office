import { useEffect, useRef, type ReactNode, type RefObject } from 'react';
import { X } from 'lucide-react';
import { androidBridge } from './desktop';

/* Chế độ tập trung trên máy cảm ứng (yêu cầu 29/12/2026; Slide, Sheet từ 30/12/2026): chỉ để đọc. Không còn hàng thẻ tệp, thanh trạng thái, nút bàn phím; màn hình chỉ có
   trang và nút Thoát. Vuốt để cuộn, chụm hai ngón để phóng (Shell.tsx); chạm vào trang không đặt con trỏ, không bôi đen, không mở menu.
   Vùng giờ, pin của Android trong suốt, văn bản cuộn qua phía sau (MainActivity.immersive báo phần bị che bằng --in-top, --in-bottom).
   Hàng thẻ tệp nằm ngoài Shell (DocTabs) nên trạng thái đặt trên thẻ html: data-zen (styles.css, formfactor.ts). */
const AREA = '.writer-scroll, .sheet-scroll';
export function FocusRead({ app, light, onExit, onKey }: { app: RefObject<HTMLElement>; light: boolean; onExit?: () => void; onKey?: (e: KeyboardEvent) => void }) {
  const cb = useRef({ onExit, onKey }); cb.current = { onExit, onKey };
  useEffect(() => {
    const root = app.current, d = document.documentElement.dataset; d.zen = '1';
    // inert đặt trên nội dung, không đặt trên khung cuộn: ngón tay vẫn vuốt được
    const kids = Array.from(root?.querySelectorAll<HTMLElement>(AREA) ?? []).flatMap((a) => Array.from(a.children) as HTMLElement[]).filter((k) => !k.inert);
    const s = window.getSelection(); if (s?.anchorNode && root?.contains(s.anchorNode)) s.removeAllRanges();
    kids.forEach((k) => { k.inert = true; });
    const stop = (e: Event) => { if ((e.target as Element).closest?.(AREA)) { e.preventDefault(); e.stopPropagation(); } };
    const evs = ['mousedown', 'click', 'dblclick', 'contextmenu'];
    evs.forEach((n) => root?.addEventListener(n, stop, true));
    if (root?.contains(document.activeElement)) (document.activeElement as HTMLElement).blur?.();
    // bàn phím rời, bút trình chiếu: chỉ Esc để thoát và phím chuyển trang của Slide; không phím nào sửa được tệp
    const key = (e: KeyboardEvent) => { e.stopImmediatePropagation(); if (/^(F\d+|Audio.*|Volume.*)$/.test(e.key)) { if (e.key !== 'F11') e.preventDefault(); return; } e.preventDefault(); if (e.key === 'Escape' || e.key === 'GoBack') cb.current.onExit?.(); else cb.current.onKey?.(e); };
    const clip = (e: Event) => { e.preventDefault(); e.stopImmediatePropagation(); };
    window.addEventListener('keydown', key, true); ['paste', 'cut', 'beforeinput', 'drop'].forEach((n) => window.addEventListener(n, clip, true));
    return () => { window.removeEventListener('keydown', key, true); ['paste', 'cut', 'beforeinput', 'drop'].forEach((n) => window.removeEventListener(n, clip, true)); delete d.zen; kids.forEach((k) => { k.inert = false; }); evs.forEach((n) => root?.removeEventListener(n, stop, true)); };
  }, [app]);
  useEffect(() => {
    try { androidBridge()?.immersive?.(true, light); } catch { /* vỏ cũ */ }
    return () => { try { androidBridge()?.immersive?.(false, light); } catch { /* vỏ cũ */ } };
  }, [light]);
  return null;
}

/** Nút Thoát của chế độ tập trung. Vừa vuốt xong mà chạm ngay thì trình duyệt coi là chạm để dừng đà trượt, không phát click → nhận luôn lúc nhấc ngón. */
/** nút của thanh nhỏ: vừa vuốt xong mà chạm ngay thì trình duyệt không phát click (lần chạm đó để dừng đà trượt) → nhận luôn lúc nhấc ngón */
function BarBtn({ run, children, className }: { run: () => void; children: ReactNode; className?: string }) {
  return (
    <button className={className} onClick={run} onTouchEnd={(e) => {
      const t = e.changedTouches[0], b = e.currentTarget.getBoundingClientRect(); if (!t || e.touches.length) return;
      e.preventDefault(); if (t.clientX >= b.left - 8 && t.clientX <= b.right + 8 && t.clientY >= b.top - 8 && t.clientY <= b.bottom + 8) run();
    }}>{children}</button>
  );
}
/** notes: Slide – nút Ẩn ghi chú / Hiện ghi chú đứng cạnh nút Thoát (30/12/2026) */
export function FocusExit({ onExit, hint, low, notes }: { onExit: () => void; hint?: string; low?: boolean; notes?: { on: boolean; toggle: () => void } }) {
  return (
    <div className={'read-bar focus-bar' + (low ? ' low' : '')}><b>Chế độ tập trung</b>{hint && <span className="muted">{hint}</span>}
      {notes && <BarBtn className="fb-notes" run={notes.toggle}>{notes.on ? 'Ẩn ghi chú' : 'Hiện ghi chú'}</BarBtn>}
      <BarBtn run={onExit}><X size={14} /> Thoát</BarBtn></div>
  );
}
