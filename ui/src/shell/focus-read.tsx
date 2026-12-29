import { useEffect, type RefObject } from 'react';
import { androidBridge } from './desktop';

/* Chế độ tập trung trên máy cảm ứng (yêu cầu 29/12/2026): chỉ để đọc. Không còn hàng thẻ tệp, thanh trạng thái, nút bàn phím; màn hình chỉ có
   trang và nút Thoát. Vuốt để cuộn, chụm hai ngón để phóng (Shell.tsx); chạm vào trang không đặt con trỏ, không bôi đen, không mở menu.
   Vùng giờ, pin của Android trong suốt, văn bản cuộn qua phía sau (MainActivity.immersive báo phần bị che bằng --in-top, --in-bottom).
   Hàng thẻ tệp nằm ngoài Shell (DocTabs) nên trạng thái đặt trên thẻ html: data-zen (styles.css, formfactor.ts). */
export function FocusRead({ app, light }: { app: RefObject<HTMLElement>; light: boolean }) {
  useEffect(() => {
    const root = app.current, d = document.documentElement.dataset; d.zen = '1';
    // inert đặt trên nội dung, không đặt trên khung cuộn: ngón tay vẫn vuốt được
    const kids = Array.from(root?.querySelectorAll<HTMLElement>('.writer-scroll > *') ?? []).filter((k) => !k.inert);
    const s = window.getSelection(); if (s?.anchorNode && root?.contains(s.anchorNode)) s.removeAllRanges();
    kids.forEach((k) => { k.inert = true; });
    const stop = (e: Event) => { if ((e.target as Element).closest?.('.writer-scroll')) { e.preventDefault(); e.stopPropagation(); } };
    const evs = ['mousedown', 'click', 'dblclick', 'contextmenu'];
    evs.forEach((n) => root?.addEventListener(n, stop, true));
    return () => { delete d.zen; kids.forEach((k) => { k.inert = false; }); evs.forEach((n) => root?.removeEventListener(n, stop, true)); };
  }, [app]);
  useEffect(() => {
    try { androidBridge()?.immersive?.(true, light); } catch { /* vỏ cũ */ }
    return () => { try { androidBridge()?.immersive?.(false, light); } catch { /* vỏ cũ */ } };
  }, [light]);
  return null;
}
