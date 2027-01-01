/* Khung chọn, tay nắm vẽ đè lên trang phải bám theo đối tượng (W180, 31/12/2026): căn trái, giữa, phải, gõ chữ phía trên, đổi lề, đổi cỡ, dàn trang lại… đều làm
   đối tượng đổi chỗ mà lớp phủ không được báo. Trong lúc đang chọn, mỗi khung hình so vị trí thật với lần trước, khác mới đo lại – khung và hình đổi chỗ cùng lúc. */
import { useEffect, useRef } from 'react';
export function useFollow(host: HTMLElement | null, els: () => (Element | null | undefined)[], moved: () => void, on: boolean) {
  const live = useRef({ els, moved }); live.current = { els, moved };
  useEffect(() => {
    if (!host || !on) return;
    let raf = 0, last = '';
    const run = () => {
      raf = requestAnimationFrame(run);
      const h = host.getBoundingClientRect(), x = h.left - host.scrollLeft, y = h.top - host.scrollTop;
      const k = live.current.els().map((e) => { if (!e?.isConnected) return '-'; const r = e.getBoundingClientRect(); return [r.left - x, r.top - y, r.width, r.height].map((v) => Math.round(v * 2)).join(); }).join(';');
      if (k !== last) { const first = !last; last = k; if (!first) live.current.moved(); }
    };
    run(); return () => cancelAnimationFrame(raf);
  }, [host, on]);
}
