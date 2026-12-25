import { useEffect, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight } from 'lucide-react';
import { readCount, readStep } from './view-keep';

/** Lật màn trong Chế độ đọc: nút trước/sau, phím mũi tên, PageUp/PageDown, phím cách, con lăn chuột; vuốt ngang thì dừng đúng mép màn */
export function ReadPager({ host, tick }: { host: HTMLElement | null; tick: string }) {
  const [at, setAt] = useState<[number, number]>([1, 1]);
  const go = useRef<(d: number | 'home' | 'end') => void>(() => {});
  useEffect(() => {
    const sc = host; if (!sc) return;
    const page = () => sc.querySelector<HTMLElement>('.view-read .body-sec');
    const step = () => { const p = page(); return p ? readStep(p) : sc.clientWidth; };
    const end0 = document.createElement('div'); end0.className = 'read-end'; sc.appendChild(end0); // màn cuối lẻ cột: vẫn lật đủ một màn
    const upd = () => { const st = step(), n = readCount(sc); end0.style.left = `${n * st - 1}px`; setAt([Math.min(n, Math.round(sc.scrollLeft / st) + 1), n]); };
    let last = sc.scrollLeft, timer = 0, busy = 0;
    go.current = (d) => {
      const st = step(), n = readCount(sc), cur = Math.round(sc.scrollLeft / st), k = d === 'home' ? 0 : d === 'end' ? n - 1 : Math.max(0, Math.min(n - 1, cur + d));
      sc.scrollLeft = k * st; last = sc.scrollLeft; upd();
    };
    const onScroll = () => {
      window.clearTimeout(timer);
      timer = window.setTimeout(() => {
        const st = step(), q = sc.scrollLeft / st, end = sc.scrollLeft + sc.clientWidth >= sc.scrollWidth - 2;
        const k = sc.scrollLeft > last ? Math.floor(q + 0.5 + 1e-3) : Math.ceil(q - 0.5 - 1e-3); // lệnh khác cuộn tới (nhận xét, thay đổi tiếp): canh lại đúng màn
        if (!end && Math.abs(k * st - sc.scrollLeft) > 1.5) sc.scrollLeft = k * st;
        last = sc.scrollLeft; upd();
      }, 140);
    };
    const onWheel = (e: WheelEvent) => {
      if (e.ctrlKey || e.metaKey) return;
      e.preventDefault(); const now = performance.now(), d = Math.abs(e.deltaY) > Math.abs(e.deltaX) ? e.deltaY : e.deltaX;
      if (now < busy || Math.abs(d) < 4) return; busy = now + 160; go.current(d > 0 ? 1 : -1);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.defaultPrevented || e.ctrlKey || e.metaKey || e.altKey || (e.target as Element | null)?.closest?.('input, textarea, select, .dlg, .pop-menu, .cmt-pane')) return;
      if (!sc.offsetParent) return; // tài liệu ở thẻ khác
      const m: Record<string, number | 'home' | 'end'> = { ArrowRight: 1, ArrowDown: 1, PageDown: 1, ' ': e.shiftKey ? -1 : 1, ArrowLeft: -1, ArrowUp: -1, PageUp: -1, Home: 'home', End: 'end' };
      const d = m[e.key]; if (d === undefined || (e.shiftKey && e.key !== ' ')) return;
      e.preventDefault(); go.current(d);
    };
    sc.addEventListener('scroll', onScroll, { passive: true }); sc.addEventListener('wheel', onWheel, { passive: false }); window.addEventListener('keydown', onKey);
    const t = window.setTimeout(upd, 60);
    return () => { end0.remove(); window.clearTimeout(t); window.clearTimeout(timer); sc.removeEventListener('scroll', onScroll); sc.removeEventListener('wheel', onWheel); window.removeEventListener('keydown', onKey); };
  }, [host, tick]);
  return (
    <>
      <button title="Màn trước (PageUp)" aria-label="Màn trước" disabled={at[0] <= 1} onMouseDown={(e) => e.preventDefault()} onClick={() => go.current(-1)}><ChevronLeft size={15} /></button>
      <span className="read-at">Màn {at[0]} / {at[1]}</span>
      <button title="Màn sau (PageDown)" aria-label="Màn sau" disabled={at[0] >= at[1]} onMouseDown={(e) => e.preventDefault()} onClick={() => go.current(1)}><ChevronRight size={15} /></button>
    </>
  );
}
