/* Phóng to, thu nhỏ trang trong bản xem trước khi in (30/12/2026, C20): nút − / +, thanh phần trăm, Vừa bề rộng, Cả trang; Ctrl/⌘ + lăn chuột,
   chụm hai ngón, Ctrl/⌘ +, −, 0. Chỉ đổi cách nhìn: trang in, số trang, thiết lập không đổi. 100 % = cỡ thật trên giấy. */
import { createContext, useEffect, useLayoutEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { Minus, Plus, MoveHorizontal, File as FileIcon } from 'lucide-react';

/** trang (một hàng tờ giấy) ở 100 %: rộng, cao (px); fit = tỉ lệ mặc định lúc mở bảng In */
export interface PvSize { w: number; h: number; fit: number }
export const PreviewZoomCtx = createContext<{ z: number | null; report: (s: PvSize) => void } | null>(null);
const LO = 0.1, HI = 4, clamp = (z: number) => Math.max(LO, Math.min(HI, z));

export function PreviewZoom(p: { children: ReactNode }) {
  const [z, setZ] = useState<number | null>(null);
  const [size, setSize] = useState<PvSize>({ w: 794, h: 1123, fit: 0.53 });
  const box = useRef<HTMLDivElement>(null), cur = z ?? size.fit, last = useRef(cur), now = useRef(cur), at = useRef<{ el: Element; fx: number; fy: number; x: number; y: number } | null>(null);
  now.current = cur;
  const go = (n: number, pt?: [number, number]) => {
    // nhớ điểm của trang đang nằm dưới con trỏ (hoặc giữa khung), đổi mức xong đưa điểm đó về đúng chỗ
    const el = box.current;
    if (el && !at.current) {
      const b = el.getBoundingClientRect(), x = pt?.[0] ?? b.left + el.clientWidth / 2, y = pt?.[1] ?? b.top + el.clientHeight / 2; let best: Element | null = null, bd = Infinity;
      for (const g of el.querySelectorAll('.po-page')) { const r = g.getBoundingClientRect(), d = Math.max(r.left - x, 0, x - r.right) + Math.max(r.top - y, 0, y - r.bottom); if (d < bd) { bd = d; best = g; } if (!d) break; }
      if (best) { const r = best.getBoundingClientRect(); at.current = { el: best, fx: (x - r.left) / r.width, fy: (y - r.top) / r.height, x, y }; }
    }
    now.current = clamp(n); if (now.current === last.current) at.current = null; setZ(now.current);
  };
  useLayoutEffect(() => {
    const el = box.current, q = at.current; at.current = null; last.current = cur; if (!el || !q) return;
    const r = q.el.getBoundingClientRect(); if (!r.width) return;
    el.scrollLeft += r.left + q.fx * r.width - q.x; el.scrollTop += r.top + q.fy * r.height - q.y;
  }, [cur]);
  useEffect(() => {
    const el = box.current!; let acc = 0, base = 1, gest = false, d0 = 0;
    const step = (s: number, pt?: [number, number]) => go((Math.round(now.current * 10 + (s > 0 ? 0.001 : -0.001)) + s) / 10, pt);
    const wheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return; e.preventDefault(); if (gest) return;
      const dy = e.deltaMode === 1 ? e.deltaY * 33 : e.deltaY, pt: [number, number] = [e.clientX, e.clientY];
      if (e.ctrlKey && Math.abs(dy) < 50 && (dy % 1 !== 0 || Math.abs(dy) < 10)) return go(now.current * Math.exp(-dy / 100), pt); // chụm trên bàn di chuột
      acc += dy; if (Math.abs(acc) < 40) return; const s = acc < 0 ? 1 : -1; acc = 0; step(s, pt);
    };
    type G = Event & { scale?: number; clientX?: number; clientY?: number };
    const gs = (e: Event) => { e.preventDefault(); gest = true; base = now.current; };
    const gc = (e: Event) => { e.preventDefault(); const q = e as G; if (q.scale) go(base * q.scale, q.clientX !== undefined ? [q.clientX, q.clientY ?? 0] : undefined); };
    const ge = (e: Event) => { e.preventDefault(); gest = false; };
    const dist = (t: TouchList) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
    const ts = (e: TouchEvent) => { if (e.touches.length === 2) { d0 = dist(e.touches); base = now.current; } };
    const tm = (e: TouchEvent) => { if (e.touches.length !== 2 || !d0 || gest) return; e.preventDefault(); const t = e.touches; go(base * (dist(t) / d0), [(t[0].clientX + t[1].clientX) / 2, (t[0].clientY + t[1].clientY) / 2]); };
    const te = (e: TouchEvent) => { if (e.touches.length < 2) d0 = 0; };
    const cmd = (e: Event) => { if (!el.getClientRects().length) return; const d = (e as CustomEvent<number | 'reset'>).detail; if (d === 'reset') go(1); else step(d > 0 ? 1 : -1); };
    const o = { passive: false } as AddEventListenerOptions;
    el.addEventListener('wheel', wheel, o); el.addEventListener('gesturestart', gs, o); el.addEventListener('gesturechange', gc, o); el.addEventListener('gestureend', ge, o);
    el.addEventListener('touchstart', ts, { passive: true }); el.addEventListener('touchmove', tm, o); el.addEventListener('touchend', te); window.addEventListener('po-zoom', cmd);
    return () => { el.removeEventListener('wheel', wheel, o); el.removeEventListener('gesturestart', gs, o); el.removeEventListener('gesturechange', gc, o); el.removeEventListener('gestureend', ge, o); el.removeEventListener('touchstart', ts); el.removeEventListener('touchmove', tm, o); el.removeEventListener('touchend', te); window.removeEventListener('po-zoom', cmd); };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const report = useRef((s: PvSize) => setSize((o) => (Math.abs(o.w - s.w) < 0.5 && Math.abs(o.h - s.h) < 0.5 && Math.abs(o.fit - s.fit) < 1e-4 ? o : s))).current;
  const ctx = useMemo(() => ({ z, report }), [z, report]);
  const fit = (all: boolean) => { const el = box.current!, w = (el.clientWidth - 44) / size.w; go(all ? Math.min(w, (el.clientHeight - 70) / size.h) : w); };
  const pct = Math.round(cur * 100);
  return (
    <div className="pv-wrap">
      <div className="print-preview" ref={box}><PreviewZoomCtx.Provider value={ctx}>{p.children}</PreviewZoomCtx.Provider></div>
      <div className="pv-zoom" role="toolbar" aria-label="Thu phóng bản xem trước">
        <button title="Thu nhỏ trang xem trước" onClick={() => go((Math.ceil(cur * 10 - 0.001) - 1) / 10)} disabled={cur <= LO}><Minus size={15} /></button>
        <input type="range" min={10} max={400} value={pct} aria-label="Mức phóng bản xem trước" onChange={(e) => go(+e.target.value / 100)} />
        <button title="Phóng to trang xem trước" onClick={() => go((Math.floor(cur * 10 + 0.001) + 1) / 10)} disabled={cur >= HI}><Plus size={15} /></button>
        <button className="pv-pct" title="Xem cỡ thật (100%)" onClick={() => go(1)}>{pct}%</button>
        <button title="Phóng trang vừa bề rộng khung xem" onClick={() => fit(false)}><MoveHorizontal size={15} /> Vừa bề rộng</button>
        <button title="Thu trang để thấy trọn cả trang" onClick={() => fit(true)}><FileIcon size={15} /> Cả trang</button>
      </div>
    </div>
  );
}
