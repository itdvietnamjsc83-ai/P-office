import { useEffect, useRef, useState } from 'react';

/* Thanh trượt chọn trang ở chế độ tập trung trên máy cảm ứng (kế hoạch 3.31, yêu cầu 30/12/2026), như Word trên điện thoại:
   chỉ hiện khi đang vuốt hoặc vừa đổi trang, tự ẩn; kéo tay nắm thì hiện số trang, thả ra thì dừng ở trang đó. */
export function PageSlider({ at, label, onMove, onDrop, poke }: {
  /** vị trí hiện tại 0..1 */
  at: number;
  /** chữ hiện cạnh tay nắm khi đang kéo */
  label: string;
  onMove: (f: number) => void;
  onDrop: (f: number) => void;
  /** đổi giá trị = vừa vuốt, vừa chuyển trang: hiện thanh trượt */
  poke: unknown;
}) {
  const [on, setOn] = useState(true), [f, setF] = useState<number | null>(null);
  const track = useRef<HTMLDivElement>(null), grab = useRef(0), held = useRef(false), raf = useRef(0), next = useRef(0);
  useEffect(() => { setOn(true); if (f !== null) return; const t = setTimeout(() => setOn(false), 2000); return () => clearTimeout(t); }, [poke, f === null]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => () => cancelAnimationFrame(raf.current), []);
  const frac = (y: number, th: HTMLElement) => { const b = track.current!.getBoundingClientRect(), room = b.height - th.offsetHeight; return room > 0 ? Math.max(0, Math.min(1, (y - grab.current - b.top) / room)) : 0; };
  const move = (v: number) => { next.current = v; setF(v); if (!raf.current) raf.current = requestAnimationFrame(() => { raf.current = 0; onMove(next.current); }); };
  const drop = () => { if (!held.current) return; held.current = false; if (raf.current) { cancelAnimationFrame(raf.current); raf.current = 0; onMove(next.current); } setF(null); onDrop(next.current); };
  const v = f ?? Math.max(0, Math.min(1, at));
  return (
    <div className={'pg-slider' + (on || f !== null ? ' on' : '')} ref={track} data-own-pinch>
      <div className="pg-thumb" role="slider" aria-label="Kéo để chọn trang" aria-valuenow={Math.round(v * 100)} aria-valuetext={label} style={{ top: `calc((100% - 52px) * ${v})` }}
        onPointerDown={(e) => { e.stopPropagation(); held.current = true; grab.current = e.clientY - e.currentTarget.getBoundingClientRect().top; next.current = v; e.currentTarget.setPointerCapture(e.pointerId); setF(v); }}
        onPointerMove={(e) => { if (held.current) move(frac(e.clientY, e.currentTarget)); }}
        onPointerUp={drop} onPointerCancel={drop}>
        {f !== null && <span className="pg-lab">{label}</span>}
        <svg width="16" height="28" viewBox="0 0 16 28" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M3.5 10 8 5.5l4.5 4.5M3.5 18 8 22.5l4.5-4.5" /></svg>
      </div>
    </div>
  );
}

/** Thanh trượt cho khung cuộn dọc nhiều trang (Writer). pages: số trang, trang đang ở giữa màn hình, mép trên của trang k trên màn hình; n = 0 khi không chia trang */
export function ScrollPages({ scroller, pages }: { scroller: HTMLElement; pages: () => { n: number; at: number; top: (k: number) => number } }) {
  const [st, setSt] = useState({ f: 0, label: '', tick: 0, room: false });
  const get = useRef(pages); get.current = pages;
  const read = () => {
    const room = scroller.scrollHeight - scroller.clientHeight, g = get.current(), f = room > 1 ? scroller.scrollTop / room : 0;
    setSt((o) => ({ f, label: g.n ? `Trang ${Math.min(g.n, g.at + 1)} / ${g.n}` : `${Math.round(f * 100)}%`, tick: o.tick + 1, room: room > 40 }));
  };
  useEffect(() => {
    let raf = 0; const on = () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; read(); }); };
    scroller.addEventListener('scroll', on, { passive: true }); const ro = new ResizeObserver(on); ro.observe(scroller); if (scroller.firstElementChild) ro.observe(scroller.firstElementChild); on();
    return () => { cancelAnimationFrame(raf); scroller.removeEventListener('scroll', on); ro.disconnect(); };
  }, [scroller]); // eslint-disable-line react-hooks/exhaustive-deps
  if (!st.room) return null;
  return <PageSlider at={st.f} label={st.label} poke={st.tick}
    onMove={(f) => { scroller.scrollTop = f * (scroller.scrollHeight - scroller.clientHeight); read(); }}
    onDrop={(f) => {
      const g = get.current(); if (!g.n || f > 0.998) return; // cuối tài liệu: giữ ở đáy
      const inTop = parseFloat(getComputedStyle(scroller).paddingTop) || 0;
      scroller.scrollTop += g.top(Math.min(g.n - 1, g.at)) - scroller.getBoundingClientRect().top - Math.min(inTop, 48);
    }} />;
}
