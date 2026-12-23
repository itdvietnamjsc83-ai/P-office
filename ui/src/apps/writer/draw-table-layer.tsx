/* Lớp phủ Vẽ bảng / Tẩy (như Word): con trỏ bút chì / tẩy, kéo để vẽ khung bảng hoặc kẻ đường trong bảng, bấm đường kẻ để
   gộp ô. Esc hoặc bấm lại nút để thoát. Cuộn chuột vẫn cuộn tài liệu. */
import { useEffect, useRef, useState } from 'react';
import { wordTable } from './new-table';
import { eraseAt, newDrawnTable, splitAtX, splitAtY } from './draw-table';

const PENCIL = `url("data:image/svg+xml,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="#fff" stroke="#111" stroke-width="1.4"><path d="M3 21l1.2-4.6L16.6 4a2 2 0 0 1 2.8 0l.6.6a2 2 0 0 1 0 2.8L7.6 19.8z"/><path d="M3 21l4.6-1.2" /></svg>')}") 2 22, crosshair`;
const ERASER = `url("data:image/svg+xml,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="#fde68a" stroke="#111" stroke-width="1.4"><path d="M8 20h12"/><path d="M4.5 15.5l9-9a2 2 0 0 1 2.8 0l3.2 3.2a2 2 0 0 1 0 2.8L12 20H8.5z"/></svg>')}") 4 20, cell`;

export function DrawTableLayer(p: {
  host: HTMLElement | null; root: HTMLElement | null; zoom: number; mode: 'draw' | 'erase';
  onChange: () => void; onExit: () => void; notify: (m: string) => void;
}) {
  const [box, setBox] = useState<DOMRect | null>(null);
  const [drag, setDrag] = useState<{ x0: number; y0: number; x1: number; y1: number; t: HTMLTableElement | null } | null>(null);
  const me = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const h = p.host; if (!h) return;
    const upd = () => setBox(h.getBoundingClientRect());
    upd();
    const ro = new ResizeObserver(upd); ro.observe(h);
    window.addEventListener('resize', upd);
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); p.onExit(); } };
    window.addEventListener('keydown', key, true);
    return () => { ro.disconnect(); window.removeEventListener('resize', upd); window.removeEventListener('keydown', key, true); };
  }, [p.host]); // eslint-disable-line react-hooks/exhaustive-deps
  if (!box || !p.root) return null;
  const zf = p.zoom / 100;
  const under = (x: number, y: number) => document.elementsFromPoint(x, y).find((el) => !me.current?.contains(el) && p.root!.contains(el)) ?? null;
  const tableAt = (x: number, y: number) => {
    const el = under(x, y); const t = el?.closest('table') as HTMLTableElement | null;
    return t && p.root!.contains(t) ? t : null;
  };
  const up = (e: React.PointerEvent) => {
    const d = drag; setDrag(null); if (!d) return;
    const x1 = e.clientX, y1 = e.clientY, dx = Math.abs(x1 - d.x0), dy = Math.abs(y1 - d.y0);
    if (p.mode === 'erase') {
      const t = tableAt(x1, y1); if (!t) return;
      const r = eraseAt(t, x1, y1);
      if (typeof r === 'string') p.notify(r); else if (r) p.onChange();
      return;
    }
    if (d.t) {
      if (Math.max(dx, dy) < 8) return;
      const ok = dx >= dy ? splitAtY(d.t, (d.y0 + y1) / 2, d.x0, x1, zf) : splitAtX(d.t, (d.x0 + x1) / 2, d.y0, y1, zf);
      if (ok) p.onChange();
      return;
    }
    if (dx < 16 || dy < 10) return;
    // khung bảng mới: đặt tại đoạn dưới điểm bắt đầu kéo (như Word: bảng nằm ở vị trí vẽ)
    const root = p.root!;
    let blk = under(Math.min(d.x0, x1) + 4, Math.min(d.y0, y1) + 4);
    while (blk && blk.parentElement !== root) blk = blk.parentElement;
    const t = newDrawnTable(dx / zf, dy / zf);
    if (blk && blk !== root) {
      const br = blk.getBoundingClientRect();
      const empty = blk.tagName === 'P' && !blk.textContent?.trim() && !blk.querySelector('img,table');
      if (empty) blk.before(t);
      else if (Math.min(d.y0, y1) < br.top + br.height / 2) blk.before(t); else blk.after(t);
    } else root.appendChild(t);
    if (!(t.nextElementSibling && t.nextElementSibling.tagName === 'P')) { const pp = document.createElement('p'); pp.innerHTML = '<br>'; t.after(pp); }
    wordTable(t);
    p.onChange();
  };
  const r = drag && { l: Math.min(drag.x0, drag.x1), t: Math.min(drag.y0, drag.y1), w: Math.abs(drag.x1 - drag.x0), h: Math.abs(drag.y1 - drag.y0) };
  const lineH = drag?.t && r && r.w >= r.h;
  return (
    <div ref={me} className={'draw-tbl-layer ' + p.mode} role="application" aria-label={p.mode === 'draw' ? 'Vẽ bảng' : 'Tẩy đường kẻ bảng'}
      style={{ position: 'fixed', left: box.left, top: box.top, width: box.width - 14, height: box.height - 14, cursor: p.mode === 'draw' ? PENCIL : ERASER, zIndex: 40 }}
      onWheel={(e) => p.host?.scrollBy(e.deltaX, e.deltaY)}
      onPointerDown={(e) => { if (e.button !== 0) return; e.preventDefault(); (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId); setDrag({ x0: e.clientX, y0: e.clientY, x1: e.clientX, y1: e.clientY, t: p.mode === 'draw' ? tableAt(e.clientX, e.clientY) : null }); }}
      onPointerMove={(e) => drag && setDrag({ ...drag, x1: e.clientX, y1: e.clientY })}
      onPointerUp={up}
      onContextMenu={(e) => { e.preventDefault(); p.onExit(); }}
    >
      {drag && r && p.mode === 'draw' && (drag.t
        ? <div className="draw-tbl-prev line" style={lineH ? { left: r.l - box.left, top: (drag.y0 + drag.y1) / 2 - box.top, width: r.w, height: 0 } : { left: (drag.x0 + drag.x1) / 2 - box.left, top: r.t - box.top, width: 0, height: r.h }} />
        : <div className="draw-tbl-prev" style={{ left: r.l - box.left, top: r.t - box.top, width: r.w, height: r.h }} />)}
    </div>
  );
}
