/* Ảnh, logo nằm trong ô chữ của đầu/chân trang: bấm để chọn, kéo nút góc đổi cỡ (giữ tỉ lệ), kéo ảnh ra chỗ khác thì thành ảnh đặt tự do
   (hình 'pic' của hf-design), Delete xóa. Vị trí khung đo từ ảnh thật trên trang. */
import { useFollow } from './follow';
import { useEffect, useLayoutEffect, useRef, useState } from 'react';

/** ảnh đang chọn: ô (part, i như lastSlot.i, cột của bảng) và thứ tự ảnh trong ô */
export type HfPicSel = { k: number; part: 'hdr' | 'ftr'; i: number; n: number };
export type HfRect = { x: number; y: number; w: number; h: number };
export const hfPicEl = (box: Element | null | undefined, s: HfPicSel, cols: number, cell0: number): HTMLImageElement | null => {
  const hf = box?.querySelector(`.hf.${s.part}`); if (!hf) return null;
  const slot = s.i < cell0 ? hf.querySelector(`:scope > .slot.s${s.i}`) : hf.querySelectorAll('.slot.cell')[Math.floor((s.i - cell0) / 20) * cols + ((s.i - cell0) % 20)];
  return slot?.querySelectorAll('img')[s.n] ?? null;
};
export function HfPicBox(p: { host: HTMLElement | null; sel: HfPicSel; w: number; find: (box: Element | null) => HTMLImageElement | null; onSize: (h: number) => void; onFree: (r: HfRect) => void; onDel: () => void; onClose: () => void; onMenu: (e: React.MouseEvent) => void }) {
  const ref = useRef<HTMLDivElement>(null), [r, setR] = useState<HfRect | null>(null), g = useRef<{ m: 'mv' | 'sz'; cx: number; cy: number; x: number; y: number; o: HfRect; moved: boolean } | null>(null), live = useRef(p); live.current = p;
  const [d, setD] = useState<HfRect | null>(null);
  const page = () => ref.current?.parentElement ?? null;
  const measure = () => {
    const box = page(), im = p.find(box); if (!box || !im) { setR(null); return; }
    const a = box.getBoundingClientRect(), b = im.getBoundingClientRect(), z = a.width / p.w || 1, n = { x: (b.left - a.left) / z, y: (b.top - a.top) / z, w: b.width / z, h: b.height / z };
    setR((o) => (o && Math.abs(o.x - n.x) + Math.abs(o.y - n.y) + Math.abs(o.w - n.w) + Math.abs(o.h - n.h) < 0.3 ? o : n));
    if (!im.complete) im.addEventListener('load', () => live.current && setR(null), { once: true });
  };
  useLayoutEffect(measure);
  useFollow(p.host, () => [p.find(page())], measure, !!p.host);
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if (e.ctrlKey || e.metaKey || e.altKey || document.querySelector('.pop-menu, .dlg')) return;
      const a = document.activeElement as HTMLElement | null; if (a && (a.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName))) return;
      if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); e.stopImmediatePropagation(); live.current.onDel(); }
      else if (e.key === 'Escape') { e.preventDefault(); e.stopImmediatePropagation(); g.current = null; setD(null); live.current.onClose(); }
    };
    window.addEventListener('keydown', key, true); return () => window.removeEventListener('keydown', key, true);
  }, []);
  const down = (e: React.PointerEvent) => {
    if (e.button || !e.isPrimary || !r) return;
    e.preventDefault(); e.stopPropagation();
    const h = (e.target as HTMLElement).dataset.c;
    g.current = { m: h ? 'sz' : 'mv', cx: h ? +h[0] : 0, cy: h ? +h[1] : 0, x: e.clientX, y: e.clientY, o: r, moved: false };
    try { ref.current!.setPointerCapture(e.pointerId); } catch { /* con trỏ đã nhả */ }
  };
  const move = (e: React.PointerEvent) => {
    const q = g.current; if (!q) return;
    const z = (page()?.getBoundingClientRect().width ?? p.w) / p.w || 1, dx = (e.clientX - q.x) / z, dy = (e.clientY - q.y) / z;
    if (!q.moved && Math.hypot(dx, dy) * z < 5) return; q.moved = true;
    if (q.m === 'mv') return setD({ ...q.o, x: q.o.x + dx, y: q.o.y + dy });
    const k = Math.max(8 / q.o.h, Math.max((q.o.w + (q.cx ? dx : -dx)) / q.o.w, (q.o.h + (q.cy ? dy : -dy)) / q.o.h)), w = q.o.w * k, h = q.o.h * k;
    setD({ x: q.cx ? q.o.x : q.o.x + q.o.w - w, y: q.cy ? q.o.y : q.o.y + q.o.h - h, w, h });
  };
  const up = () => { const q = g.current, n = d; g.current = null; setD(null); if (!q?.moved || !n) return; if (q.m === 'sz') p.onSize(Math.round(n.h)); else p.onFree(n); };
  const b = d ?? r, src = d ? p.find(page())?.src : undefined;
  return (
    <div ref={ref} className="hf-pic" style={b ? { left: b.x, top: b.y, width: b.w, height: b.h } : { display: 'none' }} onPointerDown={down} onPointerMove={move} onPointerUp={up} onPointerCancel={() => { g.current = null; setD(null); }}
      onMouseDown={(e) => { e.preventDefault(); e.stopPropagation(); }} onDoubleClick={(e) => e.stopPropagation()} onContextMenu={p.onMenu} title="Kéo ảnh để đặt tự do, kéo nút góc để đổi cỡ, Delete để xóa">
      {src && <img src={src} alt="" draggable={false} />}
      {['00', '10', '01', '11'].map((c) => <i key={c} data-c={c} style={{ left: c[0] === '1' ? '100%' : 0, top: c[1] === '1' ? '100%' : 0 }} />)}
    </div>
  );
}

/** Đổi độ đậm nhạt của chữ trong các vùng: bọc từng đoạn chữ, giữ màu gốc trong rgba() */
export function fadeText(root: HTMLElement, a: number, range: Range | null, tint: (c: string, a: number) => string) {
  const todo: Node[] = [], add = (n: Node) => { if (n.nodeType === 3) { if ((n.textContent ?? '').replace(/\u200b/g, '')) todo.push(n); } else if ((n as HTMLElement).classList?.contains('fld')) todo.push(n); else n.childNodes.forEach(add); };
  if (range && !range.collapsed) {
    // cắt chữ ở hai đầu vùng chọn để chỉ đổi đúng phần đang chọn
    let { startContainer: s, startOffset: so, endContainer: e, endOffset: eo } = range;
    if (e.nodeType === 3 && eo < (e as Text).length) (e as Text).splitText(eo);
    if (s.nodeType === 3 && so > 0) { const t = (s as Text).splitText(so); if (e === s) { e = t; eo -= so; } s = t; so = 0; }
    const r = document.createRange(); r.setStart(s, so); r.setEnd(e, eo);
    add(root); for (let i = todo.length - 1; i >= 0; i--) { const q = document.createRange(); q.selectNode(todo[i]); if (r.compareBoundaryPoints(Range.END_TO_START, q) >= 0 || r.compareBoundaryPoints(Range.START_TO_END, q) <= 0) todo.splice(i, 1); }
  } else add(root);
  const done: HTMLElement[] = [];
  for (const n of todo) {
    const up = n.parentElement!, c = tint(getComputedStyle(up).color, a);
    if (up !== root && up.tagName === 'SPAN' && !up.classList.contains('fld') && Array.from(up.childNodes).every((x) => x === n || !(x.textContent ?? '').replace(/\u200b/g, ''))) { up.style.color = c; done.push(up); continue; }
    const w = document.createElement('span'); w.style.color = c; n.parentNode!.insertBefore(w, n); w.appendChild(n); done.push(w);
  }
  if (range && done.length) { const s = getSelection(), r = document.createRange(); r.setStartBefore(done[0]); r.setEndAfter(done[done.length - 1]); s?.removeAllRanges(); s?.addRange(r); }
}
