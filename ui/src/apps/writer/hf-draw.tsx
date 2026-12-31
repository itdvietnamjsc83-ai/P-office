/* Lớp vẽ hình trong đầu/chân trang đang sửa (W169): bút, đường thẳng, mũi tên, chữ nhật, bo góc, elip; chọn, kéo dời, kéo nút tròn
   đổi cỡ, phím mũi tên dời 1 px, Delete xóa. Chuột, bút cảm ứng và ngón tay dùng chung sự kiện con trỏ. Trong lúc kéo chỉ lớp này vẽ
   lại, nhả tay mới ghi vào tài liệu (một bước Hoàn tác). */
import { useEffect, useRef, useState } from 'react';
import { boxOf, penPath, penShape, penStyle, ShapeG, shapeTotal, type HfPartKey, type HfPen, type HfShape, type HfTool } from './hf-design';

type Sel = { part: HfPartKey; i: number };
type Drag = { m: 'new' | 'mv' | 'p0' | 'p1' | 'c'; cx?: number; cy?: number; a: [number, number]; pts: [number, number][]; o: HfShape; part: HfPartKey; i: number; moved: boolean };
/** gần nằm ngang hoặc thẳng đứng thì thành thẳng hẳn */
const straight = (w: number, h: number): [number, number] => (Math.abs(h) < Math.abs(w) * 0.06 ? [w, 0] : Math.abs(w) < Math.abs(h) * 0.06 ? [0, h] : [w, h]);

export function HfDrawLayer(p: {
  k: number; w: number; h: number; lists: Record<HfPartKey, HfShape[]>; band: Record<HfPartKey, boolean>; part: HfPartKey; tool: HfTool; pen: HfPen; sel: Sel | null;
  onSel: (s: Sel | null) => void; onTool: (t: HfTool) => void; onEdit: (part: HfPartKey, f: (l: HfShape[]) => void) => void; onMenu?: (e: React.MouseEvent, s: Sel) => void;
}) {
  const svg = useRef<SVGSVGElement>(null), drag = useRef<Drag | null>(null);
  const [draft, setDraft] = useState<HfShape | null>(null);
  const draw = p.tool !== 'sel', cur = p.sel ? p.lists[p.sel.part][p.sel.i] : undefined, live = useRef(p); live.current = p;
  const at = (e: { clientX: number; clientY: number }): [number, number] => { const r = svg.current!.getBoundingClientRect(); return [((e.clientX - r.left) / r.width) * p.w, ((e.clientY - r.top) / r.height) * p.h]; };
  const scale = () => { const r = svg.current?.getBoundingClientRect(); return r && r.width ? r.width / p.w : 1; };
  /** hình đang kéo: ẩn bản vẽ sẵn trên trang */
  const hide = (s: Sel, on: boolean) => { const sec = svg.current?.closest('.body-sec'); sec?.querySelectorAll<SVGElement>(`[data-hk="${p.k}"] [data-hs="${s.part}${s.i}"]`).forEach((g) => { g.style.visibility = on ? 'hidden' : ''; }); };
  const cancel = () => { const g = drag.current; if (g && g.m !== 'new') hide(g, false); drag.current = null; setDraft(null); };
  const stop = useRef(cancel); stop.current = cancel;
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      const q = live.current, a = document.activeElement as HTMLElement | null, typing = !!a && (a.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName)), eat = () => { e.preventDefault(); e.stopImmediatePropagation(); };
      if (e.key === 'Escape' && !document.querySelector('.pop-menu, .dlg')) { if (drag.current) { eat(); cancel(); } else if (q.tool !== 'sel') { eat(); q.onTool('sel'); } else if (q.sel) { eat(); q.onSel(null); } return; }
      const s = q.sel; if (!s || typing || e.ctrlKey || e.metaKey || e.altKey) return;
      if (e.key === 'Delete' || e.key === 'Backspace') { eat(); q.onSel(null); q.onEdit(s.part, (l) => { l.splice(s.i, 1); }); return; }
      const d = ({ ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] } as Record<string, [number, number]>)[e.key]; if (!d) return;
      eat(); const n = e.shiftKey ? 10 : 1; q.onEdit(s.part, (l) => { if (l[s.i]) { l[s.i].x += d[0] * n; l[s.i].y += d[1] * n; } });
    };
    window.addEventListener('keydown', key, true); return () => window.removeEventListener('keydown', key, true);
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  // ngón tay: touch-action trên hình SVG bên trong không chặn được cuộn trang, phải chặn từ touchstart (React gắn sự kiện này ở dạng passive)
  useEffect(() => { const el = svg.current!, f = (e: TouchEvent) => { if (e.touches.length === 1 && e.cancelable) e.preventDefault(); }; el.addEventListener('touchstart', f, { passive: false }); return () => el.removeEventListener('touchstart', f); }, []);
  // đặt thêm ngón, kể cả ngoài lớp vẽ, là chụm phóng: bỏ nét đang vẽ
  useEffect(() => { const f = (e: TouchEvent) => { if (e.touches.length > 1 && drag.current) stop.current(); }; window.addEventListener('touchstart', f, { capture: true, passive: true }); return () => window.removeEventListener('touchstart', f, true); }, []);
  const start = (e: React.PointerEvent, g: Drag) => { e.preventDefault(); e.stopPropagation(); (document.activeElement as HTMLElement | null)?.blur?.(); try { svg.current!.setPointerCapture(e.pointerId); } catch { /* con trỏ đã nhả */ } drag.current = g; };
  const down = (e: React.PointerEvent) => {
    if (e.button || drag.current || !e.isPrimary) return;
    const q = at(e), t = e.target as SVGElement;
    if (draw) { const o: HfShape = { k: p.tool as HfShape['k'], x: q[0], y: q[1], w: 0, h: 0, ...penStyle(p.pen, p.band[p.part]) }; if (o.k === 'line' || o.k === 'arrow') { delete o.f; delete o.b; } p.onSel(null); start(e, { m: 'new', a: q, pts: [q], o, part: p.part, i: -1, moved: false }); return; }
    const h = t.dataset.h, id = t.dataset.s;
    if (h && p.sel && cur) { start(e, { m: h[0] === 'c' ? 'c' : (h as 'p0' | 'p1'), cx: +h[1], cy: +h[2], a: q, pts: [], o: { ...cur }, part: p.sel.part, i: p.sel.i, moved: false }); return; }
    if (!id) return;
    // bấm vào nền của hình ngay chỗ có chữ: để gõ chữ, không chọn hình
    if (t.dataset.fill) {
      const slot = document.elementsFromPoint(e.clientX, e.clientY).find((x) => x.classList.contains('slot')) as HTMLElement | undefined;
      if (slot && (slot.classList.contains('cell') || (slot.textContent ?? '').replace(/\u200b/g, ''))) { e.preventDefault(); slot.focus({ preventScroll: true }); svg.current!.style.display = 'none'; const c = document.caretRangeFromPoint?.(e.clientX, e.clientY); svg.current!.style.display = ''; if (c && slot.contains(c.startContainer)) { const s = getSelection(); s?.removeAllRanges(); s?.addRange(c); } return; }
    }
    const part = id.slice(0, 3) as HfPartKey, i = +id.slice(3), o = p.lists[part][i]; if (!o) return;
    p.onSel({ part, i }); start(e, { m: 'mv', a: q, pts: [], o: { ...o }, part, i, moved: false });
  };
  const move = (e: React.PointerEvent) => {
    const g = drag.current; if (!g || !e.isPrimary) return;
    const q = at(e), dx = q[0] - g.a[0], dy = q[1] - g.a[1], k = scale(), o = g.o;
    if (!g.moved && Math.hypot(dx, dy) * k < 3) return;
    if (!g.moved) { g.moved = true; if (g.m !== 'new') hide(g, true); }
    if (g.m === 'new') {
      if (o.k === 'pen') { const evs = (e.nativeEvent.getCoalescedEvents?.() ?? []).map(at); for (const z of evs.length ? evs : [q]) { const l = g.pts[g.pts.length - 1]; if (Math.hypot(z[0] - l[0], z[1] - l[1]) * k > 2.5) g.pts.push(z); } if (g.pts.length > 1) setDraft({ ...penShape(g.pts, p.pen), ...(p.band[g.part] ? { b: undefined } : {}) }); return; }
      const [w, h] = o.k === 'line' || o.k === 'arrow' ? straight(dx, dy) : e.shiftKey ? [Math.sign(dx) * Math.max(Math.abs(dx), Math.abs(dy)), Math.sign(dy) * Math.max(Math.abs(dx), Math.abs(dy))] : [dx, dy];
      setDraft({ ...o, w, h });
    } else if (g.m === 'mv') setDraft({ ...o, x: o.x + dx, y: o.y + dy });
    else if (g.m === 'p1') { const [w, h] = straight(o.w + dx, o.h + dy); setDraft({ ...o, w, h }); }
    else if (g.m === 'p0') { const [w, h] = straight(o.w - dx, o.h - dy); setDraft({ ...o, x: o.x + o.w - w, y: o.y + o.h - h, w, h }); }
    else {
      const b = boxOf(o), fx = g.cx ? b.x : b.x + b.w, fy = g.cy ? b.y : b.y + b.h, X = (g.cx ? b.x + b.w : b.x) + dx, Y = (g.cy ? b.y + b.h : b.y) + dy;
      if (o.k === 'pic' && !e.shiftKey) { // ảnh giữ tỉ lệ, giữ Shift thì kéo tự do
        const r = Math.max(8 / b.h, Math.abs(X - fx) / b.w, Math.abs(Y - fy) / b.h), w = b.w * r, h = b.h * r; setDraft({ ...o, x: g.cx ? b.x : b.x + b.w - w, y: g.cy ? b.y : b.y + b.h - h, w, h }); return;
      }
      setDraft({ ...o, x: Math.min(fx, X), y: Math.min(fy, Y), w: Math.max(1, Math.abs(X - fx)), h: Math.max(1, Math.abs(Y - fy)) });
    }
  };
  const up = () => {
    const g = drag.current, d = draft; if (!g) return;
    drag.current = null; setDraft(null);
    if (g.m !== 'new') hide(g, false);
    if (!g.moved || !d) return;
    const r = (v: number) => Math.round(v * 100) / 100, s: HfShape = { ...d, x: r(d.x), y: r(d.y), w: r(d.w), h: r(d.h) }; if (!s.b) delete s.b;
    if (g.m !== 'new') { p.onEdit(g.part, (l) => { l[g.i] = s; }); return; }
    if (Math.hypot(s.w, s.h) * scale() < 4) return;
    if (s.k !== 'line' && s.k !== 'arrow') Object.assign(s, boxOf(s));
    const n = p.lists[g.part].length;
    p.onEdit(g.part, (l) => { l.push(s); });
    if (s.k !== 'pen') { p.onTool('sel'); p.onSel({ part: g.part, i: n }); } // bút: vẽ tiếp nét khác cho tới khi bấm Chọn
  };
  const hit = (s: HfShape, part: HfPartKey, i: number) => {
    const b = boxOf(s), d = s.k === 'pen' ? penPath(s) : s.k === 'line' || s.k === 'arrow' ? `M${s.x} ${s.y}L${s.x + s.w} ${s.y + s.h}` : `M${b.x} ${b.y}h${b.w}v${b.h}h${-b.w}z`, id = part + i;
    return <g key={id} transform={s.rot ? `rotate(${s.rot} ${b.x + b.w / 2} ${b.y + b.h / 2})` : undefined}>{(s.f || s.k === 'pic') && <path className="hit f" data-s={id} data-fill="1" d={d} />}<path className="hit" data-s={id} d={d} strokeWidth={shapeTotal(s) + 12} /></g>;
  };
  const shown = draft ?? cur, line = shown && (shown.k === 'line' || shown.k === 'arrow'), z = 1 / scale(), box = shown && boxOf(shown);
  const pts: [string, number, number][] = !shown || draw ? [] : line ? [['p0', shown.x, shown.y], ['p1', shown.x + shown.w, shown.y + shown.h]] : [['c00', box!.x, box!.y], ['c10', box!.x + box!.w, box!.y], ['c01', box!.x, box!.y + box!.h], ['c11', box!.x + box!.w, box!.y + box!.h]];
  return (
    <svg ref={svg} className={'hf-draw' + (draw ? ' on' : '')} viewBox={`0 0 ${p.w} ${p.h}`} width={p.w} height={p.h} onPointerDown={down} onPointerMove={move} onPointerUp={up} onPointerCancel={cancel} onDoubleClick={(e) => e.stopPropagation()}
      onContextMenu={(e) => { const id = (e.target as SVGElement).dataset.s, s = id ? { part: id.slice(0, 3) as HfPartKey, i: +id.slice(3) } : (e.target as SVGElement).dataset.h ? p.sel : null; if (!s) return; e.preventDefault(); e.stopPropagation(); cancel(); p.onSel(s); p.onMenu?.(e, s); }}>
      {!draw && (['hdr', 'ftr'] as const).map((part) => p.lists[part].map((s, i) => hit(s, part, i)))}
      {draft && <ShapeG s={draft} />}
      {shown && !draw && !line && <rect className="hf-selbox" x={box!.x} y={box!.y} width={box!.w} height={box!.h} strokeWidth={z} strokeDasharray={`${4 * z} ${3 * z}`} />}
      {pts.map(([id, x, y]) => <g key={id}><circle className="hd-hit" data-h={id} cx={x} cy={y} r={14 * z} /><circle className="hd" data-h={id} cx={x} cy={y} r={5.5 * z} strokeWidth={1.5 * z} /></g>)}
    </svg>
  );
}
