import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { SlideView, sizeOf, type Deck } from './SlideView';
import type { SlideT } from './model';
import { PageSlider } from '../../shell/page-slider';
import { FocusExit } from '../../shell/focus-read';
import { raw } from '../../i18n/raw';

/* Chế độ tập trung của Slide trên máy cảm ứng (kế hoạch 3.31, yêu cầu 30/12/2026): chỉ để xem khi trình bày. Trang chiếu và ghi chú của trang để đọc, chỉ có nút Thoát và nút ẩn, hiện ghi chú;
   trang không có ghi chú thì trang chiếu vừa khít màn hình. Vuốt sang trái: trang sau, sang phải: trang trước; chụm hai ngón để phóng, đang phóng thì kéo để xem phần khác, chạm đúp để về vừa màn hình.
   Ghi chú dài cuộn riêng trong ô, chụm hai ngón trên ghi chú để đổi cỡ chữ (dùng chung với chế độ người thuyết trình). Bỏ qua trang ẩn (như trình chiếu). Không có đường nào sửa được nội dung. */
const MAX_Z = 6;
type Box = { x: number; y: number; w: number; h: number };
/** chỗ đặt trang chiếu và ghi chú; t, b: phần nằm dưới vùng giờ, pin và thanh điều hướng. Dựng dọc, màn trong máy gập: ghi chú ở dưới; xoay ngang: ở bên phải */
function frameOf(w: number, h: number, t: number, b: number, ratio: number, notes: boolean): { a: Box; n?: Box } {
  if (!notes) return { a: { x: 0, y: 0, w, h } };
  const top = t + 46; // hàng nút Thoát
  if (w / h < 1.25) { const p = w < 600 ? 0 : 10, aw = w - 2 * p, ah = Math.min(aw / ratio, (h - top - b) * 0.6); return { a: { x: p, y: top, w: aw, h: ah }, n: { x: 10, y: top + ah + 12, w: w - 20, h: h - b - top - ah - 24 } }; }
  const aw = Math.round((w - 30) * 0.665); return { a: { x: 10, y: t + 8, w: aw, h: h - t - b - 18 }, n: { x: aw + 20, y: top, w: w - aw - 30, h: h - top - b - 10 } };
}
export function SlideFocus({ slides, deck, start, onExit, keys }: {
  slides: SlideT[]; deck: Deck; start: number; onExit: (i: number) => void;
  /** nhận phím mũi tên của bàn phím rời, bút trình chiếu (FocusRead chặn mọi phím khác) */
  keys: { current: ((e: KeyboardEvent) => void) | null };
}) {
  const list = useMemo(() => slides.map((s, i) => ({ s, i })).filter((x) => !x.s.hidden || x.i === start), [slides, start]);
  const [pos, setPos] = useState(() => Math.max(0, list.findIndex((x) => x.i === start)));
  const [box, setBox] = useState({ w: window.innerWidth, h: window.innerHeight, t: 0, b: 0 }), [fs, setFs] = useState(() => +(localStorage.getItem('poffice.pvNotesFs') ?? 0) || 20), [tick, setTick] = useState(0);
  const hasNotes = useMemo(() => list.some((x) => x.s.notes.trim()), [list]), [showN, setShowN] = useState(() => localStorage.getItem('poffice.focusNotes') !== '0'); // người dùng ẩn hay hiện ghi chú, nhớ cho lần sau
  const root = useRef<HTMLDivElement>(null), safe = useRef<HTMLDivElement>(null), track = useRef<HTMLDivElement>(null), posR = useRef(pos); posR.current = pos;
  const view = useRef({ z: 1, x: 0, y: 0 }), anim = useRef(0);
  const { w: SW, h: SH } = sizeOf(deck);
  const frame = (k: number) => { const f = frameOf(box.w, box.h, box.t, box.b, SW / SH, showN && !!list[k]?.s.notes.trim()); return { ...f, fit: Math.min(f.a.w / SW, f.a.h / SH) }; };
  const { a: A, fit } = frame(pos), CX = A.x + A.w / 2, CY = A.y + A.h / 2; // tâm vùng trang chiếu
  useLayoutEffect(() => {
    const el = root.current!, sf = safe.current!, read = () => setBox((o) => { const n = { w: el.clientWidth, h: el.clientHeight, t: sf.offsetTop, b: Math.max(0, el.clientHeight - sf.offsetTop - sf.offsetHeight) }; return JSON.stringify(n) === JSON.stringify(o) ? o : n; });
    read(); const ro = new ResizeObserver(read); ro.observe(el); ro.observe(sf); return () => ro.disconnect();
  }, []);

  const room = () => { const z = view.current.z; return { x: Math.max(0, (SW * fit * z - A.w) / 2), y: Math.max(0, (SH * fit * z - A.h) / 2) }; };
  const paint = () => {
    const v = view.current, r = room(); v.x = Math.max(-r.x, Math.min(r.x, v.x)); v.y = Math.max(-r.y, Math.min(r.y, v.y));
    const el = root.current?.querySelector<HTMLElement>('.sf-page.cur .sf-zoom'); if (el) el.style.transform = v.z === 1 ? '' : `translate(${v.x}px, ${v.y}px) scale(${v.z})`;
    if (root.current) root.current.dataset.zoom = v.z.toFixed(2);
  };
  const slide = (dx: number, ms = 0) => { const t = track.current; if (t) { t.style.transition = ms ? `transform ${ms}ms ease-out` : 'none'; t.style.transform = dx ? `translateX(${dx}px)` : ''; } };
  // sang trang khác hay xoay màn hình: trang mới vừa khít màn hình
  useLayoutEffect(() => { view.current = { z: 1, x: 0, y: 0 }; root.current?.querySelectorAll<HTMLElement>('.sf-zoom').forEach((e) => { e.style.transform = ''; }); paint(); slide(0); }, [pos, A.w, A.h]); // eslint-disable-line react-hooks/exhaustive-deps
  const go = useCallback((d: number) => {
    const n = posR.current + d; setTick((x) => x + 1);
    if (n < 0 || n >= list.length) { slide(0, 160); return; }
    const calm = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    slide(-d * (root.current?.clientWidth ?? 0), calm ? 0 : 200); clearTimeout(anim.current);
    anim.current = window.setTimeout(() => { anim.current = 0; setPos(n); }, calm ? 0 : 200);
  }, [list.length]);
  useEffect(() => () => clearTimeout(anim.current), []);
  useEffect(() => {
    keys.current = (e) => {
      if (anim.current) return;
      if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter'].includes(e.key)) go(1); else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(e.key)) go(-1);
      else if (e.key === 'Home') setPos(0); else if (e.key === 'End') setPos(list.length - 1);
    };
    return () => { keys.current = null; };
  }, [go, keys, list.length]);

  /* một ngón: vuốt sang trang, hoặc dời trang khi đang phóng (hết chỗ dời mà kéo tiếp thì sang trang); hai ngón: phóng quanh điểm giữa hai ngón */
  type G = { k: 'one'; x: number; y: number; t: number; vx: number; vy: number; edge: number; axis: '' | 'x' | 'y'; dx: number; note: boolean } | { k: 'font'; d: number; fs: number } | { k: 'two'; d: number; z: number; mx: number; my: number; vx: number; vy: number } | null;
  const g = useRef<G>(null), tap = useRef({ t: 0, x: 0, y: 0 });
  const begin = (t: React.TouchList) => {
    const v = view.current, cx = CX, cy = CY, note = !!(t[0]?.target as Element | undefined)?.closest?.('.sf-notes');
    if (t.length >= 2 && note) g.current = { k: 'font', d: Math.max(20, Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY)), fs };
    else if (t.length >= 2) g.current = { k: 'two', d: Math.max(20, Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY)), z: v.z, mx: (t[0].clientX + t[1].clientX) / 2 - cx, my: (t[0].clientY + t[1].clientY) / 2 - cy, vx: v.x, vy: v.y };
    else if (t.length === 1) { const r = room(); g.current = { k: 'one', x: t[0].clientX, y: t[0].clientY, t: Date.now(), vx: v.x, vy: v.y, edge: r.x < 1 ? 0 : v.x <= -r.x + 1 ? 1 : v.x >= r.x - 1 ? -1 : 2, axis: '', dx: 0, note }; } else g.current = null;
  };
  const start1 = (e: React.TouchEvent) => { if (anim.current) { g.current = null; return; } if (e.touches.length >= 2) slide(0); begin(e.touches); };
  const move = (e: React.TouchEvent) => {
    const a = g.current, t = e.touches; if (!a) return;
    if (a.k === 'font') { if (t.length < 2) return; const v = Math.max(12, Math.min(48, Math.round((a.fs * Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY)) / a.d))); if (v !== fs) { setFs(v); try { localStorage.setItem('poffice.pvNotesFs', String(v)); } catch { /* bỏ qua */ } } return; }
    if (a.k === 'two') {
      if (t.length < 2) return;
      const z = Math.max(1, Math.min(MAX_Z, (a.z * Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY)) / a.d)), mx = (t[0].clientX + t[1].clientX) / 2 - CX, my = (t[0].clientY + t[1].clientY) / 2 - CY;
      view.current = { z, x: mx - ((a.mx - a.vx) * z) / a.z, y: my - ((a.my - a.vy) * z) / a.z }; paint(); return;
    }
    const dx = t[0].clientX - a.x, dy = t[0].clientY - a.y;
    if (!a.axis) { if (Math.hypot(dx, dy) < 8) return; a.axis = Math.abs(dx) >= Math.abs(dy) ? 'x' : 'y'; }
    // đang phóng: dời trang; chỉ sang trang khi đặt ngón lúc trang đã sát mép phía đó
    if (!a.note && view.current.z > 1.01 && !(a.axis === 'x' && (a.edge === 0 || (a.edge === 1 && dx < 0) || (a.edge === -1 && dx > 0)))) { view.current.x = a.vx + dx; view.current.y = a.vy + dy; paint(); return; }
    if (a.axis !== 'x') return;
    const stop = (dx > 0 && pos === 0) || (dx < 0 && pos === list.length - 1); a.dx = dx; slide(stop ? dx * 0.25 : dx);
  };
  const end = (e: React.TouchEvent) => {
    const a = g.current; if (e.touches.length) { begin(e.touches); return; } // còn một ngón sau khi chụm: dời tiếp
    g.current = null; if (!a || a.k === 'font') return;
    if (a.k === 'two') { if (view.current.z < 1.02) { view.current = { z: 1, x: 0, y: 0 }; paint(); } return; }
    const c = e.changedTouches[0], ms = Date.now() - a.t;
    if (a.dx) { const need = Math.abs(a.dx) > Math.min(90, box.w * 0.18) || (Math.abs(a.dx) > 30 && Math.abs(a.dx) / Math.max(1, ms) > 0.35); if (need) go(a.dx < 0 ? 1 : -1); else slide(0, 160); return; }
    if (a.axis || !c) return;
    const now = Date.now(), p = tap.current; setTick((x) => x + 1); if (a.note) return;
    if (now - p.t < 320 && Math.hypot(c.clientX - p.x, c.clientY - p.y) < 40) { // chạm đúp: vừa màn hình ↔ phóng gấp đôi quanh chỗ chạm
      tap.current = { t: 0, x: 0, y: 0 }; const z = view.current.z > 1.01 ? 1 : 2; view.current = { z, x: z === 1 ? 0 : CX - c.clientX, y: z === 1 ? 0 : CY - c.clientY }; paint();
    } else tap.current = { t: now, x: c.clientX, y: c.clientY };
  };
  const cur = list[pos] ?? list[0];
  return (
    <div className="slide-focus" ref={root} data-own-pinch onContextMenu={(e) => e.preventDefault()}>
      <div className="sf-track" ref={track} onTouchStart={start1} onTouchMove={move} onTouchEnd={end} onTouchCancel={() => { g.current = null; slide(0, 120); }}>
        {[pos - 1, pos, pos + 1].map((k) => { if (!list[k]) return null; const f = frame(k); return (
          <div key={list[k].s.id} className={'sf-page' + (k === pos ? ' cur' : '')} style={{ left: `${(k - pos) * 100}%` }} aria-hidden={k !== pos || undefined}>
            <div className="sf-area" style={{ left: f.a.x, top: f.a.y, width: f.a.w, height: f.a.h }}><div className="sf-zoom"><SlideView s={list[k].s} deck={deck} scale={f.fit} num={list[k].i + 1} /></div></div>
            {f.n && <div className="sf-notes" style={{ left: f.n.x, top: f.n.y, width: f.n.w, height: f.n.h, fontSize: fs }}>{raw(list[k].s.notes)}</div>}
          </div>
        ); })}
      </div>
      <div className="sf-safe" ref={safe} />
      <FocusExit onExit={() => onExit(cur.i)} notes={hasNotes ? { on: showN, toggle: () => { const v = !showN; setShowN(v); try { localStorage.setItem('poffice.focusNotes', v ? '1' : '0'); } catch { /* bỏ qua */ } } } : undefined} />
      {list.length > 1 && <PageSlider at={pos / (list.length - 1)} label={`Trang ${cur.i + 1} / ${slides.length}`} poke={`${pos}|${tick}`}
        onMove={(f) => setPos(Math.round(f * (list.length - 1)))} onDrop={(f) => setPos(Math.round(f * (list.length - 1)))} />}
    </div>
  );
}
