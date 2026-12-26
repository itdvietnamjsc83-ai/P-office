/* Hai chấm tròn chọn vùng bằng ngón tay (bản di động, 26/12/2026) như Excel trên điện thoại: ô đang chọn có chấm ở góc trên trái và góc
   dưới phải; kéo một chấm thì góc đối diện đứng yên, vùng chọn nới/thu theo ngón, tới mép lưới thì tự cuộn. Chọn cả cột/cả hàng: hai chấm
   nằm sát dưới tiêu đề cột (cạnh số hàng) để nới số cột/hàng, vạch kép trên tiêu đề để kéo đổi độ rộng cột/chiều cao hàng. Đang gõ công thức ở chế độ Trỏ: chấm nằm ở vùng tham chiếu đang đưa vào công thức.
   Lưới chỉ vẽ hàng/cột trong tầm nhìn nên vị trí chấm đo từ ô thật trên màn hình; chấm là phần tử riêng trong .grid (không nằm trong td)
   để đang kéo mà ô cũ bị gỡ khỏi lưới thì ngón tay vẫn điều khiển tiếp. */
import { useEffect, useLayoutEffect, useRef, type PointerEvent as RPointer, type RefObject } from 'react';
import type { Rect } from './model';
import { addr, parseAddr } from '../formula';

export type HandleMode = 'cell' | 'col' | 'row';
type P2 = [number, number];
type Props = {
  grid: RefObject<HTMLDivElement>;
  rect: Rect;
  mode: HandleMode;
  freeze: { r: number; c: number };
  merges?: Rect[];
  isHiddenRow: (r: number) => boolean;
  /** vùng mới: fixed = góc đứng yên, to = góc theo ngón tay (đã nới trọn các ô gộp) */
  onDrag: (r: Rect, fixed: P2, to: P2) => void;
};

/** Nới vùng cho chứa trọn mọi ô gộp mà nó chạm tới như Excel */
export function growMerges(x: Rect, merges?: Rect[]): Rect {
  let q = x, again = !!merges?.length;
  while (again) {
    again = false;
    for (const m of merges!) {
      if (m.r1 < q.r0 || m.r0 > q.r1 || m.c1 < q.c0 || m.c0 > q.c1) continue;
      const n = { r0: Math.min(q.r0, m.r0), c0: Math.min(q.c0, m.c0), r1: Math.max(q.r1, m.r1), c1: Math.max(q.c1, m.c1) };
      if (n.r0 !== q.r0 || n.c0 !== q.c0 || n.r1 !== q.r1 || n.c1 !== q.c1) { q = n; again = true; }
    }
  }
  return q;
}

const EDGE = 26, MAX_STEP = 16;

export function TouchHandles(p: Props) {
  const live = useRef(p); live.current = p;
  const probe = useRef<HTMLDivElement>(null), hS = useRef<HTMLDivElement>(null), hE = useRef<HTMLDivElement>(null), hR = useRef<HTMLDivElement>(null);
  const lastTap = useRef({ t: 0, el: null as Element | null, dot: false });
  const stop = useRef<(() => void) | null>(null);
  const colTh = (g: Element, c: number) => g.querySelector<HTMLElement>(`:scope > table > thead > tr > th:nth-child(${c + 2})`);
  const rowTh = (g: Element, r: number) => g.querySelector<HTMLElement>(`:scope > table > tbody > tr[data-r="${r}"] > th`);

  /** vùng nhìn thấy của phần cuộn (đã trừ tiêu đề và ngăn cố định) */
  const bounds = () => {
    const g = live.current.grid.current!, sc = g.parentElement!, b = sc.getBoundingClientRect(), fr = live.current.freeze;
    const k = g.querySelector('th.corner')?.getBoundingClientRect();
    const x0 = Math.max(b.left, k?.right ?? 0), y0 = Math.max(b.top, k?.bottom ?? 0);
    const fc = fr.c > 0 ? colTh(g, fr.c - 1)?.getBoundingClientRect().right : undefined, fy = fr.r > 0 ? rowTh(g, fr.r - 1)?.getBoundingClientRect().bottom : undefined;
    return { sc, x0, y0, fx: Math.max(x0, fc ?? x0), fy: Math.max(y0, fy ?? y0), x1: b.left + sc.clientWidth, y1: b.top + sc.clientHeight };
  };

  const place = () => {
    const { rect: q, mode, freeze: fr, merges, isHiddenRow } = live.current, g = live.current.grid.current;
    if (!g || !probe.current || !hS.current || !hE.current) return;
    const o = probe.current.getBoundingClientRect(), k = o.width / 100;
    if (!k) return;
    const B = bounds();
    let r0 = q.r0, r1 = q.r1;
    while (r0 < r1 && isHiddenRow(r0)) r0++;
    while (r1 > r0 && isHiddenRow(r1)) r1--;
    const put = (h: HTMLElement, end: boolean) => {
      const r = end ? r1 : r0, c = end ? q.c1 : q.c0;
      const m = mode === 'cell' ? merges?.find((t) => r >= t.r0 && r <= t.r1 && c >= t.c0 && c <= t.c1) : undefined;
      const el = mode === 'col' ? colTh(g, c) : mode === 'row' ? rowTh(g, r) : g.querySelector<HTMLElement>(`:scope > table > tbody > tr > td[data-a="${m ? addr(m.r0, m.c0) : addr(r, c)}"]`);
      const b = el?.getBoundingClientRect();
      if (!b) { h.style.display = 'none'; return; }
      const x = mode === 'row' ? b.right + 11 : end ? b.right : b.left, y = mode === 'col' ? b.bottom + 11 : end ? b.bottom : b.top;
      const lx = c < fr.c ? B.x0 : B.fx, ly = r < fr.r ? B.y0 : B.fy;
      const seen = (mode === 'row' || (x >= lx - 2 && x <= B.x1 + 2)) && (mode === 'col' || (y >= ly - 2 && y <= B.y1 + 2));
      h.style.display = seen ? 'block' : 'none';
      h.style.left = (x - o.left) / k + 'px'; h.style.top = (y - o.top) / k + 'px';
      h.style.transform = `scale(${1 / k})`; // cỡ chấm không đổi theo mức thu phóng của trang tính
      const z = hR.current; if (!end || !z) return;
      z.style.display = seen ? 'block' : 'none'; z.style.transform = h.style.transform;
      z.style.left = ((mode === 'row' ? (b.left + b.right) / 2 : b.right) - o.left) / k + 'px'; z.style.top = ((mode === 'col' ? (b.top + b.bottom) / 2 : b.bottom) - o.top) / k + 'px';
    };
    put(hS.current, false); put(hE.current, true);
  };
  useLayoutEffect(place);
  useEffect(() => {
    const g = live.current.grid.current, sc = g?.parentElement; if (!g || !sc) return;
    let raf = 0, tm = 0;
    // cuộn: hàng mới vẽ sau sự kiện cuộn một nhịp → đặt lại lần nữa khi đã vẽ xong
    const on = () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; place(); }); clearTimeout(tm); tm = window.setTimeout(place, 120); };
    // nghe mousedown (không nghe click): chấm hiện ra ngay dưới ngón thì click rơi vào khung lưới chứ không vào ô
    const clk = (e: MouseEvent) => { if (e.isTrusted && e.target instanceof Element && !e.target.closest('.tsel-h')) tapped(e.target, e.clientX, e.clientY, false); };
    g.addEventListener('mousedown', clk); sc.addEventListener('scroll', on, { passive: true }); window.addEventListener('resize', on);
    const ro = new ResizeObserver(on); ro.observe(g); ro.observe(sc);
    return () => { g.removeEventListener('mousedown', clk); sc.removeEventListener('scroll', on); window.removeEventListener('resize', on); ro.disconnect(); cancelAnimationFrame(raf); clearTimeout(tm); stop.current?.(); };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  /** ô/cột/hàng tại điểm (x, y) của màn hình */
  const hit = (x: number, y: number): P2 | null => {
    const g = live.current.grid.current; if (!g) return null;
    for (const e of document.elementsFromPoint(x, y)) {
      if (live.current.mode === 'cell') { const td = e.closest<HTMLElement>('td[data-a]'); if (td && g.contains(td)) return parseAddr(td.dataset.a!) as P2; }
      else { const th = e.closest<HTMLTableCellElement>('th'); if (th && g.contains(th) && !th.classList.contains('corner')) return live.current.mode === 'col' ? [0, th.cellIndex - 1] : [Number(th.parentElement!.dataset.r), 0]; }
    }
    return null;
  };

  /** thả ngón: ô cuối còn bị mép lưới che một phần thì cuộn cho hiện trọn, chấm tròn không bị khuất */
  const showCell = ([r, c]: P2) => {
    const g = live.current.grid.current; if (!g) return;
    const b = g.querySelector(`:scope > table > tbody > tr > td[data-a="${addr(r, c)}"]`)?.getBoundingClientRect(); if (!b) return;
    const B = bounds(), fr = live.current.freeze;
    if (r >= fr.r) B.sc.scrollTop += b.bottom > B.y1 - 8 ? Math.min(b.bottom - B.y1 + 8, Math.max(0, b.top - B.fy)) : b.top < B.fy ? b.top - B.fy : 0;
    if (c >= fr.c) B.sc.scrollLeft += b.right > B.x1 - 8 ? Math.min(b.right - B.x1 + 8, Math.max(0, b.left - B.fx)) : b.left < B.fx ? b.left - B.fx : 0;
  };

  const down = (end: boolean) => (e: RPointer<HTMLDivElement>) => {
    if (!e.isPrimary || e.button !== 0) return;
    e.preventDefault(); e.stopPropagation(); stop.current?.();
    const h = e.currentTarget, id = e.pointerId, q0 = live.current.rect, mode = live.current.mode;
    const fixed: P2 = end ? [q0.r0, q0.c0] : [q0.r1, q0.c1];
    const c0 = h.getBoundingClientRect(), sx = e.clientX, sy = e.clientY;
    // điểm dò = góc vùng chọn (lùi vào trong 3 px) dời đúng quãng ngón tay đã đi, nên đặt ngón lệch chấm vẫn chính xác
    const ox = c0.left + (mode === 'row' ? 0 : end ? -3 : 3) - sx, oy = c0.top + (mode === 'col' ? 0 : end ? -3 : 3) - sy;
    let x = sx, y = sy, moved = false, raf = 0, last = '', at: P2 | null = null;
    h.setPointerCapture(id);
    const update = () => {
      const B = bounds(), k0 = live.current.grid.current!.querySelector('th.corner')!.getBoundingClientRect();
      const px = mode === 'row' ? k0.left + k0.width / 2 : x + ox, py = mode === 'col' ? k0.top + k0.height / 2 : y + oy;
      // đã cuộn tới đầu trang thì cho dò cả ngăn cố định; chưa thì giữ trong phần cuộn
      const lx = B.sc.scrollLeft > 0 && px > B.fx - EDGE ? B.fx : B.x0, ly = B.sc.scrollTop > 0 && py > B.fy - EDGE ? B.fy : B.y0;
      const k = hit(mode === 'row' ? px : Math.min(B.x1 - 2, Math.max(lx + 2, px)), mode === 'col' ? py : Math.min(B.y1 - 2, Math.max(ly + 2, py)));
      if (!k || k.some(Number.isNaN)) return;
      at = k;
      const to: P2 = mode === 'col' ? [end ? q0.r1 : q0.r0, k[1]] : mode === 'row' ? [k[0], end ? q0.c1 : q0.c0] : k;
      const r = growMerges({ r0: Math.min(fixed[0], to[0]), r1: Math.max(fixed[0], to[0]), c0: Math.min(fixed[1], to[1]), c1: Math.max(fixed[1], to[1]) }, mode === 'cell' ? live.current.merges : undefined);
      const key = [r.r0, r.c0, r.r1, r.c1].join();
      if (key !== last) { last = key; live.current.onDrag(r, fixed, to); }
    };
    const sp = (d: number) => Math.min(MAX_STEP, Math.ceil(d / 3));
    const tick = () => {
      raf = 0; const B = bounds();
      const dx = mode === 'row' ? 0 : x > B.x1 - EDGE ? sp(x - B.x1 + EDGE) : x < B.fx + EDGE && x < sx ? -sp(B.fx + EDGE - x) : 0;
      const dy = mode === 'col' ? 0 : y > B.y1 - EDGE ? sp(y - B.y1 + EDGE) : y < B.fy + EDGE && y < sy ? -sp(B.fy + EDGE - y) : 0;
      if (!dx && !dy) return;
      const a = B.sc.scrollLeft, b = B.sc.scrollTop;
      B.sc.scrollLeft += dx; B.sc.scrollTop += dy;
      if (B.sc.scrollLeft !== a || B.sc.scrollTop !== b) update();
      raf = requestAnimationFrame(tick);
    };
    const mv = (ev: PointerEvent) => {
      if (ev.pointerId !== id) return;
      x = ev.clientX; y = ev.clientY;
      if (!moved && Math.hypot(x - sx, y - sy) < 6) return;
      moved = true; update(); if (!raf) raf = requestAnimationFrame(tick);
    };
    const done = () => { cancelAnimationFrame(raf); h.removeEventListener('pointermove', mv); h.removeEventListener('pointerup', up); h.removeEventListener('pointercancel', done); stop.current = null; };
    const up = (ev: PointerEvent) => { if (ev.pointerId !== id) return; done(); if (!moved) passTap(sx, sy); else if (mode === 'cell' && at) requestAnimationFrame(() => showCell(at!)); };
    stop.current = done;
    h.addEventListener('pointermove', mv); h.addEventListener('pointerup', up); h.addEventListener('pointercancel', done);
  };

  /** vạch kép trên tiêu đề: kéo đổi độ rộng cột/chiều cao hàng (mọi cột/hàng đang chọn), chạm hai lần = tự vừa – chuyển cho dải kéo sẵn có của tiêu đề */
  const sizeDown = (e: RPointer<HTMLDivElement>) => {
    if (!e.isPrimary || e.button !== 0) return;
    e.preventDefault(); e.stopPropagation(); stop.current?.();
    const g = live.current.grid.current!, q = live.current.rect, col = live.current.mode === 'col', h = e.currentTarget, id = e.pointerId, sx = e.clientX, sy = e.clientY;
    let r1 = q.r1; while (r1 > q.r0 && live.current.isHiddenRow(r1)) r1--;
    const bar = (col ? colTh(g, q.c1) : rowTh(g, r1))?.querySelector(col ? '.col-rsz' : '.row-rsz'); if (!bar) return;
    const ms = (t: EventTarget, type: string, x: number, y: number) => t.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, view: window, clientX: x, clientY: y, button: 0, buttons: type === 'mouseup' ? 0 : 1 }));
    let on = false;
    h.setPointerCapture(id);
    const mv = (ev: PointerEvent) => {
      if (ev.pointerId !== id || (!on && Math.hypot(ev.clientX - sx, ev.clientY - sy) < 5)) return;
      if (!on) { on = true; ms(bar, 'mousedown', sx, sy); }
      ms(window, 'mousemove', ev.clientX, ev.clientY); place();
    };
    const done = () => { h.removeEventListener('pointermove', mv); h.removeEventListener('pointerup', up); h.removeEventListener('pointercancel', cancel); stop.current = null; };
    const cancel = () => { done(); if (on) ms(window, 'mouseup', sx, sy); };
    const up = (ev: PointerEvent) => {
      if (ev.pointerId !== id) return;
      done();
      if (on) { ms(window, 'mouseup', ev.clientX, ev.clientY); return; }
      const now = Date.now(), l = lastTap.current;
      if (now - l.t < 400 && l.el === h) { lastTap.current = { t: 0, el: null, dot: false }; ms(bar, 'dblclick', sx, sy); } else lastTap.current = { t: now, el: h, dot: false };
    };
    stop.current = cancel;
    h.addEventListener('pointermove', mv); h.addEventListener('pointerup', up); h.addEventListener('pointercancel', cancel);
  };

  /** chạm nhẹ lên chấm (không kéo): coi như chạm vào ô nằm dưới – chạm hai lần vẫn vào sửa ô */
  const under = (x: number, y: number) => document.elementsFromPoint(x, y).find((k) => !k.closest('.tsel-h')) ?? null;
  const fire = (el: Element, type: string, x: number, y: number) => el.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, view: window, clientX: x, clientY: y, button: type === 'contextmenu' ? 2 : 0 }));
  /** hai lần chạm liền nhau vào cùng ô mà có lần rơi vào chấm: trình duyệt không tự sinh dblclick → phát thay */
  const tapped = (el: Element, x: number, y: number, dot: boolean) => {
    const now = Date.now(), cell = el.closest('td, th'), l = lastTap.current;
    if (cell && now - l.t < 400 && cell === l.el && (dot || l.dot)) { lastTap.current = { t: 0, el: null, dot: false }; fire(el, 'dblclick', x, y); } else lastTap.current = { t: now, el: cell, dot };
  };
  const passTap = (x: number, y: number) => {
    const el = under(x, y); if (!el) return;
    fire(el, 'mousedown', x, y); fire(el, 'mouseup', x, y); fire(el, 'click', x, y);
    tapped(el, x, y, true);
  };
  const h = (end: boolean) => (
    <div ref={end ? hE : hS} className={`tsel-h ${end ? 'e' : 's'} m-${p.mode}`} aria-hidden onPointerDown={down(end)}
      // giữ ô nhập công thức không mất tiêu điểm khi chạm vào chấm
      onMouseDown={(e) => { e.preventDefault(); e.stopPropagation(); }}
      onContextMenu={(e) => { e.preventDefault(); e.stopPropagation(); stop.current?.(); const el = under(e.clientX, e.clientY); if (el) fire(el, 'contextmenu', e.clientX, e.clientY); }}><i /></div>
  );
  return <><div ref={probe} className="tsel-probe" aria-hidden />{h(false)}{h(true)}
    {p.mode !== 'cell' && <div ref={hR} className={`tsel-h rsz m-${p.mode}`} aria-hidden onPointerDown={sizeDown} onMouseDown={(e) => { e.preventDefault(); e.stopPropagation(); }}><i /></div>}</>;
}
