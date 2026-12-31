/* Vẽ hình bằng chuột dùng chung cho Writer, Sheet, Slide: chọn hình trong bảng Hình khối thì con trỏ thành dấu cộng, kéo trên tài liệu để vẽ đúng cỡ,
   bấm một cái thì đặt hình cỡ có sẵn, Enter thì đặt ngay chỗ con trỏ hoặc ô đang chọn, giữ Shift để vẽ đều cạnh hoặc đường thẳng góc. Esc để thôi. Đường cong, hình tự do: bấm từng điểm, bấm đúp để xong; Nét vẽ tay: kéo. */
import { isDrawnLine, usedShape, type LibShape } from '../apps/slide/shape-lib';
import { prstPath } from '../apps/slide/dml';

export interface Drawn {
  /** khung hình theo màn hình (px); w = h = 0 khi chỉ bấm một cái */ x: number; y: number; w: number; h: number; /** chỗ bắt đầu bấm */ sx: number; sy: number; click?: boolean; /** Enter: đặt ở chỗ con trỏ, ô đang chọn */ home?: boolean;
  /** đường kẻ kéo ngược chiều */ flipH?: boolean; flipV?: boolean; /** đường tự vẽ trong ô 1000 × 1000 và khép kín hay không */ path?: string; closed?: boolean;
}
type Pt = [number, number];
const NS = 'http://www.w3.org/2000/svg', n1 = (v: number) => Math.round(v * 10) / 10;
/** đường cong mượt đi qua các điểm */
function smooth(p: Pt[], close: boolean): string {
  const at = (i: number): Pt => (close ? p[(i + p.length) % p.length] : p[Math.max(0, Math.min(p.length - 1, i))]); let d = `M${n1(p[0][0])},${n1(p[0][1])}`;
  for (let i = 0; i < p.length - (close ? 0 : 1); i++) { const a = at(i - 1), b = at(i), c = at(i + 1), e = at(i + 2); d += ` C${n1(b[0] + (c[0] - a[0]) / 6)},${n1(b[1] + (c[1] - a[1]) / 6)},${n1(c[0] - (e[0] - b[0]) / 6)},${n1(c[1] - (e[1] - b[1]) / 6)},${n1(c[0])},${n1(c[1])}`; }
  return d + (close ? ' Z' : '');
}
const straight = (p: Pt[], close: boolean) => 'M' + p.map(([x, y]) => `${n1(x)},${n1(y)}`).join(' L') + (close ? ' Z' : '');
/** bỏ bớt điểm nằm gần như thẳng hàng của nét vẽ tay */
function thin(p: Pt[], tol: number): Pt[] {
  if (p.length < 3) return p; const [a, b] = [p[0], p[p.length - 1]], L = Math.hypot(b[0] - a[0], b[1] - a[1]) || 1; let k = 0, far = 0;
  for (let i = 1; i < p.length - 1; i++) { const d = Math.hypot(b[0] - a[0], b[1] - a[1]) < 1 ? Math.hypot(p[i][0] - a[0], p[i][1] - a[1]) : Math.abs((b[0] - a[0]) * (a[1] - p[i][1]) - (a[0] - p[i][0]) * (b[1] - a[1])) / L; if (d > far) { far = d; k = i; } }
  return far <= tol ? [a, b] : [...thin(p.slice(0, k + 1), tol).slice(0, -1), ...thin(p.slice(k), tol)];
}
let stop: (() => void) | null = null;
export const drawingShape = () => !!stop;
/** thôi vẽ (đổi tệp, đổi thẻ) */
export const cancelDraw = () => stop?.();
/** cảm ứng: đặt hình ngay, không phải kéo */
export const drawByMouse = () => !document.documentElement.dataset.ff || document.documentElement.dataset.ff === 'desktop';
/** area: vùng được vẽ (chỗ khác bấm vào thì thôi vẽ); trả null khi thôi */
export function drawShape(area: () => HTMLElement | null, it: LibShape): Promise<Drawn | null> {
  stop?.(); usedShape(it);
  return new Promise((ok) => {
    const root = document.documentElement, svg = document.createElementNS(NS, 'svg'), path = document.createElementNS(NS, 'path'), line = isDrawnLine(it);
    svg.setAttribute('class', 'draw-ghost'); path.setAttribute('fill', 'none'); path.setAttribute('stroke', '#2563eb'); path.setAttribute('stroke-width', '1.5'); path.setAttribute('stroke-linejoin', 'round'); svg.append(path); document.body.append(svg); root.classList.add('shape-draw');
    let st: Pt | null = null, pts: Pt[] = [], pen = false;
    const EV = ['pointerdown', 'pointermove', 'pointerup', 'pointercancel', 'pointerover', 'mousedown', 'mousemove', 'mouseover', 'mouseup', 'click', 'dblclick', 'contextmenu', 'touchstart', 'touchmove', 'touchend', 'keydown'] as const;
    const end = (r: Drawn | null) => { EV.forEach((k) => window.removeEventListener(k, on, true)); window.removeEventListener('blur', off); svg.remove(); root.classList.remove('shape-draw'); stop = null; ok(r); };
    const off = () => { if (!st && !pts.length) end(null); };
    const inside = (e: Event) => { const a = area(), t = e.target as Element | null; if (!a || !t) return false; if (!a.contains(t)) return false; const r = a.getBoundingClientRect(), m = e as MouseEvent; return m.clientX === undefined || (m.clientX - r.left < a.clientWidth + 1 && m.clientY - r.top < a.clientHeight + 1); };
    const box = (e: MouseEvent): Drawn => {
      let dx = e.clientX - st![0], dy = e.clientY - st![1];
      if (e.shiftKey) { if (line) { if (Math.abs(dx) > 2 * Math.abs(dy)) dy = 0; else if (Math.abs(dy) > 2 * Math.abs(dx)) dx = 0; else { const m = Math.max(Math.abs(dx), Math.abs(dy)); dx = Math.sign(dx) * m; dy = Math.sign(dy) * m; } } else { const k = Math.max(Math.abs(dx) / (it.w || 1), Math.abs(dy) / (it.h || 1)); dx = (Math.sign(dx) || 1) * k * it.w; dy = (Math.sign(dy) || 1) * k * it.h; } }
      return { x: Math.min(st![0], st![0] + dx), y: Math.min(st![1], st![1] + dy), w: Math.abs(dx), h: Math.abs(dy), sx: st![0], sy: st![1], ...(line && dx < 0 ? { flipH: true } : {}), ...(line && dy < 0 ? { flipV: true } : {}) };
    };
    const finish = () => {
      let p = pts; if (pen) p = thin(p, 1.2); if (p.length > 1 && Math.hypot(p[0][0] - p[p.length - 1][0], p[0][1] - p[p.length - 1][1]) < 0.5) p = p.slice(0, -1);
      const a = pts[0], z = pts[pts.length - 1], closed = p.length > 2 && Math.hypot(a[0] - z[0], a[1] - z[1]) < 9; if (closed && Math.hypot(p[p.length - 1][0] - a[0], p[p.length - 1][1] - a[1]) < 9) p = p.slice(0, -1);
      if (p.length < 2) return end(null);
      const X = p.map((q) => q[0]), Y = p.map((q) => q[1]), x = Math.min(...X), y = Math.min(...Y), w = Math.max(1, Math.max(...X) - x), h = Math.max(1, Math.max(...Y) - y), u = p.map(([a1, b1]): Pt => [((a1 - x) / w) * 1000, ((b1 - y) / h) * 1000]);
      end({ x, y, w, h, sx: a[0], sy: a[1], closed, path: it.free === 'poly' ? straight(u, closed) : smooth(u, closed) });
    };
    const ghost = (cur?: Pt) => { const p = cur ? [...pts, cur] : pts; if (p.length) path.setAttribute('d', it.free === 'curve' ? smooth(p, false) : straight(p, false)); };
    const on = (ev: Event) => {
      if (ev.type === 'keydown') { const k = (ev as KeyboardEvent).key; if (/^(Shift|Control|Alt|Meta)/.test(k) || (ev as KeyboardEvent).repeat) return; const go = k === 'Enter' && !st; if (k === 'Escape' || go) { ev.preventDefault(); ev.stopPropagation(); } if (go && pts.length > 1) finish(); else end(go && !it.free ? { x: 0, y: 0, w: 0, h: 0, sx: 0, sy: 0, click: true, home: true } : null); return; }
      const e = ev as PointerEvent, busy = !!st || !!pts.length;
      if (/^touch/.test(e.type)) { if (busy || inside(e)) { if (e.cancelable) e.preventDefault(); e.stopPropagation(); } return; }
      if (!busy && !inside(e)) { if (e.type === 'pointerdown') end(null); return; } // bấm nút khác trên màn hình: thôi vẽ, nút vẫn chạy
      ev.preventDefault(); ev.stopPropagation(); const at: Pt = [e.clientX, e.clientY];
      if (e.type === 'pointercancel') return end(null);
      if (e.type === 'contextmenu') { if (pts.length > 1) finish(); else end(null); return; }
      if (it.free) {
        if (e.type === 'pointerdown' && e.button === 0) { if (it.free === 'pen') { pts = [at]; pen = true; return; } const l = pts[pts.length - 1], a = pts[0]; if (l && Math.hypot(l[0] - at[0], l[1] - at[1]) < 3) { finish(); return swallow(); } if (pts.length > 2 && Math.hypot(a[0] - at[0], a[1] - at[1]) < 8) { pts.push([a[0], a[1]]); finish(); return swallow(); } pts.push(at); ghost(); }
        else if (e.type === 'pointermove') { if (pen || (it.free === 'poly' && e.buttons === 1 && pts.length)) { const l = pts[pts.length - 1]; if (Math.hypot(l[0] - at[0], l[1] - at[1]) > (pen ? 1.5 : 6)) pts.push(at); ghost(); } else if (pts.length) ghost(at); }
        else if (e.type === 'pointerup' && pen) { finish(); swallow(); }
        return;
      }
      if (e.type === 'pointerdown' && e.button === 0) { st = at; return; }
      if (e.type === 'pointermove' && st) {
        const b = box(e); if (b.w < 3 && b.h < 3) return; const fx = b.flipH ? -1 : 1, fy = b.flipV ? -1 : 1, g = prstPath(it.prst, b.w, b.h, it.adj);
        path.setAttribute('d', g.d + (g.inner ? ' ' + g.inner : '')); path.setAttribute('transform', `translate(${b.x + (b.flipH ? b.w : 0)} ${b.y + (b.flipV ? b.h : 0)}) scale(${fx} ${fy})`); return;
      }
      if (e.type === 'pointerup' && st) { const b = box(e); end(b.w < 4 && b.h < 4 ? { x: st[0], y: st[1], w: 0, h: 0, sx: st[0], sy: st[1], click: true } : b); swallow(); }
    };
    // lần bấm chuột vừa vẽ xong không được rơi xuống tài liệu (đặt con trỏ, chọn ô khác)
    const swallow = () => { const s = (e: Event) => { e.preventDefault(); e.stopPropagation(); }, K = ['mousedown', 'mouseup', 'click', 'dblclick'] as const; K.forEach((k) => window.addEventListener(k, s, true)); setTimeout(() => K.forEach((k) => window.removeEventListener(k, s, true)), 0); };
    stop = () => end(null);
    // phím nghe ngay (Enter gõ liền sau khi chọn hình vẫn đặt được); chuột thì chờ hết lượt bấm đang chọn hình trong bảng
    window.addEventListener('keydown', on, { capture: true });
    setTimeout(() => { if (stop) { EV.forEach((k) => window.addEventListener(k, on, { capture: true, passive: false })); window.addEventListener('blur', off); } }, 0);
  });
}
