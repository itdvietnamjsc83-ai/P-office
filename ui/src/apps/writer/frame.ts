/* Khung cho kiểu đoạn (w:framePr): đoạn dùng kiểu nằm trong một khung có bề rộng, chiều cao, vị trí riêng, chữ bên ngoài chạy quanh.
   Hiện bằng khối nổi (float) ngay tại đoạn neo; vị trí dọc tính từ lề hay mép trang đặt sau khi chia trang (placeFrames). */
export type FrameRefH = 'text' | 'margin' | 'page';
export type StyleFrame = {
  /** chữ chạy quanh khung; false = khung đứng riêng một dải */
  wrap: boolean;
  /** cm; bỏ trống = tự động */
  w?: number; h?: number; exact?: boolean;
  x: number | 'left' | 'center' | 'right'; hRef: FrameRefH;
  y: number | 'top' | 'center' | 'bottom'; vRef: FrameRefH;
  /** cách chữ (cm) */
  dx?: number; dy?: number;
  lock?: boolean;
};
export const DEF_FRAME: StyleFrame = { wrap: true, w: 5, x: 'left', hRef: 'text', y: 0, vRef: 'text', dx: 0.32 };
const c = (v: number) => `${Math.round(v * 1000) / 1000}cm`;

/** Khai báo CSS của khung; lề trái, phải, trên của đoạn chuyển vào trong khung */
export function frameDecl(f: StyleFrame, p: { left?: number; right?: number; before?: number }, boxed: boolean): string[] {
  const w = f.w ? c(f.w) : '', pg = f.hRef === 'page', L = pg ? 'var(--fml,0px)' : '0px', Rr = pg ? 'var(--fmr,0px)' : '0px';
  const dx = c(f.dx ?? 0), top = f.vRef === 'text' ? c(typeof f.y === 'number' ? Math.max(0, f.y) : 0) : 'var(--fy,0px)', d: string[] = [];
  const left = typeof f.x === 'number' ? `calc(${c(f.x)} - ${L})` : f.x === 'left' ? `calc(0px - ${L})` : f.x === 'center' && w ? `calc((100% + ${L} + ${Rr} - ${w})/2 - ${L})` : '0px';
  // khung nằm lệch phải thì chữ chạy bên trái khung, và ngược lại
  const right = f.x === 'right' || (typeof f.x === 'number' && f.x - (pg ? 3 : 0) + (f.w ?? 0) / 2 > 8.5);
  d.push('box-sizing:content-box', 'position:relative', 'z-index:1', `width:${w || 'fit-content'}`, 'max-width:none', `margin-top:calc(${top} + ${p.before ?? 0}pt)`);
  if (f.wrap) {
    d.push(`float:${right ? 'right' : 'left'}`, `margin-bottom:${c(f.dy ?? 0)}`);
    if (right) d.push(`margin-right:${f.x === 'right' ? `calc(0px - ${Rr})` : `calc(100% - ${w || '0px'} - (${left}))`}`, `margin-left:${dx}`);
    else d.push(`margin-left:${left}`, `margin-right:${dx}`);
  } else if (f.x === 'right' || (f.x === 'center' && !w)) d.push('margin-left:auto', `margin-right:${f.x === 'right' ? `calc(0px - ${Rr})` : 'auto'}`);
  else d.push(`margin-left:${left}`, 'margin-right:0');
  if (f.h) d.push(f.exact ? `height:${c(f.h)}` : `min-height:${c(f.h)}`, ...(f.exact ? ['overflow:hidden'] : []));
  if (p.left) d.push(`padding-left:calc(${c(p.left)} + ${boxed ? '4pt' : '0pt'})`);
  if (p.right) d.push(`padding-right:calc(${c(p.right)} + ${boxed ? '4pt' : '0pt'})`);
  return d;
}

/** Đặt vị trí dọc của các khung tính từ lề hoặc mép trang (sau khi chia trang). Trả về true khi có khung đổi chỗ → cần chia trang lại */
export function placeFrames(ed: HTMLElement, frames: { sel: string; f: StyleFrame }[], g: { zoom: number; at: (y: number) => number; pg: (k: number) => { top: number; h: number; t: number; b: number; ml: number; mr: number } }): boolean {
  let moved = false;
  ed.querySelectorAll<HTMLElement>('[data-fry]').forEach((e) => { if (!frames.some((x) => e.matches(x.sel))) { e.style.removeProperty('--fy'); e.style.removeProperty('--fml'); e.style.removeProperty('--fmr'); delete e.dataset.fry; moved = true; } });
  const er = frames.length ? ed.getBoundingClientRect() : null;
  for (const { sel, f } of frames) {
    if (f.vRef === 'text' && f.hRef !== 'page') continue;
    for (const el of ed.querySelectorAll<HTMLElement>(sel)) {
      if (el.parentElement !== ed) continue;
      const r = el.getBoundingClientRect(), cur = parseFloat(el.style.getPropertyValue('--fy')) || 0;
      const y0 = (r.top - er!.top) / g.zoom - cur, P = g.pg(g.at(y0)), h = r.height / g.zoom; // y0: chỗ neo, tính từ đầu vùng chữ
      const mar = f.vRef === 'margin', a = P.top + (mar ? P.t : 0), H = mar ? P.h - P.t - P.b : P.h;
      const want = f.vRef === 'text' || el.previousElementSibling?.matches(sel) ? 0 : f.y === 'top' ? a : f.y === 'center' ? a + (H - h) / 2 : f.y === 'bottom' ? a + H - h : a + f.y * 37.7953;
      const fy = f.vRef === 'text' ? 0 : Math.max(0, Math.round((want - y0) * 10) / 10);
      const set = (k: string, v: number) => { if (Math.abs((parseFloat(el.style.getPropertyValue(k)) || 0) - v) > 0.3) { el.style.setProperty(k, v + 'px'); moved = true; } };
      el.dataset.fry = f.vRef === 'text' ? 'h' : 'v'; set('--fy', el.previousElementSibling?.matches(sel) ? 0 : fy); set('--fml', P.ml); set('--fmr', P.mr);
    }
  }
  return moved;
}

/* ---------- DOCX ---------- */
const tw = (v: number) => String(Math.round(v * 566.929));
export function frameAttrs(f: StyleFrame): Record<string, string> {
  const o: Record<string, string> = {};
  if (f.w) o.w = tw(f.w);
  if (f.h) { o.h = tw(f.h); o.hRule = f.exact ? 'exact' : 'atLeast'; }
  if (f.dx) o.hSpace = tw(f.dx); if (f.dy) o.vSpace = tw(f.dy);
  o.wrap = f.wrap ? 'around' : 'notBeside'; o.vAnchor = f.vRef; o.hAnchor = f.hRef;
  if (typeof f.x === 'number') o.x = String(Math.round(f.x * 566.929) || 1); else o.xAlign = f.x;
  if (typeof f.y === 'number') o.y = String(Math.round(f.y * 566.929) || 1); else o.yAlign = f.y;
  if (f.lock) o.anchorLock = '1';
  return o;
}
/** Đọc w:framePr của kiểu; chữ hoa đầu đoạn (dropCap) không phải khung */
export function readFrame(el: Element | null | undefined): StyleFrame | null {
  if (!el) return null;
  const a = (n: string) => el.getAttribute('w:' + n) ?? undefined, cm = (n: string) => { const v = a(n); return v === undefined || !Number.isFinite(+v) ? undefined : Math.round(+v / 5.66929) / 100; };
  if (a('dropCap') && a('dropCap') !== 'none') return null;
  const ref = (v?: string): FrameRefH => (v === 'text' || v === 'margin' ? v : 'page'), xa = a('xAlign'), ya = a('yAlign');
  const f: StyleFrame = { wrap: !/^(none|notBeside)$/.test(a('wrap') ?? 'around'), x: xa ? (xa === 'center' ? 'center' : /right|outside/.test(xa) ? 'right' : 'left') : cm('x') ?? 0, hRef: ref(a('hAnchor')),
    y: ya === 'top' || ya === 'center' || ya === 'bottom' ? ya : ya ? 0 : cm('y') ?? 0, vRef: ref(a('vAnchor')) };
  if (cm('w')) f.w = cm('w');
  if (cm('h') && a('hRule') !== 'auto') { f.h = cm('h'); if (a('hRule') === 'exact') f.exact = true; }
  if (cm('hSpace')) f.dx = cm('hSpace'); if (cm('vSpace')) f.dy = cm('vSpace');
  if (/^(1|true|on)$/.test(a('anchorLock') ?? '')) f.lock = true;
  return f;
}
