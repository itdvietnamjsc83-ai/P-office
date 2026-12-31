/* Sửa hình vẽ của Writer theo ngữ cảnh hình (31/12/2026): thêm/bỏ chữ trong hình, trong suốt, tô chuyển màu, màu và vị trí chữ. */
import type { GradFill } from '../sheet/model';
import type { Fill } from '../slide/dml';
import { parseColor, withAlpha } from '../../shell/color-alpha';
import { gradToFill, transparency } from '../slide/shape-style';
export { fillToGrad, gradPresets, gradToFill, mix, transparency } from '../slide/shape-style';
import { spanBlocks, type WS } from './wshape';

export function setTransparency(ws: WS, pct: number) {
  const a = 1 - pct / 100, f = ws.fill;
  if (f?.kind === 'solid') ws.fill = { ...f, c: withAlpha(f.c, a) };
  else if (f?.kind === 'grad') ws.fill = { ...f, stops: f.stops.map(([p, c]) => [p, withAlpha(c, a)]) };
}
/** đổi màu tô, giữ độ trong suốt đang có; c rỗng = không tô */
export function setFillColor(ws: WS, c: string) {
  const t = transparency(ws.fill);
  ws.fill = c ? { kind: 'solid', c: withAlpha(c, 1 - t / 100) } : { kind: 'none' };
}
export const fillColorOf = (ws: WS): string => (ws.fill?.kind === 'solid' ? withAlpha(ws.fill.c, 1) : ws.fill?.kind === 'grad' ? withAlpha(ws.fill.stops[ws.fill.stops.length - 1][1], 1) : '');
export function setGrad(ws: WS, g: GradFill) { const t = transparency(ws.fill); ws.fill = gradToFill(g); if (t) setTransparency(ws, t); }
export const isLineShape = (ws: WS) => ws.prst === 'line' || !!ws.prst?.includes('Connector') || !!ws.nf;
export const txOf = (el: HTMLElement) => el.querySelector<HTMLElement>(':scope > .wsh-tx');
/** màu chữ mặc định trong hình: trắng trên nền đậm, đen trên nền nhạt hoặc không nền */
export function textColorFor(ws: WS): string {
  const c = fillColorOf(ws); if (!c || transparency(ws.fill) > 60) return '#000000';
  const p = parseColor(c); return (p.r * 0.299 + p.g * 0.587 + p.b * 0.114) < 150 ? '#FFFFFF' : '#000000';
}
const VA: Record<string, string> = { ctr: 'center', b: 'flex-end' };
/** hình chưa có chữ → thêm vùng chữ ở giữa hình; trả về vùng chữ (đường thẳng thì không có) */
export function addText(el: HTMLElement): HTMLElement | null {
  const had = txOf(el); if (had) return had;
  let ws: WS; try { ws = JSON.parse(el.dataset.ws ?? ''); } catch { return null; }
  if (ws.k !== 'sp' || isLineShape(ws)) return null;
  ws.tx = { l: 9.6, t: 4.8, r: 9.6, b: 4.8, va: 'ctr' };
  el.dataset.ws = JSON.stringify(ws); el.classList.add('wsh-text');
  const t = document.createElement('span');
  t.className = 'wsh-tx'; t.contentEditable = 'true'; t.dataset.i = '0';
  t.style.cssText = 'left:0;top:0;width:100%;height:100%;padding:4.8px 9.6px;justify-content:center';
  t.innerHTML = spanBlocks(`<p style="text-align:center;color:${textColorFor(ws)}"><br></p>`);
  el.appendChild(t);
  return t;
}
export function removeText(el: HTMLElement) {
  el.querySelectorAll(':scope > .wsh-tx').forEach((t) => t.remove());
  el.classList.remove('wsh-text');
  try { const ws = JSON.parse(el.dataset.ws ?? ''); delete ws.tx; el.dataset.ws = JSON.stringify(ws); } catch { /* hình không có mô tả */ }
}
export function setVAlign(el: HTMLElement, va: 't' | 'ctr' | 'b') {
  const t = txOf(el); if (!t) return;
  const ws: WS = JSON.parse(el.dataset.ws!); ws.tx = { ...(ws.tx ?? { l: 9.6, t: 4.8, r: 9.6, b: 4.8 }) };
  if (va === 't') delete ws.tx.va; else ws.tx.va = va;
  el.dataset.ws = JSON.stringify(ws); t.style.justifyContent = VA[va] ?? 'flex-start';
}
export const setHAlign = (el: HTMLElement, a: string) => txOf(el)?.querySelectorAll<HTMLElement>('[data-b="p"], [data-b^="h"], [data-b="li"]').forEach((p) => { p.style.textAlign = a; });
/** màu cho toàn bộ chữ trong hình */
export function setTextColor(el: HTMLElement, c: string) {
  const t = txOf(el); if (!t) return;
  t.querySelectorAll<HTMLElement>('[style*="color"], font[color]').forEach((x) => { x.style.color = ''; x.removeAttribute('color'); if (!x.getAttribute('style')) x.removeAttribute('style'); });
  t.querySelectorAll<HTMLElement>('[data-b="p"], [data-b^="h"], [data-b="li"]').forEach((p) => { p.style.color = c; });
}
const NAMES: Record<string, string> = { rect: 'Hình chữ nhật', roundRect: 'Hình chữ nhật bo góc', ellipse: 'Hình elip', triangle: 'Hình tam giác', line: 'Đường thẳng' };
export const shapeTitle = (el: HTMLElement, ws: WS) => (ws.k === 'grp' ? 'Nhóm hình' : isLineShape(ws) ? 'Đường thẳng' : txOf(el) && ws.prst === 'rect' && (ws.fill?.kind === 'none' || fillColorOf(ws) === '#FFFFFF') ? 'Hộp văn bản' : NAMES[ws.prst ?? ''] ?? 'Hình vẽ');
/** điểm bấm có trúng chữ đã gõ trong hình không (vùng trống của hình thì tính là bấm vào hình) */
export function hitsText(tx: HTMLElement, x: number, y: number): boolean {
  const w = document.createTreeWalker(tx, NodeFilter.SHOW_TEXT), r = document.createRange();
  for (let n = w.nextNode(); n; n = w.nextNode()) { if (!n.nodeValue?.trim()) continue; r.selectNodeContents(n); for (const b of Array.from(r.getClientRects())) if (x >= b.left - 2 && x <= b.right + 2 && y >= b.top && y <= b.bottom) return true; }
  return false;
}
