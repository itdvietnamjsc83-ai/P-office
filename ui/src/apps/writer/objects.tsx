import { useFollow } from './follow';
import { ModelKnob } from './model3d';
import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { rotMargin } from './rot-box';
import { Eye, EyeOff, ChevronUp, ChevronDown, X } from 'lucide-react';
import { Dialog } from '../../shell/ui';
import { WRAP_CARDS, WrapDemo, type WrapCard } from './wrap-demo';
import { smartOf } from '../slide/smart-art';
import { fitSmartText, flowSide, outlineOf, wshToGroup } from './wshape';

/* Đối tượng trong văn bản (ảnh, hình, biểu đồ, sơ đồ, hộp văn bản, nhóm) và các lệnh Sắp xếp như Word:
   Vị trí, Ngắt chữ, Đưa lên/xuống lớp, Ngăn Lựa chọn, Căn chỉnh, Nhóm, Xoay/Lật, Kích thước. */
export const OBJ_SEL = '.shape, .chart, img, .textbox, .obj-group';
export type Wrap = 'inline' | 'square' | 'tight' | 'through' | 'topBottom' | 'behind' | 'front';
export const WRAPS: { id: Wrap; label: string }[] = [
  { id: 'inline', label: 'Ảnh cùng dòng với chữ' },
  { id: 'square', label: 'Chữ bao quanh ảnh (hình vuông)' },
  { id: 'tight', label: 'Chữ bao khít theo ảnh' },
  { id: 'through', label: 'Chữ xuyên qua ảnh' },
  { id: 'topBottom', label: 'Chữ ở trên và dưới ảnh' },
  { id: 'behind', label: 'Ảnh nằm sau chữ' },
  { id: 'front', label: 'Ảnh nằm trước chữ (che chữ)' },
];
export const POSITIONS = ['Trên – trái', 'Trên – giữa', 'Trên – phải', 'Giữa – trái', 'Chính giữa', 'Giữa – phải', 'Dưới – trái', 'Dưới – giữa', 'Dưới – phải'];
export type Geo = {
  pitch: number; H: number; ml: number; mr: number; mt: number; mb: number; zoom: number;
  /** tài liệu nhiều khổ (W29): trang chứa y (tọa độ vùng chữ) và vùng chữ của trang k (x, y, W, H theo tọa độ vùng chữ, lề trang) */
  at?: (y: number) => number; pg?: (k: number) => { x: number; y: number; W: number; H: number; ml: number; mr: number; mt: number; mb: number };
};
/** vùng chữ của trang k theo tọa độ vùng chữ */
const areaOf = (g: Geo, k: number, W: number) => g.pg?.(k) ?? { x: 0, y: k * g.pitch, W, H: g.H, ml: g.ml, mr: g.mr, mt: g.mt, mb: g.mb };
const pageAt = (g: Geo, y: number) => Math.max(0, g.at ? g.at(y) : Math.floor(y / g.pitch));

export const objOf = (t: EventTarget | null): HTMLElement | null => {
  const el = (t as Element | null)?.closest?.(OBJ_SEL) as HTMLElement | null;
  if (!el || !el.closest('.ed')) return null;
  let top = el; for (let g = el.parentElement?.closest<HTMLElement>('.obj-group'); g; g = g.parentElement?.closest<HTMLElement>('.obj-group')) top = g; // chọn cả nhóm, kể cả nhóm nằm trong nhóm
  return top;
};
/** hình con nằm trong nhóm, sơ đồ */
export const isPart = (el: HTMLElement) => !!el.parentElement?.closest('.obj-group');
/** nhóm ngoài cùng chứa hình con; không phải hình con thì chính nó */
export const rootObj = (el: HTMLElement): HTMLElement => { let r = el; for (let g = el.parentElement?.closest<HTMLElement>('.obj-group'); g; g = g.parentElement?.closest<HTMLElement>('.obj-group')) r = g; return r; };
export const isGroupObj = (el: HTMLElement) => el.classList.contains('obj-group') || (el.classList.contains('wsh') && /^\{"k":"grp"/.test(el.dataset.ws ?? ''));
/** hình con tại điểm chạm trong nhóm, sơ đồ */
export function partAt(g: HTMLElement, x: number, y: number): HTMLElement | null {
  const hit = document.elementsFromPoint(x, y).map((e) => e.closest<HTMLElement>('.wsh, img')).find((e) => e && e !== g && g.contains(e)); return hit ?? null;
}
/** hình con vừa dời hay đổi cỡ ra ngoài khung nhóm: nới khung cho đủ, các hình khác đứng yên */
export function growGroup(g: HTMLElement) {
  if (+(g.dataset.rot ?? 0) || g.dataset.fh === '1' || g.dataset.fv === '1') return;
  const W = parseFloat(g.style.width) || g.offsetWidth, H = parseFloat(g.style.height) || g.offsetHeight, ks = Array.from(g.children) as HTMLElement[], n = (v: string) => parseFloat(v) || 0;
  const b = ks.map((k) => { const w = n(k.style.width) || k.offsetWidth, h = n(k.style.height) || k.offsetHeight, a = (+(k.dataset.rot ?? 0) * Math.PI) / 180, c = Math.abs(Math.cos(a)), d = Math.abs(Math.sin(a)), bw = w * c + h * d, bh = w * d + h * c, cx = n(k.style.left) + w / 2, cy = n(k.style.top) + h / 2; return [cx - bw / 2, cy - bh / 2, cx + bw / 2, cy + bh / 2]; });
  const x0 = Math.min(0, ...b.map((q) => q[0])), y0 = Math.min(0, ...b.map((q) => q[1])), x1 = Math.max(W, ...b.map((q) => q[2])), y1 = Math.max(H, ...b.map((q) => q[3])); if (x0 > -0.5 && y0 > -0.5 && x1 < W + 0.5 && y1 < H + 0.5) return;
  ks.forEach((k) => { k.style.left = n(k.style.left) - x0 + 'px'; k.style.top = n(k.style.top) - y0 + 'px'; });
  g.style.width = x1 - x0 + 'px'; g.style.height = y1 - y0 + 'px';
  if (isFloating(g) || isPart(g)) { g.style.left = n(g.style.left) + x0 + 'px'; g.style.top = n(g.style.top) + y0 + 'px'; }
}
/** chữ trong các hình con đang chọn: chọn một ô thì lệnh căn tác động chữ trong ô, như ô của bảng */
export const partBlocks = (els: HTMLElement[]): HTMLElement[] | null => (els.length && els.every(isPart) ? els.flatMap((o) => Array.from(o.querySelectorAll<HTMLElement>('.wsh-tx :is([data-b="p"], [data-b^="h"], [data-b="li"])'))) : null);
export const wrapOf = (el: HTMLElement): Wrap => (el.dataset.wrap as Wrap) || 'inline';
export const isFloating = (el: HTMLElement) => ['behind', 'front'].includes(wrapOf(el));
const edOf = (el: HTMLElement) => el.closest('.ed') as HTMLElement;

export function objName(el: HTMLElement, i: number) {
  if (el.dataset.name) return el.dataset.name;
  const wk = el.classList.contains('wsh') ? (() => { try { const w = JSON.parse(el.dataset.ws ?? ''); return w.k === 'grp' ? 'Nhóm' : el.querySelector(':scope > .wsh-tx') ? 'Hộp văn bản' : w.prst === 'line' || String(w.prst ?? '').includes('Connector') ? 'Đường thẳng' : 'Hình'; } catch { return 'Hình'; } })() : '';
  const kind = wk ? wk : el.classList.contains('chart') ? 'Biểu đồ' : el.hasAttribute('data-svg') ? (el.getAttribute('alt') === 'Sơ đồ' ? 'Sơ đồ' : 'Biểu tượng') : el.classList.contains('obj-group') ? 'Nhóm' : el.tagName === 'IMG' ? 'Ảnh' : el.classList.contains('textbox') ? 'Hộp văn bản' : el.classList.contains('icon') ? 'Biểu tượng' : 'Hình';
  return `${kind} ${i + 1}`;
}
export const listObjects = (ed: HTMLElement) => Array.from(ed.querySelectorAll<HTMLElement>(OBJ_SEL)).filter((e) => !e.parentElement?.closest('.obj-group'));

/** Hộp chữ nhật của đối tượng trong hệ tọa độ vùng chữ (.ed), đã bỏ thu phóng. */
export function boxOf(el: HTMLElement, z: number) {
  const ed = edOf(el);
  const a = el.getBoundingClientRect(), b = ed.getBoundingClientRect();
  return { x: (a.left - b.left) / z, y: (a.top - b.top) / z, w: a.width / z, h: a.height / z };
}

function applyTransform(el: HTMLElement) {
  const r = +(el.dataset.rot ?? 0), fh = el.dataset.fh === '1', fv = el.dataset.fv === '1';
  el.style.transform = r || fh || fv ? `rotate(${r}deg) scale(${fh ? -1 : 1}, ${fv ? -1 : 1})` : '';
  fitRot(el);
}
/** Ảnh cùng dòng: chừa chỗ theo khung đã xoay như Word (rot-box.ts) */
function fitRot(el: HTMLElement) {
  if (el.tagName !== 'IMG' || wrapOf(el) !== 'inline' || el.style.position === 'absolute') return;
  const s = el.style, w = parseFloat(s.width) || el.offsetWidth, h = parseFloat(s.height) || el.offsetHeight, m = rotMargin(w, h, +(el.dataset.rot ?? 0));
  if (m) { s.width = w + 'px'; s.height = h + 'px'; s.maxWidth = 'none'; }
  s.margin = m;
}
export function rotate(el: HTMLElement, deg: number, absolute = false) {
  const r = ((absolute ? deg : +(el.dataset.rot ?? 0) + deg) % 360 + 360) % 360;
  el.dataset.rot = String(r);
  applyTransform(el);
}
export function flip(el: HTMLElement, axis: 'h' | 'v') {
  const k = axis === 'h' ? 'fh' : 'fv';
  el.dataset[k] = el.dataset[k] === '1' ? '0' : '1';
  applyTransform(el);
}

const floats = (ed: HTMLElement) => listObjects(ed).filter(isFloating);
const zOf = (el: HTMLElement) => +(el.dataset.z ?? 0);
function setZ(el: HTMLElement, z: number) {
  el.dataset.z = String(z);
  el.style.zIndex = String(wrapOf(el) === 'behind' ? -100 + z : 10 + z);
}

const BLK = 'p, li, h1, h2, h3, h4, h5, h6';
/** ảnh, hình vẽ, nhóm hình, sơ đồ: neo vào đoạn như Word khi chữ bao quanh */
const anchors = (el: HTMLElement) => el.tagName === 'IMG' || el.classList.contains('wsh') || el.classList.contains('obj-group');
const wraps = (w: Wrap) => w === 'square' || w === 'tight' || w === 'through' || w === 'topBottom';
/** Trên và dưới: để hở đỉnh đoạn một chút. Đặt sát đỉnh thì Word coi dòng cuối của đoạn TRƯỚC vướng hình và đẩy đề mục đang ở trên hình xuống dưới hình */
const TB_Y = 2;
/** Ảnh có chữ bao quanh: neo ở đầu đoạn blk như Word, lệch xuống y px so với đỉnh đoạn, sát lề trái/phải. Cách dựng (float, shape-outside)
 *  trùng với cách đọc tệp (docx-read floatCss) nên lưu rồi mở lại vẫn đúng chỗ. */
function anchorWrap(el: HTMLElement, blk: HTMLElement | null, side: 'left' | 'right', y: number, tbAt: 'left' | 'center' | 'right' = 'center') {
  const w = wrapOf(el), s = el.style, tb = w === 'topBottom';
  const poly = (w === 'tight' || w === 'through') && el.tagName !== 'IMG' ? outlineOf(el) : undefined; delete el.dataset.hug; s.removeProperty('shape-margin');
  let old: { z?: number; dist?: [number, number, number, number] } = {};
  try { old = JSON.parse(el.dataset.anc ?? '{}'); } catch { /* neo hỏng → dựng mới */ }
  const [dt, db, dl, dr] = old.dist ?? [0, 0, 12, 12], y0 = tb ? TB_Y : Math.max(0, Math.round(y * 100) / 100), right = side === 'right';
  el.dataset.side = side;
  el.dataset.anc = JSON.stringify({ hr: 'margin', ha: tb ? tbAt : side, x: 0, vr: 'paragraph', y: y0, wrap: w, z: old.z ?? 0, cell: 1, dist: [dt, db, dl, dr], ...(poly ? { poly } : {}) });
  delete el.dataset.pl; delete el.dataset.z; delete el.dataset.z0; delete el.dataset.tbq; delete el.dataset.otb; // phần dời khi chia trang: dựng lại từ đầu
  s.float = ''; s.display = ''; s.clear = ''; s.shapeOutside = ''; s.position = ''; s.left = ''; s.top = ''; s.zIndex = '';
  if (tb) { s.display = 'block'; s.clear = 'both'; s.margin = `${y0 + dt}px ${tbAt === 'right' ? '0' : 'auto'} ${db}px ${tbAt === 'left' ? '0' : 'auto'}`; }
  else { s.float = side; s.margin = `${y0 + dt}px ${right ? 0 : dr}px ${db}px ${right ? dl : 0}px`; if (y0 > 0) s.shapeOutside = `inset(${y0}px 0px 0px)`; }
  if (blk) moveTo(el, blk, blk.firstChild);
  if (el.tagName !== 'IMG') flowSide(el);
}
/** Dời đối tượng tới trước nút before của khối blk; đoạn cũ thành trống vẫn giữ một dòng */
export function moveTo(el: HTMLElement, blk: Node, before: Node | null) {
  let b = before; while (b && (b === el || (b.nodeType === 1 && (b as Element).matches('.pg-gap, img[data-anc], .wsh[data-anc]')))) b = b.nextSibling;
  if (el.parentNode === blk && el.nextSibling === b) return;
  const from = el.closest<HTMLElement>(BLK);
  blk.insertBefore(el, b);
  if (from && from !== blk && from.isConnected && !from.textContent && !from.querySelector('br, img, .shape, .chart, .kobj, .eq, table')) from.appendChild(document.createElement('br'));
}
/** Đoạn neo cho đối tượng có đỉnh ở y (tọa độ vùng chữ): đoạn gần nhất bắt đầu phía trên y trong CÙNG trang (Word luôn giữ đối tượng nổi
 *  cùng trang với đoạn neo); trang bắt đầu giữa đoạn thì lấy đoạn bắt đầu đầu tiên trên trang. x: phân biệt ô bảng nằm cạnh nhau. */
function anchorBlock(el: HTMLElement, x: number, y: number, g: Geo): { blk: HTMLElement; top: number } | null {
  const ed = edOf(el), er = ed.getBoundingClientRect(), k = pageAt(g, y);
  type At = { blk: HTMLElement; top: number } | null;
  let best: At = null, next: At = null, over: At = null;
  for (const top of Array.from(ed.children) as HTMLElement[]) {
    const r = top.getBoundingClientRect(); if (!r.height || top.matches('.pg-gap, .brk, .toc')) continue;
    if (pageAt(g, (r.bottom - er.top) / g.zoom - 1) < k) continue;
    if (pageAt(g, (r.top - er.top) / g.zoom + 1) > k) break;
    const list = top.matches(BLK) && !top.querySelector(BLK) ? [top] : [top, ...Array.from(top.querySelectorAll<HTMLElement>(BLK))].filter((b) => b.matches(BLK));
    for (const b of list) {
      if (b.closest('.wsh, .obj-group, .pg-gap, [contenteditable="false"]')) continue;
      const q = b.getBoundingClientRect(); if (!q.height) continue;
      const cell = b.closest('td, th');
      if (cell) { const c = cell.getBoundingClientRect(), cx = er.left + x * g.zoom; if (cx < c.left || cx > c.right) continue; }
      const t = (q.top - er.top) / g.zoom, pg = pageAt(g, t + 1);
      if (pg < k) over = { blk: b, top: t };
      else if (pg === k && t <= y + 0.5) best = { blk: b, top: t };
      else if (pg === k && !next) next = { blk: b, top: t };
    }
  }
  return best ?? next ?? over;
}
/** Kéo ảnh có chữ bao quanh tới (x, y) của góc trên trái: neo vào đoạn gần nhất ở trang đó, sát lề trái hoặc phải tùy nửa trang */
export function dropWrapped(el: HTMLElement, x: number, y: number, g: Geo) {
  const b = boxOf(el, g.zoom), ed = edOf(el), a = areaOf(g, pageAt(g, y + Math.min(b.h, 40) / 2), ed.clientWidth);
  const yy = Math.max(a.y, Math.min(y, a.y + a.H - b.h)), t = anchorBlock(el, x + b.w / 2, yy, g); // không để ảnh thò qua chân trang
  if (!t) return;
  const bw = (t.blk.closest('td, th') ?? null)?.getBoundingClientRect(), ex = ed.getBoundingClientRect().left;
  const mid = bw ? ((bw.left + bw.right) / 2 - ex) / g.zoom : a.x + a.W / 2;
  anchorWrap(el, t.blk, x + b.w / 2 > mid ? 'right' : 'left', yy - t.top);
}
/** Đối tượng nổi vừa kéo sang trang khác: đổi đoạn neo sang trang đó (neo ở trang cũ thì Word giữ đối tượng ở trang cũ) */
export function reanchor(el: HTMLElement, g: Geo) {
  if (!el.dataset.anc || !/^(front|behind)$/.test(el.dataset.wrap ?? '')) return;
  const from = el.closest<HTMLElement>(BLK); if (!from) return;
  const b = boxOf(el, g.zoom), er = edOf(el).getBoundingClientRect(), y = b.y + Math.min(b.h / 2, 20), k = pageAt(g, Math.max(0, y));
  if (pageAt(g, (from.getBoundingClientRect().top - er.top) / g.zoom + 1) === k) return;
  const t = anchorBlock(el, b.x + b.w / 2, Math.max(0, y), g); if (!t || t.blk === from) return;
  moveTo(el, t.blk, t.blk.firstChild);
  try { el.dataset.anc = JSON.stringify({ ...JSON.parse(el.dataset.anc), nw: 1 }); } catch { /* neo hỏng: giữ nguyên */ }
  delete el.dataset.pl;
}
/** Đoạn để neo hình vừa vẽ tại điểm (x, y) của màn hình: đoạn ngay dưới con trỏ, không có thì đoạn gần nhất phía trên cùng cột trang */
export function blockUnder(ed: HTMLElement, x: number, y: number): HTMLElement | null {
  const ok = (b: Element | null | undefined): b is HTMLElement => !!b && ed.contains(b) && b !== ed && !b.closest('.wsh, .obj-group, .pg-gap, .toc, .brk, [contenteditable="false"]');
  const hit = document.elementsFromPoint(x, y).map((e) => e.closest(BLK)).find(ok); if (hit) return hit;
  const cell = document.elementsFromPoint(x, y).map((e) => e.closest('td, th')).find((c) => c && ed.contains(c)); if (cell) { const b = Array.from(cell.querySelectorAll(BLK)).filter(ok); if (b.length) return b[b.length - 1]; }
  let best: HTMLElement | null = null, bd = 1e9;
  for (const b of Array.from(ed.querySelectorAll<HTMLElement>(BLK))) {
    if (b.closest('td, th') || !ok(b)) continue; const r = b.getBoundingClientRect(); if (!r.height || r.right < 0 || r.bottom < -400) continue; if (r.top > innerHeight + 400) { if (best) break; continue; }
    const dy = r.top <= y ? Math.max(0, y - r.bottom) : (r.top - y) * 1.5, dx = x < r.left ? r.left - x : x > r.right ? x - r.right : 0, d = dy + dx * 2; if (d < bd) { bd = d; best = b; }
  }
  return best;
}
/** Vị trí con chữ dưới con trỏ chuột để thả đối tượng cùng dòng */
export function dropRange(el: HTMLElement, cx: number, cy: number): Range | null {
  const r = (document as Document & { caretRangeFromPoint?: (x: number, y: number) => Range | null }).caretRangeFromPoint?.(cx, cy)
    ?? (() => { const p = (document as Document & { caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null }).caretPositionFromPoint?.(cx, cy); if (!p) return null; const q = document.createRange(); q.setStart(p.offsetNode, p.offset); return q; })();
  if (!r) return null;
  const n = r.startContainer, e = (n.nodeType === 1 ? n : n.parentElement) as HTMLElement | null;
  if (!e || el.contains(n) || e.closest('.ed') !== el.closest('.ed') || e.closest('.pg-gap, .toc, [contenteditable="false"]') || !e.closest(BLK)) return null;
  r.collapse(true); return r;
}
export function dropInline(el: HTMLElement, r: Range) {
  const from = el.closest<HTMLElement>(BLK), n = r.startContainer;
  if (n === el.parentNode && (n.childNodes[r.startOffset] === el || n.childNodes[r.startOffset - 1] === el)) return;
  r.insertNode(el);
  const to = el.closest<HTMLElement>(BLK);
  if (from && from !== to && !from.textContent && !from.querySelector('br, img, .shape, .chart, .kobj, .eq, table')) from.appendChild(document.createElement('br'));
}

/** Đặt kiểu ngắt chữ; khi chuyển sang nổi (sau/trước văn bản) giữ nguyên vị trí đang thấy. */
export function setWrap(el: HTMLElement, w: Wrap, z: number) {
  el = rootObj(el); // chữ chạy quanh là của cả nhóm
  const ed = edOf(el);
  const box = boxOf(el, z);
  const wasFloat = isFloating(el);
  const s = el.style;
  delete el.dataset.wc; delete el.dataset.hug; s.removeProperty('shape-margin');
  if (el.dataset.tbq) { delete el.dataset.tbq; delete el.dataset.otb; }
  if (anchors(el) && wraps(w)) {
    // Word neo ảnh vào đoạn chứa nó: ảnh đang nổi giữ độ cao đang thấy, ảnh cùng dòng về đầu đoạn
    const blk = el.closest<HTMLElement>(BLK), top = blk ? (blk.getBoundingClientRect().top - ed.getBoundingClientRect().top) / z : 0, mid = box.x + box.w / 2 > ed.clientWidth / 2;
    el.dataset.wrap = w;
    anchorWrap(el, blk, wasFloat ? (mid ? 'right' : 'left') : el.dataset.side === 'right' ? 'right' : 'left', wasFloat && blk ? box.y - top : 0);
    return;
  }
  if (anchors(el) && !wasFloat) delete el.dataset.anc; // neo của kiểu bao chữ cũ không dùng cho ảnh nổi/cùng dòng
  s.float = ''; s.margin = ''; s.display = ''; s.shapeOutside = ''; s.position = ''; s.left = ''; s.top = ''; s.zIndex = ''; s.clear = '';
  el.dataset.wrap = w;
  if (w === 'inline') { delete el.dataset.wrap; fitRot(el); return; }
  if (w === 'square' || w === 'tight' || w === 'through') {
    s.float = el.dataset.side === 'right' ? 'right' : 'left';
    s.margin = w === 'square' ? '4px 14px 8px 0' : '2px 6px 4px 0';
    if (w !== 'square') s.shapeOutside = 'margin-box';
    s.display = 'block';
    return;
  }
  if (w === 'topBottom') { s.display = 'block'; s.margin = '8px auto'; s.width = s.width || 'fit-content'; return; }
  // nổi: tọa độ tuyệt đối trong vùng chữ; neo vào đoạn chứa đối tượng như Word (placeShapes quy vị trí đang thấy ra lệch so với cột/đoạn)
  if (!el.dataset.anc) el.dataset.anc = JSON.stringify({ hr: 'column', x: 0, vr: 'paragraph', y: 0, wrap: 'none', z: 0, cell: 1, nw: 1 });
  delete el.dataset.pl;
  s.position = 'absolute';
  if (!wasFloat) { // tọa độ theo khối chứa định vị (ô bảng, mục danh sách…), không phải lúc nào cũng là vùng chữ
    const op = el.offsetParent as HTMLElement | null;
    if (op && op !== ed && ed.contains(op)) { const q = op.getBoundingClientRect(), e = ed.getBoundingClientRect(); box.x -= (q.left - e.left) / z + op.clientLeft; box.y -= (q.top - e.top) / z + op.clientTop; }
  }
  s.left = (wasFloat ? parseFloat(s.left) || box.x : box.x) + 'px';
  s.top = (wasFloat ? parseFloat(s.top) || box.y : box.y) + 'px';
  const maxZ = Math.max(0, ...floats(ed).filter((x) => x !== el).map(zOf));
  setZ(el, maxZ + 1);
}

export function ensureFloating(el: HTMLElement, z: number) {
  if (!isFloating(el)) setWrap(el, 'front', z);
}

/** Ảnh đang có chữ bao quanh: căn/đặt chỗ mà vẫn giữ chữ bao quanh như Word (không đổi thành ảnh nổi che chữ). Chữ chỉ bao được khi ảnh
 *  sát lề trái hoặc phải, nên căn giữa dùng kiểu chữ ở trên và dưới (data-wc nhớ kiểu cũ để căn lại trái, phải thì trả về). Đang để chữ ở trên và
 *  dưới thì căn trái, phải vẫn giữ kiểu đó, chỉ dời hình. y: đỉnh mong muốn (tọa độ vùng chữ), bỏ trống = giữ độ cao đang có */
function placeWrapped(el: HTMLElement, col: 'l' | 'c' | 'r', g: Geo, y?: number) {
  const b = boxOf(el, g.zoom), ed = edOf(el), y1 = y ?? b.y, a = areaOf(g, pageAt(g, y1 + 1), ed.clientWidth);
  const cur = wrapOf(el), side = col === 'r' ? 'right' : 'left';
  const own = el.closest<HTMLElement>(BLK), t = y === undefined && own ? { blk: own, top: (own.getBoundingClientRect().top - ed.getBoundingClientRect().top) / g.zoom } : anchorBlock(el, b.x + b.w / 2, y1, g);
  if (!t) return;
  const back = el.dataset.wc as Wrap | undefined; if (col === 'c') { if (cur !== 'topBottom' && wraps(cur)) el.dataset.wc = cur; } else delete el.dataset.wc;
  el.dataset.wrap = col === 'c' ? 'topBottom' : cur === 'topBottom' ? back ?? 'topBottom' : !wraps(cur) ? 'square' : cur;
  anchorWrap(el, t.blk, side, Math.min(y1, a.y + a.H - b.h) - t.top, col === 'l' ? 'left' : col === 'r' ? 'right' : 'center');
}

/** Đặt nhanh vị trí theo lưới 3×3 trong vùng lề của trang đang chứa đối tượng. Ảnh: chữ bao quanh như thư viện Vị trí của Word */
export function placeAt(el: HTMLElement, idx: number, g: Geo) {
  el = rootObj(el);
  if (el.tagName === 'IMG' && !isFloating(el)) {
    const b = boxOf(el, g.zoom), a = areaOf(g, pageAt(g, b.y + 1), edOf(el).clientWidth);
    placeWrapped(el, (['l', 'c', 'r'] as const)[idx % 3], g, a.y + [0, (a.H - b.h) / 2, a.H - b.h][Math.floor(idx / 3)]);
    return;
  }
  ensureFloating(el, g.zoom);
  const ed = edOf(el);
  const b = boxOf(el, g.zoom);
  const a = areaOf(g, pageAt(g, b.y + b.h / 2), ed.clientWidth);
  const col = idx % 3, row = Math.floor(idx / 3);
  el.style.left = a.x + [0, (a.W - b.w) / 2, a.W - b.w][col] + 'px';
  el.style.top = a.y + [0, (a.H - b.h) / 2, a.H - b.h][row] + 'px';
}

export function order(el: HTMLElement, op: 'front' | 'back' | 'fwd' | 'bwd' | 'aboveText' | 'belowText', z: number) {
  if (op === 'aboveText' || op === 'belowText') { setWrap(el, op === 'aboveText' ? 'front' : 'behind', z); return; }
  const part = isPart(el); if (!part) ensureFloating(el, z);
  const ed = edOf(el);
  const list = (part ? (Array.from(el.parentElement!.children) as HTMLElement[]) : floats(ed).filter((x) => wrapOf(x) === wrapOf(el) || x.classList.contains('obj-group'))).sort((a, b) => zOf(a) - zOf(b));
  const i = list.indexOf(el);
  list.splice(i, 1);
  const ni = op === 'front' ? list.length : op === 'back' ? 0 : op === 'fwd' ? Math.min(list.length, i + 1) : Math.max(0, i - 1);
  list.splice(ni, 0, el);
  list.forEach((x, j) => setZ(x, j + 1));
}

export type AlignRel = 'sel' | 'margin' | 'page';
export function align(els: HTMLElement[], how: 'l' | 'c' | 'r' | 't' | 'm' | 'b' | 'dh' | 'dv', rel: AlignRel, g: Geo) {
  if (!els.length) return;
  if (els.every(isPart) && (els.length === 1 || rel !== 'sel')) { // hình con: căn trong khung của nhóm
    if (how === 'dh' || how === 'dv') return;
    els.forEach((e) => { const p = e.parentElement!, w = parseFloat(e.style.width) || e.offsetWidth, h = parseFloat(e.style.height) || e.offsetHeight, k = { l: 0, c: 0.5, r: 1, t: 0, m: 0.5, b: 1 }[how]; if (how === 'l' || how === 'c' || how === 'r') e.style.left = (p.offsetWidth - w) * k + 'px'; else e.style.top = (p.offsetHeight - h) * k + 'px'; });
    return;
  }
  if (els.length === 1 && anchors(els[0]) && !isFloating(els[0]) && wraps(wrapOf(els[0])) && how !== 'dh' && how !== 'dv') {
    const e = els[0], b = boxOf(e, g.zoom), a = areaOf(g, pageAt(g, b.y + 1), edOf(e).clientWidth);
    if (how === 'l' || how === 'c' || how === 'r') placeWrapped(e, how, g);
    else placeWrapped(e, wrapOf(e) === 'topBottom' ? 'c' : e.dataset.side === 'right' ? 'r' : 'l', g, a.y + (how === 't' ? 0 : how === 'm' ? (a.H - b.h) / 2 : a.H - b.h));
    return;
  }
  // hình xoay: hộp thấy được khác hộp left/top của hình – đặt chỗ theo hộp thấy được, chuyển sang nổi không được làm hình nhảy (KB-007 sổ kịch bản)
  const b0 = els.map((e) => boxOf(e, g.zoom));
  els.forEach((e, i) => { ensureFloating(e, g.zoom); const q = boxOf(e, g.zoom), dx = b0[i].x - q.x, dy = b0[i].y - q.y; if (Math.abs(dx) > 0.5 || Math.abs(dy) > 0.5) { e.style.left = (parseFloat(e.style.left) || 0) + dx + 'px'; e.style.top = (parseFloat(e.style.top) || 0) + dy + 'px'; } });
  const ed = edOf(els[0]);
  const bx = els.map((e) => { const q = boxOf(e, g.zoom); return { e, ...q, ox: q.x - (parseFloat(e.style.left) || 0), oy: q.y - (parseFloat(e.style.top) || 0) }; });
  const a = areaOf(g, pageAt(g, bx[0].y), ed.clientWidth);
  let ref: { x: number; y: number; w: number; h: number };
  if (rel === 'sel' && els.length > 1) {
    const x0 = Math.min(...bx.map((b) => b.x)), y0 = Math.min(...bx.map((b) => b.y));
    ref = { x: x0, y: y0, w: Math.max(...bx.map((b) => b.x + b.w)) - x0, h: Math.max(...bx.map((b) => b.y + b.h)) - y0 };
  } else if (rel === 'page') ref = { x: a.x - a.ml, y: a.y - a.mt, w: a.W + a.ml + a.mr, h: a.H + a.mt + a.mb };
  else ref = { x: a.x, y: a.y, w: a.W, h: a.H };
  if (how === 'dh' || how === 'dv') {
    const hz = how === 'dh';
    const s = [...bx].sort((a, b) => (hz ? a.x - b.x : a.y - b.y));
    const total = s.reduce((a, b) => a + (hz ? b.w : b.h), 0);
    const span = hz ? ref.w : ref.h;
    const gap = s.length > 1 ? (span - total) / (s.length - 1) : 0;
    let pos = hz ? ref.x : ref.y;
    s.forEach((b) => { if (hz) b.e.style.left = pos - b.ox + 'px'; else b.e.style.top = pos - b.oy + 'px'; pos += (hz ? b.w : b.h) + gap; });
    return;
  }
  bx.forEach((b) => {
    if (how === 'l') b.e.style.left = ref.x - b.ox + 'px';
    if (how === 'c') b.e.style.left = ref.x + (ref.w - b.w) / 2 - b.ox + 'px';
    if (how === 'r') b.e.style.left = ref.x + ref.w - b.w - b.ox + 'px';
    if (how === 't') b.e.style.top = ref.y - b.oy + 'px';
    if (how === 'm') b.e.style.top = ref.y + (ref.h - b.h) / 2 - b.oy + 'px';
    if (how === 'b') b.e.style.top = ref.y + ref.h - b.h - b.oy + 'px';
  });
}

/** kiểu căn ngang đang thấy của đối tượng: nằm trong dòng chữ thì theo đoạn chứa nó, đặt nổi thì theo chỗ đứng so với hai lề; '' = không theo kiểu nào */
export function objAlignOf(el: HTMLElement, g: Geo): 'left' | 'center' | 'right' | 'justify' | '' {
  if (wrapOf(el) === 'inline') { const b = el.closest<HTMLElement>(BLK), a = b ? getComputedStyle(b).textAlign : ''; return /center/.test(a) ? 'center' : /right|end/.test(a) ? 'right' : a === 'justify' ? 'justify' : 'left'; }
  const b = boxOf(el, g.zoom), a = areaOf(g, pageAt(g, b.y + 1), edOf(el).clientWidth), near = (v: number) => Math.abs(v) < 2;
  return near(b.x - a.x) ? 'left' : near(b.x + b.w - a.x - a.W) ? 'right' : near(b.x + b.w / 2 - a.x - a.W / 2) ? 'center' : '';
}
/** các đoạn chữ TRONG hộp văn bản, hình đang có con trỏ hoặc vùng bôi đen; null: con trỏ không ở trong chữ của hình */
export function shapeTextBlocks(sel: HTMLElement[]): HTMLElement[] | null {
  const s = window.getSelection(); if (!s?.rangeCount) return null;
  const r = s.getRangeAt(0), n = r.startContainer, tx = (n.nodeType === 1 ? (n as Element) : n.parentElement)?.closest<HTMLElement>('.wsh-tx'); if (!tx || !tx.contains(r.endContainer)) return null;
  const w = tx.closest<HTMLElement>('.wsh'); if (!w || (sel.length && (sel.length > 1 || !sel[0].contains(tx)))) return null;
  const bs = Array.from(tx.querySelectorAll<HTMLElement>('[data-b="p"], [data-b^="h"], [data-b="li"]')).filter((b) => r.intersectsNode(b)); return bs.length ? bs : null;
}

/** Chọn cả hình (không đặt con trỏ trong chữ): các vùng chữ có chữ của hình, sơ đồ, nhóm hình */
export const shapeTexts = (sel: HTMLElement[]): HTMLElement[] => sel.flatMap((o) => (o.classList.contains('wsh') ? Array.from(o.querySelectorAll<HTMLElement>('.wsh-tx')).filter((t) => !!(t.textContent ?? '').replace(/\u200b/g, '').trim()) : []));
/** định dạng chung của chữ trong các hình đang chọn: chỗ có chỗ không thì tắt, nhiều phông hay cỡ thì để trống */
export function shapeTextFmt(txs: HTMLElement[]): { b: boolean; i: boolean; u: boolean; s: boolean; font: string; size: string } {
  const els = txs.flatMap((t) => { const w = document.createTreeWalker(t, NodeFilter.SHOW_TEXT), o: HTMLElement[] = []; for (let n; (n = w.nextNode() as Text | null);) if (n.data.trim() && n.parentElement) o.push(n.parentElement); return o; });
  const cs = els.map((e) => getComputedStyle(e)), one = (f: (c: CSSStyleDeclaration) => string) => { const v = new Set(cs.map(f)); return v.size === 1 ? [...v][0] : ''; };
  const deco = (e: HTMLElement, k: string) => { for (let x: HTMLElement | null = e; x && !x.classList.contains('wsh-tx'); x = x.parentElement) if (getComputedStyle(x).textDecorationLine.includes(k)) return true; return false; };
  return { b: !!cs.length && cs.every((c) => +c.fontWeight >= 600), i: !!cs.length && cs.every((c) => c.fontStyle === 'italic'), u: !!els.length && els.every((e) => deco(e, 'underline')), s: !!els.length && els.every((e) => deco(e, 'line-through')),
    font: one((c) => c.fontFamily.split(',')[0].replace(/["']/g, '')), size: one((c) => String(Math.round(parseFloat(c.fontSize) * 1.5) / 2).replace('.', ',')) };
}

/** Gom các đối tượng nổi thành một nhóm; trả về phần tử nhóm. */
export function group(els: HTMLElement[], z: number): HTMLElement | null {
  if (els.length < 2) return null;
  els.forEach((e) => ensureFloating(e, z));
  const ed = edOf(els[0]);
  // khung bao của từng đối tượng (đã xoay thì rộng hơn khung gốc, tâm không đổi)
  const bx = els.map((e) => { const b = boxOf(e, z), l = parseFloat(e.style.left) || 0, t = parseFloat(e.style.top) || 0; return { e, l, t, x: l + e.offsetWidth / 2 - b.w / 2, y: t + e.offsetHeight / 2 - b.h / 2, w: b.w, h: b.h }; });
  const x0 = Math.min(...bx.map((b) => b.x)), y0 = Math.min(...bx.map((b) => b.y));
  const x1 = Math.max(...bx.map((b) => b.x + b.w)), y1 = Math.max(...bx.map((b) => b.y + b.h));
  const g = document.createElement('span');
  g.className = 'obj-group';
  g.contentEditable = 'false';
  g.dataset.wrap = 'front';
  g.dataset.anc = JSON.stringify({ hr: 'column', x: 0, vr: 'paragraph', y: 0, wrap: 'none', z: 0, cell: 1, nw: 1 }); // neo như một hình (placeShapes), ghi được thành nhóm trong DOCX
  Object.assign(g.style, { position: 'absolute', left: x0 + 'px', top: y0 + 'px', width: x1 - x0 + 'px', height: y1 - y0 + 'px' });
  (els[0].parentElement ?? ed).appendChild(g);
  bx.forEach((b) => { b.e.style.left = b.l - x0 + 'px'; b.e.style.top = b.t - y0 + 'px'; g.appendChild(b.e); });
  setZ(g, Math.max(...els.map(zOf)));
  return g;
}
export const canUngroup = (e: HTMLElement) => e.classList.contains('obj-group') || (e.classList.contains('wsh') && /^\{"k":"grp"/.test(e.dataset.ws ?? ''));
/** neo tính lại từ chỗ đang thấy (placeShapes) */
const reneo = (k: HTMLElement) => { let a = {}; try { a = JSON.parse(k.dataset.anc ?? '{}'); } catch { /* neo hỏng: neo mới */ } k.dataset.anc = JSON.stringify({ ...a, hr: 'column', x: 0, vr: 'paragraph', y: 0, wrap: 'none', z: 0, cell: 1, nw: 1, ha: undefined, va: undefined, px: undefined, py: undefined }); delete k.dataset.pl; delete k.dataset.z0; };
export function ungroup(g0: HTMLElement): HTMLElement[] {
  const g = g0.classList.contains('obj-group') ? g0 : canUngroup(g0) ? wshToGroup(g0) : null;
  if (!g) return [g0];
  const gx = parseFloat(g.style.left) || 0, gy = parseFloat(g.style.top) || 0, W = g.offsetWidth, H = g.offsetHeight;
  const rot = +(g.dataset.rot ?? 0) || 0, fh = g.dataset.fh === '1', fv = g.dataset.fv === '1', a = (rot * Math.PI) / 180;
  const kids = Array.from(g.children) as HTMLElement[], ed = edOf(g), er = ed.getBoundingClientRect(), zf = er.width / (ed.offsetWidth || 1) || 1;
  const mid = (k: HTMLElement) => { const r = k.getBoundingClientRect(); return { x: (r.left + r.width / 2 - er.left) / zf, y: (r.top + r.height / 2 - er.top) / zf }; }, was = new Map(kids.map((k) => [k, mid(k)]));
  kids.forEach((k) => {
    // nhóm đã xoay, lật: từng đối tượng giữ đúng chỗ và hướng đang thấy
    const w = k.offsetWidth, h = k.offsetHeight, dx = ((parseFloat(k.style.left) || 0) + w / 2 - W / 2) * (fh ? -1 : 1), dy = ((parseFloat(k.style.top) || 0) + h / 2 - H / 2) * (fv ? -1 : 1);
    k.style.left = gx + W / 2 + dx * Math.cos(a) - dy * Math.sin(a) - w / 2 + 'px'; k.style.top = gy + H / 2 + dx * Math.sin(a) + dy * Math.cos(a) - h / 2 + 'px';
    if (rot || fh || fv) {
      const r0 = +(k.dataset.rot ?? 0) || 0;
      k.dataset.rot = String((((fh !== fv ? -r0 : r0) + rot) % 360 + 360) % 360);
      if (fh) k.dataset.fh = k.dataset.fh === '1' ? '0' : '1';
      if (fv) k.dataset.fv = k.dataset.fv === '1' ? '0' : '1';
      applyTransform(k);
    }
    if (g.dataset.wrap === 'behind') k.dataset.wrap = 'behind';
    g.before(k);
  });
  const z0 = zOf(g); kids.sort((x, y) => zOf(x) - zOf(y)).forEach((k, i) => setZ(k, z0 + i));
  g.remove();
  // mỗi hình đứng đúng chỗ đang thấy: nhóm cùng dòng hay có chữ bao quanh không có tọa độ riêng, nên đo lại rồi bù
  const e2 = ed.getBoundingClientRect();
  Array.from(kids).forEach((k) => { k.style.position = 'absolute'; const q = was.get(k)!, r = k.getBoundingClientRect(); k.style.left = (parseFloat(k.style.left) || 0) + q.x - (r.left + r.width / 2 - e2.left) / zf + 'px'; k.style.top = (parseFloat(k.style.top) || 0) + q.y - (r.top + r.height / 2 - e2.top) / zf + 'px'; reneo(k); });
  return kids;
}

export function setSize(el: HTMLElement, w: number, h: number) {
  // đường thẳng nằm ngang/dọc (một chiều = 0) giữ nguyên chiều đó như Word
  const ws = el.classList.contains('wsh') ? (() => { try { return JSON.parse(el.dataset.ws ?? '') as { w: number; h: number; k: string }; } catch { return null; } })() : null;
  if (ws && ws.k === 'sp') {
    el.style.width = (ws.w < 1 ? 0 : Math.max(4, w)) + 'px';
    el.style.height = (ws.h < 1 ? 0 : Math.max(4, h)) + 'px';
    return; // SVG vẽ lại theo cỡ mới khi thả chuột (foldShape)
  }
  const w0 = parseFloat(el.style.width) || w, h0 = parseFloat(el.style.height) || h;
  el.style.width = Math.max(12, w) + 'px';
  el.style.height = Math.max(12, h) + 'px';
  if (el.dataset.name && smartOf(el.dataset.name)) fitSmartText(el, w0, h0, Math.max(12, w), Math.max(12, h)); // chữ trong sơ đồ co giãn theo khung
  if (el.classList.contains('obj-group')) { // cả nhóm co giãn theo khung như Word
    const fx = Math.max(12, w) / w0, fy = Math.max(12, h) / h0;
    (Array.from(el.children) as HTMLElement[]).forEach((k) => {
      const kw = parseFloat(k.style.width) || k.offsetWidth, kh = parseFloat(k.style.height) || k.offsetHeight;
      k.style.left = (parseFloat(k.style.left) || 0) * fx + 'px'; k.style.top = (parseFloat(k.style.top) || 0) * fy + 'px';
      if (k.classList.contains('obj-group')) setSize(k, kw * fx, kh * fy); else { k.style.width = kw * fx + 'px'; k.style.height = kh * fy + 'px'; if (k.tagName === 'IMG') k.style.maxWidth = 'none'; }
    });
    return;
  }
  if (el.tagName === 'IMG') { el.style.maxWidth = 'none'; fitRot(el); return; }
  const svg = el.querySelector(':scope > svg') as SVGSVGElement | null;
  if (svg) {
    if (!svg.getAttribute('viewBox')) svg.setAttribute('viewBox', `0 0 ${svg.getAttribute('width') ?? 100} ${svg.getAttribute('height') ?? 60}`);
    svg.style.width = '100%'; svg.style.height = '100%';
    if (!el.classList.contains('chart')) svg.setAttribute('preserveAspectRatio', 'none');
  }
}

/** kéo bằng viền, bấm vào trong thì tới chữ: hình có chữ, nhóm và sơ đồ nằm trong dòng chảy của chữ */
const edged = (el: HTMLElement) => !!el.querySelector(':scope > .wsh-tx') || (el.classList.contains('obj-group') && !isFloating(el));
/** Khung chọn, tay cầm đổi cỡ, tay cầm xoay; kéo để di chuyển đối tượng nổi. */
export function ObjTools(p: { host: HTMLElement | null; sel: HTMLElement[]; zoom: number; tick: number; geo: () => Geo; onChange: () => void; /** bấm viền hình đang sửa chữ: thôi sửa chữ, chọn cả hình */ onWhole?: (el: HTMLElement) => void; /** chạm, không kéo, trong khung nhóm nổi: chọn hình con ở đó */ onTap?: (el: HTMLElement, x: number, y: number, add: boolean) => void }) {
  const [boxes, setBoxes] = useState<{ el: HTMLElement; x: number; y: number; w: number; h: number; r: number }[]>([]);
  const drag = useRef<null | { kind: 'move' | 'size' | 'rot'; sx: number; sy: number; items: { el: HTMLElement; l: number; t: number; w: number; h: number; l0: string; t0: string }[]; cx: number; cy: number; st: number; sl: number; flow?: boolean; on?: boolean; tap?: HTMLElement; add?: boolean; mx: number; my: number; raf?: number }>(null);
  const [ghost, setGhost] = useState<{ x: number; y: number; w: number; h: number; caret: { x: number; y: number; h: number } | null } | null>(null);
  const applyRef = useRef<(shift: boolean) => void>(() => undefined);
  const z = p.zoom / 100;
  const measure = () => {
    const host = p.host;
    if (!host) return setBoxes([]);
    const hr = host.getBoundingClientRect();
    setBoxes(p.sel.filter((e) => e.isConnected).map((e) => {
      const r0 = +(e.dataset.rot ?? 0);
      const t = e.style.transform; e.style.transform = '';
      const r = e.getBoundingClientRect();
      e.style.transform = t;
      // đường mảnh (cao/rộng ≈ 0): khung chọn tối thiểu 8px để bấm kéo được
      const pw = Math.max(0, 8 - r.width) / 2, ph = Math.max(0, 8 - r.height) / 2;
      return { el: e, x: r.left - hr.left + host.scrollLeft - pw, y: r.top - hr.top + host.scrollTop - ph, w: r.width + 2 * pw, h: r.height + 2 * ph, r: r0 };
    }));
  };
  useLayoutEffect(measure, [p.sel, p.tick, p.zoom, p.host]);
  useFollow(p.host, () => p.sel, measure, p.sel.length > 0);
  useEffect(() => {
    const up = () => {
      const d = drag.current; if (!d) return;
      drag.current = null; if (d.raf) cancelAnimationFrame(d.raf);
      if (d.kind === 'move' && !d.flow && d.tap && Math.hypot(d.mx - d.sx, d.my - d.sy) < 4 && (isGroupObj(d.tap) || isPart(d.tap))) { d.items.forEach((it) => { it.el.style.left = it.l0; it.el.style.top = it.t0; }); p.onTap?.(d.tap, d.mx, d.my, !!d.add); return; }
      if (d.flow) {
        setGhost(null);
        if (!d.on) return; // chỉ bấm, chưa kéo
        const el = d.items[0].el, dx = (d.mx - d.sx) / z, dy = (d.my - d.sy + (p.host?.scrollTop ?? 0) - d.st) / z;
        if (wrapOf(el) === 'inline') { const r = dropRange(el, d.mx, d.my); if (!r) return; dropInline(el, r); } else dropWrapped(el, d.items[0].l + dx, d.items[0].t + dy, p.geo());
      } else if (d.kind === 'move') d.items.forEach((it) => { if (!isPart(it.el)) reanchor(it.el, p.geo()); });
      p.onChange();
    };
    const apply = (shift: boolean) => {
      const d = drag.current;
      if (!d) return;
      // kéo qua trang khác thì trang cuộn theo: cộng quãng đã cuộn
      const dx = (d.mx - d.sx + (p.host?.scrollLeft ?? 0) - d.sl) / z, dy = (d.my - d.sy + (p.host?.scrollTop ?? 0) - d.st) / z;
      if (d.flow) {
        if (!d.on && Math.hypot(d.mx - d.sx, d.my - d.sy) < 4) return;
        d.on = true;
        const el = d.items[0].el, b = boxes.find((q) => q.el === el), hr = p.host?.getBoundingClientRect(); if (!b || !hr || !p.host) return;
        let caret: { x: number; y: number; h: number } | null = null;
        if (wrapOf(el) === 'inline') {
          const r = dropRange(el, d.mx, d.my), q = r && (r.getClientRects()[0] ?? (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.getBoundingClientRect());
          if (q) caret = { x: q.left - hr.left + p.host.scrollLeft, y: q.top - hr.top + p.host.scrollTop, h: Math.min(q.height, 60) };
        }
        setGhost({ x: b.x + dx * z, y: b.y + dy * z, w: b.w, h: b.h, caret });
        return;
      }
      d.items.forEach((it) => {
        if (d.kind === 'move') { it.el.style.left = it.l + dx + 'px'; it.el.style.top = it.t + dy + 'px'; }
        else if (d.kind === 'size') { const nw = it.w + dx; setSize(it.el, nw, shift ? (nw * it.h) / it.w : it.h + dy); }
        else { const a = (Math.atan2(d.my - d.cy, d.mx - d.cx) * 180) / Math.PI + 90; rotate(it.el, shift ? Math.round(a / 15) * 15 : Math.round(a), true); }
      });
      measure();
    };
    const mv = (e: MouseEvent) => {
      const d = drag.current;
      if (!d) return;
      d.mx = e.clientX; d.my = e.clientY;
      apply(e.shiftKey);
      if (d.raf || d.kind !== 'move' || !p.host) return;
      // con trỏ sát mép trên/dưới vùng xem → tự cuộn để kéo được sang trang khác
      const step = () => {
        const q = drag.current, h = p.host; if (!q || !h) return;
        q.raf = undefined;
        const r = h.getBoundingClientRect(), v = q.my < r.top + 36 ? q.my - r.top - 36 : q.my > r.bottom - 36 ? q.my - r.bottom + 36 : 0;
        if (!v || (q.flow && !q.on)) return;
        const t0 = h.scrollTop; h.scrollTop += Math.max(-24, Math.min(24, v / 2));
        if (h.scrollTop === t0) return;
        applyRef.current(false); q.raf = requestAnimationFrame(step);
      };
      d.raf = requestAnimationFrame(step);
    };
    applyRef.current = apply;
    window.addEventListener('mousemove', mv);
    window.addEventListener('mouseup', up);
    return () => { window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); };
  });
  const start = (kind: 'move' | 'size' | 'rot', e: React.MouseEvent, target: HTMLElement) => {
    if (e.button !== 0) return; // chuột phải: menu của đối tượng
    e.preventDefault(); e.stopPropagation();
    if (kind === 'move' && document.activeElement?.closest('.wsh-tx') && target.contains(document.activeElement)) p.onWhole?.(target);
    const els = kind === 'move' ? p.sel.filter((x) => x.isConnected) : [target];
    const flow = kind === 'move' && !isFloating(target);
    if (kind === 'move' && !flow && !els.every(isFloating)) return;
    const r = target.getBoundingClientRect();
    const ed = target.closest('.ed') as HTMLElement;
    if (flow) { const b = boxOf(target, z); drag.current = { kind, flow, sx: e.clientX, sy: e.clientY, mx: e.clientX, my: e.clientY, st: p.host?.scrollTop ?? 0, sl: p.host?.scrollLeft ?? 0, cx: 0, cy: 0, items: ed ? [{ el: target, l: b.x, t: b.y, w: b.w, h: b.h, l0: '', t0: '' }] : [] }; return; }
    drag.current = { kind, tap: target, add: e.ctrlKey || e.metaKey || e.shiftKey, sx: e.clientX, sy: e.clientY, mx: e.clientX, my: e.clientY, st: p.host?.scrollTop ?? 0, sl: p.host?.scrollLeft ?? 0, cx: r.left + r.width / 2, cy: r.top + r.height / 2, items: els.map((el) => { const b = el.getBoundingClientRect(); return { el, l: parseFloat(el.style.left) || 0, t: parseFloat(el.style.top) || 0, w: b.width / z, h: b.height / z, l0: el.style.left, t0: el.style.top }; }) };
  };
  return (
    <div className={'obj-layer' + (ghost ? ' dragging' : '')}>
      {ghost && <div className="obj-ghost" style={{ left: ghost.x, top: ghost.y, width: ghost.w, height: ghost.h }} />}
      {ghost?.caret && <div className="obj-drop" style={{ left: ghost.caret.x - 1, top: ghost.caret.y, height: ghost.caret.h }} />}
      {boxes.map((b, i) => (
        <div key={i} className={'obj-box' + (isFloating(b.el) || b.el.tagName === 'IMG' ? ' movable' : '') + (edged(b.el) ? ' txt' : '')} style={{ left: b.x, top: b.y, width: b.w, height: b.h, transform: b.r ? `rotate(${b.r}deg)` : undefined }} onMouseDown={(e) => start('move', e, b.el)}>
          {edged(b.el) && <><b className="obj-edge t" /><b className="obj-edge r" /><b className="obj-edge b" /><b className="obj-edge l" /></>}
          <i className="obj-rot" title="Kéo để xoay (giữ Shift: bước 15°)" onMouseDown={(e) => start('rot', e, b.el)} />
          <i className="obj-h br" title="Kéo để đổi cỡ (giữ Shift: giữ tỉ lệ)" onMouseDown={(e) => start('size', e, b.el)} />
          <i className="obj-h tl" /><i className="obj-h tr" /><i className="obj-h bl" />
          {b.el.dataset.m3 && <ModelKnob el={b.el} onDone={p.onChange} />}
        </div>
      ))}
    </div>
  );
}

/** Ngăn Lựa chọn: danh sách đối tượng, chọn nhanh, đổi tên, ẩn/hiện, đổi lớp. */
export function SelectionPane(p: { ed: HTMLElement | null; sel: HTMLElement[]; tick: number; zoom: number; onSelect: (els: HTMLElement[], add: boolean) => void; onChange: () => void; onClose: () => void }) {
  const [editing, setEditing] = useState<number | null>(null);
  const list = p.ed ? listObjects(p.ed) : [];
  const sorted = [...list].sort((a, b) => (isFloating(b) ? 1000 + zOf(b) : 0) - (isFloating(a) ? 1000 + zOf(a) : 0));
  const setHidden = (el: HTMLElement, h: boolean) => { el.style.visibility = h ? 'hidden' : ''; el.dataset.hidden = h ? '1' : ''; };
  return (
    <aside className="pane right sel-pane">
      <div className="pane-h">Lựa chọn <button className="icon-btn" onClick={p.onClose}><X size={14} /></button></div>
      <div className="sel-tools">
        <button className="btn sm" onClick={() => { list.forEach((e) => setHidden(e, false)); p.onChange(); }}>Hiện hết</button>
        <button className="btn sm" onClick={() => { list.forEach((e) => setHidden(e, true)); p.onChange(); }}>Ẩn hết</button>
        <span className="sp" />
        <button className="icon-btn" title="Đưa lên một lớp" disabled={p.sel.length !== 1} onClick={() => { order(p.sel[0], 'fwd', p.zoom / 100); p.onChange(); }}><ChevronUp size={14} /></button>
        <button className="icon-btn" title="Đưa xuống một lớp" disabled={p.sel.length !== 1} onClick={() => { order(p.sel[0], 'bwd', p.zoom / 100); p.onChange(); }}><ChevronDown size={14} /></button>
      </div>
      {!list.length && <div className="muted small">Chưa có đối tượng nào. Chèn ảnh, hình, biểu đồ hoặc sơ đồ từ tab Chèn.</div>}
      {sorted.map((el) => {
        const i = list.indexOf(el);
        const hidden = el.dataset.hidden === '1';
        return (
          <div key={i} className={'sel-item' + (p.sel.includes(el) ? ' on' : '') + (hidden ? ' off' : '')} onClick={(e) => p.onSelect([el], e.ctrlKey || e.metaKey || e.shiftKey)} onDoubleClick={() => setEditing(i)}>
            {editing === i
              ? <input autoFocus onFocus={(e) => e.target.select()} onDoubleClick={(e) => e.stopPropagation()} defaultValue={objName(el, i)} onBlur={(e) => { el.dataset.name = e.target.value; setEditing(null); p.onChange(); }} onKeyDown={(e) => e.key === 'Enter' && (e.target as HTMLInputElement).blur()} />
              : <span>{objName(el, i)}</span>}
            <small className="muted">{WRAPS.find((w) => w.id === wrapOf(el))?.label}</small>
            <button className="icon-btn" title={hidden ? 'Hiện' : 'Ẩn'} onClick={(e) => { e.stopPropagation(); setHidden(el, !hidden); p.onChange(); }}>{hidden ? <EyeOff size={14} /> : <Eye size={14} />}</button>
          </div>
        );
      })}
      <div className="muted small" style={{ marginTop: 8 }}>Bấm để chọn, Ctrl+bấm để chọn thêm, bấm đúp để đổi tên.</div>
    </aside>
  );
}

/** Hộp thoại Bố trí (Vị trí · Ngắt chữ · Kích thước & xoay). */
export function ObjLayoutDialog(p: { el: HTMLElement; zoom: number; onClose: () => void; onDone: () => void }) {
  const z = p.zoom / 100;
  const b = boxOf(p.el, z);
  const PX_MM = 96 / 25.4, mm = (v: number) => +(v / PX_MM).toFixed(1);
  const at = (): 'l' | 'c' | 'r' => { let ha = 'center'; try { ha = JSON.parse(p.el.dataset.anc ?? '{}').ha ?? 'left'; } catch { /* neo hỏng: coi như ở giữa */ } return ha === 'center' ? 'c' : ha === 'right' ? 'r' : 'l'; };
  const [st, setSt] = useState(() => ({ wrap: wrapOf(p.el) as Wrap, side: p.el.dataset.side ?? 'left', tb: wrapOf(p.el) === 'topBottom' ? at() : 'c' as 'l' | 'c' | 'r', w: mm(b.w), h: mm(b.h), lock: true, rot: +(p.el.dataset.rot ?? 0), x: mm(b.x), y: mm(b.y) }));
  const was = useRef(st).current;
  const ratio = b.h / b.w, part = isPart(p.el); // hình con: chỉ vị trí, cỡ, xoay; chữ quanh hình là của cả nhóm
  // chỉ làm những gì vừa đổi trong hộp: mở hộp rồi bấm OK thì hình giữ nguyên chỗ, nguyên cỡ
  const apply = () => {
    const sized = st.w !== was.w || st.h !== was.h;
    if (sized) setSize(p.el, st.w * PX_MM, st.h * PX_MM);
    if (st.rot !== was.rot) rotate(p.el, st.rot, true);
    if (st.wrap !== was.wrap || ((st.wrap === 'square' || st.wrap === 'tight' || st.wrap === 'through') && (st.side !== was.side || sized)) || (st.wrap === 'topBottom' && st.tb !== was.tb)) {
      p.el.dataset.side = st.side; setWrap(p.el, st.wrap, z);
      if (st.wrap === 'topBottom' && anchors(p.el) && st.tb !== 'c') anchorWrap(p.el, p.el.closest<HTMLElement>(BLK), 'left', 0, st.tb === 'l' ? 'left' : 'right');
    }
    if (isFloating(p.el) && (st.x !== was.x || st.y !== was.y)) {
      const q = boxOf(p.el, z);
      if (st.x !== was.x) p.el.style.left = (parseFloat(p.el.style.left) || 0) + st.x * PX_MM - q.x + 'px';
      if (st.y !== was.y) p.el.style.top = (parseFloat(p.el.style.top) || 0) + st.y * PX_MM - q.y + 'px';
    }
    p.onDone();
  };
  const fl = st.wrap === 'behind' || st.wrap === 'front';
  const on = (c: WrapCard) => c.wrap === st.wrap && (!c.side || c.side === (st.side === 'right' ? 'right' : 'left')), card = WRAP_CARDS.find(on);
  const pick = (label: string, v: string, set: (v: string) => void, opts: [string, string][]) => <div className="wrap-side" role="group" aria-label={label}><span>{label}</span>{opts.map(([k, n]) => <button key={k} className={'btn sm' + (v === k ? ' primary' : '')} aria-pressed={v === k} onClick={() => set(k)}>{n}</button>)}</div>;
  return (
    <Dialog title="Bố trí hình trên trang" onClose={p.onClose} width={640} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={apply}>OK</button></>}>
      {!part && <><div className="bd-lab">Hình nằm thế nào so với chữ</div>
      <div className="wrap-grid">
        {WRAP_CARDS.map((c) => <button key={c.key} className={'wrap-opt' + (on(c) ? ' on' : '')} aria-pressed={on(c)} onClick={() => setSt({ ...st, wrap: c.wrap as Wrap, side: c.side ?? st.side })}><WrapDemo k={c.key} /><span>{c.name}</span></button>)}
      </div></>}
      {!part && card && <p className="wrap-tip">{card.tip}</p>}
      {(st.wrap === 'tight' || st.wrap === 'through') && pick('Đặt hình ở', st.side === 'right' ? 'right' : 'left', (v) => setSt({ ...st, side: v }), [['left', 'Bên trái'], ['right', 'Bên phải']])}
      {st.wrap === 'topBottom' && pick('Đặt hình ở', st.tb, (v) => setSt({ ...st, tb: v as 'l' | 'c' | 'r' }), [['l', 'Bên trái'], ['c', 'Ở giữa'], ['r', 'Bên phải']])}
      {fl && <><div className="bd-lab">Vị trí (mm, tính từ góc trên trái vùng chữ của trang 1)</div>
        <div className="form-grid">
          <label className="field">Ngang<input type="number" step={0.5} value={st.x} onChange={(e) => setSt({ ...st, x: +e.target.value })} /></label>
          <label className="field">Dọc<input type="number" step={0.5} value={st.y} onChange={(e) => setSt({ ...st, y: +e.target.value })} /></label>
        </div></>}
      <div className="bd-lab">Kích thước và xoay</div>
      <div className="form-grid">
        <label className="field">Rộng (mm)<input type="number" step={0.5} value={st.w} onChange={(e) => { const w = +e.target.value; setSt({ ...st, w, h: st.lock ? +(w * ratio).toFixed(1) : st.h }); }} /></label>
        <label className="field">Cao (mm)<input type="number" step={0.5} value={st.h} onChange={(e) => { const h = +e.target.value; setSt({ ...st, h, w: st.lock ? +(h / ratio).toFixed(1) : st.w }); }} /></label>
        <label className="check"><input type="checkbox" checked={st.lock} onChange={(e) => setSt({ ...st, lock: e.target.checked })} /> Khóa tỉ lệ</label>
        <label className="field">Xoay (độ)<input type="number" step={1} value={st.rot} onChange={(e) => setSt({ ...st, rot: +e.target.value })} /></label>
      </div>
    </Dialog>
  );
}
