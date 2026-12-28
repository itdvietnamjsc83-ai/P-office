/* Vùng bôi đen của Writer (28/12/2026): tự vẽ thay cho vùng chọn của trình duyệt. Safari/bản Mac tô cả khoảng trống từ lề này sang lề kia với
   hai độ đậm, mỗi trình duyệt một kiểu. Ở đây mỗi dòng là một dải đặc: cao đều hết dòng (dù chữ to nhỏ xen kẽ), rộng đúng phần nội dung
   được chọn, các dòng liền nhau trong một đoạn nối khít. Ô bảng được chọn trọn thì tô cả ô (data-rsel, .tsel trong styles.css).
   Chỉ vẽ quanh vùng đang xem nên không phụ thuộc độ dài tài liệu. */

import { scaleOf } from '../../shell/page-slices';
import type { MirCell } from './mirror';

const BLOCK = 'p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote, pre, div, ul, ol, table';
const BLOCK_TAG = /^(P|H[1-6]|LI|UL|OL|TABLE|TR|TD|TH|DIV|BLOCKQUOTE|PRE)$/;
type Item = { l: number; r: number; t: number; b: number; /** phần được chọn */ sl: number; sr: number; on: boolean };
type Line = Item;
export type Band = { l: number; t: number; w: number; h: number };

/** Gom các mảnh chữ (theo thứ tự trong đoạn) thành dòng: cao bằng mảnh cao nhất, phần chọn từ mảnh đầu tới mảnh cuối */
export function linesOf(items: Item[]): Line[] {
  const out: Line[] = [];
  for (const it of items) {
    const c = out[out.length - 1], m = (it.t + it.b) / 2, cm = c ? (c.t + c.b) / 2 : 0;
    if (!c || !((m > c.t && m < c.b) || (cm > it.t && cm < it.b))) { out.push({ ...it }); continue; }
    c.l = Math.min(c.l, it.l); c.r = Math.max(c.r, it.r); c.t = Math.min(c.t, it.t); c.b = Math.max(c.b, it.b);
    if (it.on) { if (c.on) { c.sl = Math.min(c.sl, it.sl); c.sr = Math.max(c.sr, it.sr); } else { c.on = true; c.sl = it.sl; c.sr = it.sr; } }
  }
  return out;
}
/** Dải tô của một đoạn. tail: vùng chọn đi qua dấu kết thúc đoạn → thêm một mẩu sau chữ cuối (đoạn trống vẫn thấy là đang chọn) */
export function bandsOf(lines: Line[], tail: boolean, right = Infinity): Band[] {
  // khoảng hở giữa hai dòng liền nhau trong đoạn (giãn dòng); lớn hơn nhiều lần chiều cao dòng là chỗ sang trang
  const gap = (i: number) => { const n = lines[i + 1], c = lines[i], g = n ? n.t - c.b : NaN; return g > -(c.b - c.t) * 0.6 && g < (c.b - c.t) * 3 ? g : NaN; };
  let extra = Infinity; lines.forEach((_, i) => { const g = gap(i); if (g >= 0) extra = Math.min(extra, g); }); if (!Number.isFinite(extra)) extra = 0;
  const out: Band[] = [];
  lines.forEach((c, i) => {
    if (!c.on) return;
    const h0 = c.b - c.t, mark = h0 * 0.3, g = gap(i), last = i === lines.length - 1;
    const t = Math.round(c.t), b = Math.round(Number.isNaN(g) ? c.b + extra : lines[i + 1].t);
    let r = c.sr > right && c.sr - right < h0 ? right : c.sr; // dấu cách cuối dòng căn đều thò ra ngoài lề
    if ((last && tail) || r - c.sl < 0.5) r = Math.max(r, c.sl) + ((last && tail) || c.r - c.l < 0.5 ? mark : 0);
    // chọn tới hết dòng mà chữ dừng sát lề phải: kéo tới đúng lề cho các dòng thẳng mép (cả mẩu dấu đoạn không thò ra ngoài lề)
    if (c.sr >= c.r - 0.5 && c.sr <= right && right - c.sr < h0 * 0.4) r = right;
    const l = Math.round(c.sl), w = Math.round(r) - l;
    if (w > 0 && b > t) out.push({ l, t, w, h: b - t });
  });
  return out;
}

const box = document.createRange();
/** Các dải tô của vùng chọn r trong vùng soạn root, chỉ phần nằm giữa y0 và y1 (tọa độ màn hình) */
export function selBands(root: HTMLElement, r: Range, y0: number, y1: number, tops: ArrayLike<Element> = root.children): Band[] {
  const groups = new Map<Element, Item[]>();
  const add = (b: Element, rs: DOMRect[], on: boolean, part?: DOMRect[]) => {
    const g = groups.get(b) ?? groups.set(b, []).get(b)!;
    for (const q of rs) if (q.height > 0) {
      const it: Item = { l: q.left, r: q.right, t: q.top, b: q.bottom, sl: q.left, sr: q.right, on: on && !part };
      if (part) { const hit = part.filter((x) => x.height > 0 && Math.abs(x.top - q.top) < 1.5 && x.left >= q.left - 1.5 && x.right <= q.right + 1.5 && x.width > 0); if (hit.length) { it.on = true; it.sl = Math.min(...hit.map((x) => x.left)); it.sr = Math.max(...hit.map((x) => x.right)); } }
      g.push(it);
    }
  };
  const rects = (n: Text, a: number, z: number) => { box.setStart(n, a); box.setEnd(n, z); return Array.from(box.getClientRects()); };
  const off = (e: Element) => { const q = e.getBoundingClientRect(); return q.height > 0 && (q.bottom < y0 || q.top > y1); };
  for (const top of Array.from(tops) as HTMLElement[]) {
    if (!r.intersectsNode(top) || off(top)) continue;
    const pick = (n: Node) => {
      if (n.nodeType === 3) return (n as Text).length ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
      const e = n as HTMLElement;
      if (e.matches('.pg-gap, [data-rsel], .tsel, style, script, svg *')) return NodeFilter.FILTER_REJECT;
      // đang kéo chọn ô: vùng bôi đen của trình duyệt đi theo thứ tự chữ nên phủ cả các ô khác cột; chỉ các ô được chọn (.tsel) mới tô
      if (e.tagName === 'TABLE' && e.querySelector('.tsel')) return NodeFilter.FILTER_REJECT;
      if (BLOCK_TAG.test(e.tagName) && (!r.intersectsNode(e) || off(e))) return NodeFilter.FILTER_REJECT;
      return /^(BR|IMG|svg|CANVAS)$/.test(e.tagName) || e.classList.contains('tabst') ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
    };
    const tw = document.createTreeWalker(top, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, pick);
    const first = pick(top); if (first === NodeFilter.FILTER_REJECT) continue;
    for (let n: Node | null = first === NodeFilter.FILTER_ACCEPT ? top : tw.nextNode(); n; n = tw.nextNode()) {
      if (n.nodeType === 3) {
        const t = n as Text, len = t.length, b = t.parentElement!.closest(BLOCK) ?? root;
        const s = t === r.startContainer ? r.startOffset : 0, e = t === r.endContainer ? r.endOffset : len;
        const on = e > s && (t === r.startContainer || t === r.endContainer || r.comparePoint(t, 0) === 0);
        add(b, rects(t, 0, len), on, on && (s > 0 || e < len) ? rects(t, s, e) : undefined);
      } else {
        const e = n as HTMLElement; let b: Element = e.parentElement!.closest(BLOCK) ?? root;
        // ảnh, hình đứng ngoài dòng chữ: khung riêng, không kéo cao dòng neo
        if (e.tagName !== 'BR' && !e.classList.contains('tabst')) for (let x: Element | null = e; x && x !== b; x = x.parentElement) { const cs = getComputedStyle(x); if (cs.position === 'absolute' || cs.float !== 'none') { b = e; break; } }
        add(b, Array.from(e.getClientRects()), r.intersectsNode(e));
      }
    }
  }
  const out: Band[] = []; let sheets: DOMRect[] | null = null;
  for (const [b, items] of groups) {
    if (items.length === 1 && /^(IMG|svg|CANVAS)$/.test(b.tagName)) { // ảnh đứng riêng: phần ngoài mép giấy không thấy thì không tô
      const it = items[0], m = (it.t + it.b) / 2; sheets ??= Array.from(root.closest('.body-sec')?.querySelectorAll(':scope > .sheet') ?? [], (x) => x.getBoundingClientRect());
      const sh = sheets.find((x) => m >= x.top && m <= x.bottom && it.l < x.right && it.r > x.left);
      if (sh) { it.sl = Math.max(it.l, sh.left); it.sr = Math.min(it.r, sh.right); }
      if (it.on && it.sr > it.sl) out.push({ l: Math.round(it.sl), t: Math.round(it.t), w: Math.round(it.sr - it.sl), h: Math.round(it.b - it.t) });
      continue;
    }
    const cell = /^(TD|TH)$/.test(b.tagName), q = b.getBoundingClientRect();
    const tail = !cell && b !== root && !b.contains(r.endContainer) && BLOCK_TAG.test(b.tagName) && r.comparePoint(b, b.childNodes.length) === 0;
    const bs = bandsOf(linesOf(items), tail, q.width ? q.right : Infinity);
    if (bs.length) joinBands(out[out.length - 1], bs[0]);
    out.push(...bs);
  }
  return out;
}
/** Hai đoạn sát nhau (danh sách, khoảng cách đoạn bằng 0): nối dải trên xuống dải dưới, không để vệt trắng hay chồng màu vài px */
export function joinBands(a: Band | undefined, b: Band) {
  if (!a || a.l >= b.l + b.w || b.l >= a.l + a.w) return;
  const g = b.t - (a.t + a.h), m = Math.min(a.h, b.h) * 0.3;
  if (g && Math.abs(g) <= m) a.h += g;
}

type Near = (root: HTMLElement, y0: number, y1: number) => ArrayLike<Element>;
/** Lưới nhiều trang bằng bản sao (bản Mac, mirror.ts): đo trên tài liệu thật đang ẩn rồi đưa về chỗ của từng ô trang đang thấy */
function gridBands(wrap: Element, root: HTMLElement, r: Range, y0: number, y1: number, near: Near): Band[] {
  const out: Band[] = [], sec = root.closest<HTMLElement>('.body-sec'); if (!sec) return out;
  const b = sec.getBoundingClientRect(), z = scaleOf(sec);
  for (const c of Array.from(wrap.parentElement?.querySelector(':scope > .mp-mirror')?.children ?? []) as MirCell[]) {
    if ((c.__k ?? -1) < 0) continue;
    const q = c.getBoundingClientRect(); if (!q.height || q.bottom < y0 || q.top > y1) continue;
    const k = q.width / (c.offsetWidth || 1) || 1, t = b.top + (c.__top ?? 0) * z, e = t + (q.height / k) * z, x0 = b.left + (c.__left ?? 0) * z, l = near(root, t, e);
    const all = selBands(root, r, t, e, l); // bảng được tô trọn ô bằng CSS trên tài liệu thật, ô trang không có → tô thêm theo khung ô
    for (const n of Array.from(l)) if (n.tagName === 'TABLE') n.querySelectorAll('tr').forEach((tr) => { if (tr.closest('[data-rsel]')) for (const d of Array.from(tr.cells)) { const x = d.getBoundingClientRect(); all.push({ l: x.left, t: x.top, w: x.width, h: x.height }); } });
    for (const x of all) {
      const a = Math.max(x.t, t), f = Math.min(x.t + x.h, e); if (f - a < 1) continue; // phần thuộc trang khác
      const L = Math.round(q.left + ((x.l - x0) / z) * k), T = Math.round(q.top + ((a - t) / z) * k);
      out.push({ l: L, t: T, w: Math.round(q.left + ((x.l + x.w - x0) / z) * k) - L, h: Math.round(q.top + ((f - t) / z) * k) - T });
    }
  }
  return out;
}

/** ::selection chưa thừa kế từ phần tử cha → phải đặt luật cho từng phần tử (.sel-each, styles.css) */
export const SEL_EACH = !(+(/Chrome\/(\d+)/.exec(typeof navigator === 'undefined' ? '' : navigator.userAgent)?.[1] ?? 0) >= 131);

/** Gắn lớp tô vào vùng cuộn của một tài liệu. ranges: các vùng chọn thêm bằng Ctrl/⌘. Trả về hàm vẽ lại (gọi sau mỗi lần dàn trang) và hàm gỡ */
export function selLayer(host: HTMLElement, editorOf: (n: Node | null) => HTMLElement | null, ranges: () => Range[], near: Near) {
  const layer = document.createElement('div'); layer.className = 'sel-bands'; layer.setAttribute('aria-hidden', 'true'); host.appendChild(layer);
  let raf = 0, html = '', held: Range | null = null, at = 0; // at: chỗ cuộn của lần vẽ trước
  const paint = () => {
    raf = 0;
    const sel = window.getSelection(), a = document.activeElement as HTMLElement | null;
    // đang gõ vào ô Phông chữ, Cỡ chữ, Tìm…: tài liệu vẫn giữ vùng chọn thì vẫn thấy nó
    const away = !!a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName) && !host.contains(a);
    if (sel?.rangeCount && editorOf(sel.anchorNode) && host.contains(sel.anchorNode)) held = sel.isCollapsed ? null : sel.getRangeAt(0); else if (!away) held = null;
    const hb = host.getBoundingClientRect(), pad = hb.height * 0.6; let next = '';
    at = host.scrollTop;
    const all = [...(held ? [held] : []), ...ranges()];
    if (hb.height) for (const r of all) {
      const root = r.collapsed ? null : editorOf(r.commonAncestorContainer) ?? editorOf(r.startContainer);
      if (!root || !host.contains(root)) continue;
      const wrap = root.closest('.mp-wrap.mirrored');
      for (const q of wrap ? gridBands(wrap, root, r, hb.top - pad, hb.bottom + pad, near) : selBands(root, r, hb.top - pad, hb.bottom + pad, near(root, hb.top - pad, hb.bottom + pad))) next += `<i style="left:${q.l - Math.round(hb.left) + host.scrollLeft}px;top:${q.t - Math.round(hb.top) + host.scrollTop}px;width:${q.w}px;height:${q.h}px"></i>`;
    }
    if (next !== html) { html = next; layer.innerHTML = next; }
  };
  const ask = () => { if (!raf) raf = requestAnimationFrame(paint); };
  const onSel = () => { const s = window.getSelection(); if (html || (s?.rangeCount && !s.isCollapsed)) ask(); };
  const onScroll = (e: Event) => { if (html && (e.target !== host || Math.abs(host.scrollTop - at) > host.clientHeight * 0.3)) ask(); };
  const ro = new ResizeObserver(ask); ro.observe(host);
  document.addEventListener('selectionchange', onSel); document.addEventListener('focusin', onSel); document.addEventListener('scroll', onScroll, true);
  return { ask: () => { if (html || held || ranges().length) ask(); }, stop: () => { cancelAnimationFrame(raf); ro.disconnect(); document.removeEventListener('selectionchange', onSel); document.removeEventListener('focusin', onSel); document.removeEventListener('scroll', onScroll, true); layer.remove(); } };
}
