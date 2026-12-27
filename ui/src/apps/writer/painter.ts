/* Chép định dạng (Format Painter) như Word:
   - định dạng chữ: phông, cỡ, màu, đậm/nghiêng/gạch, chỉ số trên/dưới, tô sáng, giãn ký tự, tỷ lệ, chữ hoa nhỏ, hiệu ứng…
   - định dạng đoạn: kiểu/đề mục, căn lề, thụt lề, giãn cách, khoảng cách dòng, viền/nền đoạn, điểm dừng tab, giữ với đoạn sau…
   - đánh số / dấu đầu dòng (cả cấp lồng) – đoạn được áp dụng nhập vào cùng danh sách và số chạy liên tục;
   - định dạng ô bảng (nền, viền, căn dọc, lề ô) và định dạng hình/ảnh.
   Phần thao tác DOM thuần ở đây (kiểm thử được bằng jsdom); phần cần execCommand nằm ở Writer.tsx. */

export type CharFmt = {
  b: boolean; i: boolean; u: boolean; s: boolean; sup: boolean; sub: boolean;
  deco: null | { line: string; style: string; color: string; thick: string }; // gạch chân kiểu riêng (kép, lượn sóng, màu…)
  bg: string; hidden: boolean;
  css: Record<string, string>;
  scale: string; shift: string;
};
export type ListLevel = { tag: string; attrs: [string, string][] };
export type ParaFmt = { tag: string; cls: string; style: string; data: [string, string][]; list: null | { chain: ListLevel[]; liStyle: string; src: HTMLElement } };
export type CellFmt = { style: string };
export type ObjFmt = { style: Record<string, string>; svg: null | Record<string, string> };
export type PaintFmt = { char: CharFmt | null; para: ParaFmt | null; cell: CellFmt | null; obj: null | (ObjFmt & { src: HTMLElement }) };

export const BLOCK_SEL = 'p, h1, h2, h3, h4, h5, h6, li, blockquote, pre';
const SKIP_SEL = '.brk, .toc-row, .toc, [data-toc], .fn-area, .pg-gap';
const LIST_ATTRS = ['class', 'data-nf', 'data-num', 'data-ilvl'];
export const PARA_DATA = ['data-keep', 'data-csp', 'data-pbb', 'data-outline', 'data-olp', 'data-ps', 'data-tabs', 'data-ol', 'data-asp'];
const isList = (el: Element | null): el is HTMLElement => !!el && (el.tagName === 'OL' || el.tagName === 'UL');

/** Thuộc tính chữ mở rộng được chép (ngoài phông/cỡ/màu) và giá trị mặc định của chúng */
const EXT: [keyof CSSStyleDeclaration & string, string][] = [
  ['letterSpacing', 'normal'], ['textTransform', 'none'], ['fontVariantCaps', 'normal'], ['textShadow', 'none'],
  ['fontKerning', 'auto'], ['fontFeatureSettings', 'normal'], ['fontVariantNumeric', 'normal'], ['fontVariantLigatures', 'normal'],
];
/** Mọi thuộc tính chữ bị xóa khỏi phần tử con khi áp dụng (để định dạng chép được thay thế hoàn toàn, như Word) */
const CHAR_PROPS = ['font-family', 'font-size', 'color', 'font-weight', 'font-style', 'letter-spacing', 'text-transform', 'font-variant-caps', 'text-shadow',
  '-webkit-text-stroke', 'font-kerning', 'font-feature-settings', 'font-variant-numeric', 'font-variant-ligatures', 'text-decoration', 'text-decoration-line',
  'text-decoration-style', 'text-decoration-color', 'text-decoration-thickness', 'vertical-align', 'transform', 'transform-origin', '-webkit-box-reflect'];

const ptOf = (px: string) => Math.round((parseFloat(px) * 72) / 96 * 2) / 2 + 'pt';
const isTransparent = (c: string) => !c || c === 'transparent' || /^rgba\([^)]*,\s*0\)$/.test(c);

/** Phần tử chứa ký tự đầu tiên của vùng chọn (Word lấy định dạng ký tự đầu). */
export function firstCharEl(r: Range): HTMLElement {
  const base = r.startContainer.nodeType === 1 ? (r.startContainer as HTMLElement) : r.startContainer.parentElement!;
  if (r.collapsed) {
    // con trỏ ở đầu nút văn bản → lấy định dạng ký tự đứng trước nếu có (như Word)
    if (r.startContainer.nodeType === 1) { const k = r.startContainer.childNodes[r.startOffset - 1] ?? r.startContainer.childNodes[r.startOffset]; if (k) return (k.nodeType === 1 ? k : k.parentElement) as HTMLElement; }
    return base;
  }
  const root = r.commonAncestorContainer;
  const w = document.createTreeWalker(root.nodeType === 1 ? root : root.parentNode!, NodeFilter.SHOW_TEXT);
  for (let n = w.nextNode(); n; n = w.nextNode()) {
    if (!r.intersectsNode(n)) continue;
    const t = n.textContent ?? '';
    const from = n === r.startContainer ? r.startOffset : 0;
    const to = n === r.endContainer ? r.endOffset : t.length;
    if (t.slice(from, to).trim()) return n.parentElement!;
  }
  return base;
}

/** Hai đầu vùng chọn quy về nút văn bản (các nút văn bản được giữ nguyên khi đổi thẻ đoạn, nên dựng lại được vùng chọn) */
export function textBounds(r: Range): [[Node, number], [Node, number]] {
  const pin = (n: Node, o: number, end: boolean): [Node, number] => {
    if (n.nodeType === 3) return [n, o];
    const k = n.childNodes[end ? o - 1 : o] ?? n.childNodes[end ? 0 : n.childNodes.length - 1];
    if (!k) return [n, o];
    const w = document.createTreeWalker(k, NodeFilter.SHOW_TEXT);
    const all: Node[] = []; for (let t = k.nodeType === 3 ? k : w.nextNode(); t; t = w.nextNode()) all.push(t);
    if (!all.length) return [n, o];
    const t = end ? all[all.length - 1] : all[0];
    return [t, end ? (t.textContent ?? '').length : 0];
  };
  return [pin(r.startContainer, r.startOffset, false), pin(r.endContainer, r.endOffset, true)];
}

export const blockOf = (el: Element | null): HTMLElement | null => {
  const b = el?.closest(BLOCK_SEL) as HTMLElement | null;
  if (!b || !b.closest('.ed') || b.closest(SKIP_SEL)) return null;
  return b;
};

/** Vùng chọn phủ trọn phần chữ của đoạn (Word: chọn cả dấu đoạn → chép cả định dạng đoạn). */
let bound: Range | undefined; // dùng chung một Range (xem runstyle.ts: nhiều Range còn sống làm mọi lần sửa sau đó chậm đi)
export function coversBlock(r: Range, blk: HTMLElement): boolean {
  const own = Array.from(blk.childNodes).filter((x) => !isList(x as Element));
  if (!own.length) return true;
  const br = (bound ??= document.createRange()); br.setStartBefore(own[0]); br.setEndAfter(own[own.length - 1]);
  if (r.compareBoundaryPoints(Range.START_TO_START, br) <= 0 && r.compareBoundaryPoints(Range.END_TO_END, br) >= 0) return true;
  const ir = br.cloneRange();
  if (r.compareBoundaryPoints(Range.START_TO_START, br) > 0) ir.setStart(r.startContainer, r.startOffset);
  if (r.compareBoundaryPoints(Range.END_TO_END, br) < 0) ir.setEnd(r.endContainer, r.endOffset);
  const t = (x: Range) => x.toString().replace(/\s+/g, '');
  return t(ir) === t(br);
}

export function readCharFmt(el: HTMLElement, blk: HTMLElement | null): CharFmt {
  const cs = getComputedStyle(el);
  const anc: HTMLElement[] = [];
  for (let x: HTMLElement | null = el; x && x !== blk && !x.classList.contains('ed') && !/^(TD|TH)$/.test(x.tagName); x = x.parentElement) anc.push(x);
  let u = false, s = false, sup = false, sub = false, deco: CharFmt['deco'] = null, bg = '', scale = '', shift = '';
  for (const x of anc) {
    const t = x.tagName;
    if (t === 'U') u = true;
    if (t === 'S' || t === 'STRIKE') s = true;
    if (t === 'SUP' && !x.className) sup = true;
    if (t === 'SUB' && !x.className) sub = true;
    const st = x.style;
    const line = st.textDecorationLine || (st.textDecoration && /underline|line-through/.test(st.textDecoration) ? st.textDecoration : '');
    if (line && line !== 'none' && !deco) {
      const plain = (!st.textDecorationStyle || st.textDecorationStyle === 'solid') && !st.textDecorationColor && !st.textDecorationThickness;
      if (plain) { if (line.includes('underline')) u = true; if (line.includes('line-through')) s = true; }
      else deco = { line, style: st.textDecorationStyle || 'solid', color: st.textDecorationColor, thick: st.textDecorationThickness };
    }
    if (st.verticalAlign === 'super') sup = true;
    if (st.verticalAlign === 'sub') sub = true;
    if (!shift && /pt$/.test(st.verticalAlign)) shift = st.verticalAlign;
    if (!scale && /scaleX/.test(st.transform)) scale = st.transform;
    if (!bg && !x.classList.contains('cmt') && !/^(INS|DEL|A)$/.test(t) && !isTransparent(st.backgroundColor)) bg = st.backgroundColor;
    if (!bg && t === 'FONT' && x.getAttribute('style')?.includes('background')) bg = getComputedStyle(x).backgroundColor;
  }
  const css: Record<string, string> = {
    fontFamily: cs.fontFamily.split(',')[0].replace(/["']/g, '').trim(),
    fontSize: ptOf(sup || sub ? getComputedStyle(anc.find((x) => /^(SUP|SUB)$/.test(x.tagName))?.parentElement ?? el).fontSize : cs.fontSize),
    color: cs.color,
  };
  for (const [k, d] of EXT) { const v = String(cs[k] ?? ''); if (v && v !== d && !(k === 'fontKerning' && v === 'normal')) css[k] = v; }
  const stroke = anc.map((x) => x.style.getPropertyValue('-webkit-text-stroke')).find(Boolean);
  if (stroke) css.webkitTextStroke = stroke;
  return {
    b: +cs.fontWeight >= 600 || cs.fontWeight === 'bold', i: cs.fontStyle === 'italic', u, s, sup, sub, deco,
    bg, hidden: anc.some((x) => x.classList.contains('hid')), css, scale, shift,
  };
}

/** Gán định dạng chữ đã chép cho một span bọc phần chữ đích; xóa định dạng chữ riêng của các phần tử con. */
export function stampChars(span: HTMLElement, c: CharFmt) {
  span.querySelectorAll<HTMLElement>('*').forEach((d) => {
    for (const p of CHAR_PROPS) d.style.removeProperty(p);
    d.classList.remove('hid');
    if (d.getAttribute('style') === '') d.removeAttribute('style');
  });
  // bỏ thẻ định dạng thuần (không mang chức năng) bên trong để định dạng chép thay thế hoàn toàn
  span.querySelectorAll<HTMLElement>('b, strong, i, em, font, span:not([class]):not([id]):not([data-cid])').forEach((d) => {
    if (d.attributes.length > (d.hasAttribute('style') ? 1 : 0)) return;
    if (d.tagName === 'SPAN' && d.getAttribute('style')) return;
    d.replaceWith(...Array.from(d.childNodes));
  });
  const st = span.style;
  for (const p of CHAR_PROPS) st.removeProperty(p);
  // chỉ ghi giá trị khác với giá trị thừa hưởng từ đoạn đích (không rải định dạng thừa)
  const base = getComputedStyle(span);
  if (base.fontFamily.split(',')[0].replace(/["']/g, '').trim() !== c.css.fontFamily) st.fontFamily = c.css.fontFamily;
  if (ptOf(base.fontSize) !== c.css.fontSize) st.fontSize = c.css.fontSize;
  if (base.color !== c.css.color) st.color = c.css.color;
  const cs = getComputedStyle(span);
  const bold = +cs.fontWeight >= 600 || cs.fontWeight === 'bold';
  if (bold !== c.b) st.fontWeight = c.b ? '700' : '400';
  if ((cs.fontStyle === 'italic') !== c.i) st.fontStyle = c.i ? 'italic' : 'normal';
  for (const [k, d] of EXT) {
    const want = c.css[k] ?? d;
    const now = String(cs[k] ?? d);
    if (want !== d || (now !== want && !(k === 'fontKerning' && now === 'normal'))) (st as unknown as Record<string, string>)[k] = want;
  }
  if (c.css.webkitTextStroke) st.setProperty('-webkit-text-stroke', c.css.webkitTextStroke);
  if (c.deco) { st.textDecorationLine = c.deco.line; st.textDecorationStyle = c.deco.style; if (c.deco.color) st.textDecorationColor = c.deco.color; if (c.deco.thick) st.textDecorationThickness = c.deco.thick; }
  if (c.shift) st.verticalAlign = c.shift;
  if (c.scale) { st.display = 'inline-block'; st.transform = c.scale; st.transformOrigin = 'left'; }
  span.classList.toggle('hid', c.hidden);
  if (!span.className) span.removeAttribute('class');
  if (!span.getAttribute('style')) span.removeAttribute('style');
  if (span.tagName === 'SPAN' && !span.attributes.length) span.replaceWith(...Array.from(span.childNodes));
}

/* ---------- định dạng đoạn ---------- */
const attrsOf = (el: Element, names: string[]): [string, string][] => names.filter((n) => el.hasAttribute(n)).map((n) => [n, el.getAttribute(n)!]);

/** Danh sách cha (một cấp lên) của một danh sách lồng: li > ol hoặc ol > ol */
const parentList = (list: HTMLElement): HTMLElement | null => {
  const up = list.parentElement;
  if (up?.tagName === 'LI' && isList(up.parentElement)) return up.parentElement;
  return isList(up) ? up : null;
};
const topListOf = (list: HTMLElement) => { let t = list; for (let p = parentList(t); p; p = parentList(t)) t = p; return t; };
const chainOf = (li: HTMLElement): HTMLElement[] => { const c: HTMLElement[] = []; for (let l: HTMLElement | null = li.parentElement; isList(l); l = parentList(l)) c.unshift(l); return c; };

export function readParaFmt(blk: HTMLElement): ParaFmt {
  if (blk.tagName === 'LI' && isList(blk.parentElement)) {
    const chain = chainOf(blk);
    return { tag: 'P', cls: '', style: '', data: [], list: { chain: chain.map((l) => ({ tag: l.tagName, attrs: attrsOf(l, LIST_ATTRS) })), liStyle: blk.getAttribute('style') ?? '', src: chain[0] } };
  }
  return { tag: blk.tagName, cls: blk.className, style: blk.getAttribute('style') ?? '', data: attrsOf(blk, PARA_DATA), list: null };
}

const sig = (tag: string, get: (n: string) => string | null) => `${tag}|${get('data-nf') ?? ''}|${/\bml-dec\b/.test(get('class') ?? '') ? 'm' : ''}`;
const levelSig = (l: ListLevel) => sig(l.tag, (n) => l.attrs.find(([k]) => k === n)?.[1] ?? null);
const elSig = (el: Element) => sig(el.tagName, (n) => el.getAttribute(n));
const compatible = (el: Element | null, l: ListLevel): el is HTMLElement => {
  if (!isList(el) || elSig(el) !== levelSig(l)) return false;
  const a = el.getAttribute('data-num'), b = l.attrs.find(([k]) => k === 'data-num')?.[1];
  return !a || !b || a === b;
};
const make = (l: ListLevel) => { const e = document.createElement(l.tag.toLowerCase()); for (const [k, v] of l.attrs) e.setAttribute(k, v); return e; };

/** Số bắt đầu tiếp theo sau danh sách prev (cho danh sách đánh số tách rời mà vẫn chạy số liên tục). */
export function continueNumbering(prev: HTMLElement, next: HTMLElement) {
  if (next.tagName !== 'OL' || prev.tagName !== 'OL' || next.classList.contains('ml-dec')) return;
  const n = prev.querySelectorAll(':scope > li').length;
  const v = prev.style.getPropertyValue('--start');
  const base = v !== '' ? +v : (parseInt(prev.getAttribute('start') ?? '1', 10) || 1) - 1;
  next.style.setProperty('--start', String(base + n));
  next.setAttribute('start', String(base + n + 1));
}

/** Xóa danh sách rỗng và mục rỗng sau khi tách */
function prune(list: HTMLElement) {
  list.querySelectorAll('ol, ul').forEach((l) => { if (!l.querySelector('li')) l.remove(); });
  list.querySelectorAll('li').forEach((li) => { if (!li.childNodes.length) li.remove(); });
  if (!list.querySelector('li')) list.remove();
}

/** Đưa một mục danh sách ra thành đoạn thường; tách danh sách làm hai, phần sau vẫn chạy số tiếp. */
export function unlist(li: HTMLElement): HTMLElement {
  const top = topListOf(li.parentElement as HTMLElement);
  const p = document.createElement('p');
  const nested: HTMLElement[] = [];
  for (const n of Array.from(li.childNodes)) { if (isList(n as Element)) nested.push(n as HTMLElement); else p.appendChild(n); }
  if (!p.childNodes.length) p.appendChild(document.createElement('br'));
  if (li.id) p.id = li.id;
  const r = document.createRange(); r.setStartAfter(li); r.setEnd(top, top.childNodes.length);
  const frag = r.extractContents();
  li.remove();
  const after = top.cloneNode(false) as HTMLElement;
  after.removeAttribute('id');
  after.appendChild(frag);
  // mục bị tách đôi ở phần sau (chỉ còn danh sách con) → bỏ vỏ mục
  const first = after.firstElementChild as HTMLElement | null;
  if (first?.tagName === 'LI' && Array.from(first.childNodes).every((n) => isList(n as Element) || !(n.textContent ?? '').trim())) first.replaceWith(...Array.from(first.childNodes).filter((n) => isList(n as Element)));
  after.querySelectorAll('[id]').forEach((e) => { if (document.getElementById(e.id)) e.removeAttribute('id'); });
  top.after(p);
  const tail: Node[] = [...nested];
  if (after.querySelector('li')) tail.push(after);
  if (tail.length) p.after(...tail);
  prune(top);
  if (top.isConnected && after.isConnected) continueNumbering(top, after);
  return p;
}

const precedes = (a: Node, b: Node) => !!(a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING);

/** Biến đoạn thường thành mục danh sách theo kiểu đã chép: nhập vào danh sách liền kề cùng kiểu, hoặc tạo danh sách mới chạy số tiếp từ danh sách nguồn. */
export function toList(p: HTMLElement, list: NonNullable<ParaFmt['list']>): HTMLElement {
  const li = document.createElement('li');
  while (p.firstChild) li.appendChild(p.firstChild);
  if (list.liStyle) li.setAttribute('style', list.liStyle);
  if (p.id) li.id = p.id;
  const chain = list.chain;
  const prev = p.previousElementSibling, next = p.nextElementSibling;
  let top: HTMLElement;
  const insert = (root: HTMLElement) => {
    let cur = root;
    for (let k = 1; k < chain.length; k++) {
      const host = (cur.lastElementChild?.tagName === 'LI' ? cur.lastElementChild : cur) as HTMLElement;
      let sub = host.lastElementChild;
      if (!compatible(sub, chain[k])) { sub = make(chain[k]); host.appendChild(sub); }
      cur = sub as HTMLElement;
    }
    cur.appendChild(li);
  };
  if (compatible(prev, chain[0])) { top = prev; insert(top); }
  else if (chain.length === 1 && compatible(next, chain[0])) { top = next; next.insertBefore(li, next.firstElementChild); }
  else {
    top = make(chain[0]);
    p.before(top);
    insert(top);
    // cùng danh sách với nguồn (như Word: cùng numId) → số chạy tiếp từ mục cuối của danh sách nguồn phía trên
    const src = list.src;
    if (src.isConnected && src !== top && precedes(src, top)) {
      const root = top.closest('.ed') ?? document.body;
      const num = src.getAttribute('data-num');
      let last = src;
      if (num) for (const l of Array.from(root.querySelectorAll<HTMLElement>(`${top.tagName.toLowerCase()}[data-num="${num}"]`))) if (l !== top && !parentList(l) && precedes(src, l) && precedes(l, top)) last = l;
      continueNumbering(last, top);
    }
  }
  p.remove();
  const after = top.nextElementSibling;
  if (after && after !== top && compatible(after, chain[0])) { while (after.firstChild) top.appendChild(after.firstChild); after.remove(); }
  return li;
}

/** Đổi đoạn sang kiểu đoạn đã chép (thẻ đề mục, lớp kiểu, style, thuộc tính đoạn). */
export function retag(p: HTMLElement, f: ParaFmt): HTMLElement {
  let el = p;
  if (p.tagName !== f.tag) {
    el = document.createElement(f.tag.toLowerCase());
    for (const a of Array.from(p.attributes)) el.setAttribute(a.name, a.value);
    while (p.firstChild) el.appendChild(p.firstChild);
    p.replaceWith(el);
  }
  if (f.cls) el.className = f.cls; else el.removeAttribute('class');
  if (f.style) el.setAttribute('style', f.style); else el.removeAttribute('style');
  for (const k of PARA_DATA) el.removeAttribute(k);
  for (const [k, v] of f.data) el.setAttribute(k, v);
  return el;
}

const sameChain = (li: HTMLElement, list: NonNullable<ParaFmt['list']>) => {
  const c = chainOf(li);
  return c.length === list.chain.length && c.every((l, i) => elSig(l) === levelSig(list.chain[i]));
};

/** Áp dụng định dạng đoạn cho các khối (theo thứ tự trong văn bản). */
export function applyParaFmt(blocks: HTMLElement[], f: ParaFmt): HTMLElement[] {
  const out: HTMLElement[] = [];
  for (const b of blocks) {
    if (!b.isConnected || b.closest(SKIP_SEL)) continue;
    if (f.list) {
      if (b.tagName === 'LI' && sameChain(b, f.list)) { if (f.list.liStyle) b.setAttribute('style', f.list.liStyle); else b.removeAttribute('style'); out.push(b); continue; }
      const p = b.tagName === 'LI' && isList(b.parentElement) ? unlist(b) : b;
      out.push(toList(p, f.list));
    } else {
      const p = b.tagName === 'LI' && isList(b.parentElement) ? unlist(b) : b;
      out.push(retag(p, f));
    }
  }
  return out;
}

/** Các khối đoạn (lá) chạm vùng chọn trong một gốc soạn thảo, theo thứ tự văn bản. */
export function blocksIn(r: Range, root: HTMLElement): HTMLElement[] {
  const all = Array.from(root.querySelectorAll<HTMLElement>(BLOCK_SEL)).filter((b) => !b.closest(SKIP_SEL));
  const hit = all.filter((b) => r.intersectsNode(b));
  // bỏ khối cha khi đã có khối con (li chứa danh sách con, blockquote chứa p…)
  const leaf = hit.filter((b) => !hit.some((o) => o !== b && b.contains(o) && (b.tagName !== 'LI' || !isList(o.parentElement) || o.parentElement !== b)));
  const res = leaf.filter((b) => {
    // mục danh sách có danh sách con: chỉ tính khi vùng chọn chạm phần chữ của chính mục
    if (b.tagName !== 'LI' || !b.querySelector('ol,ul')) return true;
    return Array.from(b.childNodes).some((n) => !isList(n as Element) && r.intersectsNode(n));
  });
  if (res.length) return res;
  const el = r.startContainer.nodeType === 1 ? (r.startContainer as HTMLElement) : r.startContainer.parentElement;
  const b = blockOf(el);
  return b ? [b] : [];
}

/* ---------- ô bảng ---------- */
const CELL_SKIP = ['width', 'height', 'min-width', 'max-width'];
export function readCellFmt(c: HTMLElement): CellFmt {
  const d = c.cloneNode(false) as HTMLElement;
  for (const k of CELL_SKIP) d.style.removeProperty(k);
  return { style: d.getAttribute('style') ?? '' };
}
export function applyCellFmt(c: HTMLElement, f: CellFmt) {
  const keep = CELL_SKIP.map((k) => [k, c.style.getPropertyValue(k)] as const).filter(([, v]) => v);
  if (f.style) c.setAttribute('style', f.style); else c.removeAttribute('style');
  for (const [k, v] of keep) c.style.setProperty(k, v);
}

/* ---------- hình, ảnh, hộp văn bản ---------- */
const OBJ_PROPS = ['border', 'border-radius', 'box-shadow', 'filter', 'opacity', 'outline', 'background', 'background-color', 'padding'];
const SVG_ATTRS = ['fill', 'stroke', 'stroke-width', 'stroke-dasharray', 'opacity'];
const svgShape = (el: HTMLElement) => (el.classList.contains('icon') ? null : el.querySelector('svg rect, svg ellipse, svg circle, svg path, svg polygon, svg line'));
export function readObjFmt(el: HTMLElement): ObjFmt {
  const style: Record<string, string> = {};
  for (const p of OBJ_PROPS) { const v = el.style.getPropertyValue(p); if (v) style[p] = v; }
  const sh = svgShape(el);
  const svg = sh ? Object.fromEntries(SVG_ATTRS.filter((a) => sh.hasAttribute(a)).map((a) => [a, sh.getAttribute(a)!])) : null;
  return { style, svg };
}
export function applyObjFmt(el: HTMLElement, f: ObjFmt) {
  for (const p of OBJ_PROPS) el.style.removeProperty(p);
  for (const [k, v] of Object.entries(f.style)) el.style.setProperty(k, v);
  if (f.svg && !el.classList.contains('icon')) {
    el.querySelectorAll('svg rect, svg ellipse, svg circle, svg path, svg polygon, svg line').forEach((sh) => {
      for (const [k, v] of Object.entries(f.svg!)) {
        if (k === 'fill' && (sh.getAttribute('fill') === 'none' || sh.tagName === 'line')) continue; // đường nét giữ không tô
        sh.setAttribute(k, v);
      }
    });
  }
}
