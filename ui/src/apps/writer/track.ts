/* Theo dõi thay đổi như Word: chữ thêm bọc <ins class="tc">, chữ xóa bọc <del class="tc">; dấu đoạn thêm (Enter) hoặc xóa (gộp đoạn)
   ghi ở khối: data-pm="ins|del", data-pma (người sửa), data-pmt (thời điểm) ↔ w:pPr/w:rPr/w:ins|w:del. Dấu đoạn của một khối là
   dấu KẾT THÚC khối đó: Từ chối dấu đoạn thêm / Chấp nhận dấu đoạn xóa = gộp khối với khối liền sau. */
export type Who = { author: string; time: string; cls: string };
import { resolveFmt, stripFmtMarks } from './fmt-track';
/** k: đổi định dạng chữ (fc), định dạng đoạn (pf), hàng bảng (row) */
export type RevItem = { el: HTMLElement; pm: boolean; k?: 'fc' | 'pf' | 'row' };

const BLK = 'p, h1, h2, h3, h4, h5, h6, li, blockquote, pre';
const isBlk = (e: Element | null): e is HTMLElement => !!e && e.matches(BLK);
const NESTED = /^(UL|OL|TABLE|P|DIV|H[1-6]|BLOCKQUOTE|PRE|HR)$/;
/** đối tượng tính như một ký tự */
const ATOM = 'img, svg, canvas, sup.fnref, .eq, .fld, .kobj, .chart, .shape, .wsh, .tabst, br, [contenteditable="false"]';
const isGap = (n: Node) => n.nodeType === 1 && (n as Element).matches('.pg-gap, a.bm, .hpm');
const up = (n: Node | null): HTMLElement | null => (n ? (n.nodeType === 1 ? (n as HTMLElement) : n.parentElement) : null);
export const blockOf = (n: Node | null) => up(n)?.closest<HTMLElement>(BLK) ?? null;
const realText = (s: string) => s.replace(/[\u200B\u2060]/g, '');

const stamp = (el: HTMLElement, w: Who) => { el.className = 'tc ' + w.cls; el.dataset.author = w.author; el.dataset.time = w.time; return el; };
const mine = (el: HTMLElement | null | undefined, w: Who) => !!el && (el.dataset.author ?? '') === w.author;
const setPm = (b: HTMLElement, k: 'ins' | 'del', w: Who) => { b.dataset.pm = k; b.dataset.pma = w.author; b.dataset.pmt = w.time; };
const clearPm = (b: HTMLElement) => { delete b.dataset.pm; delete b.dataset.pma; delete b.dataset.pmt; };
const copyPm = (to: HTMLElement, from: HTMLElement) => { clearPm(to); if (from.dataset.pm) { to.dataset.pm = from.dataset.pm; to.dataset.pma = from.dataset.pma ?? ''; to.dataset.pmt = from.dataset.pmt ?? ''; } };

/** các nút dòng của chính khối (không tính danh sách lồng bên trong mục) */
const inlineKids = (b: HTMLElement) => { const o: ChildNode[] = []; for (const k of Array.from(b.childNodes)) { if (k.nodeType === 1 && NESTED.test((k as Element).tagName)) break; o.push(k); } return o; };
const holderBr = (k: ChildNode): boolean => k.nodeType === 1 && (k as Element).tagName === 'BR';
/** khối còn chữ hoặc đối tượng (bỏ qua dấu xuống dòng giữ chỗ) */
export function hasContent(b: HTMLElement): boolean {
  const ks = inlineKids(b);
  return ks.some((k, i) => (k.nodeType === 3 ? !!realText((k as Text).data) : k.nodeType === 1 && !isGap(k) && !(holderBr(k) && i === ks.length - 1) && (!!realText(k.textContent ?? '') || (k as Element).matches(ATOM) || !!(k as Element).querySelector(ATOM))));
}
/** khối chữ liền sau trong cùng vùng chứa (thân, ô bảng); giữa hai khối có bảng/dấu ngắt thì không gộp được */
export function nextBlock(b: HTMLElement, root: HTMLElement): HTMLElement | null {
  let n: Element | null = b.tagName === 'LI' ? b.querySelector(':scope > ul > li, :scope > ol > li') : null;
  if (n) return n as HTMLElement;
  let c: Element = b;
  for (;;) {
    n = c.nextElementSibling;
    while (n && n.matches('.pg-gap, a.bm')) n = n.nextElementSibling;
    if (n) break;
    const p = c.parentElement;
    if (!p || p === root || /^(TD|TH)$/.test(p.tagName)) return null;
    c = p;
  }
  while (n && /^(UL|OL|DIV)$/.test(n.tagName) && !n.matches('.brk, .toc, .biblio, .cols')) n = n.firstElementChild;
  return n && isBlk(n) ? n : null;
}
/** Gộp khối b với khối liền sau (xóa dấu đoạn của b). Khối b trống → biến mất, khối sau giữ định dạng của nó */
export function mergeNext(b: HTMLElement, root: HTMLElement): boolean {
  const n = nextBlock(b, root);
  if (!n) { clearPm(b); return false; }
  const drop = (x: HTMLElement) => { const p = x.parentElement; x.remove(); if (p && /^(UL|OL)$/.test(p.tagName) && !p.querySelector('li')) p.remove(); };
  if (!hasContent(b) && !b.querySelector('ul, ol')) { for (const k of Array.from(b.childNodes)) if (k.nodeType === 1 && (k as Element).matches('a.bm')) n.insertBefore(k, n.firstChild); drop(b); return true; }
  const ks = inlineKids(b), last = ks[ks.length - 1];
  if (last && holderBr(last) && ks.length > 1) last.remove();
  const ref = Array.from(b.childNodes).find((k) => k.nodeType === 1 && NESTED.test((k as Element).tagName)) ?? null;
  if (hasContent(n)) for (const k of inlineKids(n)) b.insertBefore(k, ref);
  copyPm(b, n);
  // danh sách con của mục vừa gộp: ở lại dưới khối đã gộp
  const sub = Array.from(n.children).filter((k) => /^(UL|OL)$/.test(k.tagName));
  if (sub.length && !b.contains(n)) { if (b.tagName === 'LI') b.append(...sub); else b.after(...sub); }
  drop(n);
  return true;
}

/* ---------- hàng bảng ---------- */
const setRv = (r: HTMLElement, k: 'ins' | 'del', w: Who) => { r.dataset.rv = k; r.dataset.rva = w.author; r.dataset.rvt = w.time; };
/** Xóa hàng có theo dõi: hàng mình vừa thêm thì xóa thật, còn lại đánh dấu xóa cả hàng và chữ trong hàng */
export function trackRows(rows: HTMLTableRowElement[], root: HTMLElement, w: Who) {
  for (const r of rows.slice().reverse()) {
    if (r.dataset.rv === 'del') continue;
    if (r.dataset.rv === 'ins' && r.dataset.rva === w.author) { resolveFmt(r, 'row', false); continue; }
    for (const c of Array.from(r.cells)) { const q = document.createRange(); q.selectNodeContents(c); trackDelete(q, root, w); }
    setRv(r, 'del', w);
  }
}

/* ---------- xóa có theo dõi ---------- */
/** nút chữ/đối tượng nằm trong vùng r (đã cắt chữ ở hai đầu) */
function leaves(r: Range, root: HTMLElement): Node[] {
  let { startContainer: sc, endContainer: ec } = r; const { startOffset: so, endOffset: eo } = r;
  if (ec.nodeType === 3 && eo > 0 && eo < (ec as Text).length) (ec as Text).splitText(eo);
  if (sc.nodeType === 3 && so > 0 && so < (sc as Text).length) { const t = (sc as Text).splitText(so); if (ec === sc) ec = t; sc = t; }
  else if (sc.nodeType === 3 && so >= (sc as Text).length && sc !== ec) { /* đầu vùng ở cuối nút: nút này không thuộc vùng */ }
  const q = document.createRange(); q.selectNodeContents(root);
  const w = document.createRange();
  try {
    if (sc.nodeType === 3) { if (so >= (sc as Text).length && so > 0 && sc === r.startContainer) w.setStartAfter(sc); else w.setStartBefore(sc); } else w.setStart(sc, so);
    if (ec.nodeType === 3) { if (eo === 0) w.setEndBefore(ec); else w.setEndAfter(ec); } else w.setEnd(ec, eo);
  } catch { return []; }
  const out: Node[] = [];
  const top = up(w.commonAncestorContainer)!;
  const inR = (n: Node) => { const x = document.createRange(); x.selectNode(n); return w.compareBoundaryPoints(Range.START_TO_START, x) <= 0 && w.compareBoundaryPoints(Range.END_TO_END, x) >= 0; };
  const walk = (n: Node) => {
    if (!w.intersectsNode(n) || isGap(n)) return;
    if (n.nodeType === 3) { if ((n as Text).data && inR(n) && !(/^\s*$/.test((n as Text).data) && !blockOf(n))) out.push(n); return; }
    if (n.nodeType !== 1) return;
    if (n !== root && (n as Element).matches(ATOM)) { if (inR(n)) out.push(n); return; }
    for (const k of Array.from(n.childNodes)) walk(k);
  };
  walk(top);
  return out;
}
/** nối hai dấu cùng loại, cùng người đứng sát nhau */
function joinTc(el: HTMLElement): HTMLElement {
  const same = (x: ChildNode | null): x is HTMLElement => !!x && x.nodeType === 1 && (x as Element).tagName === el.tagName && (x as Element).classList.contains('tc') && (x as HTMLElement).dataset.author === el.dataset.author;
  const side = (d: 'previousSibling' | 'nextSibling') => { let x = el[d] as ChildNode | null; while (x && x.nodeType === 3 && !(x as Text).data) { const y = x[d] as ChildNode | null; x.remove(); x = y; } return x; };
  const p = side('previousSibling'); if (same(p)) { while (el.firstChild) p.appendChild(el.firstChild); el.remove(); el = p; }
  const n = side('nextSibling'); if (same(n)) { while (n.firstChild) el.appendChild(n.firstChild); n.remove(); }
  return el;
}
/** thay mốc con trỏ tạm bằng con trỏ thật */
function settleCaret(caret: Text) {
  const s = window.getSelection(); if (!s) { caret.remove(); return; }
  const blk = blockOf(caret), q = document.createRange();
  const side = (k: 'previousSibling' | 'nextSibling'): Text | null => { // nút chữ sát mốc, trong cùng khối
    for (let c: Node = caret; ;) {
      for (let x = c[k] as Node | null; x; x = x[k] as Node | null) { const d = deep(x, k === 'previousSibling'); if (d) return d.nodeType === 3 ? (d as Text) : null; if (x.nodeType === 1 && NESTED.test((x as Element).tagName)) return null; }
      const p = c.parentNode; if (!p || p === blk || !blk?.contains(p)) return null; c = p;
    }
  };
  const pv = side('previousSibling'), nx = pv ? null : side('nextSibling');
  if (blk && !hasContent(blk) && !blk.querySelector('br')) { caret.replaceWith(document.createElement('br')); q.setStart(blk, 0); }
  else if (pv) {
    // chữ thêm còn lại kết thúc bằng dấu cách ở cuối đoạn: trình duyệt coi như không có, lần Backspace sau xóa lố một ký tự
    if (/ $/.test(pv.data) && up(pv)?.closest('ins.tc') && !beside(caret, 1, false)) pv.replaceData(pv.length - 1, 1, '\u00a0');
    q.setStart(pv, pv.length); caret.remove();
  } else if (nx) { q.setStart(nx, 0); caret.remove(); }
  else q.setStart(caret, 1); // cạnh đối tượng (ảnh, trường…): giữ ký tự rỗng làm chỗ đứng cho con trỏ
  q.collapse(true); s.removeAllRanges(); s.addRange(q);
}
/** Xóa vùng r có theo dõi. Chữ do chính mình vừa thêm thì xóa thật, chữ đã đánh dấu xóa giữ nguyên. Con trỏ: back = đầu vùng */
export function trackDelete(r: Range, root: HTMLElement, w: Who, back = true): boolean {
  const all = Array.from(root.querySelectorAll<HTMLElement>(BLK)).filter((b) => r.intersectsNode(b));
  // khối có dấu đoạn nằm trong vùng: mọi khối trừ khối chứa điểm cuối
  const endB = blockOf(r.endContainer), startB = blockOf(r.startContainer);
  const marks = all.filter((b) => b !== endB && !b.contains(endB) ? true : b !== endB && b.contains(endB) && b === startB).filter((b) => nextBlock(b, root));
  const ns = leaves(r, root);
  let first: HTMLElement | null = null, last: HTMLElement | null = null, did = false;
  const at0: [Node, number] = [r.startContainer, r.startOffset];
  const caret = document.createTextNode('\u200B'); // mốc con trỏ tạm
  let placed = false;
  const putCaret = (ref: Node, after: boolean) => { ref.parentNode?.insertBefore(caret, after ? ref.nextSibling : ref); placed = true; };
  for (const n of ns) {
    const del = up(n)!.closest<HTMLElement>('del.tc');
    if (del) { first ??= del; last = del; continue; }
    const ins = up(n)!.closest<HTMLElement>('ins.tc');
    if (ins && mine(ins, w)) { // chữ mình vừa thêm: xóa thật
      if (!placed) putCaret(n, false);
      (n as ChildNode).remove(); did = true;
      if (!realText(ins.textContent ?? '') && !ins.querySelector(ATOM)) { if (ins.contains(caret)) ins.before(caret); ins.remove(); }
      continue;
    }
    const pv = n.previousSibling, d = pv && pv === last && !(pv as Element).matches?.('ins') ? last : null;
    if (d && mine(d, w)) { d.appendChild(n); did = true; continue; }
    const e = stamp(document.createElement('del'), w); n.parentNode!.insertBefore(e, n); e.appendChild(n); did = true;
    first ??= e; last = e;
  }
  if (first) { first = joinTc(first); if (!last?.isConnected) last = first; else last = joinTc(last); if (!first.isConnected) first = last; }
  if (first && last) { if (back && placed) { /* giữ mốc ở chữ đã xóa thật */ } else { caret.remove(); putCaret(back ? first : last, !back); } }
  if (!placed) { const p = document.createRange(); try { p.setStart(at0[0], at0[1]); p.insertNode(caret); placed = true; } catch { /* vị trí đã mất */ } }
  // dấu đoạn: từ dưới lên để gộp liên tiếp
  for (const b of marks.reverse()) {
    if (!b.isConnected || b.dataset.pm === 'del') continue;
    did = true;
    if (b.dataset.pm === 'ins' && (b.dataset.pma ?? '') === w.author) mergeNext(b, root); else setPm(b, 'del', w);
  }
  // vùng xóa đi từ ngoài vào bảng: hàng nằm trọn trong vùng cũng xóa
  for (const tr of Array.from(root.querySelectorAll<HTMLTableRowElement>('table tr')).reverse()) {
    if (!r.intersectsNode(tr) || tr.classList.contains('pg-gap') || tr.dataset.rv === 'del') continue;
    const t = tr.closest('table')!, c = r.commonAncestorContainer; if (t === c || t.contains(c)) continue;
    const x = document.createRange(); x.selectNode(tr); if (r.compareBoundaryPoints(Range.START_TO_START, x) > 0 || r.compareBoundaryPoints(Range.END_TO_END, x) < 0) continue;
    if (tr.dataset.rv === 'ins' && tr.dataset.rva === w.author) { if (!tr.contains(caret)) resolveFmt(tr, 'row', false); } else setRv(tr, 'del', w);
    did = true;
  }
  const s = window.getSelection();
  if (caret.isConnected && s) {
    // xóa về phía trước qua dấu đoạn: con trỏ sang đoạn sau, ngược lại đứng ở đầu vùng
    if (!back && !ns.length && marks.length && marks[0].isConnected && marks[0].dataset.pm === 'del') { const nx = nextBlock(marks[0], root); if (nx) { caret.remove(); nx.insertBefore(caret, nx.firstChild); } }
    if (back && !ns.length && marks.length) { const b0 = marks[marks.length - 1]; if (b0.isConnected && b0.dataset.pm === 'del') { const ks = inlineKids(b0), l = ks[ks.length - 1]; caret.remove(); if (l && holderBr(l)) b0.insertBefore(caret, l); else if (l) l.after(caret); else b0.appendChild(caret); } }
    settleCaret(caret);
  } else caret.remove();
  return did;
}

/** Vùng cần xóa khi con trỏ không bôi đen: một ký tự/từ/dòng, bỏ qua chữ đã đánh dấu xóa */
export function extendForDelete(inputType: string, root: HTMLElement): Range | null {
  const s = window.getSelection(); if (!s?.rangeCount) return null;
  if (!s.isCollapsed) return s.getRangeAt(0);
  const back = inputType.includes('Backward');
  const gran = /Word/.test(inputType) ? 'word' : /Line/.test(inputType) ? 'lineboundary' : 'character';
  const mod = (s as unknown as { modify: (a: string, b: string, c: string) => void }).modify.bind(s);
  for (let i = 0; i < 4000; i++) {
    const a0 = s.anchorNode, o0 = s.anchorOffset, b0 = blockOf(a0);
    // sát mép chữ đã xóa: nhảy qua cả cụm một lần
    const near = beside(s.anchorNode!, s.anchorOffset, back);
    const dl = near ? up(near)?.closest<HTMLElement>('del.tc') : null;
    if (dl && root.contains(dl)) { const q = document.createRange(); if (back) q.setStartBefore(dl); else q.setStartAfter(dl); q.collapse(true); s.removeAllRanges(); s.addRange(q); if (s.anchorNode === a0 && s.anchorOffset === o0) return null; continue; }
    mod('extend', back ? 'backward' : 'forward', gran);
    if (s.isCollapsed) return null;
    const r = s.getRangeAt(0);
    if (!root.contains(r.startContainer) || !root.contains(r.endContainer)) return null;
    const txt = realText(r.toString()), atom = !!r.cloneContents().querySelector(ATOM);
    const cross = blockOf(r.startContainer) !== blockOf(r.endContainer);
    if (txt || atom || cross) {
      if (cross) { // qua dấu đoạn: dấu đoạn đã xóa rồi thì đi tiếp vào đoạn kia
        const f = back ? blockOf(r.startContainer) : b0;
        if (f?.dataset.pm === 'del' && !txt) { if (back) s.collapse(r.startContainer, r.startOffset); else s.collapse(r.endContainer, r.endOffset); continue; }
      }
      return r;
    }
    if (back) s.collapse(r.startContainer, r.startOffset); else s.collapse(r.endContainer, r.endOffset);
    if (s.anchorNode === a0 && s.anchorOffset === o0) return null;
  }
  return null;
}
/** nút có nội dung sát con trỏ trong cùng khối */
function beside(n: Node, o: number, back: boolean): Node | null {
  if (n.nodeType === 3 && realText(back ? (n as Text).data.slice(0, o) : (n as Text).data.slice(o))) return n;
  const b = blockOf(n); if (!b) return null;
  const dir = back ? 'previousSibling' : 'nextSibling';
  let q: Node | null = n.nodeType === 3 ? n : n.childNodes[back ? o - 1 : o] ?? null;
  if (q && n.nodeType !== 3) { const d = deep(q, back); if (d) return d; } else if (!q) q = null;
  let c: Node = q ?? n;
  if (!q && n === b) return null;
  for (;;) {
    let k = c[dir] as Node | null;
    while (k) { const d = deep(k, back); if (d) return d; k = k[dir] as Node | null; }
    const p = c.parentNode; if (!p || p === b || !b.contains(p)) return null;
    c = p;
  }
}
function deep(n: Node, back: boolean): Node | null {
  if (n.nodeType === 3) return realText((n as Text).data) ? n : null;
  if (n.nodeType !== 1 || isGap(n)) return null;
  if ((n as Element).matches(ATOM)) return n;
  const ks = Array.from(n.childNodes); if (back) ks.reverse();
  for (const k of ks) { const d = deep(k, back); if (d) return d; }
  return null;
}

/* ---------- thêm có theo dõi ---------- */
/** con trỏ đang trong chữ đã xóa → ra ngay sau cụm đó */
export function leaveDel(root: HTMLElement) {
  const s = window.getSelection(); if (!s?.rangeCount) return;
  const d = up(s.anchorNode)?.closest<HTMLElement>('del.tc'); if (!d || !root.contains(d)) return;
  // đứng ở đầu cụm (vừa Backspace xong): chữ gõ vào nằm trước chữ đã xóa; còn lại nằm sau cụm
  const h = document.createRange(); h.setStart(d, 0); h.setEnd(s.anchorNode!, s.anchorOffset); const head = !realText(h.toString());
  const r = document.createRange(); if (head) r.setStartBefore(d); else r.setStartAfter(d); r.collapse(true); s.removeAllRanges(); s.addRange(r);
}
/** chữ đứng ngay trước nút n trong cùng khối */
function beforeTx(n: Node): string {
  const b = blockOf(n); if (!b) return '';
  const r = document.createRange(); r.setStart(b, 0); r.setEndBefore(n); return r.toString().replace(/[\u200B\u2060]/g, '').slice(-1);
}
/** chèn chữ tại con trỏ (vùng bôi đen được đánh dấu xóa trước) */
export function trackText(t: string, root: HTMLElement, w: Who) {
  const s = window.getSelection(); if (!s?.rangeCount) return;
  if (!s.isCollapsed) trackDelete(s.getRangeAt(0), root, w, false);
  leaveDel(root);
  const r = s.getRangeAt(0), own = up(s.anchorNode)?.closest<HTMLElement>('ins.tc') ?? null;
  const put = (n: Text, o: number) => {
    n.insertData(o, t);
    // dấu cách ở mép chữ bị trình duyệt gộp mất: tạm giữ bằng khoảng trắng cứng, gõ tiếp chữ thì trả về dấu cách thường (như khi gõ không theo dõi)
    const e = o + t.length, d = n.data;
    if (o > 0 && d[o - 1] === '\u00a0' && t[0] !== ' ' && t[0] !== '\u00a0' && o > 1 && !/\s/.test(d[o - 2])) n.replaceData(o - 1, 1, ' ');
    else if (o === 1 && d[0] === '\u00a0' && t[0] !== ' ' && /[^\s]$/.test(beforeTx(n))) n.replaceData(0, 1, ' ');
    if (n.data[e - 1] === ' ' && (e === n.length || (e > 1 && /\s/.test(n.data[e - 2])))) n.replaceData(e - 1, 1, '\u00a0');
    s.collapse(n, e);
  };
  if (own && mine(own, w)) { if (r.startContainer.nodeType === 3) { put(r.startContainer as Text, r.startOffset); return; } const x = document.createTextNode(t); r.insertNode(x); s.collapse(x, t.length); return; }
  const b = blockOf(r.startContainer), ks = b ? inlineKids(b) : [];
  // ins của chính mình nằm ngay trước con trỏ: gõ tiếp vào đó
  const pv = r.startContainer.nodeType === 3 ? (r.startOffset === 0 ? r.startContainer.previousSibling : null) : r.startContainer.childNodes[r.startOffset - 1] ?? null;
  if (pv?.nodeType === 1 && (pv as Element).matches('ins.tc') && mine(pv as HTMLElement, w)) { const l = pv.lastChild; if (l?.nodeType === 3) { put(l as Text, (l as Text).length); return; } }
  const ins = stamp(document.createElement('ins'), w); const x = document.createTextNode(''); ins.appendChild(x);
  const br = b && !hasContent(b) && ks.length ? ks[ks.length - 1] : null;
  if (br && holderBr(br) && (r.startContainer === b || r.startContainer === br)) br.replaceWith(ins); else r.insertNode(ins);
  put(x, 0);
}
/** bộ gõ (IME) vừa chốt cụm chữ len ký tự ngay trước con trỏ: bọc thành chữ thêm */
export function trackComposed(len: number, root: HTMLElement, w: Who) {
  const s = window.getSelection(); const n = s?.anchorNode;
  if (!len || !s?.isCollapsed || n?.nodeType !== 3 || !root.contains(n)) return;
  if (mine(up(n)!.closest<HTMLElement>('ins.tc'), w)) return;
  const o = s.anchorOffset, a = Math.max(0, o - len); if (o <= a) return;
  const t = n as Text; if (o < t.length) t.splitText(o); const x = a > 0 ? t.splitText(a) : t;
  const e = stamp(document.createElement('ins'), w); x.parentNode!.insertBefore(e, x); e.appendChild(x); joinTc(e);
  s.collapse(x, x.length);
}
/** sau khi trình duyệt tách đoạn (Enter): dấu đoạn mới là dấu của phần phía trên con trỏ */
export function trackSplit(before: { block: HTMLElement | null; prev: Element | null; pm: string }, w: Who) {
  const b1 = blockOf(window.getSelection()?.anchorNode ?? null); if (!b1) return;
  let pv = b1.previousElementSibling; while (pv?.matches('.pg-gap, a.bm')) pv = pv.previousElementSibling;
  if (!isBlk(pv) || (b1 === before.block && pv === before.prev)) return;
  setPm(pv, 'ins', w);
}
/** HTML dán/chèn vào con trỏ, mọi chữ là chữ thêm. Khối: đoạn đang đứng tách tại con trỏ, khối đầu và cuối nối vào hai nửa như Word */
export const trackHtml = (html: string, root: HTMLElement, w: Who, mark?: boolean): boolean => putHtml(html, root, w, mark);
/** Dán không theo dõi thay đổi, cùng cách nối hai nửa đoạn. mark = phần chép gồm cả dấu đoạn cuối (không thì chữ sau con trỏ nối tiếp khối cuối) */
export const plainHtml = (html: string, root: HTMLElement, mark: boolean): boolean => putHtml(html, root, null, mark);
const APPLE = typeof navigator !== 'undefined' && /Apple/.test(navigator.vendor ?? '');
/** Lệnh insertHTML của trình duyệt. WebKit (bản Mac) nhét thêm phông, cỡ chữ của đoạn vào phần chèn, nuốt dấu cách cuối đoạn và có lúc
    không chèn gì (sau dấu trang, nhiều ảnh liền nhau, bảng vào đoạn trống) → trên Mac chèn thẳng vào tài liệu */
export function insertHtmlCmd(html: string): boolean {
  if (APPLE && window.getSelection()?.rangeCount) {
    const root = up(window.getSelection()?.anchorNode ?? null)?.closest<HTMLElement>('[contenteditable="true"]');
    // khối (bảng, mục lục…) chèn khi sau con trỏ còn chữ: phần chữ đó vẫn là đoạn riêng, giữ nguyên kiểu (đề mục không bị nhập vào đoạn trống đi kèm khối)
    const cur = blockOf(window.getSelection()!.anchorNode), rest = document.createRange(), sr = window.getSelection()!.getRangeAt(0);
    if (cur?.contains(sr.endContainer)) { rest.setStart(sr.endContainer, sr.endOffset); rest.setEnd(cur, cur.childNodes.length); }
    const m = realText(rest.toString()) ? /^([^]*<\/(?:table|div)>|<hr[^>]*>)<p><br><\/p>$/i.exec(html) : null;
    if (root && (m ? plainHtml(m[1], root, true) : plainHtml(html, root, false))) { root.dispatchEvent(new InputEvent('input', { bubbles: true })); return true; }
  }
  return document.execCommand('insertHTML', false, html);
}
function putHtml(html: string, root: HTMLElement, w: Who | null, mark?: boolean): boolean {
  const s = window.getSelection(); if (!s?.rangeCount) return false;
  if (!s.isCollapsed) { if (w) trackDelete(s.getRangeAt(0), root, w, false); else if (!plainDelete(s.getRangeAt(0), root)) s.getRangeAt(0).deleteContents(); }
  if (w) leaveDel(root);
  const tpl = document.createElement('template'); tpl.innerHTML = html; const f = tpl.content;
  f.querySelectorAll('ins.tc, del.tc').forEach((e) => (e.tagName === 'DEL' ? e.remove() : e.replaceWith(...Array.from(e.childNodes))));
  f.querySelectorAll('[data-pm]').forEach((e) => clearPm(e as HTMLElement)); stripFmtMarks(f);
  // vùng chép của trình duyệt có nút chữ trống giữa các khối
  for (const n of Array.from(f.childNodes)) if (n.nodeType === 8 || (n.nodeType === 1 && /^(META|STYLE|LINK|TITLE)$/.test((n as Element).tagName))) n.remove();
  const isB = (n: Node) => n.nodeType === 1 && NESTED.test((n as Element).tagName);
  const groups: ({ b: HTMLElement } | { i: Node[] })[] = [];
  for (const n of Array.from(f.childNodes)) {
    if (isB(n)) { groups.push({ b: n as HTMLElement }); continue; }
    const g = groups[groups.length - 1];
    if (n.nodeType === 3 && !(n as Text).data.trim() && (!g || 'b' in g)) continue;
    if (g && 'i' in g) g.i.push(n); else groups.push({ i: [n] });
  }
  if (!groups.length) return false;
  const wrap = (ns: Node[]) => { const e = w ? stamp(document.createElement('ins'), w) : document.createElement('i'); e.append(...ns); return e; };
  const bare = (e: HTMLElement) => { if (!w) e.replaceWith(...Array.from(e.childNodes)); }; // không theo dõi: vỏ chỉ dùng tạm khi chèn
  const cur = blockOf(s.anchorNode), r = s.getRangeAt(0);
  const own = up(s.anchorNode)?.closest<HTMLElement>('ins.tc') ?? null;
  const kids = (g: (typeof groups)[number]) => ('i' in g ? g.i : Array.from(g.b.childNodes));
  if (groups.length === 1 && !(mark && 'b' in groups[0] && cur) && ('i' in groups[0] || (isBlk(groups[0].b) && cur))) {
    const ns = kids(groups[0]).filter((n) => !holderBr(n as ChildNode)); if (!ns.length) return true;
    const x = !w || (own && mine(own, w)) ? null : wrap(ns), l = ns[ns.length - 1];
    if (cur && !hasContent(cur)) cur.querySelector(':scope > br')?.remove();
    if (x) r.insertNode(x); else { const q = document.createDocumentFragment(); q.append(...ns); r.insertNode(q); }
    const e = document.createRange(); if (l.nodeType === 3) e.setStart(l, (l as Text).length); else e.setStartAfter(l); e.collapse(true); s.removeAllRanges(); s.addRange(e);
    return true;
  }
  if (!cur || cur.tagName === 'LI' && cur.querySelector('ul, ol')) return false;
  // tách đoạn đang đứng
  const q = document.createRange(); q.setStart(r.startContainer, r.startOffset); q.setEnd(cur, cur.childNodes.length);
  const tail = cur.cloneNode(false) as HTMLElement; tail.removeAttribute('id'); tail.removeAttribute('data-ox'); tail.appendChild(q.extractContents());
  tail.querySelectorAll('ins.tc, del.tc').forEach((e) => { if (!realText(e.textContent ?? '') && !e.querySelector(ATOM)) e.remove(); });
  cur.after(tail); if (w) setPm(cur, 'ins', w);
  const fix = (b: HTMLElement) => { if (!hasContent(b) && !b.querySelector('br')) b.appendChild(document.createElement('br')); };
  let g = groups.slice();
  const headEmpty = !hasContent(cur);
  if (!headEmpty && ('i' in g[0] || isBlk(g[0].b))) { const m = wrap(kids(g[0])); cur.append(m); bare(m); g = g.slice(1); }
  let after: HTMLElement = cur, lastEl: HTMLElement | null = null, tailIns: HTMLElement | null = null;
  const lg = g[g.length - 1];
  if (lg && 'i' in lg) { tailIns = wrap(lg.i); tail.insertBefore(tailIns, tail.firstChild); g = g.slice(0, -1); }
  for (const x of g) {
    let b: HTMLElement; if ('i' in x) { b = document.createElement('p'); b.append(...x.i); } else b = x.b;
    if (w) for (const t of [b, ...Array.from(b.querySelectorAll<HTMLElement>(BLK + ', td, th'))]) {
      if (!t.matches(BLK + ', td, th')) continue;
      const ks = inlineKids(t).filter((k) => !holderBr(k) && !(k.nodeType === 3 && !(k as Text).data.trim()));
      if (ks.length) { const m = wrap([]); t.insertBefore(m, ks[0]); m.append(...ks); }
      if (isBlk(t) && !t.closest('td, th')) setPm(t, 'ins', w);
    }
    if (w) for (const r of Array.from(b.querySelectorAll<HTMLElement>('tr'))) setRv(r, 'ins', w);
    after.after(b); after = b; lastEl = b;
  }
  if (headEmpty && lastEl) { for (const a of ['id', 'data-ox']) if (cur.hasAttribute(a)) tail.setAttribute(a, cur.getAttribute(a)!); cur.remove(); } else fix(cur); // dán ở đầu đoạn: đoạn cũ vẫn là chính nó
  if (!w && !tailIns && !mark) {
    // phần chép không gồm dấu đoạn cuối: chữ sau con trỏ nối tiếp ngay sau chữ vừa dán (đoạn trống thừa thì bỏ)
    const l = lastEl ?? cur, e = document.createRange();
    if (isBlk(l) && l.tagName !== 'LI') {
      const ks = inlineKids(l), k = ks[ks.length - 1];
      if (hasContent(tail)) { if (k && holderBr(k) && ks.length > 1) k.remove(); const m = document.createTextNode('\u200B'); l.append(m, ...Array.from(tail.childNodes)); e.setStart(m, 1); }
      else { if (k) { if (holderBr(k)) e.setStartBefore(k); else e.setStartAfter(k); } else e.setStart(l, 0); }
      tail.remove(); e.collapse(true); s.removeAllRanges(); s.addRange(e); return true;
    }
  }
  fix(tail);
  const e = document.createRange(); if (tailIns) e.setStartAfter(tailIns); else e.setStart(tail, 0); e.collapse(true); if (tailIns && !w) { const m = document.createTextNode('\u200B'); tailIns.after(m); bare(tailIns); e.setStart(m, 1); e.collapse(true); } s.removeAllRanges(); s.addRange(e);
  return true;
}

/* ---------- danh sách thay đổi, chấp nhận / từ chối ---------- */
/** Gom các dấu liền nhau cùng loại, cùng người thành một thay đổi như Word (gõ "A⏎B" là một chỗ chèn) */
export function groupRevs(items: RevItem[], root: Element): RevItem[][] {
  const kind = (x: RevItem) => (x.k === 'row' ? x.el.dataset.rv : x.k ? x.k : x.pm ? x.el.dataset.pm : x.el.tagName.toLowerCase());
  const who = (x: RevItem) => (x.k === 'row' ? x.el.dataset.rva : x.k === 'pf' ? x.el.dataset.pfa : x.pm ? x.el.dataset.pma : x.el.dataset.author) ?? '';
  const clean = (a: Node, aIn: boolean, b: Node | null, blk: Node) => { // không có chữ giữa a và b (b rỗng: tới cuối khối; aIn: từ đầu khối)
    const r = document.createRange();
    if (aIn) r.setStart(blk, 0); else r.setStartAfter(a);
    if (b) r.setEndBefore(b); else { const ks = inlineKids(blk as HTMLElement); if (ks.length) r.setEndAfter(ks[ks.length - 1]); else r.setEnd(blk, 0); }
    if (r.collapsed) return true;
    const f = r.cloneContents(); f.querySelectorAll('.pg-gap').forEach((x) => x.remove());
    const br = f.lastChild; if (!b && br && holderBr(br)) br.remove();
    return !realText(f.textContent ?? '') && !f.querySelector(ATOM);
  };
  const out: RevItem[][] = [];
  const row = (x: RevItem) => (x.k === 'row' ? x.el : null);
  const nextRow = (r: Element) => { let n = r.nextElementSibling; while (n?.classList.contains('pg-gap')) n = n.nextElementSibling; return n; };
  let last: HTMLElement | null = null; // hàng thêm/xóa đang gom: chữ thêm/xóa trong hàng và các hàng liền sau cùng một thay đổi
  for (const x of items) {
    const g = out[out.length - 1], p = g?.[g.length - 1], h = g?.[0];
    if (last && h && kind(h) === kind(x) && who(h) === who(x)) {
      if (row(x) ? nextRow(last) === x.el : !x.k && last.contains(x.el)) { g.push(x); last = row(x) ?? last; continue; }
    }
    last = row(x);
    if (x.k) { if (x.k === 'fc' && p?.k === 'fc' && who(p) === who(x) && p.el.dataset.fo === x.el.dataset.fo && blockOf(p.el) === blockOf(x.el) && clean(p.el, false, x.el, blockOf(x.el)!)) g.push(x); else out.push([x]); continue; }
    if (p?.k) { out.push([x]); continue; }
    let ok = !!p && kind(p) === kind(x) && who(p) === who(x);
    if (ok) {
      const bp = p!.pm ? p!.el : blockOf(p!.el), bx = x.pm ? x.el : blockOf(x.el);
      if (!bp || !bx) ok = false;
      else if (!p!.pm && !x.pm) ok = bp === bx && !p!.el.contains(x.el) && clean(p!.el, false, x.el, bp);
      else if (!p!.pm && x.pm) ok = bp === bx && clean(p!.el, false, null, bp);
      else if (p!.pm) { ok = nextBlock(bp, root as HTMLElement) === bx && (x.pm ? !hasContent(bx) : clean(bx, true, x.el, bx)); }
    }
    if (ok) g!.push(x); else out.push([x]);
  }
  return out;
}
/** mọi dấu thay đổi trong root theo thứ tự tài liệu (dấu đoạn đứng sau chữ của khối) */
export function listRevs(root: Element): RevItem[] {
  const out: RevItem[] = []; const wait: HTMLElement[] = [];
  const done = (n: Element | null) => { while (wait.length && (!n || !wait[wait.length - 1].contains(n) || (n.matches(BLK) && wait[wait.length - 1] !== n))) out.push({ el: wait.pop()!, pm: true }); };
  root.querySelectorAll<HTMLElement>('ins.tc, del.tc, .fc, [data-pm], [data-pf], tr[data-rv]').forEach((e) => { done(e); if (e.matches('[data-pf]')) out.push({ el: e, pm: false, k: 'pf' }); if (e.matches('.fc, tr[data-rv]')) out.push({ el: e, pm: false, k: e.matches('.fc') ? 'fc' : 'row' }); else if (e.matches('[data-pf]:not([data-pm])')) return; else if (e.matches('[data-pm]')) wait.push(e); else out.push({ el: e, pm: false }); });
  done(null);
  return out;
}
/** Chấp nhận/Từ chối một nhóm dấu: chữ trước, dấu đoạn từ dưới lên */
export function resolveRevs(items: RevItem[], accept: boolean, root: HTMLElement) {
  for (const { el, k } of items) if (k && k !== 'row') resolveFmt(el, k, accept);
  for (const { el } of items.filter((x) => !x.pm && !x.k)) {
    if (!el.isConnected) continue;
    const b = blockOf(el), par = el.parentNode as Element | null;
    if ((el.tagName === 'INS') === accept) el.replaceWith(...Array.from(el.childNodes)); else el.remove();
    par?.normalize();
    if (b?.isConnected && !hasContent(b) && !b.querySelector('br')) b.insertBefore(document.createElement('br'), Array.from(b.childNodes).find((k) => k.nodeType === 1 && NESTED.test((k as Element).tagName)) ?? null);
  }
  for (const { el } of items.filter((x) => x.pm).reverse()) {
    if (!el.isConnected || !el.dataset.pm) continue;
    if ((el.dataset.pm === 'ins') === accept) clearPm(el); else mergeNext(el, root);
  }
  for (const { el, k } of [...items].reverse()) if (k === 'row') resolveFmt(el, k, accept);
}
/** So sánh/Kết hợp: đoạn thêm (xóa) nguyên vẹn thì dấu đoạn cũng thêm (xóa). Đoạn thêm ở cuối vùng chứa: Word đánh dấu ở dấu đoạn
    của đoạn ngay trước (dấu đoạn cuối cùng không đổi được) */
export function markWholeParas(root: Element) {
  root.querySelectorAll<HTMLElement>(BLK).forEach((b) => {
    if (b.querySelector(BLK + ', table') || b.dataset.pm) return;
    const t = Array.from(b.querySelectorAll<HTMLElement>('ins.tc, del.tc')).filter((x) => !x.parentElement?.closest('ins.tc, del.tc'));
    if (!t.length || t.some((x) => x.tagName !== t[0].tagName)) return;
    const c = b.cloneNode(true) as HTMLElement; c.querySelectorAll('ins.tc, del.tc').forEach((x) => x.remove());
    if (hasContent(c)) return;
    const k = t[0].tagName === 'INS' ? 'ins' : 'del', w = { author: t[0].dataset.author ?? '', time: t[0].dataset.time ?? '', cls: '' };
    if (b.nextElementSibling) setPm(b, k, w);
    else if (k === 'ins' && isBlk(b.previousElementSibling)) setPm(b.previousElementSibling, 'ins', w);
  });
}

/** Sắp xóa dấu đoạn (Backspace ở đầu đoạn, Delete ở cuối đoạn) không theo dõi: dấu cách cuối đoạn trên bị trình duyệt nuốt khi gộp
    → đổi tạm thành khoảng trắng cứng, sau khi gộp softenNbspAtCaret trả lại dấu cách thường (Word giữ dấu cách này) */
export function keepJoinSpace(inputType: string, root: HTMLElement) {
  const s = window.getSelection(); if (!s?.isCollapsed || !s.anchorNode || !root.contains(s.anchorNode)) return;
  const back = inputType === 'deleteContentBackward'; if (!back && inputType !== 'deleteContentForward') return;
  const b = blockOf(s.anchorNode); if (!b || beside(s.anchorNode, s.anchorOffset, back)) return;
  let up1: HTMLElement | null = b;
  if (back) { let p = b.previousElementSibling; while (p?.matches('.pg-gap, a.bm')) p = p.previousElementSibling; up1 = isBlk(p) ? p : null; }
  if (!up1 || nextBlock(up1, root) === null) return;
  const ks = inlineKids(up1); let l: Node | null = null;
  for (const k of [...ks].reverse()) { l = deep(k, true); if (l) break; }
  if (l?.nodeType === 3 && / $/.test((l as Text).data)) (l as Text).replaceData((l as Text).length - 1, 1, '\u00a0');
}

/* ---------- xóa/gộp đoạn không theo dõi ---------- */
const boxOf = (b: Element, root: HTMLElement) => { const c = b.closest('td, th'); return c && root.contains(c) ? c : root; };
const KEPT = 'img, svg, canvas, sup.fnref, .eq, .fld, .kobj, .chart, .shape, .wsh';
/** Vùng bôi đen phủ cả tài liệu (Ctrl+A rồi gõ, xóa, dán) mà một đầu nằm trong bảng: còn một đoạn trống mang định dạng đoạn cuối như Word.
    Để trình duyệt tự xóa từng nút thì tệp 176 trang đứng hơn một phút. */
function wipeAll(r: Range, root: HTMLElement): boolean {
  const table = (n: Node) => { let t: Element | null = null; for (let e = up(n); e && e !== root; e = e.parentElement) if (e.tagName === 'TABLE') t = e; return t; };
  const ta = table(r.startContainer), tz = table(r.endContainer);
  if (r.collapsed || (ta && ta === tz) || (!ta && !tz) || !root.contains(r.startContainer) || !root.contains(r.endContainer)) return false;
  const q = document.createRange(), none = () => !realText(q.toString()).trim() && !q.cloneContents().querySelector(KEPT);
  q.setStart(root, 0); q.setEnd(r.startContainer, r.startOffset); if (!none()) return false;
  q.setStart(r.endContainer, r.endOffset); q.setEnd(root, root.childNodes.length); if (!none()) return false;
  const last = root.lastElementChild, p = (last?.tagName === 'P' ? last.cloneNode(false) : document.createElement('p')) as HTMLElement;
  if (p.dataset.push) p.style.marginTop = p.dataset.omt ?? ''; // bỏ khoảng đẩy sang trang của lần chia trang trước
  ['id', 'data-push', 'data-omt', 'data-ox', 'data-pm', 'data-pma', 'data-pmt'].forEach((k) => p.removeAttribute(k)); p.append(document.createElement('br'));
  root.replaceChildren(p); window.getSelection()?.collapse(p, 0);
  return true;
}
/** Xóa vùng bôi đen qua nhiều đoạn rồi nối hai đầu. Trình duyệt tự làm thì "nướng" kiểu tính được (giãn chữ căn đều, thụt dòng, cỡ px)
    vào đoạn nối, ngắt dòng sai cho tới khi mở lại tệp. Trả về false khi vùng không thuộc dạng này (cùng đoạn, khác ô…): để trình duyệt */
export function plainDelete(r: Range, root: HTMLElement): boolean {
  if (wipeAll(r, root)) return true;
  const a = blockOf(r.startContainer), z = blockOf(r.endContainer);
  if (r.collapsed || !a || !z || a === z || a.contains(z) || z.contains(a) || !root.contains(a) || !root.contains(z) || boxOf(a, root) !== boxOf(z, root)) return false;
  if (a.closest('.toc, .biblio') || z.closest('.toc, .biblio')) return false;
  const own = (b: HTMLElement, n: Node) => inlineKids(b).some((k) => k === n || k.contains(n)) || n === b;
  if (!own(a, r.startContainer) || !own(z, r.endContainer)) return false;
  const eo = r.endContainer, ez = r.endOffset, ka = inlineKids(a), kz = inlineKids(z);
  // đoạn đầu bị xóa trọn: dấu trang của nó đi theo chữ (cắt rồi dán chỗ khác thì liên kết, tham chiếu vẫn tới đúng chỗ), không dính sang đoạn sau
  const pre = document.createRange(); pre.setStart(a, 0); pre.setEnd(r.startContainer, r.startOffset);
  if (!pre.toString().replace(/\u200b/g, '') && !pre.cloneContents().querySelector('img, svg, table, .eq, .kobj, .fld')) a.querySelectorAll(':scope > a.bm').forEach((x) => { if (!r.startContainer.contains(x) || r.startContainer === a) x.remove(); });
  // giữa hai đoạn: đoạn, bảng, ngắt trang nằm trọn trong vùng
  const mid = document.createRange(); mid.setStartAfter(a); mid.setEndBefore(z); mid.deleteContents();
  const q = document.createRange();
  if (kz.length && !(eo === z && ez === 0)) { q.setStartBefore(kz[0]); q.setEnd(eo, ez); q.deleteContents(); }
  if (ka.length) { q.setStart(r.startContainer, r.startOffset); q.setEndAfter(ka[ka.length - 1]); q.deleteContents(); }
  const last = inlineKids(a).pop();
  const caret = document.createTextNode('\u200B'); if (last && !holderBr(last)) last.after(caret); else a.insertBefore(caret, a.firstChild);
  boxOf(a, root).querySelectorAll(':scope > ul, :scope > ol, :scope ul, :scope ol').forEach((u) => { if (!u.querySelector('li')) u.remove(); });
  join(a, caret, root); return true;
}
function join(a: HTMLElement, caret: Text, root: HTMLElement) {
  const n = nextBlock(a, root); caret.remove();
  const keep = hasContent(a), ks = inlineKids(a), l = ks[ks.length - 1];
  if (keep) { if (l && holderBr(l)) l.before(caret); else l!.after(caret); } else if (n) n.insertBefore(caret, n.firstChild); else a.insertBefore(caret, a.firstChild);
  // mốc không tính là chữ (ký tự rỗng) nên không đổi cách gộp
  if (n) mergeNext(a, root);
  settleCaret(caret);
}
/** Backspace ở đầu đoạn / Delete ở cuối đoạn: gộp hai đoạn chữ thường */
export function plainJoin(inputType: string, root: HTMLElement): boolean {
  const s = window.getSelection(); if (!s?.isCollapsed || !s.anchorNode || !root.contains(s.anchorNode)) return false;
  const back = /Backward$/.test(inputType); if (!back && !/Forward$/.test(inputType)) return false;
  const b = blockOf(s.anchorNode); if (!b || beside(s.anchorNode, s.anchorOffset, back) || b.closest('.toc, .biblio')) return false;
  let a: HTMLElement = b;
  if (back) {
    if (b.tagName === 'LI') return false; // đầu mục danh sách: bỏ số trước
    let p = b.previousElementSibling; while (p?.matches('.pg-gap, a.bm')) p = p.previousElementSibling;
    while (p && /^(UL|OL)$/.test(p.tagName)) p = p.lastElementChild;
    if (!isBlk(p) || p.closest('.toc, .biblio')) return false; a = p;
  }
  const n = nextBlock(a, root); if (!n || (back && n !== b) || n.closest('.toc, .biblio')) return false;
  if (!hasContent(b) && !hasContent(n) && a === b && !back && n.querySelector('ul, ol')) return false;
  join(a, document.createTextNode('\u200B'), root); return true;
}
