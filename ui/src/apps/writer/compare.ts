/* L9 (P2): So sánh / Kết hợp tài liệu như Word (Xem lại › So sánh).
   Kết quả = bản sao tài liệu gốc, chữ bị bỏ bọc del.tc, chữ thêm chèn ins.tc (có tác giả, thời điểm) – dùng ngay được
   các lệnh Chấp nhận/Từ chối của Writer và ghi DOCX w:ins/w:del.
   So sánh: thay đổi đã theo dõi trong hai tài liệu coi như đã chấp nhận (như Word).
   Kết hợp: giữ thay đổi đã theo dõi của cả hai (đúng tác giả), phần khác nhau chưa đánh dấu ghi nhãn theo "author". */

import { srcSig } from '../../shell/blobs';
import { repara, retype, runKey } from './fmt-track';
import { listRevs, markWholeParas, resolveRevs } from './track';
import type { DocxModel } from './docx-common';

export type CmpLevel = 'word' | 'char';
export interface CmpOpts { mode: 'compare' | 'combine'; author: string; time: string; level: CmpLevel; cls: (author: string) => string; /** kiểu (Style) có trong tài liệu gốc: đoạn chỉ nhận kiểu mới khi kiểu ấy tồn tại */ styles?: Set<string> }
export interface CmpStats { ins: number; del: number; /** chỗ đổi định dạng chữ, đoạn */ fmt: number }

type Flag = { k: 'ins' | 'del'; author: string; time?: string };
/** một từ (hoặc ký tự) trong một nút chữ, hoặc một phần tử nguyên khối (ảnh, phương trình, trường…) */
type Tok = { t: string; node: Node; s: number; e: number; atom: boolean; flag?: Flag };

const ATOM = 'img, .eq, .fld, .kobj, .chart, .shape, .tabst, br, sup.fnref';
const PARA = new Set(['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'pre', 'blockquote', 'td', 'th', 'caption']);
const WORD_RE = /\s+|[\p{L}\p{M}\p{N}_]+|[^\s\p{L}\p{M}\p{N}_]/gu;

const atomSig = (el: Element) => {
  if (el.matches('img')) return 'img:' + srcSig((el as HTMLImageElement).getAttribute('src') ?? '');
  if (el.matches('.eq')) return 'eq:' + (el.getAttribute('data-lin') ?? '');
  if (el.matches('.fld')) return 'fld:' + (el.getAttribute('data-instr') ?? el.getAttribute('data-f') ?? '') + (el.textContent ?? '');
  if (el.matches('br')) return '\n';
  if (el.matches('sup.fnref')) return 'fn:' + (el.getAttribute('data-fnt') ?? el.textContent ?? '');
  return el.tagName + ':' + (el.textContent ?? '').slice(0, 64);
};

/** tách khối thành dãy từ; skipDel: bỏ chữ trong del.tc (bản cuối); flags: ghi nhận ins/del đã theo dõi */
function tokens(block: Element, level: CmpLevel, opt: { skipDel: boolean; flags: boolean }): Tok[] {
  const out: Tok[] = [];
  const walk = (n: Node, flag?: Flag) => {
    for (const k of Array.from(n.childNodes)) {
      if (k.nodeType === 3) {
        const s = k.textContent ?? '';
        if (level === 'char') { for (let i = 0; i < s.length; i++) out.push({ t: s[i], node: k, s: i, e: i + 1, atom: false, flag }); }
        else for (const m of s.matchAll(WORD_RE)) out.push({ t: m[0], node: k, s: m.index!, e: m.index! + m[0].length, atom: false, flag });
        continue;
      }
      if (k.nodeType !== 1) continue;
      const el = k as Element;
      if (el.matches('.pg-gap, .obj-layer, script, style')) continue;
      if (el.matches('ins.tc, del.tc')) {
        if (el.matches('del.tc') && opt.skipDel) continue;
        walk(el, opt.flags ? { k: el.tagName === 'INS' ? 'ins' : 'del', author: el.getAttribute('data-author') ?? '', time: el.getAttribute('data-time') ?? undefined } : flag);
        continue;
      }
      if (el.matches(ATOM)) { out.push({ t: '\u0001' + atomSig(el), node: el, s: 0, e: 0, atom: true, flag }); continue; }
      walk(el, flag);
    }
  };
  walk(block);
  return out;
}
const textSig = (el: Element) => tokens(el, 'word', { skipDel: true, flags: false }).map((t) => t.t).join('').replace(/\s+/g, ' ').trim();
/** chữ trước khi có các thay đổi đang theo dõi (bỏ chữ chèn, giữ chữ xóa) – Kết hợp ghép hai bản theo chữ gốc chung; khối chèn hoàn toàn: chữ chèn, có mốc riêng */
const baseSig = (el: Element) => {
  const ts = tokens(el, 'word', { skipDel: false, flags: true }), norm = (x: Tok[]) => x.map((t) => t.t).join('').replace(/\s+/g, ' ').trim();
  const b = norm(ts.filter((t) => t.flag?.k !== 'ins'));
  return b || !ts.length ? b : '\u0002' + norm(ts);
};

/** dãy thao tác LCS (cắt đầu/đuôi trùng trước cho nhanh) */
type Op = { k: 'eq' | 'del' | 'ins'; a: number; b: number };
function lcsOps<T>(A: T[], B: T[], eq: (x: T, y: T) => boolean): Op[] {
  let p = 0; while (p < A.length && p < B.length && eq(A[p], B[p])) p++;
  let q = 0; while (q < A.length - p && q < B.length - p && eq(A[A.length - 1 - q], B[B.length - 1 - q])) q++;
  const a = A.slice(p, A.length - q), b = B.slice(p, B.length - q);
  const n = a.length, m = b.length;
  const ops: Op[] = [];
  for (let i = 0; i < p; i++) ops.push({ k: 'eq', a: i, b: i });
  if (n * m > 6e6) {
    // quá lớn: coi như thay toàn bộ phần giữa
    for (let i = 0; i < n; i++) ops.push({ k: 'del', a: p + i, b: -1 });
    for (let j = 0; j < m; j++) ops.push({ k: 'ins', a: -1, b: p + j });
  } else {
    const L = new Int32Array((n + 1) * (m + 1));
    for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) L[i * (m + 1) + j] = eq(a[i], b[j]) ? L[(i + 1) * (m + 1) + j + 1] + 1 : Math.max(L[(i + 1) * (m + 1) + j], L[i * (m + 1) + j + 1]);
    let i = 0, j = 0;
    while (i < n || j < m) {
      if (i < n && j < m && eq(a[i], b[j])) { ops.push({ k: 'eq', a: p + i, b: p + j }); i++; j++; }
      else if (j < m && (i >= n || L[i * (m + 1) + j + 1] >= L[(i + 1) * (m + 1) + j])) { ops.push({ k: 'ins', a: -1, b: p + j }); j++; }
      else { ops.push({ k: 'del', a: p + i, b: -1 }); i++; }
    }
  }
  for (let i = 0; i < q; i++) ops.push({ k: 'eq', a: A.length - q + i, b: B.length - q + i });
  return ops;
}

/** độ giống hai đoạn (Dice trên tập từ) để ghép đoạn đã sửa */
function similarity(x: string, y: string): number {
  const w = (s: string) => s.toLocaleLowerCase('vi').match(/[\p{L}\p{N}]+/gu) ?? [];
  const a = w(x), b = w(y);
  if (!a.length && !b.length) return 1;
  if (!a.length || !b.length) return 0;
  const cnt = new Map<string, number>(); a.forEach((t) => cnt.set(t, (cnt.get(t) ?? 0) + 1));
  let both = 0; b.forEach((t) => { const c = cnt.get(t) ?? 0; if (c > 0) { both++; cnt.set(t, c - 1); } });
  return (2 * both) / (a.length + b.length);
}

class Ctx {
  stats: CmpStats = { ins: 0, del: 0, fmt: 0 };
  who = () => ({ author: this.o.author, time: this.o.time, cls: this.o.cls(this.o.author) });
  constructor(public o: CmpOpts, public doc: Document) {}
  mark(tag: 'ins' | 'del', author?: string, time?: string) {
    const el = this.doc.createElement(tag);
    const a = author || this.o.author;
    el.className = 'tc ' + this.o.cls(a);
    el.setAttribute('data-author', a);
    el.setAttribute('data-time', time || this.o.time);
    return el;
  }
}

/** so sánh chữ trong một khối đoạn: sửa trực tiếp khối ob (thuộc bản kết quả) theo khối rb */
function diffInline(cx: Ctx, ob: Element, rb: Element | null) {
  const comb = cx.o.mode === 'combine';
  // Kết hợp: chữ đã chèn/xóa có theo dõi ở bản gốc là góp ý của người trước – so khớp để không ghi trùng, không khớp thì để nguyên
  const A = tokens(ob, cx.o.level, { skipDel: !comb, flags: comb });
  const B = rb ? tokens(rb, cx.o.level, { skipDel: !comb, flags: comb }) : [];
  // Kết hợp: chữ đã xóa có theo dõi ở bản sửa vẫn so khớp với bản gốc (để đánh dấu xóa đúng tác giả)
  const ops = lcsOps(A, B, (x, y) => x.t === y.t);
  type Act = { at: number; n: number; kind: 'wrap'; from: number; to: number; author?: string; time?: string } | { at: number; n: number; kind: 'fmt'; from: number; to: number; src: Node } | { at: number; n: number; kind: 'ins'; toks: Tok[]; author?: string; time?: string };
  const acts: Act[] = [];
  let pend: Tok[] = []; let pendAu: Flag | undefined; let pendCtx: Node | null = null;
  let nextA = 0;
  const flushIns = (at: number) => { if (pend.length) { acts.push({ at, n: acts.length, kind: 'ins', toks: pend, author: pendAu?.author, time: pendAu?.time }); pend = []; pendAu = undefined; pendCtx = null; } };
  const addWrap = (i: number, author?: string, time?: string) => {
    const last = acts[acts.length - 1];
    if (last && last.kind === 'wrap' && last.to === i - 1 && A[i].node === A[last.from].node && !A[i].atom && !A[last.from].atom && last.author === author) { last.to = i; return; }
    acts.push({ at: i, n: acts.length, kind: 'wrap', from: i, to: i, author, time });
  };
  // chữ giữ nguyên mà khác định dạng (đậm, màu, cỡ…): ghi dấu đổi định dạng như Word
  const base = !!rb && ob.tagName === rb.tagName && ob.className === rb.className && ob.getAttribute('data-ps') === rb.getAttribute('data-ps');
  const kA = new Map<Node, string>(), kB = new Map<Node, string>();
  const key = (m: Map<Node, string>, n: Node, b: Element) => { let v = m.get(n); if (v === undefined) m.set(n, (v = runKey(n, b, base))); return v; };
  const addFmt = (i: number, src: Node) => {
    const last = acts[acts.length - 1];
    if (last && last.kind === 'fmt' && A[last.from].node === A[i].node && key(kB, last.src, rb!) === key(kB, src, rb!)) { last.to = i; return; }
    acts.push({ at: i, n: acts.length, kind: 'fmt', from: i, to: i, src });
  };
  for (const op of ops) {
    if (op.k === 'ins') {
      const t = B[op.b];
      if (t.flag?.k === 'del') continue; // bản sửa thêm rồi tự xóa: bỏ qua
      const au = t.flag?.k === 'ins' ? t.flag : undefined;
      // tách nhóm chèn khi đổi tác giả hoặc đổi định dạng (đậm, nghiêng…) để chữ chèn giữ đúng định dạng từng phần
      const ctx = t.node.parentNode;
      if (pend.length && ((pendAu?.author ?? '') !== (au?.author ?? '') || ctx !== pendCtx)) flushIns(nextA);
      pend.push(t); pendAu = au; pendCtx = ctx;
      continue;
    }
    flushIns(op.a);
    nextA = op.a + 1;
    if (op.k === 'del') { if (!A[op.a].flag) addWrap(op.a); continue; }
    const t = B[op.b];
    if (t.flag?.k === 'del') { if (A[op.a].flag?.k !== 'del') addWrap(op.a, t.flag.author, t.flag.time); }
    else if (!comb && !t.atom && !A[op.a].atom && key(kA, A[op.a].node, ob) !== key(kB, t.node, rb!) && (t.t.trim() || acts[acts.length - 1]?.kind === 'fmt')) addFmt(op.a, t.node);
  }
  flushIns(A.length);
  if (!acts.length) return;
  // áp dụng từ cuối lên đầu để vị trí phía trước không đổi; cùng vị trí: bọc xóa trước, chèn sau (chèn nằm trước chữ xóa)
  // cùng vị trí: bọc xóa trước; các nhóm chèn xử lý nhóm sau trước (mỗi lần chèn vào cùng một chỗ đứng trước nhóm đã chèn)
  acts.sort((x, y) => y.at - x.at || (x.kind === y.kind ? y.n - x.n : x.kind === 'ins' ? 1 : -1));
  for (const a of acts) {
    if (a.kind === 'fmt') { const t0 = A[a.from]; if (retype(t0.node as Text, t0.s, A[a.to].e, ob, a.src, rb!, cx.who())) cx.stats.fmt++; continue; }
    if (a.kind === 'wrap') {
      const t0 = A[a.from], t1 = A[a.to];
      const del = cx.mark('del', a.author, a.time);
      if (t0.atom) { t0.node.parentNode!.insertBefore(del, t0.node); del.appendChild(t0.node); }
      else { const r = cx.doc.createRange(); r.setStart(t0.node, t0.s); r.setEnd(t1.node, t1.e); r.surroundContents(del); }
      cx.stats.del++;
      continue;
    }
    const ins = cx.mark('ins', a.author, a.time);
    // chữ chèn mang định dạng của bản sửa (đậm, nghiêng, gạch chân, kiểu chữ… quanh từ đầu tiên)
    let holder: Element = ins;
    const first = a.toks[0];
    const chain: Element[] = [];
    for (let p = (first.atom ? first.node.parentElement : first.node.parentElement); p && p !== rb; p = p.parentElement) {
      if (p.matches('ins.tc, del.tc')) continue;
      if (p.matches('b, strong, i, em, u, s, sub, sup, span, a, font, mark')) chain.unshift(p);
    }
    for (const p of chain) { const c = p.cloneNode(false) as Element; c.removeAttribute('id'); holder.appendChild(c); holder = c; }
    for (const t of a.toks) {
      if (t.atom) holder.appendChild(t.node.cloneNode(true));
      else { const last = holder.lastChild; if (last && last.nodeType === 3) last.textContent += t.t; else holder.appendChild(cx.doc.createTextNode(t.t)); }
    }
    cx.stats.ins++;
    // vị trí chèn: trước từ thứ a.at của bản gốc, hoặc cuối khối
    // chỗ chèn nằm trong chữ đã theo dõi của người khác: đứng ngoài khung đó (giữa khung thì tách khung), không lồng chèn trong chèn
    const wrapOf = (n: Node) => (comb ? (n.nodeType === 1 ? (n as Element) : n.parentElement)?.closest('ins.tc, del.tc') ?? null : null);
    const wa = a.at < A.length ? wrapOf(A[a.at].node) : A.length ? wrapOf(A[A.length - 1].node) : null;
    if (wa && ob.contains(wa)) {
      if (a.at >= A.length) { wa.after(ins); continue; }
      const t = A[a.at], r = cx.doc.createRange();
      r.setStart(wa, 0); if (t.atom) r.setEndBefore(t.node); else r.setEnd(t.node, t.s);
      if (r.toString() || r.cloneContents().querySelector(ATOM)) { const head = wa.cloneNode(false) as Element; head.append(r.extractContents()); wa.before(head); }
      wa.before(ins); continue;
    }
    if (a.at < A.length) {
      const t = A[a.at];
      // từ nguyên khối vừa bị bọc xóa: chèn trước khung xóa (không lọt vào trong)
      const wrapped = t.atom && t.node.parentElement?.matches('del.tc') && t.node.parentElement.firstChild === t.node ? t.node.parentElement : null;
      if (t.atom) (wrapped ?? t.node).parentNode!.insertBefore(ins, wrapped ?? t.node);
      else { const r = cx.doc.createRange(); r.setStart(t.node, t.s); r.collapse(true); r.insertNode(ins); }
    } else if (A.length) {
      const t = A[A.length - 1];
      if (t.atom) { const host = t.node.parentElement?.matches('del.tc') && t.node.parentElement.lastChild === t.node ? t.node.parentElement : t.node; if ((t.node as Element).tagName === 'BR' && t.node === ob.lastChild) t.node.parentNode!.insertBefore(ins, t.node); else host.parentNode!.insertBefore(ins, host.nextSibling); }
      else { const r = cx.doc.createRange(); r.setStart(t.node, t.e); r.collapse(true); r.insertNode(ins); }
    } else {
      ob.insertBefore(ins, ob.firstChild);
    }
  }
}

/** khối thêm mới ở bản sửa: bọc toàn bộ chữ (chưa đánh dấu) bằng ins */
function markAllIns(cx: Ctx, el: Element) {
  // đoạn mới nguyên vẹn: một dấu chèn bọc cả đoạn (định dạng nằm bên trong), như Word đánh dấu cả đoạn được thêm
  if (isPara(el) && !el.querySelector('ins.tc, del.tc, p, h1, h2, h3, h4, h5, h6, div, table, ul, ol') && ((el.textContent ?? '').trim() || el.querySelector(ATOM))) {
    const ins = cx.mark('ins'); ins.append(...Array.from(el.childNodes)); el.appendChild(ins); cx.stats.ins++; return;
  }
  const texts: Node[] = [];
  const walk = (n: Node) => {
    for (const k of Array.from(n.childNodes)) {
      if (k.nodeType === 3) { if ((k.textContent ?? '').length) texts.push(k); continue; }
      if (k.nodeType !== 1) continue;
      const e = k as Element;
      if (e.matches('ins.tc, del.tc')) { if (cx.o.mode === 'compare') { if (e.matches('del.tc')) e.remove(); else { walk(e); e.replaceWith(...Array.from(e.childNodes)); } } continue; }
      if (e.matches(ATOM)) { texts.push(e); continue; }
      walk(e);
    }
  };
  walk(el);
  for (const t of texts) { if (t.parentElement?.closest('ins.tc')) continue; const ins = cx.mark('ins'); t.parentNode!.insertBefore(ins, t); ins.appendChild(t); }
  if (texts.length) cx.stats.ins++;
}
const isPara = (el: Element) => PARA.has(el.tagName.toLowerCase()) || (el.tagName === 'DIV' && !Array.from(el.children).some((k) => /^(P|H[1-6]|DIV|TABLE|UL|OL)$/.test(k.tagName)) && !el.matches('.toc, .biblio, .brk, .obj-layer, .footnotes'));
const blocksOf = (el: Element) => Array.from(el.children).filter((k) => !k.matches('.pg-gap, .obj-layer, script, style'));
const sameShape = (a: Element, b: Element) => {
  const rows = (t: Element) => Array.from(t.querySelectorAll(':scope > tbody > tr, :scope > tr, :scope > thead > tr')).map((r) => (r as HTMLTableRowElement).cells.length);
  return JSON.stringify(rows(a)) === JSON.stringify(rows(b));
};

const ownRows = (t: Element) => Array.from((t as HTMLTableElement).rows).filter((r) => !r.classList.contains('pg-gap'));
const copyRv = (from: HTMLElement, to: HTMLElement) => { for (const k of ['rv', 'rva', 'rvt'] as const) if (from.dataset[k] !== undefined) to.dataset[k] = from.dataset[k]; };
/** hai bảng cùng số cột nhưng thêm/bớt hàng: ghép theo hàng, hàng thừa ghi dấu thêm/xóa hàng như Word. Bảng có ô gộp dọc hoặc khác số cột → false */
function diffRows(cx: Ctx, ob: HTMLTableElement, rb: HTMLTableElement): boolean {
  const O = ownRows(ob), R = ownRows(rb), n = O[0]?.cells.length;
  if (!n || [...O, ...R].some((r) => r.cells.length !== n || Array.from(r.cells).some((c) => c.rowSpan > 1))) return false;
  const comb = cx.o.mode === 'combine', sig = comb ? baseSig : textSig;
  const os = O.map((r) => Array.from(r.cells).map(sig).join('\u0003')), rs = R.map((r) => Array.from(r.cells).map(sig).join('\u0003'));
  const cells = (o: HTMLTableRowElement, r: HTMLTableRowElement) => { if (comb && !o.dataset.rv && r.dataset.rv) copyRv(r, o); Array.from(o.cells).forEach((c, i) => diffChildren(cx, c, r.cells[i])); };
  const setRow = (r: HTMLElement, k: 'ins' | 'del') => { if (r.dataset.rv) return; r.dataset.rv = k; r.dataset.rva = cx.o.author; r.dataset.rvt = cx.o.time; };
  let at: Element | null = null, gO: number[] = [], gR: number[] = [];
  const add = (r: HTMLTableRowElement) => { const c = cx.doc.importNode(r, true); if (!(comb && c.dataset.rv)) { markAllIns(cx, c); setRow(c, 'ins'); } if (at) at.after(c); else (O[0].parentElement as Element).prepend(c); at = c; };
  const flush = () => {
    // hàng chênh giữa hai mốc: cặp giống nhau (≥ 0,4) là hàng đã sửa
    let j = 0;
    for (const i of gO) {
      let k = j; while (k < gR.length && similarity(os[i], rs[gR[k]]) < 0.4) k++;
      if (k < gR.length) { while (j < k) add(R[gR[j++]]); cells(O[i], R[gR[j++]]); }
      else if (!O[i].dataset.rv) { Array.from(O[i].cells).forEach((c) => (c.querySelector('p, li, h1, h2, h3, h4, h5, h6') ? Array.from(c.querySelectorAll('p, li, h1, h2, h3, h4, h5, h6')) : [c]).forEach((p) => diffInline(cx, p, null))); setRow(O[i], 'del'); }
      at = O[i];
    }
    while (j < gR.length) add(R[gR[j++]]);
    gO = []; gR = [];
  };
  for (const op of lcsOps(os, rs, (x, y) => x === y)) {
    if (op.k === 'eq') { flush(); cells(O[op.a], R[op.b]); at = O[op.a]; } else if (op.k === 'del') gO.push(op.a); else gR.push(op.b);
  }
  flush(); return true;
}

/** so sánh hai khối đã ghép đôi */
function diffBlock(cx: Ctx, ob: Element, rb: Element) {
  const ot = ob.tagName, rt = rb.tagName;
  if (ot === 'TABLE' && rt === 'TABLE' && !sameShape(ob, rb) && diffRows(cx, ob as HTMLTableElement, rb as HTMLTableElement)) return;
  if (ot === 'TABLE' && rt === 'TABLE' && sameShape(ob, rb)) {
    // hàng thêm/xóa đã theo dõi ở bản sửa: mang dấu của hàng sang
    if (cx.o.mode === 'combine') { const rr = ownRows(rb); ownRows(ob).forEach((r, i) => { if (!r.dataset.rv && rr[i]?.dataset.rv) copyRv(rr[i], r); }); }
    const oc = Array.from(ob.querySelectorAll('td, th')).filter((c) => c.closest('table') === ob);
    const rc = Array.from(rb.querySelectorAll('td, th')).filter((c) => c.closest('table') === rb);
    oc.forEach((c, i) => diffChildren(cx, c, rc[i]));
    return;
  }
  if ((ot === 'UL' || ot === 'OL') && (rt === 'UL' || rt === 'OL')) { diffChildren(cx, ob, rb); return; }
  if (isPara(ob) && isPara(rb) && !Array.from(ob.children).some((k) => /^(UL|OL|TABLE|P)$/.test(k.tagName))) {
    diffInline(cx, ob, rb);
    const ps = rb.getAttribute('data-ps');
    if (cx.o.mode === 'compare' && (!ps || ps === ob.getAttribute('data-ps') || cx.o.styles?.has(ps)) && repara(ob as HTMLElement, rb as HTMLElement, cx.who())) cx.stats.fmt++;
    return;
  }
  if (ot === rt && ot === 'DIV' && !ob.matches('.toc, .biblio')) { diffChildren(cx, ob, rb); return; }
  // khác loại (vd. đoạn ↔ bảng): xóa cũ, thêm mới
  const nb = rb.cloneNode(true) as Element; markAllIns(cx, nb); nb.setAttribute('data-cmp-new', '1');
  diffInline(cx, ob, null); ob.after(nb);
}

/** ghép các khối con của hai vùng chứa (thân tài liệu, ô bảng, danh sách) rồi so từng cặp */
function diffChildren(cx: Ctx, oc: Element, rc: Element) {
  const O = blocksOf(oc), R = blocksOf(rc);
  const sig = cx.o.mode === 'combine' ? baseSig : textSig;
  const os = O.map(sig), rs = R.map(sig);
  const key = (el: Element, s: string) => el.tagName + '|' + s;
  const ops = lcsOps(O.map((e, i) => key(e, os[i])), R.map((e, i) => key(e, rs[i])), (x, y) => x === y);
  // các đoạn chênh giữa hai mốc khớp: ghép theo độ giống (≥ 0,4) bằng quy hoạch động
  const seq: { o?: Element; r?: Element }[] = [];
  let gO: number[] = [], gR: number[] = [];
  const flushGap = () => {
    if (!gO.length && !gR.length) return;
    const p = gO.length, q = gR.length;
    const S = Array.from({ length: p + 1 }, () => new Float64Array(q + 1));
    const sim = (i: number, j: number) => (O[gO[i]].tagName === R[gR[j]].tagName || (isPara(O[gO[i]]) && isPara(R[gR[j]])) ? similarity(os[gO[i]], rs[gR[j]]) : 0);
    for (let i = p - 1; i >= 0; i--) for (let j = q - 1; j >= 0; j--) { const s = sim(i, j); S[i][j] = Math.max(S[i + 1][j], S[i][j + 1], s >= 0.4 ? S[i + 1][j + 1] + s : -1); }
    let i = 0, j = 0;
    while (i < p || j < q) {
      if (i < p && j < q) { const s = sim(i, j); if (s >= 0.4 && Math.abs(S[i][j] - (S[i + 1][j + 1] + s)) < 1e-9) { seq.push({ o: O[gO[i]], r: R[gR[j]] }); i++; j++; continue; } }
      if (i < p && (j >= q || S[i][j] === S[i + 1][j])) { seq.push({ o: O[gO[i]] }); i++; }
      else { seq.push({ r: R[gR[j]] }); j++; }
    }
    gO = []; gR = [];
  };
  for (const op of ops) {
    if (op.k === 'eq') { flushGap(); seq.push({ o: O[op.a], r: R[op.b] }); }
    else if (op.k === 'del') gO.push(op.a); else gR.push(op.b);
  }
  flushGap();
  // dựng lại thứ tự khối trong vùng chứa của bản kết quả
  const outNodes: Element[] = [];
  for (const s of seq) {
    if (s.o && s.r) {
      const same = sig(s.o) === sig(s.r) && !(cx.o.mode === 'combine' && s.r.querySelector('ins.tc, del.tc'));
      // đổi định dạng đoạn thay cả thẻ đoạn: giữ chỗ bằng nút mốc để lấy lại khối đang đứng ở đó
      const mk = s.o.ownerDocument.createComment(''); s.o.before(mk);
      if (!same || cx.o.mode === 'compare' || s.o.tagName === 'TABLE' || /^(UL|OL|DIV)$/.test(s.o.tagName)) diffBlock(cx, s.o, s.r);
      s.o = mk.nextElementSibling!; mk.remove();
      outNodes.push(s.o);
      // diffBlock có thể chèn khối mới ngay sau khối gốc
      let nx = s.o.nextElementSibling; while (nx && nx.hasAttribute('data-cmp-new')) { outNodes.push(nx); nx = nx.nextElementSibling; }
    } else if (s.o) {
      if (s.o.matches('.toc, .biblio, .brk')) { outNodes.push(s.o); continue; }
      if (s.o.tagName === 'TABLE' || /^(UL|OL|DIV)$/.test(s.o.tagName)) s.o.querySelectorAll('p, li, td, th, h1, h2, h3, h4, h5, h6').forEach((p) => { if (!p.querySelector('p, li, td, th')) diffInline(cx, p, null); });
      else diffInline(cx, s.o, null);
      outNodes.push(s.o);
    } else if (s.r) {
      const nb = s.r.cloneNode(true) as Element;
      if (!nb.matches('.toc, .biblio, .brk')) markAllIns(cx, nb);
      outNodes.push(nb);
    }
  }
  for (const n of outNodes) n.removeAttribute('data-cmp-new');
  for (const n of outNodes) oc.appendChild(n);
}

/** thay đổi đã theo dõi → chấp nhận hết (So sánh coi như đã chấp nhận, như Word) */
export function acceptAll(root: Element) {
  resolveRevs(listRevs(root), true, root as HTMLElement);
  root.querySelectorAll('del.tc').forEach((d) => d.remove());
  root.querySelectorAll('ins.tc').forEach((i) => i.replaceWith(...Array.from(i.childNodes)));
}

/** So sánh/Kết hợp: trả về HTML kết quả (dựa trên bản gốc) và số chỗ chèn/xóa */
export function compareHtml(origHtml: string, revHtml: string, o: CmpOpts): { html: string; stats: CmpStats } {
  const doc = document.implementation.createHTMLDocument('cmp');
  const O = doc.createElement('div'); O.innerHTML = origHtml;
  const R = doc.createElement('div'); R.innerHTML = revHtml;
  if (o.mode === 'compare') { acceptAll(O); acceptAll(R); }
  doc.body.append(O, R);
  const cx = new Ctx(o, doc);
  diffChildren(cx, O, R);
  markWholeParas(O);
  return { html: O.innerHTML, stats: cx.stats };
}

/** So sánh/Kết hợp cả tài liệu: gộp đối tượng giữ nguyên (khóa của bản sửa đổi tên), ghi chú (cùng tài liệu kết quả),
    chú thích cuối trang (theo thứ tự xuất hiện trong kết quả) và nguồn trích dẫn của hai bản. Kết quả dựa trên bản gốc. */
export function compareModels(O: DocxModel, R: DocxModel, o: CmpOpts): { model: DocxModel; stats: CmpStats } {
  const doc = document.implementation.createHTMLDocument('cmpm');
  const prep = (m: DocxModel, side: 'o' | 'r') => {
    const d = doc.createElement('div'); d.innerHTML = m.html;
    // chú thích cuối trang: đánh dấu nội dung để so khớp và dựng lại danh sách theo thứ tự mới
    d.querySelectorAll('sup.fnref').forEach((s, i) => s.setAttribute('data-fnt', m.footnotes[i] ?? ''));
    if (side === 'r') {
      // đối tượng giữ XML gốc của bản sửa: ảnh/biểu đồ ghi lại từ dữ liệu; XML có quan hệ (r:id) không mang sang được → ghi phần chữ
      d.querySelectorAll('[data-kobj]').forEach((el) => {
        const k = el.getAttribute('data-kobj')!, xml = m.objs?.[k];
        if (!xml || el.matches('img, .chart') || /\br:(id|embed|link|pict)=/.test(xml)) { el.removeAttribute('data-kobj'); return; }
        el.setAttribute('data-kobj', 'r~' + k);
      });
      d.querySelectorAll('mark.cmt[data-cid]').forEach((el) => el.setAttribute('data-cid', el.getAttribute('data-cid') + '~r'));
    }
    return d.innerHTML;
  };
  const res = compareHtml(prep(O, 'o'), prep(R, 'r'), { ...o, styles: new Set([...Object.keys(O.fileStyles ?? {}), ...(O.styles ?? []).map((s) => s.id)]) });
  const out = doc.createElement('div'); out.innerHTML = res.html;
  const footnotes: string[] = [];
  out.querySelectorAll('sup.fnref').forEach((s) => { footnotes.push(s.getAttribute('data-fnt') ?? ''); s.removeAttribute('data-fnt'); s.textContent = String(footnotes.length); });
  const objs: Record<string, string> = { ...(O.objs ?? {}) };
  for (const [k, v] of Object.entries(R.objs ?? {})) objs['r~' + k] = v;
  const cids = new Set(Array.from(out.querySelectorAll('mark.cmt[data-cid]')).map((m) => m.getAttribute('data-cid')!));
  const comments = [...O.comments, ...R.comments.map((c) => ({ ...c, id: c.id + '~r' }))].filter((c) => cids.has(c.id));
  const tags = new Set((O.sources ?? []).map((s) => s.tag));
  const sources = [...(O.sources ?? []), ...(R.sources ?? []).filter((s) => !tags.has(s.tag))];
  return {
    model: { ...O, html: out.innerHTML, cover: undefined, objs, comments, footnotes, sources, track: false, fnOrig: undefined, cmtOrig: undefined },
    stats: res.stats,
  };
}
