/* =====================================================================
   Tìm và Thay thế, Đi tới của Writer như Word (Ctrl+F ngăn Dẫn hướng, Ctrl+H, Ctrl+G/F5, Shift+F4):
   - Tùy chọn: Phân biệt hoa/thường, Chỉ tìm cả từ, Dùng ký tự đại diện (cú pháp Word: ? * [ ] [!] { } @ < > \),
     ký tự đặc biệt ^p (dấu đoạn) ^l (ngắt dòng) ^t ^? ^# ^$ ^w ^^ và ^& / \1 trong chuỗi thay.
   - Chỉ mục chữ: nối các nút chữ của vùng soạn thảo, giữa hai đoạn chèn ký tự U+2029 (không thuộc nút nào),
     bỏ khoảng ngắt trang, lớp vẽ, chữ đã xóa khi theo dõi thay đổi.
   - Đi tới: Trang, Section, Dấu trang, Chú thích, Chú thích cuối trang, Trường, Bảng, Đồ họa, Đề mục;
     số tuyệt đối hoặc +n / -n tương đối như Word.
   ===================================================================== */

export type FindOpts = { text: string; matchCase: boolean; wholeWord: boolean; wildcards: boolean; prefix?: boolean; suffix?: boolean };
export type Hit = { s: number; e: number; groups: string[] };
export type TextIndex = { text: string; segs: { at: number; node: Text }[] };

const PARA = ' ', LINE = '\u000b';
const BLOCK = 'p,h1,h2,h3,h4,h5,h6,li,td,th,caption,blockquote,pre,div';
const SKIP = '.pg-gap, .obj-layer, .ln-layer, del.tc, .tt-layer';

export function buildIndex(roots: HTMLElement | HTMLElement[]): TextIndex {
  const segs: TextIndex['segs'] = [];
  let text = '';
  let lastBlock: Element | null = null;
  for (const root of Array.isArray(roots) ? roots : [roots]) {
  const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
    acceptNode: (n) => {
      if (n.nodeType !== 1) return NodeFilter.FILTER_ACCEPT;
      const el = n as Element;
      if (el.matches(SKIP)) return NodeFilter.FILTER_REJECT;
      if (el.tagName === 'BR') return !el.nextSibling && el.parentElement?.matches(BLOCK) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT; // <br> giữ chỗ của đoạn trống
      if (el.matches(BLOCK) && !el.querySelector(BLOCK) && !(el.textContent ?? '').length) return NodeFilter.FILTER_ACCEPT; // đoạn trống
      return NodeFilter.FILTER_SKIP;
    },
  });
  for (let n = w.nextNode(); n; n = w.nextNode()) {
    if (n.nodeType === 1) {
      if ((n as Element).tagName === 'BR') { text += LINE; continue; } // <br> = ngắt dòng (^l)
      if (text) text += PARA; // đoạn trống = một dấu đoạn
      lastBlock = n as Element;
      continue;
    }
    const t = n as Text;
    if (!t.data.length) continue;
    const blk = t.parentElement?.closest(BLOCK) ?? null;
    if (text && blk !== lastBlock) text += PARA;
    lastBlock = blk;
    segs.push({ at: text.length, node: t });
    text += t.data;
  }
  }
  return { text, segs };
}

const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&');
const WORD = '\\p{L}\\p{N}_';
/** Chuỗi tìm (thường) → biểu thức chính quy, có ký tự đặc biệt ^ của Word */
function plainSource(t: string): string {
  let out = '';
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (c === '^' && i + 1 < t.length) {
      const k = t[++i];
      out += k === 'p' ? PARA : k === 'l' ? '\\u000b' : k === 't' ? '\\t' : k === '?' ? '.' : k === '#' ? '\\p{N}' : k === '$' ? '\\p{L}' : k === 'w' ? '[ \\u00a0\\t]+' : k === 's' ? '\\u00a0' : k === '^' ? '\\^' : k === '-' ? '\\u00ad' : k === '~' ? '\\u2011' : k === '+' ? '\\u2014' : k === '=' ? '\\u2013' : esc('^' + k);
    } else out += esc(c);
  }
  return out;
}
/** Ký tự đại diện kiểu Word → biểu thức chính quy */
function wildSource(t: string): string {
  let out = '';
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (c === '\\' && i + 1 < t.length) { out += esc(t[++i]); continue; }
    if (c === '^' && i + 1 < t.length) { out += plainSource(t.slice(i, i + 2)); i++; continue; }
    if (c === '?') out += '.';
    else if (c === '*') out += '[^\\u2029]*?';
    else if (c === '@') out += '+';
    else if (c === '<') out += `(?<![${WORD}])(?=[${WORD}])`;
    else if (c === '>') out += `(?<=[${WORD}])(?![${WORD}])`;
    else if (c === '[') {
      const j = t.indexOf(']', i + 1);
      if (j < 0) { out += '\\['; continue; }
      let body = t.slice(i + 1, j);
      const neg = body.startsWith('!');
      if (neg) body = body.slice(1);
      out += `[${neg ? '^' : ''}${body.replace(/[\\\]^]/g, '\\$&')}]`;
      i = j;
    } else if (c === '{') {
      const j = t.indexOf('}', i + 1);
      const body = j > 0 ? t.slice(i + 1, j) : '';
      if (j > 0 && /^\d*(,\d*)?$/.test(body)) { out += `{${body.startsWith(',') ? '0' + body : body}}`; i = j; } else out += '\\{';
    } else if (c === '(' || c === ')') out += c;
    else out += esc(c);
  }
  return out;
}
export function findRegex(o: FindOpts): RegExp | null {
  if (!o.text) return null;
  let src = o.wildcards ? wildSource(o.text) : plainSource(o.text);
  if (!o.wildcards && (o.wholeWord || o.prefix)) src = `(?<![${WORD}])${src}`;
  if (!o.wildcards && (o.wholeWord || o.suffix)) src = `${src}(?![${WORD}])`;
  try { return new RegExp(src, 'gu' + (o.matchCase || o.wildcards ? '' : 'i')); } catch { return null; }
}
export function findAll(idx: TextIndex, o: FindOpts, limit = 100000): Hit[] {
  const re = findRegex(o);
  if (!re) return [];
  const out: Hit[] = [];
  for (const m of idx.text.matchAll(re)) {
    if (!m[0].length) continue;
    out.push({ s: m.index!, e: m.index! + m[0].length, groups: m.slice(1).map((g) => g ?? '') });
    if (out.length >= limit) break;
  }
  return out;
}
/** Vị trí trong chỉ mục → (nút, vị trí). Ký tự ngăn đoạn: đầu nút kế tiếp (start) hoặc cuối nút trước (end). */
function locate(idx: TextIndex, pos: number, end: boolean): [Text, number] | null {
  const segs = idx.segs;
  if (!segs.length) return null;
  let lo = 0, hi = segs.length - 1;
  while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (segs[mid].at <= pos) lo = mid; else hi = mid - 1; }
  let sg = segs[lo];
  if (end && pos === sg.at && lo > 0) { const pv = segs[lo - 1]; return [pv.node, pv.node.data.length]; }
  if (pos > sg.at + sg.node.data.length) { // nằm ở ký tự ngăn đoạn
    if (end) return [sg.node, sg.node.data.length];
    if (lo + 1 < segs.length) sg = segs[lo + 1]; else return [sg.node, sg.node.data.length];
    return [sg.node, 0];
  }
  return [sg.node, Math.min(pos - sg.at, sg.node.data.length)];
}
export function hitRange(idx: TextIndex, h: { s: number; e: number }): Range | null {
  const a = locate(idx, h.s, false), b = locate(idx, h.e, true);
  if (!a || !b) return null;
  const r = document.createRange();
  try { r.setStart(a[0], a[1]); r.setEnd(b[0], b[1]); } catch { return null; }
  return r;
}
/** Vị trí (trong chỉ mục) của một điểm trong DOM */
export function indexOf(idx: TextIndex, node: Node, off: number): number {
  if (node.nodeType === 3) {
    const sg = idx.segs.find((x) => x.node === node);
    if (sg) return sg.at + off;
  }
  // điểm nằm giữa các phần tử: lấy nút chữ đầu tiên đứng sau điểm đó
  const probe = document.createRange();
  try { probe.setStart(node, off); } catch { return 0; }
  for (const sg of idx.segs) {
    const r = document.createRange(); r.selectNode(sg.node);
    if (probe.compareBoundaryPoints(Range.START_TO_START, r) <= 0) return sg.at;
  }
  return idx.text.length;
}
/** Chuỗi thay: ^& (chữ tìm được), \1…\9 (nhóm, khi dùng ký tự đại diện), ^p ^l ^t ^^ ^s */
export function replacement(rep: string, found: string, groups: string[], wild: boolean): string {
  return rep.replace(/\^(&|p|l|t|\^|s|-|~|\+|=)|\\(\d)/g, (m, k: string | undefined, g: string | undefined) => {
    if (g !== undefined) return wild ? groups[+g - 1] ?? '' : m;
    return k === '&' ? found : k === 'p' ? PARA : k === 'l' ? LINE : k === 't' ? '\t' : k === '^' ? '^' : k === 's' ? ' ' : k === '-' ? '­' : k === '~' ? '‑' : k === '+' ? '—' : '–';
  });
}
export const PARA_MARK = PARA;
export const LINE_MARK = LINE;

/* ---------- Đi tới ---------- */
export type GotoKind = 'page' | 'sec' | 'bm' | 'cmt' | 'fn' | 'fld' | 'tbl' | 'gfx' | 'head';
export const GOTO_KINDS: [GotoKind, string, string][] = [
  ['page', 'Trang', 'Nhập số trang'],
  ['sec', 'Section', 'Nhập số section'],
  ['bm', 'Dấu trang', 'Nhập tên dấu trang'],
  ['cmt', 'Chú thích', 'Nhập số chú thích'],
  ['fn', 'Chú thích cuối trang', 'Nhập số chú thích cuối trang'],
  ['fld', 'Trường', 'Nhập số trường'],
  ['tbl', 'Bảng', 'Nhập số bảng'],
  ['gfx', 'Đồ họa', 'Nhập số đồ họa'],
  ['head', 'Đề mục', 'Nhập số đề mục'],
];
export const GOTO_SEL: Record<Exclude<GotoKind, 'page'>, string> = {
  sec: '.brk[data-brk^="sec"]',
  bm: 'a.bm[id]',
  cmt: 'mark.cmt, .cmt[data-cid]',
  fn: 'sup.fnref',
  fld: '.fld',
  tbl: 'table',
  gfx: 'img, svg.shape, .shape, .chart',
  head: 'h1:not(.title),h2,h3,h4,h5,h6,[data-outline]',
};
/** Ô nhập "+2", "-1", "5" hoặc trống → chỉ số đích (0-based) trong danh sách n phần tử, cur = phần tử hiện tại (-1 nếu chưa tới) */
export function gotoTarget(input: string, n: number, cur: number, dir: 0 | 1 | -1): number {
  const v = input.trim();
  if (!n) return -1;
  if (dir !== 0 || !v) { const i = dir < 0 ? cur - 1 : cur + 1; return i >= 0 && i < n ? i : -1; }
  const m = /^([+-]?)(\d+)$/.exec(v);
  if (!m) return -1;
  const k = +m[2];
  const i = m[1] === '+' ? cur + k : m[1] === '-' ? cur - k : k - 1;
  return Math.max(0, Math.min(n - 1, i));
}
