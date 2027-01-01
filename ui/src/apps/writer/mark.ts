/* Số và ký tự đầu dòng như một đối tượng bấm được (góp ý 31/12/2026): tìm số/dấu dưới con trỏ chuột, tìm các số cùng cấp để tô đậm,
   đổi kiểu số, ký tự, định dạng riêng của số. Số/dấu là ::before của mục danh sách, đoạn đánh số theo kiểu (data-sn), đề mục (data-hn). */
import { liGeo, markListEdit, fmtNumber, headLevelOf, setLiGeo, setUlBullet, setUlPic, type NumFmt } from './textfmt';
import { listLevel } from './list-grip';
import { setMark } from './num-mark';

export type MarkKind = 'li' | 'sn' | 'hn';
export type Mark = { el: HTMLElement; kind: MarkKind; bullet: boolean; level: number };
const SEL = 'li, [data-sn], [data-hn], [data-ps]';

const before = (el: HTMLElement) => getComputedStyle(el, '::before');
const drawn = (c: string) => !!c && c !== 'none' && c !== 'normal' && c !== '""';
/** Khối có số/dấu hiện trên trang; lvl: cấp của đoạn đánh số theo kiểu (0…8) */
export function markOf(el: HTMLElement | null, lvl: (el: HTMLElement) => { lvl: number; bullet: boolean } | null): Mark | null {
  if (!el || el.closest('.toc')) return null;
  if (el.tagName === 'LI') { const l = el.parentElement; return l && /^(UL|OL)$/.test(l.tagName) ? { el, kind: 'li', bullet: l.tagName === 'UL', level: listLevel(el) } : null; }
  if (el.hasAttribute('data-nonum') || !drawn(before(el).content)) return null;
  if (el.dataset.hn !== undefined) return { el, kind: 'hn', bullet: !/[\p{L}\p{N}]/u.test(el.dataset.hn), level: headLevelOf(el) };
  const i = lvl(el);
  if (i) return { el, kind: 'sn', bullet: i.bullet, level: i.lvl + 1 };
  return el.dataset.sn !== undefined ? { el, kind: 'sn', bullet: false, level: 1 } : null;
}
/** Chữ của số/dấu đang hiện: đọc từ content đã tính của ::before, thay bộ đếm bằng số thật */
export function markText(el: HTMLElement): string {
  if (el.tagName !== 'LI') return el.dataset.hn ?? el.dataset.sn ?? before(el).content.replace(/^"|"$/g, '');
  const idx = (li: Element, l: Element) => { const s = parseFloat((l as HTMLElement).style.getPropertyValue('--start')), a = parseInt(l.getAttribute('start') ?? '', 10); return (isFinite(s) ? s : isFinite(a) ? a - 1 : 0) + Array.from(l.children).filter((x) => x.tagName === 'LI').indexOf(li as HTMLElement) + 1; };
  const own = idx(el, el.parentElement!), c = before(el).content; let out = '';
  for (const m of c.matchAll(/"((?:[^"\\]|\\.)*)"|counters\(\s*[\w-]+\s*,\s*"([^"]*)"[^)]*\)|counter\(\s*[\w-]+\s*(?:,\s*([\w-]+))?\s*\)/g)) {
    if (m[1] !== undefined) out += m[1].replace(/\\(.)/g, '$1');
    else if (m[2] !== undefined) { const p: number[] = []; for (let li: Element | null = el; li; li = li.parentElement!.parentElement!.closest('li')) if (li.closest('ol.ml-dec')) p.unshift(idx(li, li.parentElement!)); out += p.join(m[2]); }
    else out += fmtNumber(own, m[3] ?? 'decimal');
  }
  return out;
}
let cv: CanvasRenderingContext2D | null = null;
const firstText = (el: HTMLElement): Text | null => { const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); for (let n = w.nextNode() as Text | null; n; n = w.nextNode() as Text | null) if (n.data.length && !n.parentElement!.closest('.pg-gap') && (el.tagName !== 'LI' || n.parentElement!.closest('li') === el)) return n; return null; };
/** Khung (điểm ảnh màn hình) của phần chữ số/dấu. pad: chỗ bấm được kể cả khoảng trống tới chữ */
export function markBox(el: HTMLElement): { x: number; y: number; w: number; h: number; to: number } | null {
  const er = el.getBoundingClientRect(); if (!er.width || !er.height) return null;
  const z = el.offsetWidth ? er.width / el.offsetWidth : 1, cs = before(el), t = markText(el);
  cv ??= document.createElement('canvas').getContext('2d');
  let w = 8; if (cv) { cv.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`; w = cv.measureText(t.trimEnd() || '•').width; }
  if (el.parentElement?.hasAttribute('data-bup')) w = (parseFloat(cs.fontSize) || 16) * 0.95; // ảnh làm dấu
  const tx = firstText(el); let line: DOMRect | null = null;
  if (tx) { const r = document.createRange(); r.setStart(tx, 0); r.setEnd(tx, 1); line = r.getClientRects()[0] ?? null; }
  const own = getComputedStyle(el), y = line && line.height ? line.top : er.top + (parseFloat(own.paddingTop) || 0) * z;
  const h = line && line.height ? line.height : (parseFloat(own.fontSize) || 16) * 1.2 * z;
  if (el.tagName === 'LI' && !el.dataset.wi) {
    if (cs.position === 'absolute') {
      const bw = parseFloat(cs.width) || w, L = parseFloat(cs.left), x = isFinite(L) ? er.left + ((parseFloat(own.borderLeftWidth) || 0) + L) * z : er.left - bw * z;
      return { x: x + (cs.textAlign === 'right' ? (bw - w) * z : 0), y, w: w * z, h, to: er.left };
    }
    const g = liGeo(el); return { x: er.left + (g.num - g.text) * z, y, w: w * z, h, to: er.left };
  }
  const x1 = line && line.height ? line.left : er.left + (parseFloat(own.paddingLeft) || 0) * z;
  const ow = cs.display === 'inline' ? w : Math.max(w, (parseFloat(cs.width) || 0) + (parseFloat(cs.marginRight) || 0) + (cs.boxSizing === 'border-box' ? 0 : parseFloat(cs.paddingRight) || 0));
  return { x: x1 - ow * z, y, w: w * z, h, to: x1 };
}
/** Số/dấu dưới điểm bấm (x, y tọa độ màn hình); slop: nới vùng bấm cho ngón tay */
export function markAt(target: Element | null, x: number, y: number, of: (el: HTMLElement) => Mark | null, slop = 2): Mark | null {
  const hit = (el: HTMLElement | null) => { const m = of(el!); if (!m) return null; const b = markBox(m.el); return b && x >= b.x - slop && x <= Math.max(b.x + b.w + slop, b.to - 1) && y >= b.y - slop && y <= b.y + b.h + slop ? m : null; };
  const el = target?.closest<HTMLElement>(SEL) ?? null;
  if (el) { const m = hit(el); if (m) return m; }
  // bấm vào lề của danh sách, bên trái dấu
  const l = target?.closest<HTMLElement>('ul, ol'); if (l) for (const li of Array.from(l.children)) if (li.tagName === 'LI') { const m = hit(li as HTMLElement); if (m) return m; }
  return null;
}
const topList = (l: HTMLElement) => { let t = l; for (let p = l.parentElement?.closest('ul, ol'); p && p.closest('.ed'); p = p.parentElement?.closest('ul, ol')) t = p as HTMLElement; return t; };
/** Các danh sách ngoài cùng được tính là một danh sách với l: cùng số hiệu danh sách của tệp, hoặc nối số tiếp nhau (data-cont, start) */
function family(root: HTMLElement, l: HTMLElement): HTMLElement[] {
  const top = topList(l), num = top.dataset.num;
  const tops = Array.from(root.querySelectorAll<HTMLElement>('ul, ol')).filter((x) => !x.parentElement!.closest('ul, ol') && !x.closest('.toc, .pg-ovl'));
  if (num) return tops.filter((x) => x.dataset.num === num);
  if (top.tagName !== 'OL') return [top];
  const same = tops.filter((x) => x.tagName === 'OL' && !x.dataset.num && (x.dataset.nf ?? '') === (top.dataset.nf ?? '') && x.classList.contains('ml-dec') === top.classList.contains('ml-dec'));
  const goes = (x: HTMLElement) => (parseInt(x.getAttribute('start') ?? '1', 10) || 1) > 1; // số chạy tiếp từ danh sách phía trên
  const i = same.indexOf(top); let a = i, b = i;
  while (a > 0 && goes(same[a])) a--; while (b + 1 < same.length && goes(same[b + 1])) b++;
  return same.slice(a, b + 1);
}
/** Mọi mục cùng cấp với m trong cùng danh sách, cùng kiểu, hoặc mọi đề mục cùng cấp */
export function sameLevel(root: HTMLElement, m: Mark, of: (el: HTMLElement) => Mark | null): HTMLElement[] {
  if (m.kind === 'li') {
    const out: HTMLElement[] = [], tag = m.el.parentElement!.tagName;
    for (const t of family(root, m.el.parentElement!)) for (const li of Array.from(t.querySelectorAll<HTMLElement>('li'))) if (li.parentElement!.tagName === tag && listLevel(li) === m.level) out.push(li);
    return out.includes(m.el) ? out : [m.el];
  }
  const q = m.kind === 'hn' ? '[data-hn]' : m.el.dataset.ps ? `[data-ps="${CSS.escape(m.el.dataset.ps)}"]` : '[data-sn]';
  return Array.from(root.querySelectorAll<HTMLElement>(q)).filter((e) => e === m.el || of(e)?.level === m.level);
}
export type MarkFmt = { b?: boolean; i?: boolean; z?: number; c?: string };
/** Định dạng hiện tại của số/dấu */
export function markFmt(el: HTMLElement) { const c = before(el); return { b: +c.fontWeight >= 600, i: c.fontStyle !== 'normal', z: Math.round(parseFloat(c.fontSize) * 1.5) / 2, c: c.color }; }
/** Định dạng riêng của số/dấu (chữ trong đoạn giữ nguyên) – ghi vào dấu đoạn như Word */
export function setMarkFmt(el: HTMLElement, f: MarkFmt) {
  const have = new Set((el.dataset.nmk ?? '').split(' ').filter(Boolean)); let m = el.dataset.mrpr ?? '';
  const two = (x: string, a: string) => `<w:${x}${a}/><w:${x}Cs${a}/>`;
  if (f.b !== undefined) { have.add('b'); el.style.setProperty('--nmb', f.b ? '700' : '400'); m = setMark(m, ['b', 'bCs'], two('b', f.b ? '' : ' w:val="0"')); }
  if (f.i !== undefined) { have.add('i'); el.style.setProperty('--nmi', f.i ? 'italic' : 'normal'); m = setMark(m, ['i', 'iCs'], two('i', f.i ? '' : ' w:val="0"')); }
  if (f.z !== undefined) { have.add('z'); el.style.setProperty('--nmz', f.z + 'pt'); m = setMark(m, ['sz', 'szCs'], two('sz', ` w:val="${Math.round(f.z * 2)}"`)); }
  if (f.c === '') { have.delete('c'); el.style.removeProperty('--nmc'); m = setMark(m, ['color'], ''); }
  else if (f.c) { have.add('c'); el.style.setProperty('--nmc', f.c); m = setMark(m, ['color'], `<w:color w:val="${f.c.replace('#', '').toUpperCase()}"/>`); }
  const nmk = ['b', 'i', 'z', 'c', 'u'].filter((k) => have.has(k)).join(' ');
  if (nmk) el.dataset.nmk = nmk; else delete el.dataset.nmk;
  if (m) el.dataset.mrpr = m; else delete el.dataset.mrpr;
  if (!el.getAttribute('style')) el.removeAttribute('style');
}
const setStart = (l: HTMLElement, n: number) => { delete l.dataset.cont; if (n > 1) { l.setAttribute('start', String(n)); l.style.setProperty('--start', String(n - 1)); } else { l.removeAttribute('start'); l.style.removeProperty('--start'); if (!l.getAttribute('style')) l.removeAttribute('style'); } };
/** Đứng riêng mục li thành một danh sách (đổi ký tự, kiểu số của MỘT mục): mục phía sau giữ nguyên số đang có */
export function isolate(li: HTMLElement): HTMLElement {
  const l = li.parentElement as HTMLElement, lis = Array.from(l.children).filter((x) => x.tagName === 'LI'), i = lis.indexOf(li);
  if (lis.length === 1) return l;
  const s0 = l.tagName === 'OL' ? (parseInt(l.getAttribute('start') ?? '1', 10) || 1) : 0;
  const cut = (from: Element, n: number) => {
    const c = l.cloneNode(false) as HTMLElement; c.removeAttribute('id'); c.removeAttribute('data-ox');
    let k: ChildNode | null = from; while (k) { const nx: ChildNode | null = k.nextSibling; c.appendChild(k); k = nx; }
    if (s0) setStart(c, s0 + n);
    return c;
  };
  const rest = i + 1 < lis.length ? cut(lis[i + 1], i + 1) : null;
  if (i > 0) { const own = cut(li, i); l.after(own); if (rest) own.after(rest); return own; }
  if (rest) l.after(rest);
  return l;
}
/** Đổi loại danh sách (ul ↔ ol) giữ nguyên các mục */
function retag(l: HTMLElement, tag: 'ul' | 'ol'): HTMLElement {
  if (l.tagName.toLowerCase() === tag) return l;
  const n = document.createElement(tag);
  for (const a of Array.from(l.attributes)) if (!/^(data-(bu\d?|buf|nf|cont|buc)|start)$/.test(a.name)) n.setAttribute(a.name, a.value);
  for (const v of ['--start', '--bu', '--buc', '--bu1', '--bu2', '--bu3']) n.style.removeProperty(v);
  n.classList.remove('bu-lv', 'ml-dec'); if (!n.className) n.removeAttribute('class'); if (!n.getAttribute('style')) n.removeAttribute('style');
  while (l.firstChild) n.appendChild(l.firstChild);
  l.replaceWith(n); return n;
}
/** Đổi ký tự (sym) hoặc kiểu số (f) cho các mục li */
export function setLiKind(lis: HTMLElement[], k: { sym: string } | { pic: string } | { f: NumFmt } | { multi: true }) {
  for (const l0 of new Set(lis.map((x) => x.parentElement as HTMLElement))) {
    if ('multi' in k) { const t = topList(retag(l0, 'ol')); t.classList.add('ml-dec'); for (const x of [t, ...Array.from(t.querySelectorAll<HTMLElement>('ol'))]) delete x.dataset.nf; markListEdit(t); continue; }
    const l = retag(l0, 'sym' in k || 'pic' in k ? 'ul' : 'ol');
    if ('pic' in k) { delete l.dataset.buf; setUlBullet(l, '•'); setUlPic(l, k.pic); continue; } setUlPic(l, null);
    if ('sym' in k) { delete l.dataset.buf; setUlBullet(l, k.sym); }
    else { l.dataset.nf = k.f.id; l.classList.remove('ml-dec'); markListEdit(l); }
  }
}
/** Sau số/dấu là dấu tab, dấu cách hay không có gì (mục danh sách): giữ chỗ đặt số, dời chữ */
export function setLiSuff(li: HTMLElement, s: 'tab' | 'space' | 'nothing') {
  if (li.dataset.wi) { // mục của tệp Word: ô số nằm trong dòng, chỉ đổi khoảng sau số
    const g = liGeo(li); li.dataset.wi = s === 'space' ? 's' : '1'; li.style.setProperty('--wt', s === 'tab' ? Math.max(18, g.text - g.num).toFixed(2) + 'px' : '0px');
    if (s === 'tab') delete li.dataset.suff; else li.dataset.suff = s; return;
  }
  const g = liGeo(li), b = markBox(li), z = li.offsetWidth ? li.getBoundingClientRect().width / li.offsetWidth : 1, w = b ? b.w / z : g.numW, fs = parseFloat(getComputedStyle(li).fontSize) || 16;
  setLiGeo(li, g.num, g.num + (s === 'tab' ? Math.max(24, Math.ceil((w + 2) / 24) * 24) : s === 'space' ? w + fs * 0.25 : w));
  li.dataset.suff = s === 'tab' ? '' : s; if (!li.dataset.suff) delete li.dataset.suff;
}
/** Phần sau số đang là gì (mục danh sách) */
export function liSuff(li: HTMLElement): 'tab' | 'space' | 'nothing' { return li.dataset.wi === 's' ? 'space' : li.dataset.suff === 'space' || li.dataset.suff === 'nothing' ? li.dataset.suff : 'tab'; }
