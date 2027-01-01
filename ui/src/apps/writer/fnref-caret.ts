/* Số tham chiếu chú thích cuối trang (sup.fnref) là MỘT ký tự như Word: con trỏ không đứng bên trong số, gõ chữ ngay sau số không
   thành chữ nằm trong số (trình duyệt đưa con trỏ vào trong <sup>); Backspace/Delete sát số: lần đầu chọn số, lần nữa xóa chú thích. */
const isFn = (n: Node | null): n is HTMLElement => !!n && n.nodeType === 1 && (n as HTMLElement).classList.contains('fnref');
const blank = (n: Node | null) => !!n && n.nodeType === 3 && !(n as Text).data.replace(/\u200B/g, '');
const skip = (n: Node | null, dir: 'previousSibling' | 'nextSibling') => { while (blank(n)) n = n![dir]; return n; };

/** số tham chiếu sát con trỏ ở phía trước (back) hoặc phía sau con trỏ */
export function fnrefBeside(root: HTMLElement, back: boolean): HTMLElement | null {
  const s = window.getSelection(); if (!s?.rangeCount || !s.isCollapsed || !root.contains(s.anchorNode)) return null;
  let n = s.anchorNode!; const o = s.anchorOffset;
  const inS = (n.nodeType === 1 ? (n as HTMLElement) : n.parentElement)?.closest<HTMLElement>('sup.fnref');
  if (inS) { // trong số: sau ký tự đầu coi như đã qua số
    const after = n.nodeType === 3 ? o > 0 : o > 0;
    if (after === back) return inS;
    const q = skip(back ? inS.previousSibling : inS.nextSibling, back ? 'previousSibling' : 'nextSibling');
    return isFn(q) ? q : null;
  }
  const dir = back ? 'previousSibling' : 'nextSibling';
  let q: Node | null;
  if (n.nodeType === 3) {
    const t = (n as Text).data; if ((back ? t.slice(0, o) : t.slice(o)).replace(/\u200B/g, '')) return null;
    q = n[dir];
    while (!q && n.parentNode && n.parentNode !== root && /^(SPAN|B|I|U|EM|STRONG|A|FONT|S)$/.test((n.parentNode as Element).tagName)) { n = n.parentNode; q = n[dir]; }
  } else q = n.childNodes[back ? o - 1 : o] ?? null;
  q = skip(q, dir);
  return isFn(q) ? q : null;
}

/** trước khi gõ: con trỏ đang trong số (hoặc trình duyệt sắp đưa chữ vào trong số) → ra chỗ chữ thường sát số */
export function leaveFnref(root: HTMLElement): boolean {
  const s = window.getSelection(); if (!s?.rangeCount || !s.isCollapsed || !root.contains(s.anchorNode)) return false;
  const n = s.anchorNode!, el = n.nodeType === 1 ? (n as HTMLElement) : n.parentElement;
  let sup = el?.closest<HTMLElement>('sup.fnref') ?? null, after = s.anchorOffset > 0;
  if (!sup && n.nodeType === 1) { const p = n.childNodes[s.anchorOffset - 1] ?? null; if (isFn(p)) { sup = p; after = true; } }
  if (!sup && n.nodeType === 3 && s.anchorOffset === 0 && isFn(n.previousSibling)) { sup = n.previousSibling as HTMLElement; after = true; }
  if (!sup) return false;
  // chữ định dạng của số (chỉ số trên) không lan sang chữ gõ thêm: đứng sau một ký tự rỗng ngoài số
  let t: Text; let o: number;
  if (after) {
    const nx = sup.nextSibling;
    if (nx?.nodeType === 3 && (nx as Text).data.startsWith('\u200B')) { t = nx as Text; o = 1; }
    else { t = document.createTextNode('\u200B'); sup.after(t); o = 1; }
  } else {
    const pv = sup.previousSibling;
    if (pv?.nodeType === 3) { t = pv as Text; o = t.length; } else { t = document.createTextNode('\u200B'); sup.before(t); o = 1; }
  }
  s.collapse(t, o);
  return true;
}

export function selectFnref(sup: HTMLElement) {
  const r = document.createRange(); r.setStartBefore(sup); r.setEndAfter(sup);
  const s = window.getSelection(); s?.removeAllRanges(); s?.addRange(r);
}
/** vùng chọn đúng bằng một số tham chiếu */
export function selectedFnref(root: HTMLElement): HTMLElement | null {
  const s = window.getSelection(); if (!s?.rangeCount || s.isCollapsed || !root.contains(s.anchorNode)) return null;
  const r = s.getRangeAt(0), f = r.cloneContents(), x = f.querySelectorAll('sup.fnref');
  const a = (r.commonAncestorContainer.nodeType === 1 ? (r.commonAncestorContainer as HTMLElement) : r.commonAncestorContainer.parentElement);
  const own = a?.closest<HTMLElement>('sup.fnref'); if (own) return own;
  if (x.length !== 1 || (f.textContent ?? '').replace(/\u200B/g, '') !== x[0].textContent || f.querySelector('p, img, table')) return null;
  return Array.from(a?.querySelectorAll<HTMLElement>('sup.fnref') ?? []).find((e) => r.intersectsNode(e) && (() => { const q = document.createRange(); q.selectNodeContents(e); return r.compareBoundaryPoints(Range.START_TO_START, q) <= 0 && r.compareBoundaryPoints(Range.END_TO_END, q) >= 0; })()) ?? null;
}
