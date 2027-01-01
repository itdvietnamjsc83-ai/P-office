/* =====================================================================
   Định dạng ký tự và đoạn kiểu Word cho Writer (phím tắt Ctrl+Shift+>/<, Ctrl+]/[, Ctrl+Shift+A/K/D/W/H,
   Ctrl+M, Ctrl+T, Ctrl+Q…). Không dùng mẹo execCommand('fontName') vì nó thay phông gốc của đoạn chữ:
   tách nút chữ theo đúng vùng chọn rồi bọc từng nút vào một span, các thuộc tính khác giữ nguyên.
   ===================================================================== */
import { borderOut, setIndent } from './pborder';
import { MM } from './layout';

/** Dãy cỡ của Tăng/Giảm cỡ chữ trong Word (trên 72 thì tăng 10, dưới 8 thì giảm 1) */
export const GROW_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
export function nextFontSize(pt: number, dir: 1 | -1): number {
  const e = 0.01;
  if (dir > 0) {
    if (pt < 8 - e) return Math.floor(pt + 1);
    return GROW_SIZES.find((x) => x > pt + e) ?? Math.min(1638, (Math.floor(pt / 10 + e) + 1) * 10);
  }
  if (pt > 72 + e) return Math.max(72, (Math.ceil(pt / 10 - e) - 1) * 10);
  const d = [...GROW_SIZES].reverse().find((x) => x < pt - e);
  return d ?? Math.max(1, Math.ceil(pt - 1 - e));
}
export const pxToPt = (px: number) => Math.round(px * 0.75 * 2) / 2;

const isWordChar = (c: string | undefined) => !!c && /[\p{L}\p{N}_'’]/u.test(c);
const SKIP = '.pg-gap, [contenteditable="false"], .fld';

/** Con trỏ nằm giữa một từ → mở rộng vùng chọn ra cả từ (như Word áp định dạng ký tự cho cả từ). Trả về false nếu không ở trong từ. */
export function expandToWord(s: Selection): number {
  if (!s.rangeCount || !s.isCollapsed) return -1;
  const n = s.anchorNode; const o = s.anchorOffset;
  if (!n || n.nodeType !== 3) return -1;
  const t = (n as Text).data;
  if (!isWordChar(t[o - 1]) || !isWordChar(t[o])) return -1;
  let a = o, b = o;
  while (a > 0 && isWordChar(t[a - 1])) a--;
  while (b < t.length && isWordChar(t[b])) b++;
  const r = document.createRange(); r.setStart(n, a); r.setEnd(n, b);
  s.removeAllRanges(); s.addRange(r);
  return o - a;
}
/** Đặt con trỏ ở ký tự thứ k trong dãy span (sau khi định dạng cả từ thì con trỏ về chỗ cũ) */
export function caretIn(els: HTMLElement[], k: number) {
  let acc = 0;
  for (const el of els) {
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let t = w.nextNode() as Text | null; t; t = w.nextNode() as Text | null) {
      if (acc + t.data.length >= k) { const r = document.createRange(); r.setStart(t, k - acc); r.collapse(true); const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r); return; }
      acc += t.data.length;
    }
  }
}
/** Đặt hoặc bỏ một thuộc tính CSS sao cho giá trị tính ra bằng want, để lại ít định dạng trực tiếp nhất */
export function setCss(els: HTMLElement[], prop: string, want: string, read: (cs: CSSStyleDeclaration) => string = (cs) => cs.getPropertyValue(prop)) {
  els.forEach((el) => el.style.removeProperty(prop));
  const need = els.map((el) => read(getComputedStyle(el)) !== want); // đọc hết rồi mới ghi (xem shiftIndents)
  els.forEach((el, i) => { if (need[i]) el.style.setProperty(prop, want); if (!el.getAttribute('style')) el.removeAttribute('style'); });
}
/** Chữ có gạch chân (tính cả thẻ u/kiểu của phần tử bao ngoài trong cùng đoạn) */
export function underlineOf(el: HTMLElement): { on: boolean; style: string; words: boolean } {
  for (let x: HTMLElement | null = el; x && !/^(P|H[1-6]|LI|TD|TH|DIV)$/.test(x.tagName); x = x.parentElement) {
    const cs = getComputedStyle(x);
    if (cs.textDecorationLine.includes('underline')) return { on: true, style: cs.textDecorationStyle, words: x.classList.contains('ulw') };
  }
  return { on: false, style: 'solid', words: false };
}

/** Bọc phần chữ trong vùng chọn vào span (mỗi nút chữ một span; span sẵn có chỉ chứa đúng nút chữ đó thì dùng lại) */
export function wrapText(r: Range): HTMLElement[] {
  const host = r.commonAncestorContainer.nodeType === 3 ? r.commonAncestorContainer.parentNode! : r.commonAncestorContainer;
  const texts: Text[] = [];
  if (r.commonAncestorContainer.nodeType === 3) texts.push(r.commonAncestorContainer as Text);
  else {
    const w = document.createTreeWalker(host, NodeFilter.SHOW_TEXT, {
      acceptNode: (x) => ((x as Text).data.length && r.intersectsNode(x) && !x.parentElement?.closest(SKIP) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT),
    });
    for (let x = w.nextNode(); x; x = w.nextNode()) texts.push(x as Text);
  }
  const sc = r.startContainer, so = r.startOffset, ec = r.endContainer, eo = r.endOffset;
  const out: HTMLElement[] = [];
  for (let t of texts) {
    if (t.parentElement?.closest(SKIP)) continue;
    let a = 0, b = t.data.length;
    if (t === sc) a = so;
    if (t === ec) b = eo;
    if (a >= b) continue;
    if (b < t.data.length) t.splitText(b);
    if (a > 0) t = t.splitText(a);
    if (!t.data.replace(/​/g, '').length && texts.length > 1) continue;
    const par = t.parentElement!;
    const reusable = par.tagName === 'SPAN' && par.childNodes.length === 1 && !Array.from(par.classList).some((c) => !['hid', 'ulw'].includes(c)) && !Array.from(par.attributes).some((x) => x.name.startsWith('data-') && x.name !== 'data-cs');
    if (reusable) { out.push(par); continue; }
    const sp = document.createElement('span');
    t.parentNode!.insertBefore(sp, t);
    sp.appendChild(t);
    out.push(sp);
  }
  return out;
}
/** Chọn lại đúng các span vừa định dạng */
export function selectEls(els: HTMLElement[]) {
  if (!els.length) return;
  const r = document.createRange();
  r.setStart(els[0], 0);
  const last = els[els.length - 1];
  r.setEnd(last, last.childNodes.length);
  const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r);
}
/** Con trỏ không bôi đen, không ở trong từ: chèn khúc rỗng mang định dạng để chữ gõ tiếp theo dùng định dạng đó (như Word) */
export function typingSpan(s: Selection, css: Partial<CSSStyleDeclaration>, cls?: string): HTMLElement | null {
  if (!s.rangeCount) return null;
  const r = s.getRangeAt(0);
  const sp = document.createElement('span');
  Object.assign(sp.style, css);
  if (cls) sp.classList.add(cls);
  sp.textContent = '​';
  r.insertNode(sp);
  const c = document.createRange(); c.setStart(sp.firstChild!, 1); c.collapse(true);
  s.removeAllRanges(); s.addRange(c);
  return sp;
}

/* ---------- thụt lề kiểu Word: theo điểm dừng tab mặc định 1,27 cm ---------- */
export const TAB_CM = 1.27;
const STEP = TAB_CM * 10 * MM;
const cm = (px: number) => `${(Math.round((px / (10 * MM)) * 100) / 100)}cm`;
/** Tăng/Giảm thụt lề (Ctrl+M / Ctrl+Shift+M): lề trái tới điểm dừng tab kế tiếp/trước đó */
/* đọc số đo của mọi đoạn trước rồi mới ghi – đọc, ghi xen kẽ thì trình duyệt tính lại kiểu cả tài liệu cho từng đoạn (chọn cả tệp 260 trang trên Safari: 80 giây) */
export function shiftIndents(bs: HTMLElement[], dir: 1 | -1) {
  const e = 0.5, plan = bs.map((b) => {
    const out = borderOut(b, 'left'), left = (parseFloat(getComputedStyle(b).marginLeft) || 0) + out;
    return { out, next: dir > 0 ? (Math.floor((left + e) / STEP) + 1) * STEP : Math.max(0, (Math.ceil((left - e) / STEP) - 1) * STEP) };
  });
  bs.forEach((b, i) => { const { out, next } = plan[i]; b.style.marginLeft = next ? cm(next) : '0'; if (out) setIndent(b, 'left', next); });
}
/** Thụt treo (Ctrl+T / Ctrl+Shift+T): lề trái tới điểm dừng tab kế tiếp/trước đó, dòng đầu giữ nguyên chỗ */
export function shiftHanging(bs: HTMLElement[], dir: 1 | -1) {
  const e = 0.5, plan = bs.map((b) => {
    const cs = getComputedStyle(b), out = borderOut(b, 'left'), left = (parseFloat(cs.marginLeft) || 0) + out, first = parseFloat(cs.textIndent) || 0;
    const firstPos = left + first;
    let next = dir > 0 ? (Math.floor((left + e) / STEP) + 1) * STEP : Math.max(0, (Math.ceil((left - e) / STEP) - 1) * STEP);
    if (dir < 0 && next < firstPos) next = firstPos; // bỏ hết thụt treo thì về chỗ dòng đầu
    return { out, next, ti: firstPos - next };
  });
  bs.forEach((b, i) => { const { out, next, ti } = plan[i]; b.style.marginLeft = next ? cm(next) : '0'; if (out) setIndent(b, 'left', next); b.style.textIndent = Math.abs(ti) < 0.5 ? '' : cm(ti); });
}

/** Ctrl+Q: bỏ định dạng đoạn trực tiếp, đoạn trở về theo kiểu của nó */
export const PARA_PROPS = ['text-align', 'margin-left', 'margin-right', 'margin-top', 'margin-bottom', 'text-indent', 'line-height', 'background', 'background-color', 'border', 'border-top', 'border-bottom', 'border-left', 'border-right', 'padding', 'padding-top', 'padding-bottom', 'padding-left', 'padding-right'];
export function clearParaFmt(b: HTMLElement) {
  if (b.dataset.push !== undefined) b.dataset.omt = ''; // lề trên do phân trang đẩy xuống: bỏ cả giá trị gốc
  for (const k of PARA_PROPS) b.style.removeProperty(k);
  for (const k of Array.from(b.style)) if (/^(border|padding|margin)-/.test(k)) b.style.removeProperty(k);
  if (!b.getAttribute('style')) b.removeAttribute('style');
  delete b.dataset.tabs;
}

/* ---------- di chuyển đoạn (Alt+Shift+↑/↓) giữ nguyên vùng chọn ---------- */
type UPos = [number, number];
const uPos = (units: Element[], node: Node, off: number): UPos | null => {
  const i = units.findIndex((u) => u === node || u.contains(node));
  if (i < 0) return null;
  const r = document.createRange(); r.setStart(units[i], 0);
  try { r.setEnd(node, off); } catch { return [i, 0]; }
  return [i, r.toString().length];
};
export function saveSelIn(units: Element[]): { a: UPos; f: UPos } | null {
  const s = window.getSelection();
  if (!s?.rangeCount || !s.anchorNode || !s.focusNode) return null;
  const a = uPos(units, s.anchorNode, s.anchorOffset), f = uPos(units, s.focusNode, s.focusOffset);
  return a && f ? { a, f } : null;
}
const uPlace = (units: Element[], [i, o]: UPos): [Node, number] => {
  const u = units[i];
  const w = document.createTreeWalker(u, NodeFilter.SHOW_TEXT);
  let acc = 0, last: Text | null = null;
  for (let t = w.nextNode() as Text | null; t; t = w.nextNode() as Text | null) { if (acc + t.data.length >= o) return [t, o - acc]; acc += t.data.length; last = t; }
  return last ? [last, last.data.length] : [u, 0];
};
export function restoreSelIn(units: Element[], sv: { a: UPos; f: UPos } | null) {
  if (!sv) return;
  const [an, ao] = uPlace(units, sv.a), [fn, fo] = uPlace(units, sv.f);
  try { window.getSelection()!.setBaseAndExtent(an, ao, fn, fo); } catch { /* bỏ qua */ }
}
const isLayer = (e: Element | null) => !!e && /\b(pg-gap|obj-layer|ln-layer)\b/.test(e.className || '');
/** Đổi chỗ khối các đoạn với đoạn liền trước/sau (như Word). Trả về false nếu đã ở đầu/cuối. */
export function moveUnits(units: HTMLElement[], dir: -1 | 1): boolean {
  const first = units[0], last = units[units.length - 1];
  let sib = dir < 0 ? first.previousElementSibling : last.nextElementSibling;
  while (sib && isLayer(sib)) sib = dir < 0 ? sib.previousElementSibling : sib.nextElementSibling;
  if (!sib) return false;
  const sv = saveSelIn(units);
  if (dir < 0) last.after(sib); else first.before(sib);
  restoreSelIn(units, sv);
  return true;
}
