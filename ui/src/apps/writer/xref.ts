/* Tham chiếu chéo và liên kết tới vị trí trong tài liệu (như Insert › Cross-reference / Link › Place in This Document của Word).
   Tham chiếu là <a class="xref" href="#tên-dấu-trang" data-xref="text|num|page|keep">: lưu DOCX thành trường REF / PAGEREF có \h,
   đọc lại từ trường đó. Dấu trang đích là <a class="bm" id="_Ref…"> ở đầu khối; data-span="1" = dấu trang bao trọn đoạn (Word lấy
   chữ của cả đoạn làm kết quả REF). */
export type XrefWhat = 'text' | 'num' | 'page' | 'keep';
export type XrefTarget = { kind: string; id: string; num: string; text: string; label: string; el: HTMLElement };
const BLOCK = 'p,h1,h2,h3,h4,h5,h6,li';
const CAP_RE = /^((?:Bảng|Hình|Biểu đồ|Sơ đồ|Biểu|Table|Figure)\s+[\dIVXLC][\dIVXLC.:\u2013\u2014-]*)/i;
/** số của đoạn như Word ghi trong tham chiếu: bỏ dấu chấm, hai chấm, ngoặc ở cuối ("1.2." → "1.2", "Bảng 3:" → "Bảng 3") */
export const cleanNum = (s: string) => s.replace(/[\s.:)\u2013-]+$/u, '').trim();
/** chữ của khối, bỏ phần không thuộc nội dung (khoảng ngắt trang, số chú thích, chữ đã xóa đang theo dõi, tham số ẩn) */
export function blockText(b: HTMLElement): string {
  const c = b.cloneNode(true) as HTMLElement;
  c.querySelectorAll('.pg-gap, sup.fnref, del, .cmt-anchor, [contenteditable="false"]:not(.fld):not(.sym)').forEach((x) => x.remove());
  return (c.textContent ?? '').replace(/[\u200b\ufeff]/g, '').replace(/\s+/g, ' ').trim();
}
/** số tự động của khối (đề mục đánh số, kiểu có đánh số, chú thích Bảng/Hình) – '' nếu không có */
export function blockNum(b: HTMLElement): string {
  const n = b.dataset.sn ?? b.dataset.hn ?? '';
  if (n) return cleanNum(n);
  const m = CAP_RE.exec(blockText(b));
  return m ? cleanNum(m[1]) : '';
}
const byId = (root: ParentNode, id: string) => { if (!id || /["\\\n]/.test(id)) return null; try { return root.querySelector<HTMLElement>(`[id="${id}"]`); } catch { return null; } };
/** đích của một tham chiếu: dấu trang (hoặc khối mang id), khối chứa nó, và dấu trang có bao trọn khối không */
export function xrefDest(root: ParentNode, id: string): { anchor: HTMLElement; block: HTMLElement | null; whole: boolean } | null {
  const anchor = byId(root, id);
  if (!anchor) return null;
  const isBm = anchor.tagName === 'A';
  const block = isBm ? anchor.closest<HTMLElement>(BLOCK) : anchor.matches(BLOCK) ? anchor : anchor.closest<HTMLElement>(BLOCK);
  return { anchor, block, whole: !isBm ? anchor === block : anchor.dataset.span === '1' };
}
/** giá trị hiện hành của tham chiếu – null khi không tính được (đích mất, dấu trang không bao trọn đoạn…): giữ chữ đang có */
export function xrefValue(root: ParentNode, id: string, what: XrefWhat, pageOf: (el: HTMLElement) => string): string | null {
  if (what === 'keep') return null;
  const d = xrefDest(root, id);
  if (!d) return null;
  if (what === 'page') return pageOf(d.block ?? d.anchor);
  if (d.anchor.matches('sup.fnref')) return what === 'num' ? (d.anchor.textContent ?? '').trim() || null : null;
  if (!d.block) return null;
  if (what === 'num') return blockNum(d.block) || null;
  return d.whole ? blockText(d.block) || null : null;
}
/** số của đề mục để ghép vào chú thích, số trang: "Chương II." → "II", "2.1." → "2.1"; đề mục gõ số bằng tay cũng nhận; '' = không có số */
export function headNumeral(h: HTMLElement): string {
  const auto = h.dataset.sn ?? h.dataset.hn ?? '';
  if (auto) return /([\dIVXLCivxlc]+(?:\.\d+)*)[\s.:)\u2013-]*$/.exec(auto)?.[1] ?? /([A-Za-z])[\s.)]*$/.exec(auto)?.[1] ?? '';
  return /^(?:(?:chương|phần|mục|bài)\s+)?([IVXLC]+|\d+(?:\.\d+)*)(?=[\s.:)\u2013-]|$)/i.exec(blockText(h))?.[1] ?? '';
}
let seq = 0;
/** dấu trang bao trọn khối để tham chiếu tới (dùng lại dấu trang bao trọn đã có, kể cả _Toc của mục lục); tạo mới thì tên _Ref + 9 số */
export function ensureAnchor(block: HTMLElement, root: ParentNode): string {
  const have = Array.from(block.querySelectorAll<HTMLElement>('a.bm[id][data-span="1"]')).find((a) => a.closest(BLOCK) === block);
  if (have) return have.id;
  let id = '';
  do { id = '_Ref' + String((Date.now() + seq++) % 1e9).padStart(9, '0'); } while (byId(root, id));
  const a = document.createElement('a');
  a.id = id; a.className = 'bm'; a.dataset.span = '1';
  block.insertBefore(a, block.firstChild);
  return id;
}
/** Sắp xóa vùng r: dấu trang bao trọn đoạn mà cả đoạn nằm trong vùng xóa thì mất theo như Word – không để lại ở đoạn vừa gộp, khiến tham chiếu
 *  tới đề mục/chú thích đã xóa hiện chữ của đoạn bên cạnh. Vùng chọn nằm gọn trong một đoạn (chọn chữ để gõ lại) thì giữ. */
export function dropAnchorsIn(r: Range, root: HTMLElement) {
  root.querySelectorAll<HTMLElement>('a.bm[id][data-span="1"]').forEach((a) => {
    const b = a.closest<HTMLElement>(BLOCK);
    if (!b || (b.contains(r.startContainer) && b.contains(r.endContainer))) return;
    const all = document.createRange(); all.selectNodeContents(b); all.setStartAfter(a);
    const head = r.cloneRange(); if (r.compareBoundaryPoints(Range.START_TO_START, all) > 0) { head.setStart(all.startContainer, all.startOffset); head.setEnd(r.startContainer, r.startOffset); if (head.toString().replace(/[\u200b\ufeff]/g, '')) return; }
    if (r.compareBoundaryPoints(Range.END_TO_END, all) < 0) { const tail = document.createRange(); tail.setStart(r.endContainer, r.endOffset); tail.setEnd(all.endContainer, all.endOffset); if (!all.toString() || tail.toString().replace(/[\u200b\ufeff]/g, '')) return; }
    if (r.compareBoundaryPoints(Range.START_TO_END, all) <= 0 || r.compareBoundaryPoints(Range.END_TO_START, all) >= 0) return;
    a.remove();
  });
}
/** đặt chữ hiển thị của tham chiếu, giữ định dạng của khúc chữ đầu tiên */
function setText(a: HTMLElement, v: string) {
  const tw = document.createTreeWalker(a, NodeFilter.SHOW_TEXT);
  const ts: Text[] = []; for (let n = tw.nextNode(); n; n = tw.nextNode()) ts.push(n as Text);
  if (!ts.length) { a.textContent = v; return; }
  ts[0].data = v; for (const t of ts.slice(1)) t.data = '';
}
export const LOST = 'Lỗi! Không tìm thấy nguồn tham chiếu.';
const shown = (a: HTMLElement) => (a.textContent ?? '').replace(/[\u200b\ufeff]/g, '').replace(/\s+/g, ' ').trim();
/** Cập nhật các tham chiếu. force = lệnh "Cập nhật trường": mọi tham chiếu tính được đều đặt lại. Không force (sau mỗi lần sửa): chỉ
 *  tham chiếu đang theo dõi (data-xv = giá trị lần trước) và đích đã đổi; tham chiếu chưa theo dõi mà chữ đang khớp giá trị tính được
 *  thì bắt đầu theo dõi – kết quả Word đã lưu trong tệp (có thể khác cách viết) không bị đổi khi chỉ mở tệp. Trả về số chỗ đã đổi chữ. */
export function refreshXrefs(root: ParentNode, pageOf: (el: HTMLElement) => string, force = false, only?: 'page' | 'other'): number {
  let n = 0;
  root.querySelectorAll<HTMLElement>('a.xref[href^="#"]').forEach((a) => {
    const what = (a.dataset.xref ?? 'keep') as XrefWhat;
    if (only && (what === 'page') !== (only === 'page')) return;
    let id = ''; try { id = decodeURIComponent((a.getAttribute('href') ?? '').slice(1)); } catch { return; }
    const v = xrefValue(root, id, what, pageOf);
    if (v === null) {
      // đích đã bị xóa (trước đó tính được): lệnh Cập nhật trường báo lỗi ngay tại chỗ như Word, không để lại chữ cũ như thể còn đúng
      if (force && a.dataset.xv !== undefined && !xrefDest(root, id) && a.dataset.xv !== LOST) { setText(a, LOST); a.dataset.xv = LOST; n++; }
      return;
    }
    const full = what === 'page' && /^trang\s/i.test(shown(a)) && a.dataset.xpre !== '0' ? 'trang ' + v : v; // bản cũ ghi "trang 5" trong tham chiếu
    const cur = shown(a);
    if (a.dataset.xv === undefined && !force) { if (cur === full) a.dataset.xv = full; return; }
    if (cur !== full) { setText(a, full); n++; }
    if (a.dataset.xv !== full) a.dataset.xv = full;
  });
  return n;
}
/** mã trường Word của một tham chiếu */
export function xrefInstr(name: string, what: XrefWhat): string {
  return what === 'page' ? ` PAGEREF ${name} \\h ` : what === 'num' ? ` REF ${name} \\r \\h ` : ` REF ${name} \\h `;
}
/** đọc mã trường REF / PAGEREF / NOTEREF của Word → tên dấu trang và loại tham chiếu; null nếu không phải */
export function parseXrefInstr(instr: string): { name: string; what: XrefWhat } | null {
  const m = /^\s*(REF|PAGEREF|NOTEREF)\s+("?)([^\s"\\]+)\2/i.exec(instr);
  if (!m) return null;
  const key = m[1].toUpperCase();
  const what: XrefWhat = key === 'PAGEREF' ? 'page' : key === 'NOTEREF' ? 'keep' : /\\[rnw]\b/.test(instr) ? 'num' : /\\p\b/.test(instr) ? 'keep' : 'text';
  return { name: m[3], what };
}

/* ---------- Số của chú thích Hình, Bảng: trường SEQ của Word ---------- */
const STY_RE = /^\s*STYLEREF\s+(?:([1-9])|"?(?:heading|đề mục)\s*([1-9])"?)(?=\s).*\\s\b/i;
const SEQ_RE = /^\s*SEQ\s+("?)([^\s"\\]+)\1/i;
const SEQ_FMT: Record<string, string> = { ROMAN: 'upper-roman', roman: 'lower-roman', ALPHABETIC: 'upper-alpha', alphabetic: 'lower-alpha' };
/** Đánh số chú thích: kiểu số; kèm số chương thì l = cấp đề mục, sep = dấu phân cách ("Hình 2-1") */
export type CapNum = { f: string; l?: number; sep?: string };
export const CAP_SEPS: [string, string][] = [['-', '- (gạch nối)'], ['.', '. (dấu chấm)'], [':', ': (hai chấm)'], ['\u2013', '\u2013 (gạch ngang)'], ['\u2014', '\u2014 (gạch dài)']];
export const CAP_FMTS: [string, string][] = [['ARABIC', '1, 2, 3, …'], ['alphabetic', 'a, b, c, …'], ['ALPHABETIC', 'A, B, C, …'], ['roman', 'i, ii, iii, …'], ['ROMAN', 'I, II, III, …']];
/** nhãn chú thích; nhãn hai chữ ghi trong mã trường bằng dấu gạch dưới như Word (SEQ Sơ_đồ) */
export const CAP_LABELS = ['Hình', 'Bảng', 'Sơ đồ', 'Biểu đồ'];
export const seqInstr = (label: string, c?: CapNum) => `SEQ ${label.replace(/\s+/g, '_')} \\* ${c?.f ?? 'ARABIC'}${c?.l ? ` \\s ${c.l}` : ''}`;
const fldHtml = (ins: string, v: number | string) => `<span class="fld" data-instr="${ins}" data-qv="${v}" contenteditable="false">${v}</span>`;
export const seqHtml = (label: string, n: number | string, c?: CapNum) => (c?.l ? fldHtml(`STYLEREF ${c.l} \\s`, '0') + c.sep : '') + fldHtml(seqInstr(label, c), n);
const seqOf = (p: HTMLElement) => Array.from(p.querySelectorAll<HTMLElement>('.fld[data-instr]')).find((f) => SEQ_RE.test(f.dataset.instr!));
/** trường số chương đứng ngay trước số chú thích, và chữ phân cách giữa hai trường */
const chapOf = (f: HTMLElement) => { const t = f.previousSibling, s = t?.nodeType === 3 ? t.previousSibling : t; return s instanceof HTMLElement && s.matches('.fld[data-instr]') && STY_RE.test(s.dataset.instr!) ? { s, t: t?.nodeType === 3 ? (t as Text) : null } : null; };
/** cách đánh số của chú thích đang có */
export function capNumOf(p: HTMLElement): CapNum | null {
  const f = seqOf(p); if (!f) return null; const c = chapOf(f), m = c && STY_RE.exec(c.s.dataset.instr!);
  return { f: /\\\*\s*(\w+)/.exec(f.dataset.instr!)?.[1] ?? 'ARABIC', ...(m ? { l: +(m[1] ?? m[2]), sep: c!.t?.data ?? '' } : {}) };
}
/** nhãn (Hình, Bảng…) của một đoạn chú thích; không phải chú thích thì null */
export function capLabelOf(p: HTMLElement): string | null {
  const f = seqOf(p), l = f && SEQ_RE.exec(f.dataset.instr!)?.[2].replace(/_/g, ' '); if (l) return l;
  return p.matches('p.caption') ? CAP_LABELS.find((x) => (p.textContent ?? '').trim().startsWith(x)) ?? null : null;
}
/** đổi nhãn: chữ đứng trước số và mã trường */
export function setCapLabel(p: HTMLElement, label: string) {
  const f = seqOf(p), old = capLabelOf(p); if (!old) return; const c = capNumOf(p), w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  for (let n = w.nextNode() as Text | null; n; n = w.nextNode() as Text | null) { const i = n.data.toLowerCase().indexOf(old.toLowerCase()); if (i >= 0 && !n.parentElement?.closest('.fld')) { const up = n.data.slice(i, i + old.length); n.replaceData(i, old.length, up.length > 1 && up === up.toUpperCase() ? label.toUpperCase() : label); break; } }
  if (f) { f.dataset.instr = seqInstr(label, c ?? undefined); f.dataset.qv ??= ''; }
}
/** đổi cách đánh số của một chú thích đang có */
export function setCapNum(p: HTMLElement, label: string, n: CapNum) {
  const f = seqOf(p); if (!f) return; const c = chapOf(f); if (c) { c.t?.remove(); c.s.remove(); }
  f.dataset.instr = seqInstr(label, n); f.dataset.qv ??= ''; if (n.l) f.before(document.createRange().createContextualFragment(fldHtml(`STYLEREF ${n.l} \\s`, '0') + n.sep));
}
/** Đánh lại số các trường SEQ theo thứ tự trong tài liệu (\r đặt số, \c lặp số trước, \s bắt đầu lại sau đề mục cấp n). Như tham chiếu chéo:
 *  số trong tệp Word chưa cập nhật thì để nguyên tới khi có lệnh cập nhật (force); số đang đúng thì từ đó theo dõi và tự chạy. */
export function refreshSeq(root: ParentNode, fmt: (n: number, f: string) => string, levelOf: (h: HTMLElement) => number, headSel: string, force = false): number {
  const fs = Array.from(root.querySelectorAll<HTMLElement>('.fld[data-instr]')).filter((f) => (SEQ_RE.test(f.dataset.instr!) || STY_RE.test(f.dataset.instr!)) && !f.closest('.toc, del.tc, .pg-ovl'));
  if (!fs.length) return 0;
  const needHead = fs.some((f) => /\\s\s*\d/i.test(f.dataset.instr!) || STY_RE.test(f.dataset.instr!)), chap: string[] = [];
  const all = needHead ? Array.from(root.querySelectorAll<HTMLElement>(`.fld[data-instr], ${headSel}`)).filter((e) => fs.includes(e) || (e.matches(headSel) && !e.closest('.toc'))) : fs;
  const cnt = new Map<string, number>(), lastHead = new Map<string, number>(); const heads: number[] = []; let n = 0;
  const want: [HTMLElement, string, string][] = [];
  for (const e of all) {
    if (!fs.includes(e)) { const l = levelOf(e); heads.push(l); chap.length = Math.min(chap.length, l); chap[l] = headNumeral(e); continue; }
    const sr = STY_RE.exec(e.dataset.instr!); if (sr) { want.push([e, chap[+(sr[1] ?? sr[2])] || '0', 'styleref']); continue; }
    const ins = e.dataset.instr!, id = SEQ_RE.exec(ins)![2].toLowerCase();
    const s = /\\s\s*(\d)/i.exec(ins), r = /\\r\s*(\d+)/i.exec(ins);
    let v = cnt.get(id) ?? 0;
    if (s) { const from = lastHead.get(id) ?? 0; if (heads.slice(from).some((l) => l <= +s[1])) v = 0; lastHead.set(id, heads.length); }
    if (r) v = +r[1]; else if (!/\\c\b/i.test(ins)) v++;
    cnt.set(id, v);
    if (/\\h\b/i.test(ins)) continue;
    const f = /\\\*\s*(ROMAN|roman|ALPHABETIC|alphabetic)\b/.exec(ins);
    want.push([e, fmt(v, f ? SEQ_FMT[f[1]] : 'decimal'), id]);
  }
  // nhãn nào trong tệp đang có số khác số tính được (chưa cập nhật, đánh tay) thì cả nhãn đó để nguyên
  const off = new Set<string>(); if (!force) for (const [e, v, id] of want) if (e.dataset.qv === undefined && shown(e) !== v) off.add(id);
  if (!force) for (const [e, , id] of want) if (e.dataset.qv !== undefined) off.delete(id);
  for (const [e, v, id] of want) {
    if (off.has(id)) continue;
    if (shown(e) !== v) { setText(e, v); n++; }
    if (e.dataset.qv !== v) e.dataset.qv = v;
  }
  return n;
}
/** Các đoạn chú thích có nhãn cho trước, theo thứ tự: đoạn kiểu Caption bắt đầu bằng nhãn, hoặc đoạn bất kỳ có số tự chạy (SEQ) của nhãn đó như Word */
export function captionsOf(root: ParentNode, label: string): HTMLElement[] {
  const id = label.toLowerCase().replace(/\s+/g, '_');
  return Array.from(root.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li')).filter((c) => {
    if (c.closest('.toc, .pg-ovl') || !(c.matches('p.caption') || c.querySelector('.fld[data-instr]'))) return false;
    if (Array.from(c.querySelectorAll<HTMLElement>('.fld[data-instr]')).some((f) => SEQ_RE.exec(f.dataset.instr!)?.[2].toLowerCase() === id && f.closest(BLOCK) === c)) return true;
    return c.matches('p.caption') && (c.textContent ?? '').trim().startsWith(label);
  });
}
