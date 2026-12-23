/* Tham chiếu chéo và liên kết tới vị trí trong tài liệu (như Insert › Cross-reference / Link › Place in This Document của Word).
   Tham chiếu là <a class="xref" href="#tên-dấu-trang" data-xref="text|num|page|keep">: lưu DOCX thành trường REF / PAGEREF có \h,
   đọc lại từ trường đó. Dấu trang đích là <a class="bm" id="_Ref…"> ở đầu khối; data-span="1" = dấu trang bao trọn đoạn (Word lấy
   chữ của cả đoạn làm kết quả REF). */
export type XrefWhat = 'text' | 'num' | 'page' | 'keep';
export type XrefTarget = { kind: string; id: string; num: string; text: string; label: string; el: HTMLElement };
const BLOCK = 'p,h1,h2,h3,h4,h5,h6,li';
const CAP_RE = /^((?:Bảng|Hình|Biểu đồ|Sơ đồ|Biểu|Table|Figure)\s+[\dIVXLC][\dIVXLC.\-]*)/i;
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
/** đặt chữ hiển thị của tham chiếu, giữ định dạng của khúc chữ đầu tiên */
function setText(a: HTMLElement, v: string) {
  const tw = document.createTreeWalker(a, NodeFilter.SHOW_TEXT);
  const ts: Text[] = []; for (let n = tw.nextNode(); n; n = tw.nextNode()) ts.push(n as Text);
  if (!ts.length) { a.textContent = v; return; }
  ts[0].data = v; for (const t of ts.slice(1)) t.data = '';
}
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
    if (v === null) return;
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
