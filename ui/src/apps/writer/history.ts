/* =====================================================================
   Hoàn tác / Làm lại như Word cho vùng soạn thảo (góp ý: chức năng phải vận hành đủ ngữ cảnh như MS Office).
   Hoàn tác có sẵn của trình duyệt chỉ biết các thao tác gõ chữ và execCommand; mọi lệnh sửa thẳng DOM
   (giãn dòng, thụt lề, kiểu, bảng, di chuyển đoạn…) không hoàn tác được, còn hoàn tác execCommand lại có thể
   xóa luôn định dạng đã đặt sau đó. Bộ này chụp trạng thái tài liệu sau mỗi lệnh và mỗi cụm gõ chữ:
   - Mỗi khối cấp đầu (đoạn, bảng…) được tuần tự hóa một lần rồi nhớ lại; MutationObserver đánh dấu khối nào
     vừa đổi → chụp lại chỉ những khối đó, các bản chụp dùng chung chuỗi của khối không đổi (tốn ít bộ nhớ).
   - Bỏ phần do phân trang thêm vào (khoảng ngắt trang, lề đẩy sang trang sau, dịch lề đối xứng…).
   - Gõ chữ gom theo từ như Word: kết thúc cụm khi gõ dấu cách/dấu câu, Enter, dừng gõ, di chuyển con trỏ,
     bấm chuột hoặc chạy lệnh. Đang gõ bộ gõ tiếng Việt (composition) thì không cắt cụm.
   - Khôi phục chỉ thay các khối khác nhau (giữ phần đầu và phần cuối trùng), đặt lại vùng chọn theo
     (khối, vị trí ký tự trong khối).
   ===================================================================== */

import { offline } from './offline';
import { wrote } from './layout';

type Pos = { b: number; o: number };
export type HistSel = { r: number; a: Pos; f: Pos } | null;
type Snap = { roots: string[][]; sel: HistSel; aux: readonly unknown[] };

const LAYER = (n: Node) => n.nodeType === 1 && /\b(pg-gap|obj-layer|ln-layer)\b/.test((n as Element).className || '');
const TRANSIENT_CLS = ['tsel', 'focus', 'mf-pv', 'eq-on', 'po-drag'];
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/ /g, '&nbsp;');

/** Bản sao để dọn: đặt ở một tài liệu tách rời. Gỡ nút khỏi bản sao cùng tài liệu buộc trình duyệt dò lại mọi Range còn sống của trang đang mở
    (đo dòng tạo hàng nghìn Range, chờ dọn bộ nhớ) – 7.500 khoảng ngắt dòng mất tới 75 giây thay vì 20 ms */
let away: Document | null = null;
export const cloneAway = <T extends Element>(el: T): T => (away ??= document.implementation.createHTMLDocument('')).importNode(el, true) as T;
/** Bản sao sạch của một khối: bỏ dấu vết phân trang và lớp chọn tạm thời */
export function cleanClone(el: Element): Element {
  const c = cloneAway(el);
  // khoảng ngắt dòng căn đều (layout.ts fixJustify) – không phải nội dung
  const jpa = new Set<Node>();
  c.querySelectorAll('span.jbk').forEach((x) => { if (x.parentNode) jpa.add(x.parentNode); x.replaceWith(...Array.from(x.childNodes)); });
  jpa.forEach((p) => p.normalize());
  const all = [c, ...Array.from(c.querySelectorAll('*'))] as HTMLElement[];
  const parents = new Set<Node>();
  for (const x of all) {
    if (x !== c && x.classList?.contains('pg-gap')) { if (x.parentNode) parents.add(x.parentNode); x.remove(); continue; }
    // dấu đoạn căn đều co khoảng trắng (layout.ts markJustify) – tính lại mỗi lần chia trang, không phải nội dung
    if (x !== c && x.getAttribute?.('inputmode') === 'none') x.removeAttribute('inputmode'); // khung chữ đang khóa bàn phím (shell/kb-lock.tsx)
    if (x.hasAttribute?.('data-jw')) x.removeAttribute('data-jw');
    // mã tạm của ngăn Xem lại, gắn sau khi thao tác đã ghi thành bước: để lại thì mỗi lần Hoàn tác lại sinh thêm một bước, bấm mãi không lùi được
    if (x.hasAttribute?.('data-zr')) x.removeAttribute('data-zr'); // đoạn trong bảng lề ô bằng 0 (layout.ts markRoom)
    if (x.hasAttribute?.('data-rid')) x.removeAttribute('data-rid');
    if (x.hasAttribute?.('data-rsel')) x.removeAttribute('data-rsel'); // hàng nằm trong vùng bôi đen (cell-select.ts)
    if (x.hasAttribute?.('data-tbc')) x.removeAttribute('data-tbc'); // đoạn trống bị ảnh "Trên và dưới" đẩy xuống (layout.ts markTbClear)
    if (x.hasAttribute?.('data-flc')) x.removeAttribute('data-flc'); // đoạn sau bảng bao chữ dài nhiều trang (layout.ts paginateIn)
    if (x.hasAttribute?.('data-bxi')) x.removeAttribute('data-bxi'); // khung chung của các đoạn cùng viền (para-box.ts)
    if (x.hasAttribute?.('data-cut')) x.removeAttribute('data-cut'); // nền đoạn vắt trang vẽ ở lớp dưới chữ (shade-cut.ts)
    if (x.hasAttribute?.('data-cspz')) x.removeAttribute('data-cspz'); // đoạn kề đoạn bật contextualSpacing (layout.ts markCtxNeighbors)
    if (x.hasAttribute?.('data-hmz')) x.removeAttribute('data-hmz'); // đoạn trống cuối ô có w:hideMark (layout.ts markHiddenMarks)
    if (x.hasAttribute?.('data-fl')) { x.removeAttribute('data-fl'); x.removeAttribute('data-fz'); } // số chú thích hiện theo trang (Writer.tsx relayout)
    if (x.hasAttribute?.('data-wsr')) x.removeAttribute('data-wsr'); // khúc chỉ có dấu cách (layout.ts markSpaceRuns)
    if (x.dataset?.push !== undefined) { x.style.marginTop = x.dataset.omt ?? ''; delete x.dataset.push; delete x.dataset.omt; }
    if (x.dataset?.pgva !== undefined) delete x.dataset.pgva;
    if (x.dataset?.mirw !== undefined) { x.style.width = ''; x.style.removeProperty('--mird'); x.style.removeProperty('--mirm'); if (x.style.minWidth.startsWith('calc(')) x.style.minWidth = ''; delete x.dataset.mirw; } // bề rộng nới cho lề đối xứng (layout.ts mirrorBlocks)
    if (x.dataset?.mirk !== undefined) delete x.dataset.mirk;
    if (x.dataset?.mb !== undefined) delete x.dataset.mb; // hàng có đường kẻ vẽ lại theo lề đối xứng (layout.ts mirrorBorders)
    // bề rộng dấu tab (layoutTabs) và thụt đầu dòng của đoạn trống có số (markBlankNumbered) – tính lại mỗi lần chia trang; để lại thì lần
    // chia trang nào lệch 1/64 px cũng thành "đã sửa" (thêm bước Hoàn tác thừa, Hoàn tác thay cả những khối không ai sửa)
    if (x.classList?.contains('tabst') && x.style?.width) x.style.width = '';
    if (x.hasAttribute?.('data-blank')) { x.removeAttribute('data-blank'); x.style?.removeProperty('--bti'); }
    // dòng mục lục: thứ tự đề mục/đoạn đích (fillToc đánh lại mỗi lần chia trang) – thêm một đoạn ở đâu đó là đổi cả loạt
    if (x.dataset?.hi !== undefined && x.classList?.contains('toc-row')) delete x.dataset.hi;
    if (x.style) {
      if (x.classList?.contains('brk')) x.style.height = '';
      if (x.tagName === 'IMG') x.style.removeProperty('--ih'); // chiều cao co theo vùng chữ hẹp (layout.ts fitWideImages)
      // hình nổi: vị trí do placeShapes tính từ neo (data-anc) sau mỗi lần chia trang → không phải nội dung
      if (x.dataset?.anc !== undefined && x.dataset.pl !== undefined) { x.style.left = ''; x.style.top = ''; delete x.dataset.pl; }
      if (x.style.translate) x.style.translate = '';
      // dời/giãn theo vùng chữ của trang ngang xen dọc (applySecCols) – bố cục hiển thị, không phải nội dung
      if (x.dataset?.sx !== undefined) {
        for (const k of ['--oml', '--omr', '--sx', '--sw', '--spw']) x.style.removeProperty(k);
        delete x.dataset.sx; delete x.dataset.cml; delete x.dataset.cmr;
      }
      if (x.dataset?.fry !== undefined) { for (const k of ['--fy', '--fml', '--fmr']) x.style.removeProperty(k); delete x.dataset.fry; } // chỗ của khung trên trang (frame.ts)
      if (x.dataset?.stf !== undefined) { x.style.removeProperty('--stf'); delete x.dataset.stf; } // cỡ khung dòng khi dàn trang (layout.ts markStrut)
      // thuộc tính style viết theo một dạng duy nhất: trình duyệt viết lại (thêm dấu cách, rút gọn calc) ngay khi bố cục chạm vào một
      // thuộc tính bất kỳ, nên cùng một nội dung có thể có hai dạng chữ khác nhau
      const st0 = x.getAttribute('style');
      if (st0) { const st1 = x.style.cssText; if (st1 !== st0) x.setAttribute('style', st1); }
      if (x.getAttribute('style') === '') x.removeAttribute('style');
    }
    // trường trộn thư đang xem trước giá trị người nhận → bản chụp luôn là «Tên»
    if (x.classList?.contains('mf') && x.dataset?.mf) x.textContent = `«${x.dataset.mf}»`;
    if (x.classList) { for (const k of TRANSIENT_CLS) x.classList.remove(k); if (x.getAttribute('class') === '') x.removeAttribute('class'); }
  }
  parents.forEach((p) => p.normalize());
  return c;
}

export class DocHistory {
  private past: Snap[] = [];
  private future: Snap[] = [];
  private cur: Snap | null = null;
  private cache = new WeakMap<Element, string>();
  /** chuỗi của từng hàng trong bảng dài: đổi một hàng hay bề rộng cột thì các hàng khác khỏi chép lại (bảng 500 trang: 0,7 giây mỗi lần chụp) */
  private rowsC = new WeakMap<Element, string>();
  private mo: MutationObserver;
  private watched: (HTMLElement | null)[] = [];
  private pending = false;
  private timer = 0;
  private composing = false;
  /** đang khôi phục – bỏ qua sự kiện nhập liệu */
  restoring = false;
  onChange: () => void = () => undefined;
  /** gọi trước khi chốt một bước: (HTML các khối trước, sau, khối đang hiện) → true khi có sửa thêm khối (fmt-track.ts) */
  onStep: ((before: string[], after: string[], nodes: Node[]) => boolean) | null = null;

  /** xét trước khi chốt một bước: trả về false → bỏ thay đổi, trả tài liệu về trạng thái cũ (vùng bị tác giả khác chặn, protect.ts) */
  onGuard: ((before: string[], after: string[]) => boolean) | null = null;

  /** aux: phần của tài liệu nằm ngoài vùng soạn thảo (kiểu, đầu/chân trang) – đổi thì thay cả đối tượng, so theo tham chiếu */
  constructor(private getRoots: () => (HTMLElement | null)[], private aux: { get: () => readonly unknown[]; set: (v: readonly unknown[]) => void; pre?: (v: readonly unknown[]) => void } = { get: () => [], set: () => undefined }, private limit = 100) {
    this.mo = new MutationObserver((recs) => this.dirty(recs));
  }
  get canUndo() { return this.past.length > 0 || this.pending; }
  get canRedo() { return this.future.length > 0; }

  /** Gắn theo dõi lại khi vùng soạn thảo đổi (trang bìa bật/tắt, đổi dạng xem) */
  attach() {
    const roots = this.getRoots();
    if (roots.length === this.watched.length && roots.every((r, i) => r === this.watched[i])) return;
    this.mo.disconnect();
    this.watched = roots;
    for (const r of roots) if (r) this.mo.observe(r, { subtree: true, childList: true, characterData: true, attributes: true });
    if (!this.cur) this.cur = this.snap();
    // bật/tắt dạng xem chỉ gỡ vùng soạn thì lấy trạng thái mới làm mốc; lệnh đang thêm hoặc bỏ trang bìa (aux đổi) thì để lệnh đó chốt thành bước Hoàn tác
    else { const s = this.snap(), cur = this.cur; if (!this.same(s, cur) && !s.aux.some((v, i) => v !== cur.aux[i])) this.cur = s; }
  }
  detach() { this.mo.disconnect(); this.watched = []; clearTimeout(this.timer); }

  /** Tài liệu mới / vừa mở tệp: xóa lịch sử */
  reset() {
    this.dirty(this.mo.takeRecords());
    this.past = []; this.future = []; this.pending = false; clearTimeout(this.timer);
    this.cur = this.snap();
    this.onChange();
  }

  private dirty(recs: MutationRecord[]) {
    const roots = this.watched;
    for (const rec of recs) {
      if (rec.attributeName === 'data-rsel' || rec.attributeName === 'data-rid') continue;
      for (let e: Node | null = rec.target; e && !roots.includes(e as HTMLElement); e = e.parentNode) if (e.nodeName === 'TR') this.rowsC.delete(e as Element);
      rec.addedNodes.forEach((x) => { if (x.nodeName === 'TR') this.rowsC.delete(x as Element); else if (x.nodeType === 1 && /^T(ABLE|BODY|HEAD|FOOT)$/.test(x.nodeName)) (x as Element).querySelectorAll('tr').forEach((q) => this.rowsC.delete(q)); });
      let n: Node | null = rec.target;
      while (n && n.parentNode && !roots.includes(n.parentNode as HTMLElement)) n = n.parentNode;
      if (n && n.nodeType === 1 && n.parentNode && roots.includes(n.parentNode as HTMLElement)) this.cache.delete(n as Element);
    }
  }
  private kids(root: HTMLElement): Node[] {
    return Array.from(root.childNodes).filter((n) => (n.nodeType === 1 && !LAYER(n)) || (n.nodeType === 3 && (n as Text).data.length > 0));
  }
  private ser(n: Node): string {
    if (n.nodeType === 3) return esc((n as Text).data);
    const el = n as Element;
    let s = this.cache.get(el);
    if (s === undefined) { s = (el.tagName === 'TABLE' && (el as HTMLTableElement).rows.length > 60 ? this.serTable(el) : null) ?? cleanClone(el).outerHTML; this.cache.set(el, s); }
    return s;
  }
  /** Như cleanClone(bảng).outerHTML, ghép từ chuỗi của từng hàng. null: bảng có cấu trúc lạ */
  private serTable(t: Element): string | null {
    const shell = (e: Element, inner: string) => { const h = cleanClone(e.cloneNode(false) as Element).outerHTML, k = h.lastIndexOf('</'); return h.slice(0, k) + inner + h.slice(k); };
    const list = (e: Element): string | null => {
      const out: string[] = [];
      for (const c of Array.from(e.childNodes)) {
        if (c.nodeType === 3) { if (!(c as Text).data.trim()) out.push((c as Text).data); else return null; continue; }
        if (c.nodeType !== 1) return null;
        const q = c as Element;
        if (q.classList.contains('pg-gap')) continue;
        if (q.tagName === 'TR') { let s = this.rowsC.get(q); if (s === undefined) { s = cleanClone(q).outerHTML; this.rowsC.set(q, s); } out.push(s); }
        else if (e === t && /^T(BODY|HEAD|FOOT)$/.test(q.tagName)) { const s = list(q); if (s === null) return null; out.push(shell(q, s)); }
        else out.push(cleanClone(q).outerHTML);
      }
      return out.join('');
    };
    const s = list(t); return s === null ? null : shell(t, s);
  }
  private snap(): Snap {
    const roots = this.getRoots();
    const prev = this.cur;
    return {
      roots: roots.map((r, ri) => {
        if (!r) return [];
        const out = this.kids(r).map((n) => this.ser(n));
        // dùng chung chuỗi với bản chụp trước khi nội dung trùng → bộ nhớ chỉ tăng theo phần đã đổi
        const old = prev?.roots[ri];
        if (old) for (let i = 0; i < out.length; i++) if (old[i] === out[i]) out[i] = old[i];
        return out;
      }),
      sel: this.getSel(),
      aux: this.aux.get(),
    };
  }
  private same(a: Snap, b: Snap) {
    if (a.roots.length !== b.roots.length || a.aux.some((v, i) => v !== b.aux[i])) return false;
    return a.roots.every((r, i) => r.length === b.roots[i].length && r.every((s, j) => s === b.roots[i][j]));
  }

  /* ---------- vùng chọn theo (khối, vị trí ký tự) ---------- */
  private posOf(root: HTMLElement, node: Node, off: number): Pos | null {
    const kids = this.kids(root);
    let top: Node | null = node;
    if (node === root) { // vị trí giữa các khối
      const ch = root.childNodes[off] ?? null;
      const b = ch ? kids.indexOf(ch) : kids.length;
      return { b: b < 0 ? kids.length : b, o: 0 };
    }
    while (top && top.parentNode !== root) top = top.parentNode;
    if (!top) return null;
    const b = kids.indexOf(top);
    if (b < 0) return null;
    const r = document.createRange();
    r.setStart(top, 0);
    try { r.setEnd(node, off); } catch { return { b, o: 0 }; }
    return { b, o: r.toString().length };
  }
  getSel(): HistSel {
    const s = window.getSelection();
    const roots = this.getRoots();
    if (!s || !s.rangeCount || !s.anchorNode || !s.focusNode) return this.cur?.sel ?? null;
    const ri = roots.findIndex((r) => r && r.contains(s.anchorNode));
    if (ri < 0 || !roots[ri]!.contains(s.focusNode)) return this.cur?.sel ?? null;
    const a = this.posOf(roots[ri]!, s.anchorNode, s.anchorOffset), f = this.posOf(roots[ri]!, s.focusNode, s.focusOffset);
    return a && f ? { r: ri, a, f } : null;
  }
  private place(root: HTMLElement, p: Pos): [Node, number] {
    const kids = this.kids(root);
    const blk = kids[Math.min(p.b, kids.length - 1)];
    if (!blk) return [root, 0];
    if (p.b >= kids.length) { // sau khối cuối
      const w = document.createTreeWalker(blk, NodeFilter.SHOW_TEXT); let last: Text | null = null;
      for (let t = w.nextNode() as Text | null; t; t = w.nextNode() as Text | null) last = t;
      return last ? [last, last.data.length] : [blk, 0];
    }
    if (blk.nodeType === 3) return [blk, Math.min(p.o, (blk as Text).data.length)];
    const w = document.createTreeWalker(blk, NodeFilter.SHOW_TEXT);
    let acc = 0, last: Text | null = null;
    for (let t = w.nextNode() as Text | null; t; t = w.nextNode() as Text | null) {
      if (acc + t.data.length >= p.o) return [t, p.o - acc];
      acc += t.data.length; last = t;
    }
    if (last) return [last, last.data.length];
    return [blk, 0];
  }
  private setSel(sel: HistSel) {
    if (!sel) return;
    const root = this.getRoots()[sel.r];
    if (!root) return;
    const [an, ao] = this.place(root, sel.a), [fn, fo] = this.place(root, sel.f);
    if (document.activeElement !== root && !root.contains(document.activeElement)) root.focus({ preventScroll: true });
    const s = window.getSelection()!;
    try { s.setBaseAndExtent(an, ao, fn, fo); } catch { /* vị trí không hợp lệ – bỏ qua */ }
  }
  /** vị trí con trỏ ở mốc hiện tại (để biết lệnh vừa chạy có dời con trỏ, tức có chèn gì ở đó không) */
  spot() { return JSON.stringify(this.cur?.sel ?? null); }
  /** Con trỏ, vùng chọn vừa đổi mà chưa sửa gì: nhớ lại để lệnh kế tiếp hoàn tác về đúng chỗ này, không về chỗ của lần sửa trước */
  mark() { if (this.cur && !this.restoring && !this.pending && !this.composing) this.cur.sel = this.getSel(); }

  /* ---------- ghi nhận ---------- */
  /** Chốt thay đổi đang có thành một bước Hoàn tác. Trả về true nếu có bước mới. */
  commit(): boolean {
    if (this.restoring) return false;
    clearTimeout(this.timer);
    this.dirty(this.mo.takeRecords());
    let s = this.snap();
    this.pending = false; this.word = false;
    if (!this.cur) { this.cur = s; return false; }
    if (this.onGuard && !this.same(s, this.cur) && !this.onGuard(this.cur.roots.flat(), s.roots.flat())) { this.apply(this.cur); this.onChange(); return false; }
    if (this.onStep && !this.same(s, this.cur)) { // theo dõi đổi định dạng: đánh dấu ngay trong bước này
      let did = false; const cur = this.cur;
      this.getRoots().forEach((r, ri) => {
        if (!r) return; const a = cur.roots[ri] ?? [], z = s.roots[ri]; let p = 0, q = 0;
        while (p < a.length && p < z.length && a[p] === z[p]) p++;
        while (q < a.length - p && q < z.length - p && a[a.length - 1 - q] === z[z.length - 1 - q]) q++;
        if (p + q < z.length || p + q < a.length) did = this.onStep!(a.slice(p, a.length - q), z.slice(p, z.length - q), this.kids(r).slice(p, z.length - q)) || did;
      });
      if (did) { this.dirty(this.mo.takeRecords()); s = this.snap(); }
    }
    if (this.same(s, this.cur)) { this.cur.sel = s.sel ?? this.cur.sel; return false; }
    this.past.push(this.cur);
    if (this.past.length > this.limit) this.past.shift();
    this.future = [];
    this.cur = s;
    this.onChange();
    return true;
  }
  /** Phần ngoài vùng soạn thảo vừa đổi mà chưa thành bước nào → chốt */
  commitAux() { if (this.cur && !this.restoring && this.aux.get().some((v, i) => v !== this.cur!.aux[i])) this.commit(); }
  /** Chạy phần đầu của một lệnh (vẽ lại giao diện) mà chưa chốt bước nào */
  hold(f: () => void) { this.commit(); this.restoring = true; try { f(); } finally { this.restoring = false; } }
  private kind = '';
  private dragDel = false;
  private word = false;
  /** Trước khi gõ cụm chữ mới: chốt thay đổi chưa ghi và nhớ vị trí bắt đầu gõ. Gõ chữ và xóa chữ là hai cụm riêng như Word. */
  beforeTyping(inputType = '') {
    if (this.restoring) return;
    if (inputType === 'insertFromDrop' && this.dragDel) { this.dragDel = false; return; } // kéo thả = xóa chỗ cũ + chèn chỗ mới: một bước
    this.dragDel = inputType === 'deleteByDrag';
    if (this.dragDel) { this.commit(); if (this.cur) this.cur.sel = this.getSel() ?? this.cur.sel; this.kind = 'drag'; return; }
    const kind = inputType.startsWith('delete') ? 'del' : 'ins';
    if (this.pending && kind === this.kind) return;
    if (this.pending && this.composing) return;
    this.kind = kind;
    this.commit();
    if (this.cur) this.cur.sel = this.getSel() ?? this.cur.sel;
  }
  /** Chạy việc dàn trang: chỉ thêm bớt những thứ không thuộc nội dung (khoảng sang trang, khoảng đẩy, tách nút chữ) nên bản chụp của các khối vẫn đúng.
   *  Không thì sau mỗi lệnh cả bảng trăm trang phải chụp lại lần nữa (0,2 giây) */
  quiet<T>(f: () => T): T {
    this.dirty(this.mo.takeRecords());
    try { return f(); } finally { const recs = this.mo.takeRecords(); if (wrote.on) { wrote.on = false; this.dirty(recs); } }
  }
  /** Nhận trạng thái hiện tại làm mốc mà không thêm bước (sau khi hoàn tác xong và tài liệu tự cập nhật trường, mục lục) */
  adopt() {
    if (this.pending) return;
    this.dirty(this.mo.takeRecords());
    const s = this.snap();
    if (this.cur) s.sel = this.cur.sel;
    this.cur = s;
  }
  /** Sau mỗi lần gõ: gom theo từ, chốt khi dừng gõ */
  typed(e?: InputEvent) {
    if (this.restoring) return;
    const first = !this.pending;
    this.pending = true;
    if (first && !this.past.length) this.onChange();
    clearTimeout(this.timer);
    const sep = !!e && e.inputType === 'insertText' && /[\s.,;:!?)\]}»”]/.test(e.data ?? '');
    if (e?.inputType === 'insertText' && !sep) this.word = true;
    // một từ + dấu cách/dấu câu sau nó là một bước (như Word); Enter kết thúc cụm
    const brk = !!e && !this.composing && (e.inputType === 'insertParagraph' || e.inputType === 'insertLineBreak' || (sep && this.word));
    if (brk) { this.word = false; this.commit(); return; }
    this.timer = window.setTimeout(() => { if (!this.composing) this.commit(); }, 1000);
  }
  setComposing(v: boolean) { this.composing = v; if (!v && this.pending) this.typed(); }
  /** Chốt cụm gõ chữ đang dở (bấm chuột, di chuyển con trỏ, phím tắt…) */
  flush() { if (this.pending && !this.composing) this.commit(); }

  /* ---------- hoàn tác / làm lại ---------- */
  private apply(s: Snap) {
    this.restoring = true;
    try {
      this.aux.pre?.(s.aux);
      const roots = this.getRoots();
      roots.forEach((root, ri) => {
        if (!root) return;
        const want = s.roots[ri] ?? [];
        const nodes = this.kids(root);
        const have = nodes.map((n) => this.ser(n));
        let p = 0;
        while (p < have.length && p < want.length && have[p] === want[p]) p++;
        let q = 0;
        while (q < have.length - p && q < want.length - p && have[have.length - 1 - q] === want[want.length - 1 - q]) q++;
        // phần giữa: chỉ thay những khối thật sự khác. Một bước có thể gồm hai chỗ sửa cách xa nhau (đoạn vừa gõ + số trang trong mục lục
        // tự cập nhật): thay cả dải ở giữa thì hàng trăm khối không ai sửa bị dựng lại và phải chia trang lại từ đầu dải
        const hEnd = have.length - q, wEnd = want.length - q;
        const put = (html: string[], ref: Node | null): Node | null => {
          if (!html.length) return null;
          const t = document.createElement('template');
          t.innerHTML = html.join('');
          const fresh = Array.from(t.content.childNodes);
          if (fresh.length === html.length) fresh.forEach((n, k) => { if (n.nodeType === 1) this.cache.set(n as Element, html[k]); });
          root.insertBefore(t.content, ref && ref.parentNode === root ? ref : null);
          return fresh[fresh.length - 1] ?? null;
        };
        const tail: Node | null = q > 0 ? nodes[hEnd] : null;
        // các chỗ khác nhau: [khối cũ từ, đến, khối mới từ, đến]
        const plan: [number, number, number, number][] = []; let i = p, j = p, many = 0;
        while (i < hEnd || j < wEnd) {
          if (i < hEnd && j < wEnd && have[i] === want[j]) { i++; j++; continue; }
          // đoạn lệch ngắn nhất tới chỗ hai bên lại trùng nhau (nhìn trước tối đa 64 khối mỗi bên)
          let di = hEnd - i, dj = wEnd - j, found = false;
          for (let d = 1; d <= 128 && !found; d++) for (let a = Math.max(0, d - 64); a <= Math.min(d, 64) && !found; a++) {
            const b2 = d - a;
            if (i + a < hEnd && j + b2 < wEnd && have[i + a] === want[j + b2]) { di = a; dj = b2; found = true; }
          }
          plan.push([i, i + di, j, j + dj]); many += Math.max(di, dj); i += di; j += dj;
        }
        // vùng chọn phủ nhiều khối (Ctrl+A rồi đổi định dạng): mỗi lần gỡ một khối trình duyệt phải tính lại vùng chọn → bỏ trước, setSel đặt lại sau
        if (s.sel && hEnd - p > 64) window.getSelection()?.removeAllRanges();
        offline(root, many, () => {
          let last: Node | null = null; // khối vừa đặt sau cùng
          for (const [i0, i1, j0, j1] of plan) {
            for (let k = i0; k < i1; k++) nodes[k].parentNode?.removeChild(nodes[k]);
            const prev: Node | null = i0 > 0 && nodes[i0 - 1].parentNode === root ? nodes[i0 - 1] : last;
            const ref: Node | null = i1 < hEnd ? nodes[i1] : tail ?? (prev ? prev.nextSibling : root.firstChild);
            last = put(want.slice(j0, j1), ref) ?? last;
          }
        });
      });
      this.mo.takeRecords();
      this.aux.set(s.aux);
      this.setSel(s.sel);
    } finally { this.restoring = false; }
  }
  undo(): boolean {
    this.commit();
    const prev = this.past.pop();
    if (!prev || !this.cur) return false;
    const sel = this.cur.sel;
    this.future.push(this.cur);
    this.cur = prev;
    // con trỏ về chỗ vừa sửa (vị trí trước khi sửa của bước bị hoàn tác)
    this.apply(prev);
    if (!prev.sel && sel) this.setSel(sel);
    this.onChange();
    return true;
  }
  redo(): boolean {
    this.commit();
    const next = this.future.pop();
    if (!next || !this.cur) return false;
    this.past.push(this.cur);
    this.cur = next;
    this.apply(next);
    this.onChange();
    return true;
  }
}
