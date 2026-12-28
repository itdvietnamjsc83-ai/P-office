// Giữ chỗ đang xem khi đổi chế độ xem (Bố cục in, Chế độ đọc, web, dàn ý, bản nháp): nhớ đoạn chứa con trỏ nếu đang thấy, không thì
// đoạn đầu tiên trong khung; dựng xong chế độ mới thì cuộn cho đoạn đó về đúng chỗ cũ. Đổi qua lại mà chưa cuộn thì vẫn bám đoạn ban đầu.
type Keep = { el: HTMLElement; y: number; at?: [number, number] };
const FLOW = '.view-read .body-sec';
/** các ô nội dung cấp đầu đang có hộp hiển thị; bảng dài lấy theo hàng */
const inside = (b: HTMLElement, hit: (e: HTMLElement) => boolean): HTMLElement => {
  if (/^(TABLE|UL|OL|DIV)$/.test(b.tagName)) for (const k of Array.from(b.querySelectorAll<HTMLElement>('tr, li, p'))) if (hit(k)) return k;
  return b;
};
export class ViewKeep {
  private k: Keep | null = null;
  private stop: (() => void) | null = null;
  take(sc: HTMLElement | null, ed: HTMLElement | null) {
    if (!sc || !ed) return;
    if (this.k?.at && this.k.el.isConnected && Math.abs(sc.scrollTop - this.k.at[0]) < 2 && Math.abs(sc.scrollLeft - this.k.at[1]) < 2) return;
    const s = sc.getBoundingClientRect();
    const seen = (e: HTMLElement) => Array.from(e.getClientRects()).some((r) => r.height > 0 && r.bottom > s.top + 12 && r.top < s.bottom - 12 && r.right > s.left + 4 && r.left < s.right - 4);
    const an = window.getSelection()?.anchorNode, host = (an?.nodeType === 1 ? an as HTMLElement : an?.parentElement) ?? null;
    let el: HTMLElement | null = host && ed.contains(host) ? host.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, tr') : null;
    if (!el || !ed.contains(el) || !seen(el)) {
      el = null;
      for (const b of Array.from(ed.children) as HTMLElement[]) if (!b.classList.contains('pg-gap') && seen(b)) { el = inside(b, seen); break; }
    }
    if (!el) { this.k = null; return; }
    const r = Array.from(el.getClientRects()).find((q) => q.height > 0)!;
    this.k = { el, y: Math.max(16, Math.min(s.height * 0.7, r.top - s.top)) };
  }
  /** gọi ngay sau khi đổi chế độ xem: bám trong lúc trang còn dàn lại (chia trang tài liệu dài), dừng khi người dùng cuộn hay gõ */
  restore(sc: HTMLElement | null, ed: HTMLElement | null) {
    this.stop?.(); const k = this.k; if (!sc || !ed || !k) return;
    let on = true; const off = () => { on = false; EV.forEach((e) => window.removeEventListener(e, off, true)); this.stop = null; };
    const EV = ['wheel', 'keydown', 'pointerdown', 'touchstart']; this.stop = off;
    const t0 = performance.now();
    const put = () => {
      let e: Element | null = k.el; while (e && e !== ed && !(e as HTMLElement).getClientRects().length) e = e.previousElementSibling ?? e.parentElement; // dàn ý chỉ còn đề mục: bám đề mục phía trên
      if (!e || !e.isConnected || e === ed) { k.at = [sc.scrollTop, sc.scrollLeft]; return; } // dàn ý của tài liệu chưa có đề mục: vẫn nhớ đoạn cũ
      const r = Array.from(e.getClientRects()).find((q) => q.height > 0); if (!r) return;
      const s = sc.getBoundingClientRect(), page = e.closest<HTMLElement>(FLOW);
      if (page) { const st = readStep(page); sc.scrollTop = 0; sc.scrollLeft = readScreen(sc, page, r.left) * st; }
      else { sc.scrollTop += r.top - s.top - k.y; }
      k.at = [sc.scrollTop, sc.scrollLeft];
    };
    put();
    const loop = () => { if (!on) return; put(); if (performance.now() - t0 < 1200) requestAnimationFrame(loop); else off(); };
    requestAnimationFrame(() => requestAnimationFrame(() => { EV.forEach((e) => window.addEventListener(e, off, true)); loop(); }));
  }
}
/* ---------- Chế độ đọc: nội dung chảy thành cột cao bằng màn hình, lật ngang từng màn ---------- */
/** bước lật (px trên màn hình) = bề rộng khung chữ một màn + khe cột */
export const readStep = (page: HTMLElement): number => { const w = page.getBoundingClientRect().width, k = w / (page.offsetWidth || 1) || 1; return w + (parseFloat(getComputedStyle(page).columnGap) || 0) * k; };
/** màn (từ 0) chứa hoành độ x trên màn hình */
export const readScreen = (sc: HTMLElement, page: HTMLElement, x: number): number => {
  const first = sc.querySelector<HTMLElement>('.view-read .page') ?? page, st = readStep(page);
  return Math.max(0, Math.floor((x - first.getBoundingClientRect().left + 3) / st));
};
export const readCount = (sc: HTMLElement): number => {
  const page = sc.querySelector<HTMLElement>(FLOW), first = sc.querySelector<HTMLElement>('.view-read .page'); if (!page || !first) return 1;
  const ed = page.querySelector<HTMLElement>('.body-ed'); let right = 0;
  for (let e = ed?.lastElementChild as HTMLElement | null, n = 0; e && n < 6; e = e.previousElementSibling as HTMLElement | null, n++) for (const r of Array.from(e.getClientRects())) right = Math.max(right, r.right);
  return Math.max(1, Math.ceil((right - first.getBoundingClientRect().left - 3) / readStep(page)));
};

/** vùng chọn (hay con trỏ) không có phần nào trong khung nhìn thì cuộn cho đầu vùng chọn vào giữa khung */
export function showSelection(sc: HTMLElement) {
  const q = selectionBox(sc); if (!q || q.shown) return;
  sc.scrollTop += (q.a.top + q.a.bottom) / 2 - (q.v.top + q.v.bottom) / 2;
}
/** con trỏ hoặc một phần vùng chọn đang nằm trong khung nhìn */
export const selectionShown = (sc: HTMLElement) => !!selectionBox(sc)?.shown;
function selectionBox(sc: HTMLElement) {
  const s = window.getSelection(); if (!s?.rangeCount || !sc.contains(s.anchorNode)) return null;
  const r = s.getRangeAt(0), el = (n: Node, o: number) => (n.nodeType === 1 ? (n.childNodes[Math.min(o, n.childNodes.length - 1)] ?? n) : n);
  const box = (n: Node, o: number) => { const q = document.createRange(), e = el(n, o); if (e.nodeType === 3) { const t = e as Text, i = Math.min(e === n ? o : 0, Math.max(0, t.data.length - 1)); q.setStart(t, i); q.setEnd(t, Math.min(i + 1, t.data.length)); } else q.selectNode(e); const b = q.getBoundingClientRect(); return b.height || e.nodeType !== 3 ? b : e.parentElement!.getBoundingClientRect(); };
  const a = box(r.startContainer, r.startOffset), z = box(r.endContainer, r.endOffset), v = sc.getBoundingClientRect();
  return { a, v, shown: Math.min(a.top, z.top) < v.bottom - 8 && Math.max(a.bottom, z.bottom) > v.top + 8 };
}

/** Lệnh chạy xong thì trang đứng yên: nhớ khối đang thấy (có con trỏ, không thì khối ở phần trên khung) ngay trước khi bấm lệnh, dàn trang xong
    đưa khối đó về đúng chỗ cũ trên màn hình. Lệnh dựng lại khối (danh sách, Hoàn tác) thì tìm theo thứ tự và nội dung. */
const UNIT = 'p, h1, h2, h3, h4, h5, h6, li';
export class ViewNote {
  private n: { el: HTMLElement; i: number; text: string; y: number; top: number } | null = null;
  /** lúc bấm lệnh, con trỏ hay một phần vùng chọn đang nằm trong khung nhìn */
  seen = false;
  /** có ghi nhớ cho lệnh đang chạy */
  get on() { return !!this.n; }
  clear() { this.n = null; }
  take(sc: HTMLElement | null, ed: HTMLElement | null) {
    this.n = null; if (!sc || !ed || sc.querySelector('.view-read')) return;
    const v = sc.getBoundingClientRect(), s = window.getSelection(), an = s?.anchorNode && ed.contains(s.anchorNode) ? s.anchorNode : null;
    const vis = (e: Element) => { const r = e.getBoundingClientRect(); return r.height > 0 && r.bottom > v.top + 8 && r.top < v.bottom - 8; };
    let el = (an?.nodeType === 1 ? an as HTMLElement : an?.parentElement)?.closest<HTMLElement>(UNIT) ?? null;
    this.seen = !!an && selectionShown(sc);
    if (!el || !ed.contains(el) || !s!.isCollapsed || !vis(el)) {
      el = null; const b = ed.getBoundingClientRect(), x = Math.min(v.right - 20, Math.max(v.left + 20, (b.left + b.right) / 2));
      for (let k = 0.2; k < 1 && !el; k += 0.1) for (const h of document.elementsFromPoint(x, v.top + v.height * k)) { const u = h.closest<HTMLElement>(UNIT); if (u && ed.contains(u)) { el = u; break; } }
    }
    if (!el) return;
    this.n = { el, i: Array.prototype.indexOf.call(ed.querySelectorAll(UNIT), el), text: el.textContent ?? '', y: el.getBoundingClientRect().top - v.top, top: sc.scrollTop };
  }
  restore(sc: HTMLElement, ed: HTMLElement) {
    const n = this.n; if (!n) return;
    let el: HTMLElement | null = n.el;
    if (!ed.contains(el)) { el = ed.querySelectorAll<HTMLElement>(UNIT)[n.i] ?? null; if (el && (el.textContent ?? '').toLowerCase() !== n.text.toLowerCase()) el = null; }
    if (el?.getClientRects().length) { const d = el.getBoundingClientRect().top - sc.getBoundingClientRect().top - n.y; if (Math.abs(d) > 1) sc.scrollTop += d; } else sc.scrollTop = n.top;
  }
}
