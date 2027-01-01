/* Kéo đường kẻ bảng dài (31/12/2026, W174; làm lại 01/01/2027, L42-03). Bảng hơn trăm trang mà đổi bề rộng cột theo từng bước chuột thì mỗi bước trình
   duyệt dàn lại cả nghìn hàng: chữ và đường kẻ chạy sau con trỏ. Trong lúc kéo, bảng thật đứng yên và ẩn đi (class po-drag, chỉ không tô), thay bằng một
   bảng đóng thế chỉ có các hàng quanh vùng đang xem, phần còn lại là hai hàng đệm cao đúng bằng nó. Chỗ sang trang đứng yên, hàng tiêu đề lặp lại đổi cột
   theo. Thả chuột: ghi bề rộng, chiều cao mới vào bảng thật một lần rồi dàn trang.
   Đừng ẩn hàng của bảng thật bằng display:none: lúc hiện lại trình duyệt phải tính kiểu cho mọi chữ của bảng (500 trang mất 2,5 giây trên Mac). */

type OvlEl = HTMLElement & { __t?: HTMLTableElement };
export type Fold = {
  /** bảng đóng thế đang thấy trên màn hình: mọi thay đổi lúc kéo làm ở đây */
  t: HTMLTableElement;
  /** phần tử tương ứng trong bảng đóng thế; null: nằm ngoài các hàng đang thấy */
  el: <T extends Element>(e: T) => T | null;
  /** gọi sau mỗi bước: giữ chỗ sang trang, chiều cao bảng, lớp phủ khớp với các cột mới (cols: bề rộng cột lưới, px tài liệu) */
  sync: (cols?: number[]) => void;
  /** phần bị gấp cao thấp theo tỉ lệ k (kéo góc bảng) */
  scale: (k: number) => void;
  end: () => void;
};
const gapRow = () => { const r = document.createElement('tr'); r.className = 'pg-gap pg-gap-tr'; r.contentEditable = 'false'; r.setAttribute('aria-hidden', 'true'); return r; };
/** bảng thật → bảng đóng thế đang hiện */
const LIVE = new WeakMap<HTMLTableElement, Fold>();
export const liveOf = (t: HTMLTableElement): HTMLTableElement => LIVE.get(t)?.t ?? t;
/** ô, đoạn tương ứng trong bảng đóng thế; hàng của nó ở ngoài màn hình thì lấy ô cùng thứ tự ở hàng đầu đang thấy */
export const liveEl = <T extends Element>(e: T): T => {
  const t = e.closest('table'), f = t && LIVE.get(t); if (!f) return e;
  const q = f.el(e); if (q) return q;
  const c = e.closest<HTMLTableCellElement>('td, th'), r = Array.from(f.t.rows).find((x) => !x.classList.contains('pg-gap')), c1 = r?.cells[Math.min(c?.cellIndex ?? 0, r.cells.length - 1)];
  return ((e === (c as Element | null) ? c1 : c1?.querySelector('p, li, h1, h2, h3, h4, h5, h6') ?? c1) as unknown as T) ?? e;
};

/** null: bảng ngắn, kéo thẳng trên bảng như thường. pin: bảng tự co giãn cột thì ghim bảng đóng thế theo các cột đang thấy (bề rộng cột lưới) */
export function foldTable(t: HTMLTableElement, zf: number, pin?: () => number[]): Fold | null {
  unfold();
  const host = t.closest<HTMLElement>('.writer-scroll'), rows = Array.from(t.rows), par = t.parentElement, flow = t.closest<HTMLElement>('.body-flow');
  if (!host || !flow || !par?.classList.contains('ed') || rows.length < 40 || t.closest('.mp-wrap.on')) return null;
  const hr = host.getBoundingClientRect(), tq = t.getBoundingClientRect();
  if (tq.height < hr.height * 2.5) return null;
  const n = rows.length, box = (r: Element) => r.getBoundingClientRect();
  let a = 0, b = n - 1;
  { let x = 0, y = n - 1; while (x < y) { const m = (x + y) >> 1; if (box(rows[m]).bottom > hr.top) y = m; else x = m + 1; } a = x; }
  { let x = a, y = n - 1; const lim = hr.bottom + hr.height * 1.2; while (x < y) { const m = (x + y + 1) >> 1; if (box(rows[m]).top < lim) x = m; else y = m - 1; } b = x; }
  // ô gộp dọc vắt qua chỗ gấp: lấy trọn cả nhóm hàng
  const spans: [number, number][] = [];
  t.querySelectorAll<HTMLTableCellElement>('[rowspan]').forEach((c) => { const r = c.parentElement as HTMLTableRowElement; if (c.rowSpan > 1 && r.closest('table') === t) spans.push([r.rowIndex, r.rowIndex + c.rowSpan - 1]); });
  for (let go = true; go;) { go = false; for (const [x, y] of spans) { if (x < a && y >= a) { a = x; go = true; } if (x <= b && y > b) { b = Math.min(n - 1, y); go = true; } } }
  if (n - (b - a + 1) < 30) return null;

  const ra = box(rows[a]), hTop = (ra.top - box(rows[0]).top) / zf, hBot = b < n - 1 ? (box(rows[n - 1]).bottom - box(rows[b]).bottom) / zf : 0;
  const ws = pin && !(t.style.tableLayout === 'fixed' && t.querySelector(':scope > colgroup')) ? pin() : null;
  const pq = box(par), pcs = getComputedStyle(par), pl = (parseFloat(pcs.paddingLeft) || 0) + (parseFloat(pcs.borderLeftWidth) || 0);

  /* dựng bảng đóng thế: cùng khung, cùng kiểu, chỉ các hàng a…b */
  const ed = par.cloneNode(false) as HTMLElement, c = t.cloneNode(false) as HTMLTableElement, twin = new Map<HTMLTableRowElement, HTMLTableRowElement>();
  ed.className = 'ed po-live'; ed.contentEditable = 'false'; ed.setAttribute('aria-hidden', 'true'); ed.removeAttribute('aria-label'); ed.removeAttribute('role'); ed.removeAttribute('id');
  const up = a > 0 ? gapRow() : null, dn = b < n - 1 ? gapRow() : null;
  const from = rows[a].parentElement, to = rows[b].parentElement, at = new Map(rows.map((r, i) => [r, i] as const));
  for (const k of Array.from(t.children)) {
    if (!/^T(BODY|HEAD|FOOT)$/.test(k.tagName)) { c.appendChild(k.cloneNode(true)); continue; }
    const g = k.cloneNode(false) as HTMLElement;
    for (const r of Array.from(k.children) as HTMLTableRowElement[]) {
      const i = at.get(r); if (i === undefined || i < a || i > b) continue;
      const q = r.cloneNode(true) as HTMLTableRowElement; twin.set(r, q); g.appendChild(q);
    }
    if (k === from && up) { up.style.height = hTop + 'px'; g.prepend(up); }
    if (k === to && dn) { dn.style.height = hBot + 'px'; g.appendChild(dn); }
    if (g.childNodes.length) c.appendChild(g);
  }
  c.querySelectorAll('[id]').forEach((e) => e.removeAttribute('id')); c.removeAttribute('id');
  if (ws) {
    const cg = document.createElement('colgroup'); ws.forEach((v) => { const x = document.createElement('col'); x.style.width = v + 'px'; cg.appendChild(x); });
    c.querySelector(':scope > colgroup')?.remove(); c.prepend(cg); c.style.tableLayout = 'fixed'; c.style.width = ws.reduce((x, y) => x + y, 0) + 'px';
  }
  ed.appendChild(c);
  const fq = box(flow), es = ed.style;
  es.position = 'absolute'; es.minHeight = '0'; es.margin = '0'; es.padding = '0'; es.border = '0'; es.pointerEvents = 'none'; es.width = par.clientWidth - (parseFloat(pcs.paddingLeft) || 0) - (parseFloat(pcs.paddingRight) || 0) + 'px';
  let x0 = (pq.left - fq.left) / zf + pl, y0 = (tq.top - fq.top) / zf; es.left = x0 + 'px'; es.top = y0 + 'px';
  flow.insertBefore(ed, flow.querySelector(':scope > .pg-ovl'));
  const row = twin.get(rows[a])!, q0 = box(row); // lề trên của bảng, viền hai đầu: đo rồi đặt trùng khít hàng thật
  x0 += (ra.left - q0.left) / zf; y0 += (ra.top - q0.top) / zf; es.left = x0 + 'px'; es.top = y0 + 'px';
  t.classList.add('po-drag');

  const live = Array.from(twin.values()), h0 = tq.height, w0 = tq.width, l0 = tq.left;
  /* chỗ sang trang trong các hàng còn lại: nhớ mép dưới, mỗi bước chỉnh lại độ cao cho phần sau nó đứng yên */
  type Brk = { el: HTMLElement; push: boolean; v: number; at: number };
  const edge = (e: HTMLElement, push: boolean) => { const q = box(e); return push ? q.top : q.bottom; };
  const brks: Brk[] = [];
  live.forEach((r) => {
    if (r.classList.contains('pg-gap')) brks.push({ el: r, push: false, v: parseFloat(r.style.height) || 0, at: box(r).bottom });
    else r.querySelectorAll<HTMLElement>('.pg-gap, [data-push]').forEach((e) => { const push = !e.classList.contains('pg-gap'), css = push ? e.style.marginTop : e.style.height; if (css) brks.push({ el: e, push, v: parseFloat(css) || 0, at: edge(e, push) }); });
  });
  brks.sort((x, y) => x.at - y.at);
  const groups: Brk[][] = [];
  for (const k of brks) { const g = groups[groups.length - 1]; if (g && k.at - g[0].at < 200 * zf) g.push(k); else groups.push([k]); }
  /* lớp phủ của bảng này quanh vùng đang xem: hàng tiêu đề lặp, dải che chỗ sang trang – làm trên bản sao, xong trả bản gốc */
  const ovl = Array.from(flow.querySelectorAll<HTMLElement>(':scope > .pg-ovl > *')).filter((e) => { if ((e as OvlEl).__t !== t) return false; const q = box(e); return q.bottom > hr.top - 200 && q.top < hr.bottom + hr.height; })
    .map((org) => {
      const el = org.cloneNode(true) as HTMLElement, head = el.tagName === 'TABLE';
      if (head) el.querySelectorAll<HTMLElement>('td, th, p').forEach((k) => { if (k.tagName !== 'P' || k.style.boxSizing === 'border-box') k.style.width = ''; });
      org.replaceWith(el);
      return { org, el, l: parseFloat(org.style.left) || 0, w: parseFloat(org.style.width) || 0, cols: head ? Array.from(el.querySelectorAll<HTMLElement>(':scope > colgroup > col')) : [] };
    });
  const px = (v: number) => Math.max(0, v).toFixed(2) + 'px';
  let dh = hBot, k0 = 1;

  const fold: Fold = {
    t: c,
    el<T extends Element>(e: T) {
      if ((e as Element) === t) return c as unknown as T;
      let r = e.closest('tr'); while (r && r.closest('table') !== t) r = r.parentElement?.closest('tr') ?? null;
      const q = r && twin.get(r); if (!q) return null;
      const path: number[] = []; for (let x: Element = e; x !== r; x = x.parentElement!) path.push(Array.prototype.indexOf.call(x.parentElement!.children, x));
      let x: Element | undefined = q; while (path.length && x) x = x.children[path.pop()!];
      return (x as T | undefined) ?? null;
    },
    sync(cols) {
      if (k0 === 1) for (const g of groups) {
        const d = g.map((k) => (edge(k.el, k.push) - k.at) / zf);
        g.forEach((k, i) => { if (Math.abs(d[i]) < 0.05) return; k.v = Math.max(0, k.v - d[i]); if (k.push) k.el.style.marginTop = k.v + 'px'; else k.el.style.height = px(k.v); });
      }
      const q = box(c);
      if (dn && k0 === 1) { const d = (q.height - h0) / zf; if (Math.abs(d) > 0.05) { dh = Math.max(0, dh - d); dn.style.height = px(dh); } }
      const dl = (q.left - l0) / zf, dw = (q.width - w0) / zf;
      for (const o of ovl) {
        o.el.style.left = o.l + dl + 'px'; o.el.style.width = o.w + dw + 'px';
        if (cols && o.cols.length === cols.length) o.cols.forEach((x, i) => { x.style.width = cols[i] + 'px'; });
      }
    },
    scale(k) { k0 = k; if (up) up.style.height = px(hTop * k); if (dn) dn.style.height = px(dh * k); },
    end() {
      LIVE.delete(t); ed.remove(); t.classList.remove('po-drag'); if (!t.classList.length) t.removeAttribute('class');
      ovl.forEach((o) => o.el.replaceWith(o.org));
    },
  };
  LIVE.set(t, fold);
  return fold;
}
/* Thả chuột: để nguyên hình đang thấy tới đúng lúc dàn trang (Writer.relayout gọi unfold). Mở ra sớm thì khung hình ở giữa vừa tốn một lần dàn cả
   bảng vừa hiện chỗ sang trang lệch. */
let late: Fold | null = null;
export const endLater = (f: Fold | null) => { unfold(); late = f; };
/** true: vừa có một bảng dài kéo xong, cả bảng sắp phải dàn lại */
export const unfold = (): boolean => { const f = late; late = null; f?.end(); return !!f; };
/** Gộp các bước chuột vào một lần mỗi khung hình; flush: làm ngay bước cuối (lúc thả chuột) */
export function perFrame<T>(run: (v: T) => void) {
  let raf = 0, last: T | undefined;
  const go = () => { raf = 0; const v = last; last = undefined; if (v !== undefined) run(v); };
  return { put: (v: T) => { last = v; if (!raf) raf = requestAnimationFrame(go); }, flush: () => { cancelAnimationFrame(raf); go(); } };
}
/** báo lớp đường lưới vẽ ngay trong khung hình này */
export const drawLines = (t: HTMLElement) => t.closest('.writer-scroll')?.dispatchEvent(new Event('po-live'));
