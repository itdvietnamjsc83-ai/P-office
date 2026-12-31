/* Kéo đường kẻ bảng dài (31/12/2026, W174). Bảng hơn trăm trang mà đổi bề rộng cột theo từng bước chuột thì mỗi bước trình duyệt dàn lại cả nghìn
   hàng (0,25 giây một bước): chữ và đường kẻ chạy sau con trỏ. Trong lúc kéo chỉ giữ các hàng quanh vùng đang xem, phần còn lại gấp vào hai hàng
   đệm cao đúng bằng nó, nên hàng đang thấy là hàng THẬT của bảng và chạy kịp từng khung hình. Chỗ sang trang đứng yên, hàng tiêu đề lặp lại đổi cột
   theo. Thả chuột: mở ra như cũ rồi mới dàn trang thật. Không ghi gì vào hàng, ô của tài liệu. */

type OvlEl = HTMLElement & { __t?: HTMLTableElement };
export type Fold = {
  /** gọi sau mỗi bước: giữ chỗ sang trang, chiều cao bảng, lớp phủ khớp với các cột mới (cols: bề rộng cột lưới, px tài liệu) */
  sync: (cols?: number[]) => void;
  /** phần bị gấp cao thấp theo tỉ lệ k (kéo góc bảng) */
  scale: (k: number) => void;
  end: () => void;
  /** đang ghim cột tạm: phải mở ra ngay, không để tới lúc dàn trang */
  pinned: boolean;
};
const gapRow = () => { const r = document.createElement('tr'); r.className = 'pg-gap pg-gap-tr'; r.contentEditable = 'false'; r.setAttribute('aria-hidden', 'true'); return r; };

/** null: bảng ngắn, kéo thẳng trên bảng như thường. pin: bảng tự co giãn cột thì ghim các cột đang thấy (bề rộng cột lưới), xong trả lại */
export function foldTable(t: HTMLTableElement, zf: number, pin?: () => number[]): Fold | null {
  unfold();
  const host = t.closest<HTMLElement>('.writer-scroll'), rows = Array.from(t.rows);
  if (!host || rows.length < 40 || t.parentElement?.closest('table') || t.closest('.mp-wrap.on')) return null;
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

  const hTop = (box(rows[a]).top - box(rows[0]).top) / zf, hBot = b < n - 1 ? (box(rows[n - 1]).bottom - box(rows[b]).bottom) / zf : 0;
  const live = rows.slice(a, b + 1), top0 = box(rows[a]).top, h0 = tq.height, w0 = tq.width, l0 = tq.left;
  /* chỗ sang trang trong các hàng còn lại: nhớ mép dưới, mỗi bước chỉnh lại độ cao cho phần sau nó đứng yên */
  type Brk = { el: HTMLElement; push: boolean; css: string; v: number; at: number };
  const at = (e: HTMLElement, push: boolean) => { const q = box(e); return push ? q.top : q.bottom; };
  const brks: Brk[] = [];
  live.forEach((r) => {
    if (r.classList.contains('pg-gap')) brks.push({ el: r, push: false, css: r.style.height, v: parseFloat(r.style.height) || 0, at: box(r).bottom });
    else r.querySelectorAll<HTMLElement>('.pg-gap, [data-push]').forEach((e) => { const push = !e.classList.contains('pg-gap'), css = push ? e.style.marginTop : e.style.height; if (css) brks.push({ el: e, push, css, v: parseFloat(css) || 0, at: at(e, push) }); });
  });
  brks.sort((x, y) => x.at - y.at);
  const groups: Brk[][] = [];
  for (const k of brks) { const g = groups[groups.length - 1]; if (g && k.at - g[0].at < 200 * zf) g.push(k); else groups.push([k]); }
  /* lớp phủ của bảng này quanh vùng đang xem: hàng tiêu đề lặp, dải che chỗ sang trang – làm trên bản sao, xong trả bản gốc */
  const ovl = Array.from(t.closest('.body-flow')?.querySelectorAll<HTMLElement>(':scope > .pg-ovl > *') ?? []).filter((e) => { if ((e as OvlEl).__t !== t) return false; const q = box(e); return q.bottom > hr.top - 200 && q.top < hr.bottom + hr.height; })
    .map((org) => {
      const el = org.cloneNode(true) as HTMLElement, head = el.tagName === 'TABLE';
      if (head) el.querySelectorAll<HTMLElement>('td, th, p').forEach((c) => { if (c.tagName !== 'P' || c.style.boxSizing === 'border-box') c.style.width = ''; });
      org.replaceWith(el);
      return { org, el, l: parseFloat(org.style.left) || 0, w: parseFloat(org.style.width) || 0, cols: head ? Array.from(el.querySelectorAll<HTMLElement>(':scope > colgroup > col')) : [] };
    });

  let unpin = () => {}, pinned = false;
  if (pin && !(t.style.tableLayout === 'fixed' && t.querySelector(':scope > colgroup'))) {
    const ws = pin(), old = t.querySelector(':scope > colgroup'), tl = t.style.tableLayout, w = t.style.width, cg = document.createElement('colgroup');
    ws.forEach((v) => { const c = document.createElement('col'); c.style.width = v + 'px'; cg.appendChild(c); });
    if (old) old.replaceWith(cg); else t.prepend(cg);
    t.style.tableLayout = 'fixed'; t.style.width = ws.reduce((x, y) => x + y, 0) + 'px';
    pinned = true; unpin = () => { if (old) cg.replaceWith(old); else cg.remove(); t.style.tableLayout = tl; t.style.width = w; };
  }
  /* gấp bằng luật CSS theo số thứ tự hàng: không đụng vào từng hàng */
  const css: string[] = [], K = '.ed table.po-drag > ', up = a > 0 ? gapRow() : null, dn = b < n - 1 ? gapRow() : null;
  if (up) { up.style.height = hTop + 'px'; rows[a].before(up); }
  if (dn) { dn.style.height = hBot + 'px'; rows[b].after(dn); }
  const nth = new Map<string, number>();
  for (const s of Array.from(t.children)) {
    const tag = s.tagName.toLowerCase(); if (!/^t(body|head|foot)$/.test(tag)) continue;
    const k = (nth.get(tag) ?? 0) + 1; nth.set(tag, k);
    const ch = Array.from(s.children), i = up ? ch.indexOf(up) : -1, j = dn ? ch.indexOf(dn) : -1, sel = `${K}${tag}:nth-of-type(${k}) > tr`, first = rows.indexOf(ch.find((x) => x !== up && x !== dn) as HTMLTableRowElement);
    if (i > 0) css.push(`${sel}:nth-child(-n+${i})`); if (j >= 0) css.push(`${sel}:nth-child(n+${j + 2})`);
    if (i < 0 && j < 0 && first >= 0 && (first < a || first > b)) css.push(sel);
  }
  const st = document.createElement('style'); st.textContent = css.length ? css.join(',') + '{display:none!important}' : ''; document.head.appendChild(st);
  t.classList.add('po-drag');
  const px = (v: number) => Math.max(0, v).toFixed(2) + 'px';
  let uh = hTop, dh = hBot, k0 = 1;
  if (up) { const d = (box(rows[a]).top - top0) / zf; if (Math.abs(d) > 0.05) { uh -= d; up.style.height = px(uh); } }
  if (dn) { const d = (box(t).height - h0) / zf; if (Math.abs(d) > 0.05) { dh -= d; dn.style.height = px(dh); } }

  return {
    pinned,
    sync(cols) {
      if (k0 === 1) for (const g of groups) {
        const d = g.map((k) => (at(k.el, k.push) - k.at) / zf);
        g.forEach((k, i) => { if (Math.abs(d[i]) < 0.05) return; k.v = Math.max(0, k.v - d[i]); if (k.push) k.el.style.marginTop = k.v + 'px'; else k.el.style.height = px(k.v); });
      }
      const q = box(t);
      if (dn && k0 === 1) { const d = (q.height - h0) / zf; if (Math.abs(d) > 0.05) { dh = Math.max(0, dh - d); dn.style.height = px(dh); } }
      const dl = (q.left - l0) / zf, dw = (q.width - w0) / zf;
      for (const o of ovl) {
        o.el.style.left = o.l + dl + 'px'; o.el.style.width = o.w + dw + 'px';
        if (cols && o.cols.length === cols.length) o.cols.forEach((c, i) => { c.style.width = cols[i] + 'px'; });
      }
    },
    scale(k) { k0 = k; if (up) up.style.height = px(uh * k); if (dn) dn.style.height = px(dh * k); },
    end() {
      st.remove(); up?.remove(); dn?.remove(); t.classList.remove('po-drag'); if (!t.classList.length) t.removeAttribute('class');
      brks.forEach((k) => { if (k.push) k.el.style.marginTop = k.css; else k.el.style.height = k.css; });
      ovl.forEach((o) => o.el.replaceWith(o.org));
      unpin();
    },
  };
}
/* Thả chuột: để nguyên hình đang thấy tới đúng lúc dàn trang (Writer.relayout gọi unfold). Mở ra sớm thì khung hình ở giữa vừa tốn một lần dàn cả
   bảng vừa hiện chỗ sang trang lệch. */
let late: Fold | null = null;
export const endLater = (f: Fold | null) => { unfold(); if (!f || f.pinned) f?.end(); else late = f; };
export const unfold = () => { const f = late; late = null; f?.end(); };
/** Gộp các bước chuột vào một lần mỗi khung hình; flush: làm ngay bước cuối (lúc thả chuột) */
export function perFrame<T>(run: (v: T) => void) {
  let raf = 0, last: T | undefined;
  const go = () => { raf = 0; const v = last; last = undefined; if (v !== undefined) run(v); };
  return { put: (v: T) => { last = v; if (!raf) raf = requestAnimationFrame(go); }, flush: () => { cancelAnimationFrame(raf); go(); } };
}
/** báo lớp đường lưới vẽ ngay trong khung hình này */
export const drawLines = (t: HTMLElement) => t.closest('.writer-scroll')?.dispatchEvent(new Event('po-live'));
