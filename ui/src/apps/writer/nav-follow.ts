/* Ngăn Dẫn hướng chạy theo trang đang xem như Word: cuộn tới đâu thì đề mục (hoặc trang thu nhỏ) ở đó được tô, danh sách tự trượt theo. */

type Cell = HTMLElement & { __k: number; __top?: number };
/** Safari xem nhiều trang: màn hình là lưới bản sao từng trang, tài liệu thật ẩn phía sau nên tọa độ của nó không phải chỗ đang thấy. Đổi phần nhìn thấy của
 *  từng ô về tọa độ tài liệu thật rồi mới hỏi đề mục. null = không ở cách xem này */
function inCopies(sc: HTMLElement, v: DOMRect, hs: ArrayLike<HTMLElement>): number | null {
  const wrap = sc.querySelector('.mp-wrap.mirrored'), sec = wrap?.querySelector<HTMLElement>('.body-sec'); if (!wrap || !sec) return null;
  const s = sec.getBoundingClientRect(), z = s.width / (sec.offsetWidth || 1) || 1, seen: [number, number][] = [];
  for (const c of Array.from(sc.querySelectorAll<Cell>('.mp-cell'))) {
    if (c.__top === undefined) continue; const r = c.getBoundingClientRect(), a = Math.max(r.top, v.top), b = Math.min(r.bottom, v.bottom);
    if (b - a > 4 && r.right > v.left && r.left < v.right) { const zc = r.width / (c.offsetWidth || 1) || 1; seen.push([c.__top + (a - r.top) / zc, c.__top + (b - r.top) / zc]); }
  }
  if (!seen.length) return null;
  const end = sc.scrollHeight > sc.clientHeight + 4 && sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4; let above = -1, hit = -1;
  for (let i = 0; i < hs.length; i++) {
    const r = hs[i].getBoundingClientRect(); if (!r.height) continue; const t = (r.top - s.top) / z, b = (r.bottom - s.top) / z;
    if (b <= seen[0][0]) { above = i; continue; }
    if (seen.some(([x, y]) => b > x && t < y - 4)) { hit = i; if (!end) break; }
  }
  return hit >= 0 ? hit : above;
}
/** thứ tự đề mục đang ở đầu vùng xem; -1 = chưa tới đề mục nào. multi: đang xem nhiều trang cạnh nhau */
export function headInView(sc: HTMLElement, hs: ArrayLike<HTMLElement>, multi: boolean): number {
  const v = sc.getBoundingClientRect(), n = hs.length;
  const k = inCopies(sc, v, hs); if (k !== null) return k;
  // các trang nằm cạnh nhau: đề mục đầu tiên (theo thứ tự tài liệu) nhìn thấy; đã cuộn hết tài liệu: đề mục cuối cùng nhìn thấy
  const end = sc.scrollHeight > sc.clientHeight + 4 && sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4;
  if (multi || end) {
    let above = -1, seen = -1;
    for (let i = 0; i < n; i++) {
      const r = hs[i].getBoundingClientRect(); if (!r.height) continue;
      if (r.bottom <= v.top) above = i;
      else if (r.top < v.bottom - 4) { seen = i; if (!end) break; }
    }
    return seen >= 0 ? seen : above;
  }
  const line = v.top + Math.min(64, v.height * 0.2);
  let lo = 0, hi = n - 1, at = -1;
  while (lo <= hi) {
    const m = (lo + hi) >> 1; let k = m, r = hs[k].getBoundingClientRect();
    while (!r.height && k > lo) r = hs[--k].getBoundingClientRect(); // đề mục ẩn đo ra 0: hỏi đề mục đứng trước
    if (!r.height) { lo = m + 1; continue; }
    if (r.top <= line) { at = k; lo = m + 1; } else hi = k - 1;
  }
  return at;
}

/** trang chiếm nhiều chỗ nhất trong vùng xem (tính cả trang bìa) */
export function pageInView(sc: HTMLElement, doc: HTMLElement): number {
  const v = sc.getBoundingClientRect(); let best = 0, area = 0;
  const pages = sc.querySelectorAll<HTMLElement>('.mp-cell'); // Safari xem nhiều trang: hỏi các ô bản sao
  (pages.length ? pages : doc.querySelectorAll<HTMLElement>('.page.cover, .body-sec > .sheet')).forEach((p, k) => {
    const r = p.getBoundingClientRect(), a = Math.max(0, Math.min(r.right, v.right) - Math.max(r.left, v.left)) * Math.max(0, Math.min(r.bottom, v.bottom) - Math.max(r.top, v.top));
    if (a > area * 1.02) { area = a; best = k; }
  });
  return best;
}

/** tô dòng của đề mục thứ cur; đề mục đang nằm trong nhánh thu gọn thì tô dòng cha còn hiện. Danh sách chỉ trượt khi dòng được tô đổi */
export function markNav(list: HTMLElement | null | undefined, cur: number) {
  if (!list) return;
  let row: HTMLElement | null = null; const old = list.querySelector<HTMLElement>('button.cur');
  for (const b of Array.from(list.children) as HTMLElement[]) { if (+(b.dataset.i ?? NaN) <= cur) row = b; else break; }
  if (row === old) return;
  old?.classList.remove('cur'); old?.removeAttribute('aria-current');
  if (!row) return;
  row.classList.add('cur'); row.setAttribute('aria-current', 'location');
  let box: HTMLElement | null = list; while (box && !(box.scrollHeight > box.clientHeight + 1 && /auto|scroll/.test(getComputedStyle(box).overflowY))) box = box.parentElement;
  if (!box || !box.closest('.nav-pane')) return;
  const b = box.getBoundingClientRect(), r = row.getBoundingClientRect(), pad = Math.min(48, b.height / 4);
  if (r.top < b.top + pad) box.scrollTop -= b.top + pad - r.top; else if (r.bottom > b.bottom - pad) box.scrollTop += r.bottom - (b.bottom - pad);
}
