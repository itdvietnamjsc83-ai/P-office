/* Lưới nhiều trang bằng bản sao (WebKit – Mac): tài liệu thật ẩn (.mp-wrap.mirrored), màn hình hiện các ô trang chép từ nó.
   Hai việc phải làm trên ô trang chứ không làm trên tài liệu ẩn:
   - tô kết quả tìm: WebKit dàn lại cả tài liệu cho TỪNG chỗ tô nằm trong phần ẩn (tài liệu 150 trang: 0,15 giây mỗi chỗ, gõ một chữ vào
     ô tìm là treo nhiều phút), mà tô ở đó cũng không ai thấy; tô lên chữ của ô trang bằng ::highlight cũng chậm như vậy nên vẽ thành lớp màu;
   - cuộn tới một phần tử (kết quả tìm, đề mục, dấu trang…): vị trí trong tài liệu ẩn không phải vị trí của trang trên lưới. */

export type MirCell = HTMLDivElement & { __fill?: () => void; __k?: number; /** mép trên của trang trong tài liệu (px) */ __top?: number; /** mép trái của trang trong khung tài liệu (trang dọc nằm giữa khung rộng bằng trang ngang) */ __left?: number; /** phần tử gốc → bản chép trong ô */ __map?: Map<Node, Node> };
type Key = 'find-all' | 'find-cur';
type Reg = { set: (k: string, h: unknown) => void; delete: (k: string) => void };
type HlCtor = new (...r: Range[]) => unknown;

const marks: Record<Key, Range[]> = { 'find-all': [], 'find-cur': [] };
const hiddenWrap = (n: Node | null | undefined) => ((n?.nodeType === 1 ? (n as Element) : n?.parentElement)?.closest<HTMLElement>('.mp-wrap.mirrored')) ?? null;
const mirrorOf = (wrap: Element | null) => wrap?.parentElement?.querySelector<HTMLElement>(':scope > .mp-mirror') ?? null;

/** nút tương ứng trong ô trang; null: nút không nằm trong phần được chép */
function inCell(map: Map<Node, Node>, n: Node): Node | null {
  const path: number[] = [];
  let x: Node | null = n;
  while (x && !map.has(x)) { let i = 0; for (let p = x.previousSibling; p; p = p.previousSibling) i++; path.push(i); x = x.parentNode; if (x === document.body) return null; }
  let c: Node | null | undefined = x && map.get(x);
  while (c && path.length) c = c.childNodes[path.pop()!];
  return c && c.nodeType === n.nodeType && c.nodeValue === n.nodeValue ? c : null;
}
/** Vẽ các chỗ tô thành lớp màu trên từng ô trang (đọc hết vị trí rồi mới ghi, mỗi ô một lần) */
function paintCells(mir: HTMLElement) {
  const todo: { c: MirCell; html: string }[] = [];
  for (const c of Array.from(mir.children) as MirCell[]) {
    const m = c.__map; if (!m || !c.firstChild) continue;
    let html = ''; const b = c.getBoundingClientRect(), z = b.width / (c.offsetWidth || 1) || 1;
    for (const key of Object.keys(marks) as Key[]) for (const r of marks[key]) {
      let a: Node | null = r.startContainer; while (a && !m.has(a)) a = a.parentNode; // phần lớn kết quả nằm ngoài trang này
      if (!a) continue;
      const s = inCell(m, r.startContainer), e = r.endContainer === r.startContainer ? s : inCell(m, r.endContainer);
      if (!s || !e) continue;
      const q = document.createRange();
      try { q.setStart(s, r.startOffset); q.setEnd(e, r.endOffset); } catch { continue; } // chữ vừa đổi, ô sắp dựng lại
      for (const x of Array.from(q.getClientRects())) if (x.width > 0.5 && x.bottom > b.top && x.top < b.bottom) html += `<i class="${key}" style="left:${(x.left - b.left) / z}px;top:${(x.top - b.top) / z}px;width:${x.width / z}px;height:${x.height / z}px"></i>`;
    }
    todo.push({ c, html });
  }
  for (const { c, html } of todo) {
    let l = c.querySelector<HTMLElement>(':scope > .mp-marks');
    if (!html) { l?.remove(); continue; }
    if (!l) { l = document.createElement('div'); l.className = 'mp-marks'; l.setAttribute('aria-hidden', 'true'); c.appendChild(l); }
    l.innerHTML = html;
  }
}
/** Tô lại các kết quả tìm đúng nơi đang thấy: tài liệu, hoặc các ô trang của lưới bản sao */
export function repaintMarks(only?: Key) {
  const src = marks['find-all'][0] ?? marks['find-cur'][0], wrap = hiddenWrap(src?.startContainer), mir = mirrorOf(wrap);
  if (wrap) { liftMarks(); if (mir) paintCells(mir); return; }
  if (!src) document.querySelectorAll('.mp-marks').forEach((x) => x.remove());
  const reg = (CSS as unknown as { highlights?: Reg }).highlights, Ctor = (window as unknown as { Highlight?: HlCtor }).Highlight;
  if (!reg || !Ctor) return;
  for (const key of only ? [only] : (Object.keys(marks) as Key[])) { const rs = marks[key]; if (rs.length) reg.set(key, new Ctor(...rs)); else reg.delete(key); }
}
export function markRanges(key: Key, ranges: Range[]) { marks[key] = ranges; repaintMarks(key); }
export const hasMarks = () => marks['find-all'].length + marks['find-cur'].length > 0;
/** gỡ phần tô khỏi tài liệu trước khi tài liệu bị ẩn (danh sách kết quả vẫn giữ, repaintMarks tô lại) */
export function liftMarks() { const reg = (CSS as unknown as { highlights?: Reg }).highlights; reg?.delete('find-all'); reg?.delete('find-cur'); }

/** Cuộn tới phần tử của tài liệu, cả khi đang xem lưới bản sao */
export function reveal(el: Element | null | undefined, o: ScrollIntoViewOptions = {}) {
  if (!el) return;
  const wrap = hiddenWrap(el), mir = mirrorOf(wrap), sc = mir?.closest<HTMLElement>('.writer-scroll');
  if (!wrap || !mir || !sc) { el.scrollIntoView(o); return; }
  const cover = el.closest('.page.cover'), box = cover ?? wrap.querySelector<HTMLElement>(':scope > .body-sec'); if (!box) return;
  const b = box.getBoundingClientRect(), z = b.width / ((box as HTMLElement).offsetWidth || 1) || 1, r = el.getBoundingClientRect();
  const y = (r.top - b.top) / z;
  const cells = Array.from(mir.children) as MirCell[];
  const cell = cover ? cells.find((c) => c.__k === -1) : cells.filter((c) => (c.__k ?? -1) >= 0 && (c.__top ?? 0) <= y + 1).pop() ?? cells[0];
  if (!cell) return;
  const c = cell.getBoundingClientRect(), v = sc.getBoundingClientRect(), t = c.top + (y - (cover ? 0 : cell.__top ?? 0)) * z, h = Math.min(r.height, v.height);
  if (o.block === 'nearest' && t >= v.top && t + h <= v.bottom) return;
  const to = sc.scrollTop + t - v.top - (o.block === 'start' ? 8 : (v.height - h) / 2);
  sc.scrollTo({ top: to, left: c.left < v.left || c.right > v.right ? sc.scrollLeft + c.left + c.width / 2 - v.left - v.width / 2 : sc.scrollLeft, behavior: o.behavior });
}
