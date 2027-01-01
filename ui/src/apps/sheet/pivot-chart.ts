/* PivotChart: biểu đồ đi theo một PivotTable, có nút trường (bộ lọc ở trên, trường hàng dưới bên trái, trường cột dưới bên phải).
   Vẽ thành một SVG duy nhất nên trên trang tính, bản xem trước và bản in giống hệt nhau. */
import { chartSvg, type ChartSpec } from '../writer/chart';
import type { ChartRefs } from '../ooxml/chart-xml';
import { textWidth } from './fit';
import { colName } from '../formula';
import type { SChart, SheetData } from './model';
import { renderPivot, type Pivot } from './pivot';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const qName = (n: string) => (/^[A-Za-z_][\w]*$/.test(n) && !/^([A-Za-z]{1,3}\d+|[Rr]\d*([Cc]\d*)?|[Cc]\d*)$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
const H = 22, BAND = 28;
export const pivotOf = (book: SheetData[], c: SChart): Pivot | undefined => {
  if (!c.pivot) return undefined;
  for (const S of book) { const p = S.pivots?.find((q) => q.name === c.pivot); if (p) return p; }
  return undefined;
};
/** hình của một biểu đồ thường hoặc PivotChart; spec = số liệu đã lấy theo ô nguồn */
export function sheetChartSvg(book: SheetData[], c: SChart, spec: ChartSpec): string {
  const p = pivotOf(book, c);
  if (!p) return chartSvg(spec);
  const { w, h } = spec, out: string[] = [];
  const show = !c.noBtn, top = show && p.filters.length ? BAND : 0, bot = show && (p.rows.length || p.cols.length) ? BAND : 0;
  const chip = (f: string, area: 'rows' | 'cols' | 'filters', x: number, y: number, max: number, right = false) => {
    const wOf = (s: string) => textWidth(s, { font: 'Arial', size: 9 });
    let t = f; while (t.length > 2 && wOf(t) > max - 26) t = t.slice(0, -2) + '…';
    const cw = Math.min(max, Math.ceil(wOf(t)) + 26), x0 = right ? x - cw : x, on = !!p.hide?.[f]?.length;
    out.push(`<g data-pf="${esc(f)}" data-pa="${area}" style="cursor:pointer"><rect x="${x0 + 0.5}" y="${y + 0.5}" width="${cw - 1}" height="${H - 1}" rx="3" fill="${on ? '#dbeafe' : '#f1f5f9'}" stroke="#94a3b8"/><text x="${x0 + 8}" y="${y + 15}" font-size="12" fill="#000">${esc(t)}</text><path d="M${x0 + cw - 15} ${y + 9}h8l-4 5z" fill="#000"/></g>`);
    return cw;
  };
  if (show) {
    let x = 6;
    p.filters.forEach((q) => { x += chip(q.f, 'filters', x, 4, Math.max(50, (w - 12) / p.filters.length - 4)) + 4; });
    const max = Math.max(50, (w - 16) / Math.max(1, p.rows.length + p.cols.length) - 4);
    x = 6; p.rows.forEach((q) => { x += chip(q.f, 'rows', x, h - H - 4, max) + 4; });
    x = w - 6; [...p.cols].reverse().forEach((q) => { x -= chip(q.f, 'cols', x, h - H - 4, max, true) + 4; });
  }
  const ih = Math.max(40, h - top - bot), none = p.vals.length ? 'PivotTable không còn mục nào để vẽ' : 'Chọn trường trong danh sách Trường PivotTable để dựng biểu đồ';
  const body = spec.series.length && spec.cats.length ? chartSvg({ ...spec, h: ih, fx: { ...spec.fx, bg: 'none', frame: undefined } }).replace('<svg ', `<svg y="${top}" `)
    : `<text x="${w / 2}" y="${h / 2}" text-anchor="middle" font-size="12" fill="#000">${esc(none)}</text>`;
  const bg = spec.fx?.bg && spec.fx.bg !== 'none' ? spec.fx.bg : '#fff';
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" font-family="Arial, sans-serif" class="pv-chart"><rect width="${w}" height="${h}" fill="${bg}"/>${spec.fx?.frame ? `<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" rx="${spec.fx.frame === 'round' ? 8 : 0}" fill="none" stroke="#D9D9D9"/>` : ''}${body}${out.join('')}</svg>`;
}
/** Vùng ô của báo cáo ứng với các chuỗi, để Excel nối biểu đồ với PivotTable; báo cáo nhiều cấp thì không có */
export function pivotChartRefs(book: SheetData[], c: SChart): { source: string; refs?: ChartRefs } | null {
  const si = book.findIndex((S) => S.pivots?.some((q) => q.name === c.pivot));
  if (si < 0) return null;
  const p = book[si].pivots!.find((q) => q.name === c.pivot)!, a = renderPivot(p).chart?.at, S = qName(book[si].name);
  const A = (r: number, k: number) => `$${colName(k)}$${r + 1}`, V = (k: number) => `${S}!${A(a!.r0, k)}:${A(a!.r1, k)}`;
  return { source: `${book[si].name}!${p.name}`, refs: a ? { cat: V(a.cat), ser: a.cols.map((k) => ({ name: `${S}!${A(a.head, k)}`, vals: V(k) })) } : undefined };
}
