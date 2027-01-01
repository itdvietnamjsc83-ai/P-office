/* Biểu đồ và ảnh qua bộ nhớ tạm giữa Writer, Sheet, Slide: trong P.Office thành biểu đồ sửa được (bản sao mang theo số liệu),
   phần mềm khác (Word, Excel, thư điện tử) nhận ảnh PNG kèm theo. */
import { CHART_TYPES, chartSvg, decodeSpec, encodeSpec, type ChartSpec } from '../apps/writer/chart';

const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export async function svgPng(svg: string, w: number, h: number): Promise<string> {
  const doc = /\sxmlns=/.test(svg.slice(0, 400)) ? svg : svg.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
  const im = new Image(); im.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(doc);
  try {
    await im.decode(); const cv = document.createElement('canvas'); cv.width = Math.round(w * 2); cv.height = Math.round(h * 2);
    const g = cv.getContext('2d')!; g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height); g.drawImage(im, 0, 0, cv.width, cv.height); return cv.toDataURL('image/png');
  } catch { return im.src; }
}
/** Ảnh PNG của biểu đồ trong Writer, vẽ trước lúc đang bôi đen vì lệnh chép không chờ được; chưa kịp thì dùng ảnh vector */
const pngs = new Map<string, string>();
const keyOf = (el: Element) => el.getAttribute('data-chart') ?? '';
export function warmCharts(els: Element[]) {
  for (const el of els) {
    const k = keyOf(el), svg = el.querySelector('svg'); if (!k || !svg || pngs.has(k)) continue;
    if (pngs.size > 60) pngs.clear(); pngs.set(k, '');
    void svgPng(new XMLSerializer().serializeToString(svg), +(svg.getAttribute('width') ?? 0) || 480, +(svg.getAttribute('height') ?? 0) || 280).then((p) => pngs.set(k, p));
  }
}
/** thẻ biểu đồ của Writer → ảnh kèm số liệu cho phần mềm khác */
export function chartImg(el: Element): HTMLImageElement | null {
  const k = keyOf(el), s = decodeSpec(k), svg = el.querySelector('svg'); if (!s || !svg) return null;
  const im = document.createElement('img'); im.setAttribute('data-po-chart', k); im.alt = s.title || 'Biểu đồ';
  im.width = +(svg.getAttribute('width') ?? 0) || s.w; im.height = +(svg.getAttribute('height') ?? 0) || s.h;
  im.src = pngs.get(k) || 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(new XMLSerializer().serializeToString(svg));
  return im;
}
export const wrapClip = (body: string) => `<html><body><!--StartFragment-->${body}<!--EndFragment--></body></html>`;
export async function chartClip(spec: ChartSpec, theme: string[]): Promise<string> {
  return `<p><img data-po-chart="${encodeSpec(spec)}" alt="${esc(spec.title || 'Biểu đồ')}" width="${Math.round(spec.w)}" height="${Math.round(spec.h)}" src="${await svgPng(chartSvg(spec, theme), spec.w, spec.h)}"></p>`;
}
export const imgClip = (src: string, w: number, h: number, alt = '') => `<p><img src="${esc(src)}" alt="${esc(alt)}" width="${Math.round(w)}" height="${Math.round(h)}"></p>`;
/** số liệu biểu đồ kèm trong thẻ dán; bộ nhớ tạm có thể do trang web ghi nên kiểm từng phần */
export function specOf(el: Element): ChartSpec | null {
  const d = el.getAttribute('data-po-chart') ?? el.getAttribute('data-chart'), s = d ? decodeSpec(d) : null;
  if (!s || !CHART_TYPES.some((t) => t.id === s.type) || !Array.isArray(s.cats) || !Array.isArray(s.series)) return null;
  const clean = (x: unknown): unknown => (typeof x === 'string' ? (/[<>"']/.test(x) ? undefined : x) : Array.isArray(x) ? x.map((y) => clean(y) ?? null) : x && typeof x === 'object' ? Object.fromEntries(Object.entries(x).map(([k, v]) => [k, clean(v)])) : x);
  const num = (v: unknown, lo: number, hi: number, df: number) => (typeof v === 'number' && isFinite(v) ? Math.min(hi, Math.max(lo, v)) : df);
  return {
    ...s, title: String(s.title ?? ''), cats: s.cats.map(String), w: num(s.w, 80, 3000, 480), h: num(s.h, 60, 3000, 280),
    series: s.series.map((r) => ({ name: String(r?.name ?? ''), values: Array.isArray(r?.values) ? r.values.map((v) => num(v, -1e300, 1e300, 0)) : [], ...(Array.isArray(r?.gaps) ? { gaps: r.gaps.map(Number) } : {}) })),
    fx: s.fx ? (clean(s.fx) as ChartSpec['fx']) : undefined,
  };
}
