/* =====================================================================
   Trang in của P.Office Slide: toàn trang, trang ghi chú, tài liệu phát
   tay (1/2/3/4/6/9 trang chiếu một tờ) và dàn ý. Mỗi trang chiếu được
   dựng tĩnh từ SlideView (đúng như trên màn hình) rồi thu theo tỷ lệ.
   ===================================================================== */
import { renderToStaticMarkup } from 'react-dom/server';
import { SlideView, sizeOf, type Deck } from './SlideView';
import type { SlideT } from './model';
import { PX_PER_MM } from '../../shell/print';

export type SlidePrintLayout = 'full' | 'notes' | 'outline' | 'h1' | 'h2' | 'h3' | 'h4' | 'h6' | 'h9';
export const SLIDE_PRINT_LAYOUTS: { id: SlidePrintLayout; name: string }[] = [
  { id: 'full', name: 'Trang chiếu toàn trang' },
  { id: 'notes', name: 'Trang ghi chú' },
  { id: 'outline', name: 'Dàn ý' },
  { id: 'h1', name: 'Tài liệu phát tay: 1 trang/tờ' },
  { id: 'h2', name: 'Tài liệu phát tay: 2 trang/tờ' },
  { id: 'h3', name: 'Tài liệu phát tay: 3 trang/tờ (có dòng kẻ)' },
  { id: 'h4', name: 'Tài liệu phát tay: 4 trang/tờ' },
  { id: 'h6', name: 'Tài liệu phát tay: 6 trang/tờ' },
  { id: 'h9', name: 'Tài liệu phát tay: 9 trang/tờ' },
];
export interface SlidePrintOpts { title: string; hidden?: boolean; frame?: boolean; date?: boolean; number?: boolean; paper?: [number, number] }

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const today = () => { const d = new Date(); return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`; };

/** HTML tĩnh của một trang chiếu, thu vừa ô w×h (mm) */
function slideBox(s: SlideT, deck: Deck, num: number, wMm: number, hMm: number, frame: boolean): string {
  const size = sizeOf(deck);
  const scale = Math.min((wMm * PX_PER_MM) / size.w, (hMm * PX_PER_MM) / size.h);
  const html = renderToStaticMarkup(<SlideView s={s} deck={deck} scale={scale} num={num} />);
  return `<div class="po-sl${frame ? ' frame' : ''}" style="width:${size.w * scale}px;height:${size.h * scale}px">${html}</div>`;
}

export function slidePrintPages(slides: SlideT[], deck: Deck, layout: SlidePrintLayout, o: SlidePrintOpts): { pages: string[]; pw: number; ph: number } {
  const list = slides.map((s, i) => ({ s, n: i + 1 })).filter((x) => o.hidden || !x.s.hidden);
  const size = sizeOf(deck);
  const [A4w, A4h] = o.paper ?? [210, 297];
  const landscape = layout === 'full' && size.w >= size.h;
  const pw = landscape ? A4h : A4w, ph = landscape ? A4w : A4h;
  const frame = !!o.frame;
  const hf = (page: number, total: number) => `<div class="po-sl-hf top"><span>${o.date === false ? '' : today()}</span><span>${esc(o.title)}</span></div><div class="po-sl-hf bottom"><span></span><span>${o.number === false ? '' : `${page}/${total}`}</span></div>`;
  const pages: string[] = [];
  const M = 12; // lề (mm)
  if (layout === 'full') {
    list.forEach((x) => { pages.push(`<div class="po-slide-page"><div class="po-sl-grid" style="left:${M}mm;top:${M}mm;right:${M}mm;bottom:${M}mm;place-items:center">${slideBox(x.s, deck, x.n, pw - 2 * M, ph - 2 * M, frame)}</div></div>`); });
    return { pages, pw, ph };
  }
  if (layout === 'notes') {
    list.forEach((x, k) => {
      const slW = 150, slH = (slW * size.h) / size.w;
      pages.push(`<div class="po-slide-page">${hf(k + 1, list.length)}<div class="po-sl-grid" style="left:${(pw - slW) / 2}mm;top:22mm;width:${slW}mm;height:${slH}mm;place-items:center">${slideBox(x.s, deck, x.n, slW, slH, true)}</div><div class="po-sl-notes" style="position:absolute;left:${(pw - 130) / 2}mm;top:${30 + slH}mm;width:130mm;bottom:20mm;overflow:hidden">${esc(x.s.notes || '')}</div></div>`);
    });
    return { pages, pw, ph };
  }
  if (layout === 'outline') {
    // dàn ý: tiêu đề + nội dung từng trang, tự chia theo số dòng ước lượng
    const items = list.map((x) => `<h2>${x.n}. ${esc(x.s.title || '(không tiêu đề)')}</h2>${[x.s.body, x.s.body2].filter(Boolean).map((b) => `<p>${esc(b)}</p>`).join('')}`);
    const linesOf = (x: { s: SlideT }) => 2 + ((x.s.body || '').split('\n').length + (x.s.body2 || '').split('\n').length);
    let cur: string[] = []; let acc = 0; const LIM = 42;
    list.forEach((x, i) => { const l = linesOf(x); if (cur.length && acc + l > LIM) { pages.push(cur.join('')); cur = []; acc = 0; } cur.push(items[i]); acc += l; });
    if (cur.length) pages.push(cur.join(''));
    return { pages: pages.map((p, k) => `<div class="po-slide-page">${hf(k + 1, pages.length)}<div class="po-sl-outline" style="position:absolute;left:${M + 8}mm;right:${M + 8}mm;top:18mm;bottom:18mm;overflow:hidden">${p}</div></div>`), pw, ph };
  }
  // tài liệu phát tay
  const spec: Record<string, { cols: number; rows: number; lines?: boolean }> = { h1: { cols: 1, rows: 1 }, h2: { cols: 1, rows: 2 }, h3: { cols: 1, rows: 3, lines: true }, h4: { cols: 2, rows: 2 }, h6: { cols: 2, rows: 3 }, h9: { cols: 3, rows: 3 } };
  const g = spec[layout] ?? spec.h6;
  const per = g.cols * g.rows;
  const areaW = pw - 2 * M, areaH = ph - 2 * 18; // chừa đầu/chân trang
  const gap = 6;
  const cellW = (areaW - gap * (g.cols - 1)) / g.cols, cellH = (areaH - gap * (g.rows - 1)) / g.rows;
  const slW = g.lines ? cellW * 0.55 : cellW;
  const total = Math.max(1, Math.ceil(list.length / per));
  for (let p = 0; p < total; p++) {
    const cells = list.slice(p * per, p * per + per).map((x) => `<div class="po-sl-cell">${slideBox(x.s, deck, x.n, slW, cellH, frame || g.rows > 1)}${g.lines ? '<div class="po-sl-lines"></div>' : ''}</div>`);
    pages.push(`<div class="po-slide-page">${hf(p + 1, total)}<div class="po-sl-grid" style="left:${M}mm;top:18mm;width:${areaW}mm;height:${areaH}mm;grid-template-columns:repeat(${g.cols},1fr);grid-template-rows:repeat(${g.rows},1fr);gap:${gap}mm">${cells.join('')}</div></div>`);
  }
  return { pages, pw, ph };
}
