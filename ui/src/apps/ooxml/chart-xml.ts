/* =====================================================================
   Biểu đồ DrawingML (c:chartSpace) dùng chung cho Sheet (XLSX), Slide (PPTX)
   và Writer (DOCX): ghi từ ChartSpec của P.Office và đọc ngược lại.
   refs: công thức vùng nguồn trên trang tính (Sheet) → ghi strRef/numRef
   kèm bộ đệm; không có refs → ghi strLit/numLit (dữ liệu nhúng).
   ===================================================================== */
import { at, atn, escT, kid, kids, parseXml } from '../writer/docx-common';
import type { ChartFx, ChartSpec, ChartText, ChartType, PieLabel } from '../writer/chart';
import { DEFAULT_THEME_COLORS, colorIn, loadTheme, type DCtx } from '../slide/dml';

export const CHART_CT = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
export const CHART_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
export const CHART_URI = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export const CHART_COLORS = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'];

/** Vùng nguồn của biểu đồ trên trang tính: công thức kiểu 'Trang'!$A$2:$A$7 */
export type ChartRefs = { cat?: string; ser: { name?: string; vals: string }[] };

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const hex = (c: string) => { const m = c.trim().match(/^#?([0-9a-f]{6})/i); if (m) return m[1].toUpperCase(); const m3 = c.trim().match(/^#([0-9a-f]{3})$/i); if (m3) return m3[1].split('').map((x) => x + x).join('').toUpperCase(); return undefined; };
const solid = (c: string | undefined) => { const h = c ? hex(c) : undefined; return h ? `<a:solidFill><a:srgbClr val="${h}"/></a:solidFill>` : '<a:noFill/>'; };

export function chartColor(spec: ChartSpec, i: number, accent: string) {
  return spec.palette === 'theme' ? [accent, '#3C81B5', '#0F766E', '#b45309', '#6a4ce2', '#ec4647'][i % 6]
    : spec.palette === 'mono' ? ['#1e3a5f', '#2f5f8f', '#4a83b8', '#79a8d6', '#a9c9ea', '#d3e4f5'][i % 6]
    : CHART_COLORS[i % CHART_COLORS.length];
}

/** XML phần biểu đồ (chartN.xml). accent: màu nhấn chủ đề cho bảng màu 'theme'. */
export function chartXml(spec: ChartSpec, accent: string, refs?: ChartRefs, /** PivotChart: [tệp.xlsx]Trang!PivotTable */ pivot?: string): string {
  const cats = spec.cats;
  const pie = spec.type === 'pie' || spec.type === 'donut';
  const lineLike = spec.type === 'line' || spec.type === 'scatter';
  const series = spec.series; // biểu đồ tròn chỉ vẽ chuỗi đầu nhưng tệp vẫn giữ đủ chuỗi (như Office), đổi lại kiểu cột không mất số liệu
  const col = (i: number) => chartColor(spec, i, accent);
  const strPts = (arr: string[]) => `<c:ptCount val="${arr.length}"/>${arr.map((v, i) => `<c:pt idx="${i}"><c:v>${escT(v)}</c:v></c:pt>`).join('')}`;
  const numPts = (arr: number[], gaps?: number[]) => `<c:formatCode>General</c:formatCode><c:ptCount val="${arr.length}"/>${arr.map((v, i) => gaps?.includes(i) ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`;
  const strData = (arr: string[], f?: string) => (f ? `<c:strRef><c:f>${escT(f)}</c:f><c:strCache>${strPts(arr)}</c:strCache></c:strRef>` : `<c:strLit>${strPts(arr)}</c:strLit>`);
  const numData = (arr: number[], f?: string, gaps?: number[]) => (f ? `<c:numRef><c:f>${escT(f)}</c:f><c:numCache>${numPts(arr, gaps)}</c:numCache></c:numRef>` : `<c:numLit>${numPts(arr, gaps)}</c:numLit>`);
  // biểu đồ tròn: nhãn mặc định của P.Office là phần trăm; tệp có nhãn riêng thì ghi đúng các phần của nó
  const pl = pie ? (spec.fx?.lbl ?? { pct: true, cat: false, val: false }) : { val: true, cat: false, pct: false };
  const on = (b?: boolean) => (spec.labels && b ? 1 : 0);
  const dLbls = `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${on(pl.val)}"/><c:showCatName val="${on(pl.cat)}"/><c:showSerName val="0"/><c:showPercent val="${on(pl.pct)}"/><c:showBubbleSize val="0"/></c:dLbls>`;
  const ser = (s: ChartSpec['series'][number], i: number) => {
    const rf = refs?.ser[i];
    const dPts = pie ? cats.map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr>${solid(col(k))}</c:spPr></c:dPt>`).join('') : '';
    const spPr = lineLike ? `<c:spPr><a:ln w="28575" cap="rnd">${solid(col(i))}<a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/></c:marker>` : `<c:spPr>${solid(col(i))}</c:spPr>`;
    const inv = spec.type === 'col' || spec.type === 'colStack' || spec.type === 'bar' ? '<c:invertIfNegative val="0"/>' : '';
    const catTag = spec.type === 'scatter' ? 'xVal' : 'cat', valTag = spec.type === 'scatter' ? 'yVal' : 'val';
    const catData = spec.type === 'scatter' ? numData(cats.map((c2) => +String(c2).replace(',', '.') || 0), refs?.cat) : strData(cats, refs?.cat);
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${strData([s.name], rf?.name)}</c:tx>${spPr}${inv}${dPts}<c:${catTag}>${catData}</c:${catTag}><c:${valTag}>${numData(s.values, rf?.vals, s.gaps)}</c:${valTag}>${lineLike ? '<c:smooth val="0"/>' : ''}</c:ser>`;
  };
  const sers = series.map(ser).join('');
  const axIds = '<c:axId val="111111111"/><c:axId val="222222222"/>';
  let plot = '';
  if (spec.type === 'col' || spec.type === 'colStack' || spec.type === 'bar') plot = `<c:barChart><c:barDir val="${spec.type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${spec.type === 'colStack' ? 'stacked' : 'clustered'}"/><c:varyColors val="0"/>${sers}${dLbls}<c:gapWidth val="150"/>${spec.type === 'colStack' ? '<c:overlap val="100"/>' : ''}${axIds}</c:barChart>`;
  else if (spec.type === 'line') plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}${dLbls}<c:marker val="1"/>${axIds}</c:lineChart>`;
  else if (spec.type === 'area') plot = `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}${dLbls}${axIds}</c:areaChart>`;
  else if (spec.type === 'scatter') plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers}${dLbls}${axIds}</c:scatterChart>`;
  else if (spec.type === 'pie') plot = `<c:pieChart><c:varyColors val="1"/>${sers}${dLbls}<c:firstSliceAng val="0"/></c:pieChart>`;
  else plot = `<c:doughnutChart><c:varyColors val="1"/>${sers}${dLbls}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`;
  const grid = spec.grid ? '<c:majorGridlines/>' : '';
  const axTitle = (t: string | undefined, rot: boolean) => (t ? `<c:title><c:tx><c:rich><a:bodyPr${rot ? ' rot="-5400000" vert="horz"' : ''}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="1"/></a:pPr><a:r><a:rPr lang="vi-VN" sz="1000" b="1"/><a:t>${escT(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : '');
  const yT = spec.fx?.yTitle, xT = spec.fx?.xTitle, barT = spec.type === 'bar';
  const valAx = (axId: string, crossId: string, pos: string, between: string) => `<c:valAx><c:axId val="${axId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${axId === '222222222' ? grid + axTitle(yT, pos === 'l') : axTitle(xT, false)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${crossId}"/><c:crosses val="autoZero"/><c:crossBetween val="${between}"/></c:valAx>`;
  const axes = pie ? '' : spec.type === 'scatter'
    ? valAx('111111111', '222222222', 'b', 'midCat') + valAx('222222222', '111111111', 'l', 'midCat')
    : `<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${barT ? 'l' : 'b'}"/>${axTitle(xT, barT)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` + valAx('222222222', '111111111', spec.type === 'bar' ? 'b' : 'l', 'between');
  const title = spec.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr><a:r><a:rPr lang="vi-VN" sz="1400" b="1"/><a:t>${escT(spec.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>` : '<c:autoTitleDeleted val="1"/>';
  const legend = spec.legend === 'none' ? '' : `<c:legend><c:legendPos val="${spec.legend === 'right' ? 'r' : spec.legend === 'top' ? 't' : 'b'}"/><c:overlay val="0"/></c:legend>`;
  return `${XML}<c:chartSpace xmlns:c="${CHART_URI}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:date1904 val="0"/><c:lang val="vi-VN"/><c:roundedCorners val="0"/>${pivot ? `<c:pivotSource><c:name>${escT(pivot)}</c:name><c:fmtId val="0"/></c:pivotSource>` : ''}<c:chart>${title}<c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1100"/></a:pPr><a:endParaRPr lang="vi-VN"/></a:p></c:txPr></c:chartSpace>`;
}

/** Đọc chartN.xml → ChartSpec (loại, tiêu đề, nhóm, chuỗi, chú giải, nhãn, lưới) và công thức vùng nguồn nếu có. */
/** theme: màu nhấn accent1..6 của chủ đề tệp (#RRGGBB) – chuỗi/điểm không ghi màu riêng lấy lần lượt các màu này như Office */
export function readChartX(xml: string, theme?: string[]): { spec: ChartSpec; refs?: ChartRefs } | null {
  try {
    const d = parseXml(xml).documentElement;
    const plot = d.getElementsByTagNameNS('*', 'plotArea')[0]; if (!plot) return null;
    const KINDS: [string, ChartType][] = [['barChart', 'col'], ['bar3DChart', 'col'], ['lineChart', 'line'], ['line3DChart', 'line'], ['pieChart', 'pie'], ['pie3DChart', 'pie'], ['doughnutChart', 'donut'], ['areaChart', 'area'], ['area3DChart', 'area'], ['scatterChart', 'scatter']];
    let el: Element | null = null, type: ChartType = 'col';
    for (const [tag, t] of KINDS) { const e = kid(plot, tag); if (e) { el = e; type = t; break; } }
    if (!el) return null;
    if (type === 'col') { if (at(kid(el, 'barDir'), 'val') === 'bar') type = 'bar'; else if (/stacked/.test(at(kid(el, 'grouping'), 'val') ?? '')) type = 'colStack'; }
    const pts = (e: Element | null): string[] => { if (!e) return []; const lst = e.getElementsByTagNameNS('*', 'pt'); const out: string[] = []; for (const p of Array.from(lst)) { const i = atn(p, 'idx') ?? out.length; out[i] = kid(p, 'v')?.textContent ?? ''; } return Array.from(out, (v) => v ?? ''); };
    const fOf = (e: Element | null) => e?.getElementsByTagNameNS('*', 'f')[0]?.textContent?.trim() || undefined;
    let cats: string[] = [];
    let catF: string | undefined;
    const refSer: ChartRefs['ser'] = [];
    const series = kids(el, 'ser').map((ser, i) => {
      const txEl = kid(ser, 'tx');
      const name = pts(txEl)[0] ?? txEl?.textContent?.trim() ?? `Chuỗi ${i + 1}`;
      const catEl = kid(ser, 'cat') ?? kid(ser, 'xVal');
      const c = pts(catEl); if (c.length > cats.length) { cats = c; catF = fOf(catEl); } else if (!catF && !cats.length) catF = fOf(catEl); // không có bộ đệm (openpyxl): vẫn giữ tham chiếu để lấy nhãn từ ô
      const valEl = kid(ser, 'val') ?? kid(ser, 'yVal');
      const vp = pts(valEl), values = vp.map((v) => +String(v).replace(',', '.') || 0), gaps = vp.flatMap((v, k) => (v === undefined || v === '' ? [k] : []));
      const vf = fOf(valEl); if (vf) refSer.push({ name: fOf(txEl), vals: vf });
      return { name, values, gaps, hasRef: !!vf };
    }).filter((s) => s.values.length || s.hasRef).map(({ name, values, gaps }) => ({ name, values, ...(gaps.length && gaps.length < values.length ? { gaps } : {}) }));
    if (!series.length) return null;
    if (!cats.length && !catF) cats = series[0].values.map((_, i) => String(i + 1));
    const chartEl = d.getElementsByTagNameNS('*', 'chart')[0];
    const title = Array.from(kid(chartEl, 'title')?.getElementsByTagNameNS('*', 't') ?? []).map((t) => t.textContent ?? '').join('');
    const legend = kid(chartEl, 'legend');
    const pos = at(kid(legend, 'legendPos'), 'val') ?? 'r'; // không ghi legendPos = bên phải (ECMA-376 mặc định)
    // không có c:title mà autoTitleDeleted ≠ 1 và chỉ một chuỗi: Office tự lấy tên chuỗi làm tiêu đề
    const autoTitle = !kid(chartEl, 'title') && at(kid(chartEl, 'autoTitleDeleted'), 'val') !== '1' && series.length === 1 && !/^Chuỗi \d+$/.test(series[0].name) ? series[0].name : '';
    const spec: ChartSpec = { type, title: title || autoTitle, cats, series, legend: !legend ? 'none' : pos === 'r' ? 'right' : pos === 't' ? 'top' : 'bottom', labels: ['showVal', ...(type === 'pie' || type === 'donut' ? ['showPercent', 'showCatName'] : [])].some((t) => Array.from(el!.getElementsByTagNameNS('*', t)).some((x) => at(x, 'val') === '1')), grid: !!plot.getElementsByTagNameNS('*', 'majorGridlines')[0], palette: 'default', w: 560, h: 320 };
    const fx = readFx(d, el, type, theme) ?? {};
    // c:varyColors vắng mặt = bật (Office): biểu đồ MỘT chuỗi cột/đường/vùng tô mỗi điểm một màu, chú giải liệt kê danh mục
    const varyEl = kid(el, 'varyColors');
    const vary = varyEl ? at(varyEl, 'val') !== '0' : true;
    const byPoint = type === 'pie' || type === 'donut' || (vary && series.length === 1 && (type === 'col' || type === 'bar' || type === 'line' || type === 'area'));
    if (theme?.length) {
      // màu chủ đề của tệp cho chuỗi/điểm không ghi màu riêng (bảng màu riêng của P.Office chỉ dùng cho biểu đồ tự tạo);
      // số điểm: danh mục/giá trị đã đọc, chưa có bộ đệm (openpyxl) thì đếm ô của vùng tham chiếu
      const n = byPoint ? Math.max(cats.length, series[0]?.values.length ?? 0, refCount(refSer[0]?.vals), refCount(catF)) : series.length;
      const key = byPoint ? 'ptColors' : 'colors';
      const own = fx[key] ?? [];
      fx[key] = Array.from({ length: Math.max(n, own.length) }, (_, i) => own[i] ?? theme[i % theme.length]);
    } else if (byPoint && !(type === 'pie' || type === 'donut') && !fx.ptColors) fx.ptColors = [];
    if (fx) spec.fx = fx;
    const refs = refSer.length === series.length ? { cat: catF, ser: refSer } : undefined;
    return { spec, refs };
  } catch { return null; }
}
/** Số ô của một vùng tham chiếu ('Trang'!$A$2:$A$13 → 12); không đọc được → 0 */
function refCount(f?: string): number {
  if (!f) return 0;
  const m = /\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(f.trim()); if (!m) return 0;
  const col = (s: string) => s.split('').reduce((a, ch) => a * 26 + (ch.charCodeAt(0) - 64), 0);
  if (!m[3]) return 1;
  return (Math.abs(+m[4] - +m[2]) + 1) * (Math.abs(col(m[3]) - col(m[1])) + 1);
}
/** Màu tô đặc (srgbClr) của spPr; noFill → 'none'. */
const fillOfSp = (sp: Element | null): string | undefined => {
  if (!sp) return undefined;
  if (kid(sp, 'noFill')) return 'none';
  const c = kid(kid(sp, 'solidFill'), 'srgbClr');
  return c ? '#' + (at(c, 'val') ?? '000000') : undefined;
};
const szOf = (txPr: Element | null) => { const r = txPr?.getElementsByTagNameNS('*', 'defRPr')[0]; const s = r ? atn(r, 'sz') : undefined; return s ? s / 100 : undefined; };
const clrOf = (txPr: Element | null) => { const r = txPr?.getElementsByTagNameNS('*', 'defRPr')[0]; const c = r ? kid(kid(r, 'solidFill'), 'srgbClr') : null; return c ? '#' + at(c, 'val') : undefined; };

/** Định dạng biểu đồ trong tệp Office: màu chuỗi/điểm, cột chồng ngang, trục giá trị ẩn, lỗ vành khuyên, nền, cỡ chữ, nhãn dữ liệu. */
function readFx(d: Element, el: Element, type: ChartType, theme?: string[]): ChartFx | undefined {
  const fx: ChartFx = {};
  const dc: DCtx = { theme: { ...loadTheme(null), colors: { ...DEFAULT_THEME_COLORS, ...Object.fromEntries((theme ?? []).map((c, i) => ['accent' + (i + 1), c.replace('#', '')])) } }, scale: 1 };
  const textOf = (txPr: Element | null): ChartText => {
    const r = txPr?.getElementsByTagNameNS('*', 'defRPr')[0], base = kid(d, 'txPr')?.getElementsByTagNameNS('*', 'defRPr')[0], t: ChartText = {};
    const sz = (r && atn(r, 'sz')) || (base && atn(base, 'sz')); if (sz) t.fs = (sz / 100) * (96 / 72);
    if (at(r ?? null, 'b') === '1') t.b = true;
    const c = r ? colorIn(kid(r, 'solidFill'), dc) : undefined; if (c) t.ink = c;
    const face = at(kid(r ?? null, 'latin'), 'typeface') ?? at(kid(base ?? null, 'latin'), 'typeface'); if (face && !face.startsWith('+')) t.font = face;
    return t;
  };
  const man = (e: Element | null) => { const m = kid(kid(e, 'layout'), 'manualLayout'); return m ? (k: string) => atn(kid(m, k), 'val') : undefined; };
  const ttl = kid(kid(d, 'chart'), 'title');
  if (ttl) {
    const rich = kid(kid(ttl, 'tx'), 'rich') ?? kid(ttl, 'txPr'), t = textOf(rich);
    // chữ tiêu đề đặt định dạng ngay ở đoạn chữ (a:rPr) thì theo đoạn chữ
    const rp = rich?.getElementsByTagNameNS('*', 'rPr')[0];
    if (rp) { const s = atn(rp, 'sz'); if (s) t.fs = (s / 100) * (96 / 72); const b = at(rp, 'b'); if (b != null) t.b = b === '1'; const c = colorIn(kid(rp, 'solidFill'), dc); if (c) t.ink = c; const f = at(kid(rp, 'latin'), 'typeface'); if (f && !f.startsWith('+')) t.font = f; }
    if (Object.keys(t).length) fx.tt = t;
  }
  const sers = kids(el, 'ser');
  const colors = sers.map((s) => { const f = fillOfSp(kid(s, 'spPr')); return f && f !== 'none' ? f : null; });
  if (colors.some(Boolean)) fx.colors = colors;
  if (type === 'pie' || type === 'donut') {
    const pts: (string | null)[] = [];
    for (const dp of kids(sers[0] ?? null, 'dPt')) { const i = atn(kid(dp, 'idx'), 'val') ?? pts.length; const f = fillOfSp(kid(dp, 'spPr')); pts[i] = f && f !== 'none' ? f : null; }
    if (pts.some(Boolean)) fx.ptColors = Array.from(pts, (x) => x ?? null);
    const hs = atn(kid(el, 'holeSize'), 'val'); if (type === 'donut') fx.hole = hs ?? 50;
    fx.noTotal = true;
    const v3 = kid(kid(d, 'chart'), 'view3D'); if (el.localName === 'pie3DChart') fx.tilt = atn(kid(v3, 'rotX'), 'val') || 30;
    const pm = man(el.parentElement); const box = pm ? ['x', 'y', 'w', 'h'].map(pm) : []; if (box.length && box.every((n) => n != null)) fx.plot = box as number[];
    const lbs = kid(sers[0] ?? null, 'dLbls') ?? kid(el, 'dLbls');
    if (lbs) {
      const flag = (t: string) => [lbs, ...kids(lbs, 'dLbl')].some((e) => at(kid(e, t), 'val') === '1');
      const lb: PieLabel = { ...textOf(kid(lbs, 'txPr')), cat: flag('showCatName'), val: flag('showVal'), pct: flag('showPercent') };
      if (lb.cat || lb.val || lb.pct) {
        const posL = at(kid(lbs, 'dLblPos'), 'val'); if (posL === 'outEnd') lb.out = true;
        const sep = kid(lbs, 'separator')?.textContent; if (sep) lb.sep = sep;
        const nf = kid(lbs, 'numFmt'); const code = nf && at(nf, 'sourceLinked') !== '1' ? at(nf, 'formatCode') : kid(sers[0] ?? null, 'val')?.getElementsByTagNameNS('*', 'formatCode')[0]?.textContent; if (code && code !== 'General') lb.fmt = code;
        const sp = kid(lbs, 'spPr'), bg = colorIn(kid(sp, 'solidFill'), dc), line = colorIn(kid(kid(sp, 'ln'), 'solidFill'), dc); if (bg) lb.bg = bg; if (line) lb.line = line;
        if (Array.from(lbs.getElementsByTagNameNS('*', 'prstGeom')).some((g) => /Callout/.test(at(g, 'prst') ?? ''))) lb.call = true;
        const off: (number[] | null)[] = [];
        for (const one of kids(lbs, 'dLbl')) { const i = atn(kid(one, 'idx'), 'val'), g = man(one); if (i != null && g) off[i] = [g('x') ?? 0, g('y') ?? 0]; }
        if (off.length) lb.off = Array.from(off, (x) => x ?? null);
        fx.lbl = lb;
      }
    }
  }
  if (type === 'bar' && /stacked/.test(at(kid(el, 'grouping'), 'val') ?? '')) fx.stack = true;
  if (type === 'line' && sers.length && sers.every((s) => at(kid(kid(s, 'marker'), 'symbol'), 'val') === 'none')) fx.noMarker = true;
  const gw = atn(kid(el, 'gapWidth'), 'val'); if (gw != null) fx.gap = gw;
  const plot = el.parentElement;
  const valAx = plot ? kid(plot, 'valAx') : null;
  if (valAx && at(kid(valAx, 'delete'), 'val') === '1') fx.noValAx = true;
  const vt = kid(valAx, 'title'); const vtt = vt ? Array.from(vt.getElementsByTagNameNS('*', 't')).map((t) => t.textContent ?? '').join('').trim() : ''; if (vtt) fx.yTitle = vtt;
  const ct = kid(plot ? kid(plot, 'catAx') ?? kid(plot, 'dateAx') : null, 'title'); const ctt = ct ? Array.from(ct.getElementsByTagNameNS('*', 't')).map((t) => t.textContent ?? '').join('').trim() : ''; if (ctt) fx.xTitle = ctt;
  // viền vùng biểu đồ: Office vẽ viền xám mảnh, góc bo khi c:roundedCorners vắng mặt hoặc = 1 (bo góc là mặc định của tệp)
  const rc = kid(d, 'roundedCorners'); const csp = kids(d, 'spPr')[0] ?? null; if (!(csp && kid(kid(csp, 'ln'), 'noFill'))) fx.frame = rc && at(rc, 'val') === '0' ? 'square' : 'round';
  const bg = fillOfSp(kids(d, 'spPr')[0] ?? null); if (bg) fx.bg = bg;
  const catAx = plot ? kid(plot, 'catAx') : null;
  const fs = szOf(kid(catAx, 'txPr')) ?? szOf(kid(kid(d, 'chart') ? kid(d, 'chart') : null, 'legend') ? kid(kid(kid(d, 'chart'), 'legend'), 'txPr') : null) ?? szOf(kid(d, 'txPr'));
  if (fs) fx.fs = fs * (96 / 72);
  const ink = clrOf(kid(catAx, 'txPr')) ?? clrOf(kid(kid(kid(d, 'chart'), 'legend'), 'txPr')); if (ink) fx.ink = ink;
  const dl = sers.map((s) => kid(s, 'dLbls')).find(Boolean) ?? kid(el, 'dLbls');
  if (dl) {
    const lc = clrOf(kid(dl, 'txPr')); if (lc) fx.lblColor = lc;
    if (/;;;?$|^0;;;/.test(at(kid(dl, 'numFmt'), 'formatCode') ?? '')) fx.lblHideZero = true;
    if (at(kid(dl, 'dLblPos'), 'val') === 'ctr') fx.lblCtr = true;
  }
  return Object.keys(fx).length ? fx : undefined;
}
export const readChart = (xml: string, theme?: string[]): ChartSpec | null => readChartX(xml, theme)?.spec ?? null;
