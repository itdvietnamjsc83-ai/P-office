/* Bộ nhớ tạm của Slide với phần mềm khác: đọc HTML chép từ Word, Excel, Writer, Sheet, trang web thành hộp văn bản, bảng, ảnh;
   và ghi hình, bảng, chữ đang chép ra HTML để dán sang các phần mềm đó giữ định dạng. */
import { inlineBlobs } from '../../shell/blobs';
import { parseFlow, type FlowItem, type FlowRun } from '../../shell/clip-flow';
import { fitNowrap, type ClipGrid, type Side } from '../../shell/clip-table';
import { autoNumText, plainOf } from './rich';
import { fxDecl } from './text-fx';
import { packShapes } from './shape-carry';
import { uid, type CellFmt, type Para, type Rich, type Run, type Shape, type SlideSize } from './model';

export interface PasteBase { font: string; color: string; accent: string; ptPx: number; size: SlideSize }
const DEF_PT = 18;

const toRun = (r: FlowRun, o: PasteBase, sz: number): Run => (r.t === '\n'
  ? { t: '', br: true, sz, color: o.color, font: o.font }
  : {
    t: r.t.replace(/\u00a0/g, ' '), sz: r.css.size ?? sz, font: r.css.font ?? o.font, color: r.css.color ?? o.color, ...(r.css.b ? { b: true } : {}), ...(r.css.i ? { i: true } : {}),
    ...(r.css.u ? { u: true } : {}), ...(r.css.strike ? { strike: true } : {}), ...(r.css.va ? { base: r.css.va === 'sup' ? 30 : -25 } : {}), ...(r.href ? { href: r.href } : {}),
  });
const ALGN: Record<string, Para['algn']> = { center: 'ctr', right: 'r', justify: 'just' };
function toPara(runs: FlowRun[], o: PasteBase, sz: number, align?: string, li?: { lvl: number; num: boolean; n: number }, first = false): Para {
  const R = runs.map((r) => toRun(r, o, sz)), r0 = R.find((x) => !x.br), ind = 27 * o.ptPx, lvl = Math.min(8, li?.lvl ?? 0);
  return {
    own: true, runs: R, lvl, algn: ALGN[align ?? ''] ?? 'l', marL: li ? lvl * 36 * o.ptPx + ind : 0, indent: li ? -ind : 0,
    bu: li ? (li.num ? { auto: 'arabicPeriod', ...(first && li.n > 1 ? { start: li.n } : {}) } : { ch: '•', font: 'Arial' }) : null,
    sz: r0?.sz ?? sz, color: r0?.color ?? o.color, font: r0?.font ?? o.font,
  };
}
/** đoạn trong ô bảng: tách theo dấu xuống dòng */
function cellParas(runs: FlowRun[], o: PasteBase, sz: number, align?: string): Para[] {
  const ps: FlowRun[][] = [[]]; for (const r of runs) if (r.t === '\n') ps.push([]); else ps[ps.length - 1].push(r);
  return ps.map((p) => toPara(p, o, sz, align));
}
function gridShape(g: ClipGrid, o: PasteBase, name: string): Shape {
  const rows = Array.from({ length: g.nr }, () => Array<string>(g.nc).fill('')), fmt: (CellFmt | null)[][] = rows.map((r) => r.map(() => ({ bd: ['none', 'none', 'none', 'none'] })));
  const sizes = g.cells.flatMap((c) => c.runs.map((r) => r.css.size ?? 0)).filter(Boolean), sz = sizes[0] ?? (g.nr > 12 ? 10 : 14);
  const bd = (s: Side | undefined) => (s ? `${Math.max(1, Math.round(s.w * o.ptPx * 2) / 2)}px solid ${s.c}` : 'none');
  for (const c of g.cells) {
    const paras = cellParas(c.runs, o, sz, c.align), rich: Rich = { paras, anchor: 't', ins: [0, 0, 0, 0], wrap: true, ptPx: o.ptPx };
    rows[c.r][c.c] = plainOf(rich);
    const F: CellFmt = { rich, bd: [bd(c.bd.t), bd(c.bd.r), bd(c.bd.b), bd(c.bd.l)], ...(c.bg ? { fill: c.bg } : {}), anchor: c.valign === 'middle' ? 'ctr' : c.valign === 'top' ? 't' : 'b', mar: [5 * o.ptPx, 2 * o.ptPx, 5 * o.ptPx, 2 * o.ptPx] };
    for (let a = 0; a < c.rs; a++) for (let b = 0; b < c.cs; b++) { const t = fmt[c.r + a]?.[c.c + b]; if (t !== undefined) fmt[c.r + a][c.c + b] = a || b ? { bd: F.bd, ...(c.bg ? { fill: c.bg } : {}), merged: true } : { ...F, ...(c.rs > 1 || c.cs > 1 ? { span: [c.cs, c.rs] as [number, number] } : {}) }; }
  }
  // độ rộng: theo bảng gốc; bảng rộng hơn trang thì thu đều cho vừa; không ghi độ rộng thì chia theo lượng chữ
  const W = o.size.w - 60, len = (i: number) => Math.min(30, Math.max(6, ...g.cells.filter((c) => c.c === i && c.cs === 1).map((c) => c.runs.reduce((n, r) => n + r.t.length, 0)))) * sz * 0.6;
  const known = g.cols.length === g.nc && g.cols.every((w) => w > 0), cols = (known ? fitNowrap(g, g.cols, 12, W / o.ptPx) : Array.from({ length: g.nc }, (_, i) => len(i))).map((w) => w * o.ptPx), sum = cols.reduce((a, b) => a + b, 0);
  const rowH = Array.from({ length: g.nr }, (_, i) => Math.max(g.rows[i] ?? 0, sz * 1.4 + 4) * o.ptPx), h = rowH.reduce((a, b) => a + b, 0);
  return { id: uid(), kind: 'table', x: 0, y: 0, w: Math.min(W, sum), h, fill: o.accent, stroke: 'transparent', rows, cellFmt: fmt, colW: cols.map((c) => c / sum), rowH, textSize: sz, name };
}
/** HTML → các hình xếp từ trên xuống; null khi không có gì dựng được. measure: chiều cao khung chữ */
export function shapesFromHtml(html: string, o: PasteBase, names: (kind: string) => string, measure: (r: Rich, w: number) => number): Shape[] | null {
  const items = parseFlow(html); if (!items.length) return null;
  const out: Shape[] = []; let paras: Para[] = [], prevLi = false;
  const rich = (): Rich => ({ paras, anchor: 't', ins: [7.2 * o.ptPx, 3.6 * o.ptPx, 7.2 * o.ptPx, 3.6 * o.ptPx], wrap: true, ptPx: o.ptPx, fit: 'shape' });
  const flush = () => {
    if (!paras.length) return;
    const r = rich(), chars = Math.max(...r.paras.map((p) => p.runs.reduce((n, x) => n + x.t.length * x.sz * 0.55 * o.ptPx, p.marL))), w = Math.round(Math.min(o.size.w - 120, Math.max(200, chars + 24 * o.ptPx)));
    out.push({ id: uid(), kind: 'text', x: 0, y: 0, w, h: measure(r, w), fill: 'transparent', stroke: 'transparent', text: plainOf(r), rich: r, name: names('Hộp văn bản') }); paras = [];
  };
  for (const it of items as FlowItem[]) {
    if (it.k === 'p') { paras.push(toPara(it.runs, o, DEF_PT, it.align, it.li, !prevLi)); prevLi = !!it.li?.num; continue; }
    flush(); prevLi = false;
    if (it.k === 'table') out.push(gridShape(it.grid, o, names('Bảng')));
    else if (it.k === 'chart') { const k = Math.min((o.size.w - 160) / it.spec.w, (o.size.h * 0.7) / it.spec.h); out.push({ id: uid(), kind: 'chart', x: 0, y: 0, w: Math.round(it.spec.w * k), h: Math.round(it.spec.h * k), fill: 'transparent', stroke: 'transparent', chart: it.spec, name: names('Biểu đồ') }); }
    else { const k = Math.min(1, (o.size.w * 0.6) / (it.w || 300), (o.size.h * 0.6) / (it.h || 200)); out.push({ id: uid(), kind: 'image', x: 0, y: 0, w: Math.round((it.w || 300) * k), h: Math.round((it.h || 200) * k), fill: 'transparent', stroke: 'transparent', src: it.src, name: names('Ảnh') }); }
  }
  flush(); if (!out.length) return null;
  const gap = 12, tot = out.reduce((n, x) => n + x.h + gap, -gap); let y = Math.max(20, (o.size.h - tot) / 2);
  for (const x of out) { x.x = Math.round((o.size.w - x.w) / 2); x.y = Math.round(Math.max(0, Math.min(y, o.size.h - Math.min(x.h, o.size.h - 20) - 10))); y += x.h + gap; }
  return out;
}

const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const pt = (px: number, k: number) => Math.round((px / k) * 100) / 100;
const TA: Record<string, string> = { ctr: 'center', r: 'right', just: 'justify', dist: 'justify', l: 'left' };
export function richHtml(r: Rich): string {
  let num = 0;
  return r.paras.map((p) => {
    num = p.bu?.auto ? (num ? num + 1 : p.bu.start ?? 1) : 0;
    const spans = p.runs.map((x) => (x.br ? '<br>' : `<span style="font-family:'${esc(x.font)}';font-size:${x.sz}pt;color:${x.color}${x.b ? ';font-weight:bold' : ''}${x.i ? ';font-style:italic' : ''}${x.u || x.strike ? `;text-decoration:${[x.u && 'underline', x.strike && 'line-through'].filter(Boolean).join(' ')}` : ''}${x.base ? `;vertical-align:${x.base > 0 ? 'super' : 'sub'}` : ''}${x.fx ? ';' + fxDecl(x.fx) : ''}">${esc(x.t)}</span>`)).join('');
    const mark = p.bu ? `<span style="font-family:'${esc(p.font)}';font-size:${p.sz}pt">${esc(p.bu.auto ? autoNumText(p.bu.auto, num) : p.bu.ch && p.bu.ch < '\ue000' ? p.bu.ch : '•')} </span>` : '';
    return `<p style="margin:0;text-align:${TA[p.algn]}${p.marL ? `;margin-left:${pt(p.marL, r.ptPx)}pt;text-indent:${pt(p.indent, r.ptPx)}pt` : ''}">${mark}${spans || '&nbsp;'}</p>`;
  }).join('');
}
const plainHtml = (t: string, sh: Shape, k: number, b = false, color?: string) => t.split('\n').map((l) => `<p style="margin:0;text-align:${sh.textAlign ?? 'left'}"><span style="font-family:'${esc(sh.font ?? 'Arial')}';font-size:${sh.textSize ?? Math.round(18 / k)}pt;color:${color ?? sh.textColor ?? '#000000'}${b || sh.bold ? ';font-weight:bold' : ''}">${esc(l) || '&nbsp;'}</span></p>`).join('');
/** hình, bảng, chữ → HTML cho Word, Excel, Writer, Sheet */
export function shapesToHtml(items: Shape[], ptPx: number, charts?: Map<string, string>, vec = items): string {
  const one = (sh: Shape): string => {
    if (sh.kids) return sh.kids.map(one).join('');
    if (sh.kind === 'chart') return charts?.get(sh.id) ?? '';
    if (sh.kind === 'image' && sh.src) return `<p><img src="${inlineBlobs(sh.src)}" width="${Math.round(sh.w / ptPx / 0.75)}" height="${Math.round(sh.h / ptPx / 0.75)}"></p>`;
    if (sh.kind === 'table' && sh.rows) {
      const cols = (sh.colW ?? sh.rows[0].map(() => 1 / sh.rows![0].length)).map((f) => pt(f * sh.w, ptPx)), line = sh.stroke && sh.stroke !== 'transparent' ? `0.75pt solid ${sh.stroke}` : 'none';
      return `<table style="border-collapse:collapse;width:${pt(sh.w, ptPx)}pt"><colgroup>${cols.map((w) => `<col style="width:${w}pt">`).join('')}</colgroup><tbody>` + sh.rows.map((r, ri) => '<tr>' + r.map((t, ci) => {
        const f = sh.cellFmt?.[ri]?.[ci], sp0 = f?.span ?? sh.span?.[ri]?.[ci]; if (f?.merged || sp0 === 0) return '';
        const sp = sp0 || [1, 1], hdr = ri === 0 && !!sh.hdr, bg = f?.fill ?? (hdr ? sh.fill : ''), e = ['top', 'right', 'bottom', 'left'].map((k, i) => { const m = /^([\d.]+)px (\w+) (.+)$/.exec(f?.bd?.[i] ?? ''); return `border-${k}:${m ? `${pt(+m[1], ptPx)}pt ${m[2]} ${m[3]}` : f?.bd?.[i] === 'none' ? 'none' : line}`; }).join(';');
        return `<td${sp[0] > 1 ? ` colspan="${sp[0]}"` : ''}${sp[1] > 1 ? ` rowspan="${sp[1]}"` : ''} style="${e};padding:2pt 5pt;vertical-align:${f?.anchor === 'ctr' ? 'middle' : f?.anchor === 'b' ? 'bottom' : 'top'}${bg && bg !== 'transparent' && /^(#|rgb)/.test(bg) ? `;background-color:${bg}` : ''}">${f?.rich ? richHtml(f.rich) : plainHtml(t, sh, ptPx, hdr, hdr && !f ? '#FFFFFF' : undefined)}</td>`;
      }).join('') + '</tr>').join('') + '</tbody></table>';
    }
    return sh.rich ? richHtml(sh.rich) : sh.text ? plainHtml(sh.text, sh, ptPx) : '';
  };
  const b = [...items].sort((a, c) => a.y - c.y || a.x - c.x).map(one).join('');
  const v = packShapes(vec, ptPx);
  return b || v ? `<html><body><!--StartFragment-->${v}${b}<!--EndFragment--></body></html>` : '';
}
