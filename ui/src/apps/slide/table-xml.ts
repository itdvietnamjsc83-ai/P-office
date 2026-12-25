/* Bảng đọc từ PowerPoint: sửa ngay trên XML gốc (chữ ô, thêm/xóa hàng cột, độ rộng, màu, cỡ chữ) để phần không sửa
   giữ nguyên định dạng từng ô. */
import { at, atn, kid, kids, parseXml, ser } from '../writer/docx-common';
import type { CellFmt, Shape } from './model';
import { restyleRich, richPrint, richXml } from './rich';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main', P = 'http://schemas.openxmlformats.org/presentationml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export type TableOrig = Pick<Shape, 'rows' | 'colW' | 'hdr' | 'fill' | 'stroke' | 'band' | 'textSize' | 'textColor' | 'font' | 'bold' | 'italic' | 'rowH' | 'w' | 'h'>;
export const tablePrint = (sh: Shape) => JSON.stringify({ rows: sh.rows, colW: sh.colW, hdr: sh.hdr, fill: sh.fill, stroke: sh.stroke, band: sh.band, textSize: sh.textSize, textColor: sh.textColor, font: sh.font, bold: sh.bold, italic: sh.italic, rowH: sh.rowH, w: sh.w, h: sh.h } satisfies TableOrig);
const cache = new WeakMap<Shape, TableOrig | null>();
export function tableOrig(sh: Shape): TableOrig | null {
  if (!cache.has(sh)) { let o: TableOrig | null = null; try { o = sh.orig ? JSON.parse(sh.orig) : null; } catch { o = null; } cache.set(sh, o); }
  return cache.get(sh)!;
}
/** ô gốc trong tệp ứng với ô đang hiện: [hàng, cột, ô mới chèn chép kiểu từ ô cạnh] */
export function cellSource(sh: Shape, r: number, c: number): [number, number, boolean] {
  const a = sh.tmap?.r[r] ?? r, b = sh.tmap?.c[c] ?? c;
  return [a < 0 ? -a - 1 : a, b < 0 ? -b - 1 : b, a < 0 || b < 0];
}
/** thêm/xóa một hàng hoặc cột trong bảng ánh xạ; from = hàng/cột cạnh để chép kiểu */
export const mapSplice = (map: number[] | undefined, n: number, at: number, del: boolean, from: number): number[] => {
  const m = map ? [...map] : Array.from({ length: n }, (_, i) => i);
  if (del) m.splice(at, 1); else m.splice(at, 0, m[from] < 0 ? m[from] : -m[from] - 1);
  return m;
};
/** chép kiểu ô cho hàng/cột mới chèn: cùng tô, viền, cỡ chữ; không có chữ, không gộp */
export function blankFmt(f: CellFmt | null | undefined): CellFmt | null {
  if (!f) return null;
  const { span: _s, merged: _m, rich, ...x } = f;
  if (!rich) return x;
  const p = rich.paras[0], r0 = p?.runs.find((k) => !k.br);
  return { ...x, rich: { ...rich, paras: p ? [{ ...p, runs: r0 ? [{ ...r0, t: '', o: undefined }] : [] }] : [] } };
}
/** đổi kiểu cả bảng đọc từ tệp (mỗi ô mang định dạng riêng) */
export function restyleTable(sh: Shape, p: Partial<Shape>): Shape {
  const n = { ...sh, ...p };
  if (!sh.cellFmt) return n;
  const st: Parameters<typeof restyleRich>[1] = {};
  if (p.textSize !== undefined) st.sz = p.textSize;
  if (p.textColor !== undefined) st.color = p.textColor;
  if (p.font !== undefined) st.font = p.font;
  if ('bold' in p) st.b = !!p.bold;
  if ('italic' in p) st.i = !!p.italic;
  const text = Object.keys(st).length > 0;
  const line = p.stroke !== undefined && p.stroke !== sh.stroke ? (p.stroke === 'transparent' ? 'none' : `1px solid ${p.stroke}`) : undefined;
  const fill = p.fill !== undefined && p.fill !== sh.fill ? p.fill : undefined;
  if (!text && !line && !fill) return n;
  n.cellFmt = sh.cellFmt.map((row, ri) => row.map((f) => {
    if (!f) return f;
    return { ...f, ...(text && f.rich ? { rich: restyleRich(f.rich, st) } : {}), ...(line ? { bd: [line, line, line, line] as CellFmt['bd'] } : {}), ...(fill && ri === 0 && sh.hdr ? { fill } : {}) };
  }));
  return n;
}

const hex = (c: string | undefined) => { const m = c?.match(/#([0-9a-f]{6})/i); return m ? m[1].toUpperCase() : undefined; };
/** vá XML gốc của p:graphicFrame chứa bảng; null = không vá được (dựng lại từ mô hình) */
export function patchTable(raw: string, sh: Shape, emu: (px: number) => number): string | null {
  const o = tableOrig(sh); const doc = parseXml(raw); const root = doc.documentElement;
  if (!o?.rows || !sh.rows || doc.getElementsByTagName('parsererror').length) return null;
  const tbl = root.getElementsByTagNameNS(A, 'tbl')[0]; if (!tbl) return null;
  const el = (n: string, attrs: Record<string, string> = {}) => { const e = doc.createElementNS(A, 'a:' + n); for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v); return e; };
  const solid = (c: string) => { const h = hex(c); if (!h) return el('noFill'); const f = el('solidFill'); f.appendChild(el('srgbClr', { val: h })); return f; };
  const trs = kids(tbl, 'tr'); const tcs = trs.map((tr) => kids(tr, 'tc'));
  const rows = sh.rows, nC = rows[0].length;
  if (tcs.some((t) => t.length !== o.rows![0].length) || trs.length !== o.rows.length) return null;
  // kiểu bảng: hàng tiêu đề, dải màu
  const pr = kid(tbl, 'tblPr');
  if (pr) { if (!!o.hdr !== !!sh.hdr) { if (sh.hdr) pr.setAttribute('firstRow', '1'); else pr.removeAttribute('firstRow'); } if ((o.band !== false) !== (sh.band !== false)) { if (sh.band !== false) pr.setAttribute('bandRow', '1'); else pr.removeAttribute('bandRow'); } }
  // cột
  const grid = kid(tbl, 'tblGrid')!; const cols = kids(grid, 'gridCol');
  const colCh = JSON.stringify(o.colW) !== JSON.stringify(sh.colW) || o.w !== sh.w || nC !== cols.length;
  if (colCh) {
    cols.forEach((c) => c.remove()); const W = emu(sh.w); const cw = sh.colW?.length === nC ? sh.colW : Array(nC).fill(1 / nC);
    cw.forEach((f: number) => { const g = el('gridCol', { w: String(Math.max(1, Math.round(W * f))) }); grid.insertBefore(g, kid(grid, 'extLst')); });
  }
  const setText = (tc: Element, text: string) => {
    const tb = kid(tc, 'txBody'); if (!tb) return;
    const ps = kids(tb, 'p'); const p0 = ps[0]; const ppr = kid(p0, 'pPr'); const rpr = p0?.getElementsByTagNameNS(A, 'rPr')[0] ?? kid(p0, 'endParaRPr');
    ps.forEach((p) => p.remove());
    for (const line of text.split('\n')) {
      const p = el('p'); if (ppr) p.appendChild(ppr.cloneNode(true));
      const mk = (tag: string) => { const e = el(tag); if (rpr) { for (const a of Array.from(rpr.attributes)) if (!a.name.startsWith('xmlns')) e.setAttribute(a.name, a.value); Array.from(rpr.children).forEach((c) => e.appendChild(c.cloneNode(true))); } else e.setAttribute('lang', 'vi-VN'); return e; };
      if (line) { const r = el('r'); r.appendChild(mk('rPr')); const t = el('t'); t.textContent = line; r.appendChild(t); p.appendChild(r); } else p.appendChild(mk('endParaRPr'));
      tb.appendChild(p);
    }
  };
  const hdrFill = sh.fill !== o.fill ? sh.fill : undefined, line = sh.stroke !== o.stroke ? sh.stroke : undefined;
  const txt = (['textSize', 'textColor', 'font', 'bold', 'italic'] as const).filter((k) => (o[k] ?? null) !== (sh[k] ?? null));
  const setPr = (tc: Element, f: CellFmt | null | undefined, ri: number) => {
    let tp = kid(tc, 'tcPr'); const need = (hdrFill && ri === 0 && sh.hdr) || line; if (!need) return;
    if (!tp) { tp = el('tcPr'); tc.insertBefore(tp, kid(tc, 'extLst')); }
    if (line) {
      ['lnL', 'lnR', 'lnT', 'lnB'].forEach((k) => kid(tp, k)?.remove());
      const first = tp.firstChild; for (const k of ['lnL', 'lnR', 'lnT', 'lnB']) { const l = el(k, { w: '12700' }); l.appendChild(solid(line)); tp.insertBefore(l, first); }
    }
    if (hdrFill && ri === 0 && sh.hdr) {
      Array.from(tp.children).filter((c) => ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(c.localName)).forEach((c) => c.remove());
      tp.insertBefore(solid(f?.fill ?? hdrFill), Array.from(tp.children).find((c) => ['headers', 'extLst'].includes(c.localName)) ?? null);
    }
  };
  const setRun = (tc: Element) => {
    for (const r of [...Array.from(tc.getElementsByTagNameNS(A, 'rPr')), ...Array.from(tc.getElementsByTagNameNS(A, 'endParaRPr'))]) {
      for (const k of txt) {
        if (k === 'textSize') { if (sh.textSize) r.setAttribute('sz', String(Math.round(sh.textSize * 100))); else r.removeAttribute('sz'); }
        else if (k === 'bold' || k === 'italic') r.setAttribute(k === 'bold' ? 'b' : 'i', sh[k] ? '1' : '0');
        else if (k === 'textColor') { kid(r, 'solidFill')?.remove(); if (sh.textColor) r.insertBefore(solid(sh.textColor), Array.from(r.children).find((c) => c.localName !== 'ln') ?? null); }
        else { kid(r, 'latin')?.remove(); if (sh.font) r.insertBefore(el('latin', { typeface: sh.font }), Array.from(r.children).find((c) => ['ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'].includes(c.localName)) ?? null); }
      }
    }
  };
  const kh = o.h && o.h !== sh.h && trs.length === rows.length ? sh.h / o.h : 1;
  const extra = kid(tbl, 'extLst');
  const out = rows.map((row, ri) => {
    const [sr] = cellSource(sh, ri, 0); const isNew = (sh.tmap?.r[ri] ?? ri) < 0;
    const tr = trs[sr].cloneNode(false) as Element; if (kh !== 1) tr.setAttribute('h', String(Math.round((atn(trs[sr], 'h') ?? 0) * kh)));
    const before = trs[sr].children;
    row.forEach((text, ci) => {
      const [, sc, fresh] = cellSource(sh, ri, ci); const src = tcs[sr][sc]; const tc = src.cloneNode(true) as Element;
      if (fresh) for (const k of ['gridSpan', 'rowSpan', 'hMerge', 'vMerge']) tc.removeAttribute(k);
      const f = sh.cellFmt?.[ri]?.[ci]; const f0 = sh.cellFmt0?.[sr]?.[sc];
      if (fresh || text !== o.rows![sr][sc]) setText(tc, text);
      else if (f?.rich && f0?.rich && f !== f0 && richPrint(f.rich) !== richPrint(f0.rich) && !txt.length) {
        const nb = doc.importNode(parseXml(richXml(f.rich, 'a:txBody').replace(/^<a:txBody/, `<a:txBody xmlns:a="${A}" xmlns:p="${P}" xmlns:r="${R}"`)).documentElement, true); const old = kid(tc, 'txBody'); if (old) tc.replaceChild(nb, old);
      }
      if (txt.length) setRun(tc);
      setPr(tc, f, ri); tr.appendChild(tc);
    });
    if (!isNew) Array.from(before).filter((c) => c.localName !== 'tc').forEach((c) => tr.appendChild(c.cloneNode(true)));
    return tr;
  });
  // ô gộp chạm mép hàng/cột bị xóa: bỏ gộp để bảng hợp lệ
  if (sh.tmap) fixSpans(out.map((tr) => kids(tr, 'tc')));
  trs.forEach((t) => t.remove()); out.forEach((t) => tbl.insertBefore(t, extra));
  return ser(root);
}
function fixSpans(m: Element[][]) {
  const H = m.length, W = m[0]?.length ?? 0; const ok = new Set<Element>();
  for (let r = 0; r < H; r++) for (let c = 0; c < W; c++) {
    const e = m[r][c]; let gs = +(at(e, 'gridSpan') ?? 1), rs = +(at(e, 'rowSpan') ?? 1);
    if (gs < 2 && rs < 2) continue;
    if (at(e, 'hMerge') === '1' || at(e, 'vMerge') === '1') continue;
    let g = 1; while (g < gs && c + g < W && at(m[r][c + g], 'hMerge') === '1') g++;
    let v = 1; while (v < rs && r + v < H && at(m[r + v][c], 'vMerge') === '1') v++;
    gs = g; rs = v;
    if (gs > 1) e.setAttribute('gridSpan', String(gs)); else e.removeAttribute('gridSpan');
    if (rs > 1) e.setAttribute('rowSpan', String(rs)); else e.removeAttribute('rowSpan');
    for (let a = 0; a < rs; a++) for (let b = 0; b < gs; b++) if (a || b) ok.add(m[r + a][c + b]);
  }
  for (const row of m) for (const e of row) if (!ok.has(e)) { e.removeAttribute('hMerge'); e.removeAttribute('vMerge'); }
}
