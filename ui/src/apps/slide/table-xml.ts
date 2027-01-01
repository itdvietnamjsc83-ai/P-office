/* Bảng đọc từ PowerPoint: sửa ngay trên XML gốc (chữ ô, thêm/xóa hàng cột, độ rộng, màu, cỡ chữ) để phần không sửa
   giữ nguyên định dạng từng ô. */
import { at, atn, kid, kids, parseXml, ser } from '../writer/docx-common';
import type { CellFmt, Shape } from './model';
import { plainOf, restyleRich, richFromPlain, richPrint, richXml } from './rich';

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
/** ô gốc của vùng gộp: [số cột, số hàng] */
export const spanOf = (sh: Shape, r: number, c: number): [number, number] | undefined => sh.cellFmt?.[r]?.[c]?.span ?? (sh.span?.[r]?.[c] || undefined);
/** Ô gộp sau khi chèn/xóa một hàng hoặc cột tại `at`: chèn vào giữa vùng gộp thì vùng nới ra, xóa thì vùng thu lại;
    xóa đúng hàng/cột chứa ô gốc thì chữ và định dạng dời sang ô gốc mới. old = bảng trước khi sửa; rows, cellFmt đã chèn/xóa xong. */
export function respan(old: Shape, rows: string[][], cellFmt: Shape['cellFmt'], row: boolean, at: number, del: boolean): Pick<Shape, 'rows' | 'cellFmt' | 'span'> {
  const R = old.rows!, moved: { r: number; c: number; w: number; h: number; from?: [number, number] }[] = [];
  R.forEach((x, r) => x.forEach((_, c) => {
    const sp = spanOf(old, r, c); if (!sp) return;
    let p = row ? r : c, n = row ? sp[1] : sp[0], from: [number, number] | undefined;
    if (!del) { if (at <= p) p++; else if (at < p + n) n++; }
    else if (at < p) p--;
    else if (at < p + n) { n--; if (at === p) from = [r, c]; }
    const w = row ? sp[0] : n, h = row ? n : sp[1];
    if (n > 0 && (w > 1 || h > 1 || from)) moved.push({ r: row ? p : r, c: row ? c : p, w, h, from });
  }));
  const fmt = cellFmt?.map((x) => x.map((f) => { if (!f) return f; const { span: _s, merged: _m, ...y } = f; return y as CellFmt; }));
  const out = rows.map((x) => [...x]);
  const span: NonNullable<Shape['span']> = rows.map((x) => x.map(() => null));
  for (const m of moved) {
    if (m.from) { out[m.r][m.c] = R[m.from[0]][m.from[1]]; const f = old.cellFmt?.[m.from[0]]?.[m.from[1]]; if (fmt && f) { const { span: _s, merged: _m, ...y } = f; fmt[m.r][m.c] = y; } }
    if (m.w < 2 && m.h < 2) continue;
    for (let a = 0; a < m.h; a++) for (let b = 0; b < m.w; b++) {
      const r = m.r + a, c = m.c + b, head = !a && !b;
      span[r][c] = head ? [m.w, m.h] : 0;
      if (fmt) fmt[r][c] = { ...fmt[r][c], ...(head ? { span: [m.w, m.h] as [number, number] } : { merged: true }) };
    }
  }
  return { rows: out, cellFmt: fmt, span: span.some((x) => x.some((v) => v !== null)) ? span : undefined };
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
  const setPr = (tc: Element, f: CellFmt | null | undefined, f0: CellFmt | null | undefined, ri: number) => {
    let tp = kid(tc, 'tcPr'); const own = !!f && f !== f0, fillCh = own && (f.fill ?? '') !== (f0?.fill ?? ''), bdCh = own && JSON.stringify(f.bd ?? []) !== JSON.stringify(f0?.bd ?? []), anCh = own && (f.anchor ?? '') !== (f0?.anchor ?? '');
    const need = (hdrFill && ri === 0 && sh.hdr) || line || fillCh || bdCh || anCh; if (!need) return;
    if (!tp) { tp = el('tcPr'); tc.insertBefore(tp, kid(tc, 'extLst')); }
    if (anCh) { if (f.anchor && f.anchor !== 't') tp.setAttribute('anchor', f.anchor); else tp.removeAttribute('anchor'); }
    // viền riêng từng cạnh của ô (đúng thứ tự lnL, lnR, lnT, lnB)
    if (bdCh && !line) {
      const at4 = { lnL: 3, lnR: 1, lnT: 0, lnB: 2 } as const, order = ['lnL', 'lnR', 'lnT', 'lnB'] as const;
      order.forEach((k) => { const v = f.bd?.[at4[k]]; if (v === f0?.bd?.[at4[k]]) return; kid(tp, k)?.remove(); if (!v) return; const q = /^([\d.]+)px \w+ (.+)$/.exec(v), l = el(k, { w: String(q ? emu(+q[1]) : 12700) }); l.appendChild(q ? solid(q[2]) : el('noFill')); const later = order.slice(order.indexOf(k) + 1).map((n) => kid(tp, n)).find(Boolean); tp.insertBefore(l, later ?? Array.from(tp.children).find((c) => !order.includes(c.localName as 'lnL')) ?? null); });
    }
    if (line) {
      ['lnL', 'lnR', 'lnT', 'lnB'].forEach((k) => kid(tp, k)?.remove());
      const first = tp.firstChild; for (const k of ['lnL', 'lnR', 'lnT', 'lnB']) { const l = el(k, { w: '12700' }); l.appendChild(solid(line)); tp.insertBefore(l, first); }
    }
    if (fillCh || (hdrFill && ri === 0 && sh.hdr)) {
      Array.from(tp.children).filter((c) => ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(c.localName)).forEach((c) => c.remove());
      const fc = f?.fill ?? hdrFill; if (fc) tp.insertBefore(solid(fc), Array.from(tp.children).find((c) => ['headers', 'extLst'].includes(c.localName)) ?? null);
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
      // ô mang định dạng riêng: ghi đúng từng đoạn chữ đang hiện; ô không đổi giữ XML gốc
      const own = f?.rich && f !== f0 ? (plainOf(f.rich) === text ? f.rich : richFromPlain(f.rich, text)) : undefined;
      if (own && (fresh || !f0?.rich || richPrint(own) !== richPrint(f0.rich))) {
        const nb = doc.importNode(parseXml(richXml(own, 'a:txBody').replace(/^<a:txBody/, `<a:txBody xmlns:a="${A}" xmlns:p="${P}" xmlns:r="${R}"`)).documentElement, true); const old = kid(tc, 'txBody'); if (old) tc.replaceChild(nb, old); else tc.insertBefore(nb, tc.firstChild);
      } else if (fresh || text !== o.rows![sr][sc]) setText(tc, text);
      if (txt.length && !own) setRun(tc);
      setPr(tc, f, fresh ? undefined : f0, ri); tr.appendChild(tc);
    });
    if (!isNew) Array.from(before).filter((c) => c.localName !== 'tc').forEach((c) => tr.appendChild(c.cloneNode(true)));
    return tr;
  });
  // đã chèn/xóa hàng, cột: ghi lại ô gộp theo bảng đang hiện
  if (sh.tmap) setSpans(out.map((tr) => kids(tr, 'tc')), (r, c) => spanOf(sh, r, c));
  trs.forEach((t) => t.remove()); out.forEach((t) => tbl.insertBefore(t, extra));
  return ser(root);
}
function setSpans(m: Element[][], spanAt: (r: number, c: number) => [number, number] | undefined) {
  for (const row of m) for (const e of row) for (const k of ['gridSpan', 'rowSpan', 'hMerge', 'vMerge']) e.removeAttribute(k);
  m.forEach((row, r) => row.forEach((e, c) => {
    const sp = spanAt(r, c); if (!sp) return;
    if (sp[0] > 1) e.setAttribute('gridSpan', String(sp[0]));
    if (sp[1] > 1) e.setAttribute('rowSpan', String(sp[1]));
    for (let a = 0; a < sp[1]; a++) for (let b = 0; b < sp[0]; b++) if (a || b) m[r + a]?.[c + b]?.setAttribute(a ? 'vMerge' : 'hMerge', '1');
  }));
}
