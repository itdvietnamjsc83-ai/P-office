/* =====================================================================
   Bộ đọc PPTX → mô hình P.Office Slide (960×540). Thành phần chưa hỗ trợ
   (bảng, biểu đồ, SmartArt, nhóm hình, đối tượng nhúng…) hiển thị ô giữ chỗ
   và giữ nguyên XML khi lưu lại.
   ===================================================================== */
import JSZip from 'jszip';
import { MIME, REL, at, atn, bytesToB64, joinPath, kid, kids, parseXml, readRels, relsPath, ser } from '../writer/docx-common';
import type { Rel } from '../writer/docx-common';
import { newTransition, uid, type Anim, type AnimClass, type Comment, type HF, type Layout, type LayoutKind, type Master, type Ph, type Shape, type SlideT, type Transition } from './model';
import type { ChartSpec, ChartType } from '../writer/chart';

export const CANVAS_W = 960, CANVAS_H = 540;
export interface PptxFile {
  slides: SlideT[]; master: Master; layouts: Layout[]; hf: HF;
  size: { cx: number; cy: number }; // EMU gốc
  scale: number; offX: number; offY: number; // EMU → px canvas
  keep: Uint8Array; objs: Record<string, string>; unsupported: string[]; title?: string; canvas: { w: number; h: number };
  layoutParts: Record<string, string>; // id bố cục → đường dẫn phần
  masterPart: string;
}

type Theme = { colors: Record<string, string>; major: string; minor: string };
type PhDef = { type: string; idx: string; x: number; y: number; w: number; h: number; size?: number; align?: 'left' | 'center' | 'right'; color?: string };
type Ctx = {
  zip: JSZip; theme: Theme; scale: number; offX: number; offY: number;
  objs: Record<string, string>; unsupported: Map<string, number>; images: Map<string, Map<string, string>>; // part → (rId → dataURL)
  shapeIds: Map<string, string>; // slide part → map spid → shape id
  charts: Map<string, Map<string, string>>; // part → (rId → XML biểu đồ)
};

const unsup = (c: Ctx, k: string) => c.unsupported.set(k, (c.unsupported.get(k) ?? 0) + 1);
const px = (c: Ctx, emu: number) => emu * c.scale;

/* ---------- chủ đề ---------- */
function loadTheme(xml: string | undefined): Theme {
  const t: Theme = { colors: { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' }, major: 'Calibri Light', minor: 'Calibri' };
  if (!xml) return t;
  const d = parseXml(xml);
  const cs = d.getElementsByTagNameNS('*', 'clrScheme')[0];
  if (cs) for (const k of Array.from(cs.children)) { const v = at(kid(k, 'srgbClr'), 'val') ?? ({ windowText: '000000', window: 'FFFFFF' } as Record<string, string>)[at(kid(k, 'sysClr'), 'lastClr') ? '' : ''] ?? at(kid(k, 'sysClr'), 'lastClr'); if (v) t.colors[k.localName] = v.toUpperCase(); }
  const lat = (e?: Element) => (e ? at(kid(e, 'latin'), 'typeface') : undefined);
  t.major = lat(d.getElementsByTagNameNS('*', 'majorFont')[0]) || t.major;
  t.minor = lat(d.getElementsByTagNameNS('*', 'minorFont')[0]) || t.minor;
  return t;
}
const SCHEME_ALIAS: Record<string, string> = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
function colorOf(fill: Element | null | undefined, th: Theme, clrMap?: Record<string, string>): string | undefined {
  if (!fill) return undefined;
  const srgb = kid(fill, 'srgbClr'); if (srgb) return applyMods('#' + (at(srgb, 'val') ?? '000000'), srgb);
  const sc = kid(fill, 'schemeClr');
  if (sc) { let v = at(sc, 'val') ?? 'tx1'; v = clrMap?.[v] ?? SCHEME_ALIAS[v] ?? v; return applyMods('#' + (th.colors[v] ?? '000000'), sc); }
  const sys = kid(fill, 'sysClr'); if (sys) return '#' + (at(sys, 'lastClr') ?? '000000');
  const prst = kid(fill, 'prstClr'); if (prst) return ({ black: '#000000', white: '#FFFFFF', red: '#FF0000', blue: '#0000FF', green: '#008000', yellow: '#FFFF00', gray: '#808080' } as Record<string, string>)[at(prst, 'val') ?? ''] ?? '#000000';
  return undefined;
}
function applyMods(hex: string, el: Element): string {
  const lm = atn(kid(el, 'lumMod'), 'val'), lo = atn(kid(el, 'lumOff'), 'val');
  if (lm === undefined && lo === undefined) return hex;
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  const max = Math.max(r, g, b), min = Math.min(r, g, b); let l = (max + min) / 2;
  const dlt = max - min; const s = dlt === 0 ? 0 : dlt / (1 - Math.abs(2 * l - 1));
  let h = 0; if (dlt) { if (max === r) h = ((g - b) / dlt) % 6; else if (max === g) h = (b - r) / dlt + 2; else h = (r - g) / dlt + 4; h *= 60; if (h < 0) h += 360; }
  l = Math.max(0, Math.min(1, l * ((lm ?? 100000) / 100000) + (lo ?? 0) / 100000));
  const C = (1 - Math.abs(2 * l - 1)) * s, X = C * (1 - Math.abs(((h / 60) % 2) - 1)), m = l - C / 2;
  const [r2, g2, b2] = h < 60 ? [C, X, 0] : h < 120 ? [X, C, 0] : h < 180 ? [0, C, X] : h < 240 ? [0, X, C] : h < 300 ? [X, 0, C] : [C, 0, X];
  return '#' + [r2, g2, b2].map((v) => Math.round((v + m) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}
const fillOf = (spPr: Element | null, th: Theme, clrMap?: Record<string, string>): string | undefined => {
  if (!spPr) return undefined;
  if (kid(spPr, 'noFill')) return 'transparent';
  const sf = kid(spPr, 'solidFill'); if (sf) return colorOf(sf, th, clrMap);
  const gf = kid(spPr, 'gradFill'); if (gf) { const gs = gf.getElementsByTagNameNS('*', 'gs')[0]; return gs ? colorOf(gs, th, clrMap) : undefined; }
  return undefined;
};
const lineOf = (spPr: Element | null, th: Theme, clrMap?: Record<string, string>): string | undefined => {
  const ln = kid(spPr, 'ln'); if (!ln) return undefined;
  if (kid(ln, 'noFill')) return 'transparent';
  const sf = kid(ln, 'solidFill'); return sf ? colorOf(sf, th, clrMap) : undefined;
};

/* ---------- hình, chữ ---------- */
const PRST_TO_KIND: Record<string, Shape['kind']> = { rect: 'rect', roundRect: 'rect', snipRoundRect: 'rect', ellipse: 'ellipse', rightArrow: 'arrow', leftArrow: 'arrow', upArrow: 'arrow', downArrow: 'arrow', star5: 'star', star4: 'star', star6: 'star', star8: 'star', triangle: 'triangle', rtTriangle: 'triangle', line: 'line', straightConnector1: 'line' };
function textOf(txBody: Element | null): { text: string; color?: string; size?: number; align?: 'left' | 'center' | 'right'; bold?: boolean; italic?: boolean; font?: string } {
  if (!txBody) return { text: '' };
  const lines: string[] = [];
  let color: string | undefined, size: number | undefined, align: 'left' | 'center' | 'right' | undefined, bold: boolean | undefined, italic: boolean | undefined, font: string | undefined;
  for (const p of kids(txBody, 'p')) {
    const lvl = atn(kid(p, 'pPr'), 'lvl') ?? 0;
    const algn = at(kid(p, 'pPr'), 'algn'); if (algn && !align) align = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left';
    let s = '';
    for (const n of Array.from(p.children)) {
      if (n.localName === 'r' || n.localName === 'fld') { s += kid(n, 't')?.textContent ?? ''; const rPr = kid(n, 'rPr'); if (rPr) { if (!size && atn(rPr, 'sz')) size = atn(rPr, 'sz')! / 100; if (bold === undefined && at(rPr, 'b')) bold = at(rPr, 'b') === '1'; if (italic === undefined && at(rPr, 'i')) italic = at(rPr, 'i') === '1'; const lat = at(kid(rPr, 'latin'), 'typeface'); if (lat && !font) font = lat; const sf = kid(rPr, 'solidFill'); if (sf && !color) color = colorOf(sf, THEME_REF.current!); } }
      else if (n.localName === 'br') s += '\n';
    }
    lines.push((lvl > 0 ? '  '.repeat(lvl) + '– ' : '') + s);
  }
  return { text: lines.join('\n'), color, size, align, bold, italic, font };
}
const THEME_REF: { current: Theme | null } = { current: null };

function xfrmOf(el: Element | null): { x: number; y: number; w: number; h: number; rot?: number } | undefined {
  const x = el ? (kid(el, 'xfrm') ?? el.getElementsByTagNameNS('*', 'xfrm')[0]) : null;
  if (!x) return undefined;
  const off = kid(x, 'off'), ext = kid(x, 'ext');
  if (!off || !ext) return undefined;
  const rot = atn(x, 'rot');
  return { x: atn(off, 'x') ?? 0, y: atn(off, 'y') ?? 0, w: atn(ext, 'cx') ?? 0, h: atn(ext, 'cy') ?? 0, rot: rot ? rot / 60000 : undefined };
}
const toCanvas = (c: Ctx, g: { x: number; y: number; w: number; h: number }) => ({ x: Math.round(px(c, g.x) + c.offX), y: Math.round(px(c, g.y) + c.offY), w: Math.max(1, Math.round(px(c, g.w))), h: Math.max(1, Math.round(px(c, g.h))) });

/* ---------- placeholder của master/layout ---------- */
function phDefs(c: Ctx, spTree: Element | null, inherit: PhDef[]): PhDef[] {
  const out: PhDef[] = [];
  if (!spTree) return out;
  for (const sp of kids(spTree, 'sp')) {
    const ph = sp.getElementsByTagNameNS('*', 'ph')[0];
    if (!ph) continue;
    const type = at(ph, 'type') ?? 'body'; const idx = at(ph, 'idx') ?? '';
    const g = xfrmOf(kid(sp, 'spPr'));
    const base = inherit.find((p) => (idx && p.idx === idx) || (!idx && p.type === type)) ?? inherit.find((p) => p.type === type) ?? (type === 'ctrTitle' ? inherit.find((p) => p.type === title_) : type === 'subTitle' ? inherit.find((p) => p.type === 'body') : undefined);
    const tx = textOf(kid(sp, 'txBody'));
    const lst = kid(kid(sp, 'txBody'), 'lstStyle');
    const sz = atn(lst?.getElementsByTagNameNS('*', 'defRPr')[0] ?? null, 'sz');
    const def: PhDef = { type, idx, x: g?.x ?? base?.x ?? 0, y: g?.y ?? base?.y ?? 0, w: g?.w ?? base?.w ?? 0, h: g?.h ?? base?.h ?? 0, size: sz ? sz / 100 : tx.size ?? base?.size, align: tx.align ?? base?.align, color: tx.color ?? base?.color };
    out.push(def);
  }
  return out;
}
const title_ = 'title';
const phKind = (type: string): Ph['type'] | null => (type === 'title' || type === 'ctrTitle' ? 'title' : type === 'body' || type === 'subTitle' || type === 'obj' ? 'body' : type === 'pic' ? 'pic' : null);

/* ---------- đọc slide ---------- */
function readShapes(c: Ctx, part: string, spTree: Element, layoutPh: PhDef[], rels: Rel[], s: SlideT, clrMap?: Record<string, string>) {
  let bodyN = 0;
  const idMap = new Map<string, string>();
  for (const n of Array.from(spTree.children)) {
    const ln = n.localName;
    if (ln === 'nvGrpSpPr' || ln === 'grpSpPr' || ln === 'extLst') continue;
    const cNvPr = n.getElementsByTagNameNS('*', 'cNvPr')[0];
    const spid = at(cNvPr, 'id') ?? '';
    const name = at(cNvPr, 'name') ?? '';
    if (ln === 'sp') {
      const ph = n.getElementsByTagNameNS('*', 'ph')[0];
      const spPr = kid(n, 'spPr');
      const tx = textOf(kid(n, 'txBody'));
      if (ph) {
        const type = at(ph, 'type') ?? 'body'; const idx = at(ph, 'idx') ?? '';
        const kind = phKind(type);
        if (type === 'dt' || type === 'ftr' || type === 'sldNum') continue;
        if (kind === 'title') { s.title = tx.text; idMap.set(spid, 'title'); continue; }
        if (kind === 'body') { if (bodyN === 0) { s.body = tx.text; idMap.set(spid, 'body'); } else if (bodyN === 1) { s.body2 = tx.text; idMap.set(spid, 'body2'); } else { const def = layoutPh.find((p) => p.idx === idx) ?? layoutPh.find((p) => p.type === type); const g = xfrmOf(spPr) ?? def; if (g) { const id = uid(); s.shapes.push({ id, kind: 'text', ...toCanvas(c, g), fill: 'transparent', stroke: 'transparent', text: tx.text, name, textSize: tx.size, textColor: tx.color }); idMap.set(spid, id); } } bodyN++; continue; }
        if (kind === 'pic') { const def = layoutPh.find((p) => p.idx === idx); const g = xfrmOf(spPr) ?? def; const blip = n.getElementsByTagNameNS('*', 'blip')[0]; const src = blip ? c.images.get(part)?.get(at(blip, 'embed') ?? '') : undefined; if (g && src) { const id = uid(); s.shapes.push({ id, kind: 'image', ...toCanvas(c, g), fill: 'transparent', stroke: 'transparent', src, name }); idMap.set(spid, id); } continue; }
        continue;
      }
      const g = xfrmOf(spPr);
      if (!g) continue;
      const prst = at(kid(spPr, 'prstGeom'), 'prst') ?? 'rect';
      const isTxBox = at(kid(n, 'nvSpPr') ? kid(kid(n, 'nvSpPr'), 'cNvSpPr') : null, 'txBox') === '1';
      const fill = fillOf(spPr, c.theme, clrMap);
      const stroke = lineOf(spPr, c.theme, clrMap);
      const kind: Shape['kind'] = isTxBox && (!fill || fill === 'transparent') ? 'text' : PRST_TO_KIND[prst] ?? 'rect';
      const id = uid();
      const styleFill = !fill && kid(n, 'style') ? colorOf(kid(kid(n, 'style'), 'fillRef'), c.theme, clrMap) : undefined;
      const styleLine = !stroke && kid(n, 'style') ? colorOf(kid(kid(n, 'style'), 'lnRef'), c.theme, clrMap) : undefined;
      const sh: Shape = { id, kind, ...toCanvas(c, g), rot: g.rot, fill: fill ?? styleFill ?? (kind === 'text' ? 'transparent' : '#' + c.theme.colors.accent1), stroke: stroke ?? styleLine ?? (kind === 'text' ? 'transparent' : '#' + c.theme.colors.accent1), text: tx.text || undefined, name, prst, textColor: tx.color, textSize: tx.size, textAlign: tx.align, bold: tx.bold, italic: tx.italic, font: tx.font };
      if (!(prst in PRST_TO_KIND) && prst !== 'rect') { c.objs['k' + (Object.keys(c.objs).length + 1)] = ser(n); sh.kobj = 'k' + Object.keys(c.objs).length; unsup(c, 'Hình dạng “' + prst + '” (hiển thị gần đúng)'); }
      s.shapes.push(sh); idMap.set(spid, id);
      continue;
    }
    if (ln === 'pic') {
      const g = xfrmOf(kid(n, 'spPr')); if (!g) continue;
      const blip = n.getElementsByTagNameNS('*', 'blip')[0];
      const rid = blip ? at(blip, 'embed') : undefined;
      const src = rid ? c.images.get(part)?.get(rid) : undefined;
      const id = uid();
      if (src) s.shapes.push({ id, kind: 'image', ...toCanvas(c, g), rot: g.rot, fill: 'transparent', stroke: 'transparent', src, name });
      else { const k = 'k' + (Object.keys(c.objs).length + 1); c.objs[k] = ser(n); unsup(c, 'Ảnh/video không hiển thị được'); s.shapes.push({ id, kind: 'keep', ...toCanvas(c, g), fill: 'transparent', stroke: 'transparent', label: 'Ảnh/video', kobj: k, name }); }
      idMap.set(spid, id);
      continue;
    }
    // graphicFrame (bảng, biểu đồ, SmartArt, OLE), nhóm hình, đường nối, AlternateContent…
    const g = xfrmOf(ln === 'grpSp' ? kid(n, 'grpSpPr') : n) ?? xfrmOf(kid(n, 'spPr'));
    const k = 'k' + (Object.keys(c.objs).length + 1);
    c.objs[k] = ser(n);
    if (ln === 'graphicFrame' && g) {
      const uri0 = n.getElementsByTagNameNS('*', 'graphicData')[0]?.getAttribute('uri') ?? '';
      if (uri0.endsWith('/table')) {
        const t = readTable(n, c, clrMap);
        if (t) { const id = uid(); s.shapes.push({ id, kind: 'table', ...toCanvas(c, g), fill: t.fill ?? '#' + c.theme.colors.accent1, stroke: t.stroke ?? '#94a3b8', rows: t.rows, colW: t.colW, hdr: t.hdr, textSize: t.size, name, kobj: k, orig: JSON.stringify({ rows: t.rows, colW: t.colW, hdr: t.hdr }) }); idMap.set(spid, id); continue; }
      }
      if (uri0.endsWith('/chart')) {
        const ch = n.getElementsByTagNameNS('*', 'chart')[0];
        const rid = ch ? at(ch, 'id') : undefined;
        const xml = rid ? c.charts.get(part)?.get(rid) : undefined;
        const spec = xml ? readChart(xml) : null;
        if (spec) { const id = uid(); s.shapes.push({ id, kind: 'chart', ...toCanvas(c, g), fill: 'transparent', stroke: 'transparent', chart: spec, name, kobj: k, orig: JSON.stringify(spec) }); idMap.set(spid, id); continue; }
      }
    }
    let label = 'Đối tượng';
    if (ln === 'graphicFrame') {
      const uri = n.getElementsByTagNameNS('*', 'graphicData')[0]?.getAttribute('uri') ?? '';
      if (uri.endsWith('/table')) { label = 'Bảng'; const rows = Array.from(n.getElementsByTagNameNS('*', 'tr')).map((tr) => Array.from(tr.getElementsByTagNameNS('*', 'tc')).map((tc) => tc.textContent?.trim() ?? '').join(' | ')); label = 'Bảng\n' + rows.join('\n'); unsup(c, 'Bảng (hiển thị chữ, giữ nguyên khi lưu)'); }
      else if (uri.endsWith('/chart')) { label = 'Biểu đồ'; unsup(c, 'Biểu đồ'); }
      else if (uri.includes('diagram')) { label = 'Sơ đồ SmartArt'; unsup(c, 'Sơ đồ SmartArt'); }
      else if (uri.includes('ole')) { label = 'Đối tượng nhúng'; unsup(c, 'Đối tượng nhúng'); }
      else { label = 'Đối tượng đồ họa'; unsup(c, 'Đối tượng đồ họa'); }
    } else if (ln === 'grpSp') { label = 'Nhóm hình'; unsup(c, 'Nhóm hình'); }
    else if (ln === 'cxnSp') { label = ''; unsup(c, 'Đường nối'); }
    else if (ln === 'AlternateContent') { label = 'Đối tượng'; unsup(c, 'Thành phần khác'); }
    else unsup(c, 'Thành phần khác');
    const id = uid();
    s.shapes.push({ id, kind: ln === 'cxnSp' ? 'line' : 'keep', ...(g ? toCanvas(c, g) : { x: 40, y: 40, w: 200, h: 60 }), fill: 'transparent', stroke: ln === 'cxnSp' ? (lineOf(kid(n, 'spPr'), c.theme, clrMap) ?? '#475569') : 'transparent', label, kobj: k, name });
    idMap.set(spid, id);
  }
  // ẩn, liên kết/hành động trên cNvPr của mọi đối tượng
  for (const n of Array.from(spTree.children)) {
    const cNvPr = n.getElementsByTagNameNS('*', 'cNvPr')[0]; if (!cNvPr) continue;
    const sid = idMap.get(at(cNvPr, 'id') ?? ''); const sh = sid ? s.shapes.find((x) => x.id === sid) : undefined; if (!sh) continue;
    if (at(cNvPr, 'hidden') === '1') sh.hidden = true;
    const hl = kid(cNvPr, 'hlinkClick'); if (!hl) continue;
    const action = at(hl, 'action') ?? ''; const rid = at(hl, 'id');
    const jump = /jump=(\w+)/.exec(action)?.[1];
    if (jump) sh.href = ({ nextslide: 'next', previousslide: 'prev', firstslide: 'first', lastslide: 'last' } as Record<string, string>)[jump];
    else if (action.includes('hlinksldjump') && rid) { const r = rels.find((x) => x.id === rid); if (r) sh.href = 'part:' + joinPath(part, r.target); }
    else if (rid) { const r = rels.find((x) => x.id === rid); if (r && r.type === REL('hyperlink')) sh.href = r.target; }
  }
  c.shapeIds.set(part, idMap as unknown as string);
  return idMap;
}

/* ---------- chuyển tiếp, hiệu ứng ---------- */
const TR_MAP: Record<string, string> = { fade: 'Mờ dần', push: 'Đẩy', wipe: 'Quét', split: 'Tách', cover: 'Che', pull: 'Che', reveal: 'Hiện ra', zoom: 'Thu phóng', warp: 'Thu phóng', cut: 'Không', dissolve: 'Mờ dần', blinds: 'Quét', checker: 'Tách', comb: 'Quét', wedge: 'Hiện ra', wheel: 'Hiện ra', newsflash: 'Thu phóng', plus: 'Tách', diamond: 'Tách', circle: 'Tách', random: 'Mờ dần', strips: 'Quét', randomBar: 'Quét' };
const DIR_MAP: Record<string, Transition['dir']> = { l: 'right', r: 'left', u: 'bottom', d: 'top', lu: 'right', ru: 'left', ld: 'right', rd: 'left' };
/* ---------- bảng, biểu đồ ---------- */
function readTable(gf: Element, c: Ctx, clrMap?: Record<string, string>): { rows: string[][]; colW: number[]; hdr: boolean; size?: number; fill?: string; stroke?: string } | null {
  const tbl = gf.getElementsByTagNameNS('*', 'tbl')[0]; if (!tbl) return null;
  const hdr = at(kid(tbl, 'tblPr'), 'firstRow') === '1';
  const grid = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => atn(g, 'w') ?? 1);
  const tot = grid.reduce((a, b) => a + b, 0) || 1;
  let size: number | undefined, fill: string | undefined, stroke: string | undefined;
  const rows = kids(tbl, 'tr').map((tr, ri) => kids(tr, 'tc').map((tc) => {
    const t = textOf(kid(tc, 'txBody')); if (!size && t.size) size = t.size;
    const tcPr = kid(tc, 'tcPr');
    if (ri === 0 && !fill) { const f = fillOf(tcPr, c.theme, clrMap); if (f && f !== 'transparent') fill = f; }
    if (!stroke) { const ln = kid(tcPr, 'lnB') ?? kid(tcPr, 'lnL'); const sf = kid(ln, 'solidFill'); if (sf) stroke = colorOf(sf, c.theme, clrMap); }
    return t.text;
  }));
  if (!rows.length || !rows[0].length) return null;
  const n = Math.max(...rows.map((r) => r.length));
  const colW = (grid.length === n ? grid : Array(n).fill(1)).map((w) => w / (grid.length === n ? tot : n));
  return { rows: rows.map((r) => [...r, ...Array(n - r.length).fill('')]), colW, hdr, size, fill, stroke };
}
function readChart(xml: string): ChartSpec | null {
  try {
    const d = parseXml(xml).documentElement;
    const plot = d.getElementsByTagNameNS('*', 'plotArea')[0]; if (!plot) return null;
    const KINDS: [string, ChartType][] = [['barChart', 'col'], ['bar3DChart', 'col'], ['lineChart', 'line'], ['line3DChart', 'line'], ['pieChart', 'pie'], ['pie3DChart', 'pie'], ['doughnutChart', 'donut'], ['areaChart', 'area'], ['area3DChart', 'area'], ['scatterChart', 'scatter']];
    let el: Element | null = null, type: ChartType = 'col';
    for (const [tag, t] of KINDS) { const e = kid(plot, tag); if (e) { el = e; type = t; break; } }
    if (!el) return null;
    if (type === 'col') { if (at(kid(el, 'barDir'), 'val') === 'bar') type = 'bar'; else if (/stacked/.test(at(kid(el, 'grouping'), 'val') ?? '')) type = 'colStack'; }
    const pts = (e: Element | null): string[] => { if (!e) return []; const lst = e.getElementsByTagNameNS('*', 'pt'); const out: string[] = []; for (const p of Array.from(lst)) { const i = atn(p, 'idx') ?? out.length; out[i] = kid(p, 'v')?.textContent ?? ''; } return Array.from(out, (v) => v ?? ''); };
    let cats: string[] = [];
    const series = kids(el, 'ser').map((ser, i) => {
      const name = pts(kid(ser, 'tx'))[0] ?? kid(ser, 'tx')?.textContent?.trim() ?? `Chuỗi ${i + 1}`;
      const c = pts(kid(ser, 'cat') ?? kid(ser, 'xVal')); if (c.length > cats.length) cats = c;
      const values = pts(kid(ser, 'val') ?? kid(ser, 'yVal')).map((v) => +String(v).replace(',', '.') || 0);
      return { name, values };
    }).filter((s) => s.values.length);
    if (!series.length) return null;
    if (!cats.length) cats = series[0].values.map((_, i) => String(i + 1));
    const chartEl = d.getElementsByTagNameNS('*', 'chart')[0];
    const title = Array.from(kid(chartEl, 'title')?.getElementsByTagNameNS('*', 't') ?? []).map((t) => t.textContent ?? '').join('');
    const legend = kid(chartEl, 'legend');
    const pos = at(kid(legend, 'legendPos'), 'val');
    const spec: ChartSpec = { type, title, cats, series, legend: !legend ? 'none' : pos === 'r' ? 'right' : pos === 't' ? 'top' : 'bottom', labels: Array.from(el.getElementsByTagNameNS('*', 'showVal')).some((x) => at(x, 'val') === '1'), grid: !!plot.getElementsByTagNameNS('*', 'majorGridlines')[0], palette: 'default', w: 560, h: 320 };
    return spec;
  } catch { return null; }
}
function transitionOf(sld: Element): { tr: Transition; raw?: string } {
  let trEl: Element | null = kid(sld, 'transition');
  let raw: string | undefined;
  const ac = kids(sld, 'AlternateContent').find((a) => a.getElementsByTagNameNS('*', 'transition').length);
  if (!trEl && ac) { trEl = kid(ac, 'Choice')?.getElementsByTagNameNS('*', 'transition')[0] ?? ac.getElementsByTagNameNS('*', 'transition')[0] ?? null; raw = ser(ac); }
  else if (trEl) raw = ser(trEl);
  if (!trEl) return { tr: newTransition() };
  const eff = Array.from(trEl.children).find((k) => k.localName !== 'sndAc' && k.localName !== 'extLst');
  const type = eff ? TR_MAP[eff.localName] ?? 'Mờ dần' : 'Không';
  const spd = at(trEl, 'spd'); const durAttr = atn(trEl, 'dur');
  const dur = durAttr !== undefined ? durAttr / 1000 : spd === 'slow' ? 1 : spd === 'fast' ? 0.25 : 0.6;
  const advTm = atn(trEl, 'advTm');
  const dir = DIR_MAP[at(eff, 'dir') ?? ''] ?? 'right';
  return { tr: { type, dir, dur: Math.round(dur * 100) / 100, onClick: at(trEl, 'advClick') !== '0', after: advTm !== undefined ? Math.round(advTm / 1000) : null }, raw };
}
const PRESET_IN: Record<string, string> = { 1: 'Xuất hiện', 10: 'Mờ dần', 2: 'Bay vào', 53: 'Thu phóng', 26: 'Nảy lên', 23: 'Thu phóng', 22: 'Quét' };
const PRESET_EM: Record<string, string> = { 6: 'Phóng to', 35: 'Nhấp nháy', 3: 'Đổi màu chữ', 26: 'Nhấp nháy', 32: 'Nhấp nháy' };
const PRESET_OUT: Record<string, string> = { 1: 'Biến mất', 10: 'Mờ dần ra', 2: 'Bay ra', 53: 'Mờ dần ra' };
const SUBTYPE_DIR: Record<string, Anim['dir']> = { 1: 'top', 2: 'right', 4: 'bottom', 8: 'left', 3: 'right', 6: 'right', 9: 'left', 12: 'left' };
function animsOf(sld: Element, idMap: Map<string, string>): { anims: Anim[]; raw?: string } {
  const timing = kid(sld, 'timing');
  if (!timing) return { anims: [] };
  const anims: Anim[] = [];
  // mỗi hiệu ứng = cTn có presetClass; nodeType trên cTn đó
  for (const cTn of Array.from(timing.getElementsByTagNameNS('*', 'cTn'))) {
    const pc = at(cTn, 'presetClass'); if (!pc) continue;
    const nodeType = at(cTn, 'nodeType') ?? 'clickEffect';
    const pid = at(cTn, 'presetID') ?? '1';
    const sub = at(cTn, 'presetSubtype') ?? '';
    const tgt = cTn.getElementsByTagNameNS('*', 'spTgt')[0];
    const spid = at(tgt, 'spid') ?? '';
    const target = idMap.get(spid);
    if (!target) continue;
    const cls: AnimClass = pc === 'entr' ? 'in' : pc === 'exit' ? 'out' : 'em';
    const effect = (cls === 'in' ? PRESET_IN : cls === 'out' ? PRESET_OUT : PRESET_EM)[pid] ?? (cls === 'in' ? 'Mờ dần' : cls === 'out' ? 'Mờ dần ra' : 'Phóng to');
    // thời lượng: cTn con có dur lớn nhất (bỏ dur="1" của set)
    let dur = 0;
    for (const c2 of Array.from(cTn.getElementsByTagNameNS('*', 'cTn'))) { const d = atn(c2, 'dur'); if (d !== undefined && d > dur) dur = d; }
    const st = cTn.getElementsByTagNameNS('*', 'stCondLst')[0];
    const delay = atn(kid(st, 'cond'), 'delay') ?? 0;
    const byPara = !!cTn.getElementsByTagNameNS('*', 'txEl')[0];
    anims.push({ id: uid(), target, cls, effect, start: nodeType === 'withEffect' ? 'with' : nodeType === 'afterEffect' ? 'after' : 'click', dur: dur ? Math.round(dur) / 1000 : effect === 'Xuất hiện' || effect === 'Biến mất' ? 0.01 : 0.5, delay: Math.round(delay) / 1000, dir: SUBTYPE_DIR[sub] ?? 'bottom', byPara: byPara || undefined });
  }
  // gộp hiệu ứng "theo từng đoạn" (cùng đích body, cùng kiểu, liên tiếp) thành một hiệu ứng byPara
  const merged: Anim[] = [];
  for (const a of anims) {
    const prev = merged[merged.length - 1];
    if (prev && a.byPara && prev.byPara && prev.target === a.target && prev.cls === a.cls && prev.effect === a.effect) continue;
    merged.push(a);
  }
  return { anims: merged, raw: ser(timing) };
}

/* ---------- điểm vào ---------- */
export async function readPptx(buf: ArrayBuffer | Uint8Array): Promise<PptxFile> {
  const zip = await JSZip.loadAsync(buf);
  const text = async (p: string) => { const f = zip.file(p); return f ? await f.async('string') : undefined; };
  const pkgRels = readRels(await text('_rels/.rels'));
  const presPart = (pkgRels.find((r) => r.type === REL('officeDocument'))?.target ?? 'ppt/presentation.xml').replace(/^\//, '');
  const presXml = await text(presPart);
  if (!presXml) throw new Error('Tệp không có phần trình chiếu (ppt/presentation.xml)');
  const pres = parseXml(presXml).documentElement;
  const presRels = readRels(await text(relsPath(presPart)));
  const sz = kid(pres, 'sldSz');
  const cx = atn(sz, 'cx') ?? 12192000, cy = atn(sz, 'cy') ?? 6858000;
  // canvas rộng 960, cao theo tỷ lệ thật của tệp (16:9 → 540, 4:3 → 720)
  const scale = CANVAS_W / cx; // EMU → px canvas
  const offX = 0, offY = 0;
  const canvas = { w: CANVAS_W, h: Math.round((CANVAS_W * cy) / cx) };
  void CANVAS_H;
  const masterRel = presRels.find((r) => r.type === REL('slideMaster'));
  const masterPart = masterRel ? joinPath(presPart, masterRel.target) : 'ppt/slideMasters/slideMaster1.xml';
  const masterRels = readRels(await text(relsPath(masterPart)));
  const themeRel = masterRels.find((r) => r.type === REL('theme'));
  const theme = loadTheme(themeRel ? await text(joinPath(masterPart, themeRel.target)) : undefined);
  THEME_REF.current = theme;
  const c: Ctx = { zip, theme, scale, offX, offY, objs: {}, unsupported: new Map(), images: new Map(), shapeIds: new Map(), charts: new Map() };
  const loadCharts = async (part: string, rels: Rel[]) => {
    const m = new Map<string, string>();
    for (const r of rels) { if (r.type !== REL('chart')) continue; const x = await text(joinPath(part, r.target)); if (x) m.set(r.id, x); }
    c.charts.set(part, m);
  };
  // tác giả nhận xét (kiểu cũ p:cmAuthorLst và kiểu mới p188:authorLst)
  const authors = new Map<string, string>();
  for (const r of presRels) {
    if (!/\/(commentAuthors|authors)$/.test(r.type)) continue;
    const x = await text(joinPath(presPart, r.target)); if (!x) continue;
    const d = parseXml(x);
    for (const a of Array.from(d.getElementsByTagNameNS('*', 'author'))) authors.set(at(a, 'id') ?? '', at(a, 'name') ?? 'Người dùng');
    for (const a of Array.from(d.getElementsByTagNameNS('*', 'cmAuthor'))) authors.set(at(a, 'id') ?? '', at(a, 'name') ?? 'Người dùng');
  }
  const commentsOf = async (part: string, rels: Rel[]): Promise<Comment[]> => {
    const out: Comment[] = [];
    for (const r of rels) {
      if (!/\/comments$/.test(r.type)) continue;
      const x = await text(joinPath(part, r.target)); if (!x) continue;
      const d = parseXml(x);
      for (const cm of Array.from(d.getElementsByTagNameNS('*', 'cm'))) {
        const author = authors.get(at(cm, 'authorId') ?? '') ?? 'Người dùng';
        const time = at(cm, 'dt') ?? at(cm, 'created') ?? new Date().toISOString();
        const textEl = kid(cm, 'text'); const txt = textEl ? textEl.textContent ?? '' : Array.from(cm.getElementsByTagNameNS('*', 't')).map((t) => t.textContent ?? '').join('');
        const pos = kid(cm, 'pos'); const px0 = atn(pos, 'x') ?? 0, py0 = atn(pos, 'y') ?? 0;
        // p:pos của nhận xét kiểu cũ tính theo 1/8 pt; kiểu mới theo EMU
        const big = px0 > 100000 || py0 > 100000;
        const x1 = big ? px(c, px0) : (px0 / 8) * (96 / 72), y1 = big ? px(c, py0) : (py0 / 8) * (96 / 72);
        out.push({ id: uid(), author, text: txt.trim(), time, x: Math.max(0, Math.min(CANVAS_W - 40, Math.round(x1))), y: Math.max(0, Math.min(canvas.h - 24, Math.round(y1))) });
      }
    }
    return out;
  };
  const loadImages = async (part: string, rels: Rel[]) => {
    const m = new Map<string, string>();
    for (const r of rels) {
      if (r.type !== REL('image') || r.mode === 'External') continue;
      const p = joinPath(part, r.target); const f = zip.file(p); if (!f) continue;
      const ext = p.slice(p.lastIndexOf('.') + 1).toLowerCase(); const mime = MIME[ext];
      if (!mime || ['emf', 'wmf', 'tif', 'tiff'].includes(ext)) continue;
      m.set(r.id, `data:${mime};base64,${bytesToB64(await f.async('uint8array'))}`);
    }
    c.images.set(part, m);
  };
  // master
  const masterXml = await text(masterPart);
  const masterEl = masterXml ? parseXml(masterXml).documentElement : null;
  const clrMap: Record<string, string> = {};
  const cm = masterEl ? kid(masterEl, 'clrMap') : null;
  if (cm) for (const a of Array.from(cm.attributes)) clrMap[a.name] = a.value;
  const masterTree = masterEl ? kid(kid(masterEl, 'cSld'), 'spTree') : null;
  const masterPh = phDefs(c, masterTree, []);
  const titleStyle = masterEl?.getElementsByTagNameNS('*', 'titleStyle')[0];
  const bodyStyle = masterEl?.getElementsByTagNameNS('*', 'bodyStyle')[0];
  const lvl1 = (st?: Element) => st?.getElementsByTagNameNS('*', 'lvl1pPr')[0];
  const defRPr = (st?: Element) => lvl1(st)?.getElementsByTagNameNS('*', 'defRPr')[0];
  const titleColor = colorOf(kid(defRPr(titleStyle) ?? null, 'solidFill'), theme, clrMap) ?? '#' + theme.colors[clrMap.tx1 ?? 'dk1'];
  const textColor = colorOf(kid(defRPr(bodyStyle) ?? null, 'solidFill'), theme, clrMap) ?? '#' + theme.colors[clrMap.tx1 ?? 'dk1'];
  const bgEl = masterEl ? kid(kid(masterEl, 'cSld'), 'bg') : null;
  const bg = fillOf(kid(bgEl, 'bgPr'), theme, clrMap) ?? (kid(bgEl, 'bgRef') ? colorOf(kid(bgEl, 'bgRef'), theme, clrMap) : undefined) ?? '#' + theme.colors[clrMap.bg1 ?? 'lt1'];
  const titleFontRaw = at(defRPr(titleStyle)?.getElementsByTagNameNS('*', 'latin')[0], 'typeface');
  const bodyFontRaw = at(defRPr(bodyStyle)?.getElementsByTagNameNS('*', 'latin')[0], 'typeface');
  const resolveFont = (f: string | undefined, def: string) => (!f ? def : f.startsWith('+mj') ? theme.major : f.startsWith('+mn') ? theme.minor : f);
  const master: Master = { bg: bg === 'transparent' ? '#ffffff' : bg, titleColor, textColor, accent: '#' + theme.colors.accent1, titleFont: resolveFont(titleFontRaw, theme.major), bodyFont: resolveFont(bodyFontRaw, theme.minor), showBar: false, logo: '', showLogo: false };
  const masterHf = kid(masterEl, 'hf');
  // layouts
  const layouts: Layout[] = [];
  const layoutParts: Record<string, string> = {};
  const layoutPhMap = new Map<string, PhDef[]>();
  const LK: Record<string, LayoutKind> = { title: 'title', obj: 'content', tx: 'content', secHead: 'section', twoObj: 'two', twoTxTwoObj: 'compare', twoColTx: 'two', titleOnly: 'titleOnly', blank: 'blank', picTx: 'picture', objTx: 'content', vertTx: 'content', vertTitleAndTx: 'content' };
  const masterLayoutRels = masterRels.filter((r) => r.type === REL('slideLayout'));
  let footerText = '';
  let dateAuto = true;
  let anyDt = false, anyNum = false, anyFtr = false;
  for (const r of masterLayoutRels) {
    const part = joinPath(masterPart, r.target);
    const xml = await text(part); if (!xml) continue;
    const el = parseXml(xml).documentElement;
    const tree = kid(kid(el, 'cSld'), 'spTree');
    const defs = phDefs(c, tree, masterPh);
    const id = part.replace(/^.*\//, '').replace(/\.xml$/, '');
    layoutParts[id] = part; layoutPhMap.set(id, defs);
    const ph: Ph[] = [];
    let bodies = 0;
    for (const d of defs) {
      const k = phKind(d.type);
      if (!k) { if (d.type === 'ftr') { /* nội dung chân trang nằm ở slide */ } continue; }
      if (k === 'body' && bodies > 1) { continue; }
      const type: Ph['type'] = k === 'body' ? (bodies++ === 0 ? 'body' : 'body2') : k;
      const g = toCanvas(c, d);
      const titleSz = defRPr(titleStyle) ? (atn(defRPr(titleStyle)!, 'sz') ?? 4400) / 100 : 44;
      const bodySz = defRPr(bodyStyle) ? (atn(defRPr(bodyStyle)!, 'sz') ?? 2800) / 100 : 28;
      ph.push({ type, ...g, size: Math.round((d.size ?? (k === 'title' ? titleSz : bodySz)) * scale * 12700), align: d.align === 'center' ? 'center' : 'left' });
    }
    const kind = LK[at(el, 'type') ?? ''] ?? 'custom';
    const hf = kid(el, 'hf');
    const showFooter = defs.some((d) => d.type === 'ftr' || d.type === 'sldNum' || d.type === 'dt') && at(hf, 'ftr') !== '0';
    layouts.push({ id, name: at(kid(kid(el, 'cSld'), 'spTree') ? kid(el, 'cSld') : null, 'name') || LAYOUT_NAMES[kind] || id, kind, ph, showFooter, hideBg: at(el, 'showMasterSp') === '0' ? true : undefined });
  }
  // slides theo thứ tự sldIdLst
  const slides: SlideT[] = [];
  const sldIds = kids(kid(pres, 'sldIdLst'), 'sldId');
  const idToSlide = new Map<string, SlideT>();
  const noteOf = async (part: string, rels: Rel[]) => {
    const nr = rels.find((r) => r.type === REL('notesSlide')); if (!nr) return '';
    const xml = await text(joinPath(part, nr.target)); if (!xml) return '';
    const el = parseXml(xml).documentElement;
    for (const sp of Array.from(el.getElementsByTagNameNS('*', 'sp'))) { const ph = sp.getElementsByTagNameNS('*', 'ph')[0]; if (ph && at(ph, 'type') === 'body') return textOf(kid(sp, 'txBody')).text; }
    return '';
  };
  for (const sid of sldIds) {
    const rid = at(sid, 'id') === undefined ? '' : (Array.from(sid.attributes).find((a) => a.localName === 'id' && a.namespaceURI)?.value ?? at(sid, 'id') ?? '');
    const rel = presRels.find((r) => r.id === rid); if (!rel) continue;
    const part = joinPath(presPart, rel.target);
    const xml = await text(part); if (!xml) continue;
    const rels = readRels(await text(relsPath(part)));
    await loadImages(part, rels);
    await loadCharts(part, rels);
    const el = parseXml(xml).documentElement;
    const lrel = rels.find((r) => r.type === REL('slideLayout'));
    const layoutId = lrel ? joinPath(part, lrel.target).replace(/^.*\//, '').replace(/\.xml$/, '') : layouts[0]?.id ?? 'content';
    const s: SlideT = { id: uid(), layout: layoutId, title: '', body: '', body2: '', notes: '', shapes: [], anims: [], transition: newTransition(), part };
    if (at(el, 'show') === '0') s.hidden = true;
    const tree = kid(kid(el, 'cSld'), 'spTree');
    const idMap = tree ? readShapes(c, part, tree, layoutPhMap.get(layoutId) ?? [], rels, s, clrMap) : new Map<string, string>();
    // chân trang riêng của slide
    if (tree) for (const sp of kids(tree, 'sp')) { const ph = sp.getElementsByTagNameNS('*', 'ph')[0]; if (ph && at(ph, 'type') === 'ftr') { anyFtr = true; const t = textOf(kid(sp, 'txBody')).text; if (t && !footerText) footerText = t; } if (ph && at(ph, 'type') === 'dt') { anyDt = true; const fld = sp.getElementsByTagNameNS('*', 'fld')[0]; if (!fld) dateAuto = false; } if (ph && at(ph, 'type') === 'sldNum') anyNum = true; }
    const { tr, raw } = transitionOf(el); s.transition = tr; s.trRaw = raw; s.trOrig = JSON.stringify(tr);
    const { anims, raw: tRaw } = animsOf(el, idMap); s.anims = anims; s.timingRaw = tRaw; s.animsOrig = JSON.stringify(anims.map((a) => ({ ...a, id: '' })));
    const bgS = kid(kid(el, 'cSld'), 'bg'); if (bgS) s.bgRaw = ser(bgS);
    s.notes = await noteOf(part, rels);
    const cms = await commentsOf(part, rels); if (cms.length) { s.comments = cms; s.cmtOrig = JSON.stringify(cms); }
    slides.push(s); idToSlide.set(at(sid, 'id') ?? '', s);
  }
  // liên kết tới trang chiếu: đổi phần → số thứ tự
  for (const sl of slides) for (const sh of sl.shapes) if (sh.href?.startsWith('part:')) { const i = slides.findIndex((x) => x.part === sh.href!.slice(5)); sh.href = i >= 0 ? `slide:${i + 1}` : undefined; }
  // phần (section)
  const secLst = pres.getElementsByTagNameNS('*', 'sectionLst')[0];
  if (secLst) for (const sec of kids(secLst, 'section')) { const first = kids(kid(sec, 'sldIdLst'), 'sldId')[0]; const s = first ? idToSlide.get(at(first, 'id') ?? '') : undefined; if (s) s.section = at(sec, 'name') ?? 'Phần'; }
  // đầu/chân trang
  // chân trang chỉ hiện khi slide thật sự có khung đó (như PowerPoint)
  const hf: HF = { date: anyDt && at(masterHf, 'dt') !== '0', dateAuto, dateFixed: new Date().toLocaleDateString('vi-VN'), num: anyNum && at(masterHf, 'sldNum') !== '0', footer: anyFtr && !!footerText, footerText, notOnTitle: true };
  if (!slides.length) slides.push({ id: uid(), layout: layouts[0]?.id ?? 'content', title: '', body: '', body2: '', notes: '', shapes: [], anims: [], transition: newTransition() });
  const title = await text('docProps/core.xml').then((x) => (x ? parseXml(x).getElementsByTagNameNS('*', 'title')[0]?.textContent ?? undefined : undefined));
  const bytes = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  return { slides, master, layouts, hf, size: { cx, cy }, canvas, scale, offX, offY, keep: bytes, objs: c.objs, unsupported: Array.from(c.unsupported.entries()).map(([k, n]) => (n > 1 ? `${k} (${n})` : k)), title, layoutParts, masterPart };
}
const LAYOUT_NAMES: Record<string, string> = { title: 'Trang tiêu đề', content: 'Tiêu đề và nội dung', section: 'Đầu mục phần', two: 'Hai nội dung', compare: 'So sánh', titleOnly: 'Chỉ tiêu đề', blank: 'Trống', picture: 'Ảnh có chú thích', custom: 'Bố cục' };
