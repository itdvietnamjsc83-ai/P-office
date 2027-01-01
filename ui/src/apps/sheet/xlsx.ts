/* Bộ đọc/ghi XLSX (SpreadsheetML, ECMA-376) của P.Office Sheet – không dùng thư viện ngoài trừ JSZip.
   Ánh xạ theo Kế hoạch Mục 5.16. Nguyên tắc: không từ chối tệp; phần chưa hỗ trợ được giữ nguyên khi lưu lại
   (ghi đè lên gói gốc, chỉ thay các phần P.Office hiểu). */
import { progStep, progZip } from '../../shell/save-progress';
import { officeFontsReady } from '../../shell/compat-fonts';
import { pivotChartRefs, pivotOf } from './pivot-chart';
import { hfPicSig, readHfVml, usedHfPics, writeHfVml } from './hf-pic';
import type { HfPic } from './model';
import { baseOf, vkey, type ExtBook, type ExtVals } from './ext-links';
import JSZip from 'jszip';
import type { SheetData, Cell, Style, Rect, CF, CfFmt, CfVo, Valid, Outline, Setup, BorderK, TableDef, NamedStyle, StyleCat, SheetProt, CustomView, CvSnap, Thread, CmtPost, TsDef } from './model';
import { dtBlocks, dtFormula, parseDt } from './data-table';
import { readScen, scenXml } from './scenario';
import { tsDefs } from './ts-custom';
import type { TsColor, TsDxf } from './table-styles-data';
import { newCmtId, RH, colStyleOf, type ColFmt } from './model';
import { builtinStyles, customStyles, findStyle } from './cell-styles';
import { cfValue, fmtOfRule } from './cf';
import { BORDER_KS, baseColPx, defaultSetup, fw2px, guessMdw, mdwOf, px2fw, px2pt, pt2px, scaleOf, type PatternK } from './model';
import { xlsxNumCode } from '../numfmt';
import { DEFAULT_THEME, applyTint, themeXml } from './theme';
import { filterRectOf, ownsFilter, tablesOf } from './table-style';
import { protXml, readProt } from './protect';
import { addr, canCalc, display, parseAddr, colName, shiftFormula, parseDate, XL_COLS, XL_ROWS } from '../formula';
import { parseAreas } from './print';
import { textLooksTyped } from './entry';
import { fromXlfn, toXlfn } from './xlfn';
import { collapsedRows, fromLevels, maxLevel, summaryRow, toLevels } from './outline';
import { MIME_EXT, buildDrawing, drawingRelsXml, geomOf, patchChartRefs, readDrawing, resolveChartRefs } from './drawing';
import { b64ToBytes, bytesToB64, imageSize } from '../writer/docx-common';
import { CHART_CT } from '../ooxml/chart-xml';
import { autofitLoadedRows, lineHeight } from './fit';
import type { Rel } from '../writer/docx-common';
import type { Stroke, Slicer, SheetViewSt } from './model';
import type { Pivot } from './pivot';
import { PV_MARK, pivotXml } from './pivot-xlsx';
import { CT_SLICER, CT_SLICER_CACHE, REL_SLICER, REL_SLICER_CACHE, dropMine, dropTabs, isSlicerName, planSlicers, pvCacheXml, scanSlicers, slicerExt, slicersXml, tblCacheXml } from './slicer-xlsx';
import { SPARK_EXT_URI, readSparkGroups, sparkExtXml } from './sparkline';
import { noDirs } from '../../shell/zip-clean';

/* ---------- tiện ích XML ---------- */
const parseXml = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml');
const kids = (el: Element | null | undefined, name: string): Element[] => (el ? Array.from(el.children).filter((k) => k.localName === name) : []);
const kid = (el: Element | null | undefined, name: string): Element | null => kids(el, name)[0] ?? null;
const at = (el: Element | null | undefined, name: string): string | undefined => (el?.getAttribute(name) ?? undefined);
const atn = (el: Element | null | undefined, name: string): number | undefined => { const v = at(el, name); return v === undefined ? undefined : +v; };
const ser = (el: Element) => new XMLSerializer().serializeToString(el);
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unesc = (s: string) => s.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
const escT = (s: string) => esc(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
const xmlSpace = (s: string) => (/^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : '');
const joinPath = (base: string, target: string) => {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
  return parts.join('/');
};
const dirOf = (p: string) => p.slice(0, p.lastIndexOf('/') + 1);

const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** siêu dữ liệu riêng P.Office theo trang tính (poffice.json) */
type SheetMeta = { /** PivotChart: [thứ tự biểu đồ, PivotTable, ẩn nút trường] */ pch?: [number, string, 0 | 1][]; ink?: Stroke[]; checks?: string[]; pivots?: Pivot[]; slicers?: Slicer[]; /** cỡ hàng, cột (S86, S99): công tắc đang bật (on), tắt hẳn (off, tệp cũ), cột và hàng giữ cỡ */ sz?: { on?: ('fitRows' | 'fitCols' | 'full')[]; off?: ('fitRows' | 'fitCols' | 'full')[]; c?: number[]; r?: number[] } };
/** quan hệ tới phần siêu dữ liệu riêng của P.Office trong gói XLSX */
const PO_REL = 'http://poffice.vn/2026/relationships/sheetMeta';
const REL_TC = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const REL_PERSON = 'http://schemas.microsoft.com/office/2017/10/relationships/person';
const TC_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const REL = (t: string) => `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${t}`;
const MEDIA_CT: Record<string, string> = { png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp', bmp: 'image/bmp' };
const CT = {
  drawing: 'application/vnd.openxmlformats-officedocument.drawing+xml',
  sheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  wb: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  styles: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
  sst: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
  comments: 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
  table: 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
  pivotTable: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml',
  pivotCache: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
  pivotRecords: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml',
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
};

type Rels = Record<string, { type: string; target: string; mode?: string }>;
const readRels = (xml?: string): Rels => {
  const out: Rels = {};
  if (!xml) return out;
  kids(parseXml(xml).documentElement, 'Relationship').forEach((r) => { out[at(r, 'Id')!] = { type: at(r, 'Type')!, target: at(r, 'Target')!, mode: at(r, 'TargetMode') }; });
  return out;
};
const relsPath = (part: string) => dirOf(part) + '_rels/' + part.slice(part.lastIndexOf('/') + 1) + '.rels';

/* ---------- màu ---------- */
const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
function colorOf(el: Element | null, theme: string[]): string | undefined {
  if (!el) return undefined;
  const rgb = at(el, 'rgb'), idx = atn(el, 'indexed'), th = atn(el, 'theme'), tint = atn(el, 'tint') ?? 0;
  let hex: string | undefined;
  if (rgb) hex = rgb.length === 8 ? rgb.slice(2) : rgb;
  else if (idx !== undefined) hex = INDEXED[idx] ?? (idx === 64 || idx === 65 ? undefined : '000000'); // 64/65 = màu hệ thống (chữ/nền)
  else if (th !== undefined) hex = theme[th] ?? DEFAULT_THEME[th];
  if (!hex) return undefined;
  if (tint) hex = applyTint(hex, tint);
  return '#' + hex.toUpperCase();
}
const hex6 = (c: string) => (c.startsWith('#') ? c.slice(1) : c).toUpperCase().padStart(6, '0').slice(-6);
const argb = (c: string) => 'FF' + hex6(c);

function readTheme(xml?: string): string[] {
  if (!xml) return DEFAULT_THEME;
  const doc = parseXml(xml);
  const scheme = doc.getElementsByTagNameNS('*', 'clrScheme')[0];
  if (!scheme) return DEFAULT_THEME;
  const get = (name: string) => { const e = Array.from(scheme.children).find((k) => k.localName === name); const c = e?.firstElementChild; if (!c) return undefined; return c.localName === 'sysClr' ? at(c, 'lastClr') : at(c, 'val'); };
  const names = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  return names.map((n, i) => (get(n) ?? DEFAULT_THEME[i]).toUpperCase());
}

/* ---------- định dạng số ---------- */
const BUILTIN_FMT: Record<number, string> = { 0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??', 14: 'dd/mm/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'dd/mm/yyyy h:mm', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@' };
/** mã numFmt → fmt của P.Office */
export function fmtFromCode(code: string): string | undefined {
  const c = code.trim();
  if (!c || /^general$/i.test(c)) return undefined;
  if (c === '@') return 'text';
  const pct = /^0(?:\.(0+))?%$/.exec(c); if (pct) return 'percent' + (pct[1]?.length ?? 0);
  if (c === '#,##0') return 'int';
  if (c === 'dd/mm/yyyy' || c === 'd/m/yyyy' || c === 'dd/mm/yy') return 'date';
  const cur = /^#,##0(?:\.(0+))?\s*(?:"₫"|\[\$₫-42A\]|"đ"|\\₫)$/.exec(c); if (cur) return 'currency' + (cur[1]?.length ?? 0);
  return 'c:' + c;
}
/** fmt của P.Office → mã numFmt */
export function codeFromFmt(fmt?: string): string {
  if (!fmt) return 'General';
  if (fmt === 'text') return '@';
  if (fmt === 'int') return '#,##0';
  if (fmt === 'date') return 'dd/mm/yyyy';
  if (fmt.startsWith('c:')) return fmt.slice(2);
  const m = /^(number|currency|percent)(\d)?$/.exec(fmt);
  if (!m) return 'General';
  const d = m[2] !== undefined ? +m[2] : m[1] === 'number' ? 2 : 0;
  const dec = d ? '.' + '0'.repeat(d) : '';
  if (m[1] === 'percent') return `0${dec}%`;
  if (m[1] === 'currency') return `#,##0${dec} "₫"`;
  return `#,##0${dec}`;
}
/** id dựng sẵn cho mã số (không dùng id ngày giờ 14–22, 45–47 vì phụ thuộc ngôn ngữ của Excel) */
const builtinIdOf = (code: string): number | undefined => { for (const k in BUILTIN_FMT) if (BUILTIN_FMT[k] === code && !((+k >= 14 && +k <= 22) || (+k >= 45 && +k <= 47))) return +k; return undefined; };

/* ---------- kiểu ô ---------- */
interface XfInfo { style: Style; numFmt?: string }
const dtAttr = (g: (k: string) => string | null | undefined) => { const on = (k: string) => g(k) === '1' || g(k) === 'true', two = on('dt2D'), r1 = g('r1') ?? undefined, r2 = g('r2') ?? undefined; return two ? dtFormula(r1, r2) : on('dtr') ? dtFormula(r1) : dtFormula(undefined, r1); };
const TS_SIDES: [string, 't' | 'b' | 'l' | 'r' | 'h' | 'v'][] = [['left', 'l'], ['right', 'r'], ['top', 't'], ['bottom', 'b'], ['vertical', 'v'], ['horizontal', 'h']];
function readStyles(xml: string | undefined, theme: string[]): { xfs: XfInfo[]; dxfs: CfFmt[]; defFont?: { name: string; size: number }; named?: NamedStyle[]; tstyles?: TsDef[]; defTs?: string; defPvs?: string } {
  if (!xml) return { xfs: [{ style: {} }], dxfs: [] };
  const root = parseXml(xml).documentElement;
  const numFmts: Record<number, string> = { ...BUILTIN_FMT };
  kids(kid(root, 'numFmts'), 'numFmt').forEach((n) => { numFmts[atn(n, 'numFmtId')!] = at(n, 'formatCode') ?? 'General'; });
  const onEl = (e: Element | null) => !!e && at(e, 'val') !== '0' && at(e, 'val') !== 'false';
  const fonts = kids(kid(root, 'fonts'), 'font').map((f) => {
    const uv = kid(f, 'u') ? at(kid(f, 'u'), 'val') ?? 'single' : 'none';
    const va = at(kid(f, 'vertAlign'), 'val');
    return {
      b: onEl(kid(f, 'b')), i: onEl(kid(f, 'i')), u: uv !== 'none', ul: uv === 'double' ? 'double' as const : uv === 'singleAccounting' ? 'acc' as const : uv === 'doubleAccounting' ? 'dacc' as const : undefined,
      strike: onEl(kid(f, 'strike')), va: va === 'superscript' ? 'sup' as const : va === 'subscript' ? 'sub' as const : undefined,
      name: at(kid(f, 'name'), 'val'), size: atn(kid(f, 'sz'), 'val'), color: colorOf(kid(f, 'color'), theme),
    };
  });
  const f0 = { name: fonts[0]?.name ?? 'Calibri', size: fonts[0]?.size ?? 11 };
  // tô: đặc (solid) → màu fgColor; mẫu (pattern) → nền = bgColor, màu mẫu = fgColor (như Excel)
  const fills = kids(kid(root, 'fills'), 'fill').map((f): Style | undefined => {
    const gf = kid(f, 'gradientFill');
    if (gf) {
      const st = kids(gf, 'stop').map((x): [number, string] => [Math.max(0, Math.min(1, atn(x, 'position') ?? 0)), colorOf(kid(x, 'color'), theme) ?? '#000000']);
      if (st.length < 2) return st.length ? { fill: st[0][1] } : undefined;
      return { grad: at(gf, 'type') === 'path' ? { box: ['left', 'right', 'top', 'bottom'].map((k) => atn(gf, k) ?? 0) as [number, number, number, number], st } : { deg: atn(gf, 'degree') ?? 0, st } };
    }
    const p = kid(f, 'patternFill'); const t = at(p, 'patternType');
    if (!p || !t || t === 'none') return undefined;
    if (t === 'solid') { const c = colorOf(kid(p, 'fgColor'), theme); return c ? { fill: c } : undefined; }
    const o: Style = { pat: t as PatternK };
    const bg = colorOf(kid(p, 'bgColor'), theme); if (bg) o.fill = bg;
    const fg = colorOf(kid(p, 'fgColor'), theme); if (fg && fg !== '#000000') o.patC = fg;
    return o;
  });
  const bk = (e: Element | null): BorderK | undefined => { const s = at(e, 'style'); if (!s || s === 'none') return undefined; return (BORDER_KS as string[]).includes(s) ? (s as BorderK) : 'thin'; };
  // viền từng cạnh kèm màu (màu tự động/đen thì bỏ trống)
  const bc = (e: Element | null, k?: BorderK) => { if (!k) return undefined; const c = colorOf(kid(e, 'color'), theme); return c && c !== '#000000' ? c : undefined; };
  const borders = kids(kid(root, 'borders'), 'border').map((b) => {
    const l = kid(b, 'left'), r = kid(b, 'right'), t = kid(b, 'top'), d = kid(b, 'bottom');
    const o: Style = { bl: bk(l), br: bk(r), bt: bk(t), bb: bk(d) };
    o.blC = bc(l, o.bl); o.brC = bc(r, o.br); o.btC = bc(t, o.bt); o.bbC = bc(d, o.bb);
    // đường chéo: một kiểu + một màu, cờ diagonalUp/diagonalDown trên <border>
    const dg = kid(b, 'diagonal'), dk = bk(dg);
    if (dk) { const on = (a: string) => at(b, a) === '1' || at(b, a) === 'true'; if (on('diagonalUp')) o.dgU = dk; if (on('diagonalDown')) o.dgD = dk; if (o.dgU || o.dgD) o.dgC = bc(dg, dk); }
    return o;
  });
  // Kiểu ô có tên: cellStyles (tên, xfId → cellStyleXfs, builtinId)
  const styleXfs = kids(kid(root, 'cellStyleXfs'), 'xf');
  const byBuiltin = new Map(builtinStyles(theme).map((x) => [x.builtin!, x.name]));
  const xfName = new Map<number, string>(); const named: NamedStyle[] = [];
  const offAttr = (x: Element, a: string) => at(x, a) === '0' || at(x, a) === 'false';
  kids(kid(root, 'cellStyles'), 'cellStyle').forEach((cs) => {
    const name = at(cs, 'name'), xid = atn(cs, 'xfId'), bid = atn(cs, 'builtinId');
    if (!name || xid === undefined) return;
    if (bid === 0) return; // Normal
    const known = bid !== undefined ? byBuiltin.get(bid) : undefined;
    if (!xfName.has(xid)) xfName.set(xid, known ?? name);
    if (known || at(cs, 'hidden') === '1') return;
    // kiểu tùy chỉnh (hoặc kiểu dựng sẵn P.Office chưa có như Hyperlink): định nghĩa lấy từ cellStyleXfs
    const sx = styleXfs[xid]; if (!sx) return;
    const full = styleOf(sx);
    const inc: StyleCat[] = [];
    if (!offAttr(sx, 'applyNumberFormat')) inc.push('num'); if (!offAttr(sx, 'applyAlignment')) inc.push('align');
    if (!offAttr(sx, 'applyFont')) inc.push('font'); if (!offAttr(sx, 'applyBorder')) inc.push('border');
    if (!offAttr(sx, 'applyFill')) inc.push('fill'); if (!offAttr(sx, 'applyProtection')) inc.push('prot');
    const pick: Style = {};
    for (const [k, v] of Object.entries(full)) if (v !== undefined) (pick as Record<string, unknown>)[k] = v;
    named.push({ name, ...(bid !== undefined ? { builtin: bid } : {}), inc, s: pick });
  });
  function styleOf(x: Element): Style {
    const st: Style = {};
    const f = fonts[atn(x, 'fontId') ?? 0];
    // phông/cỡ chỉ ghi vào ô khi khác phông mặc định của sổ (phông 0 = kiểu Normal) – không mặc định là Calibri 11
    if (f) {
      if (f.b) st.b = true; if (f.i) st.i = true; if (f.u) st.u = true; if (f.ul) st.ul = f.ul; if (f.strike) st.strike = true; if (f.va) st.va = f.va;
      if (f.name && f.name !== f0.name) st.font = f.name; if (f.size && f.size !== f0.size) st.size = f.size; if (f.color && f.color !== '#000000') st.color = f.color;
    }
    const fill = fills[atn(x, 'fillId') ?? 0]; if (fill) Object.assign(st, fill);
    const bd = borders[atn(x, 'borderId') ?? 0]; if (bd) Object.assign(st, Object.fromEntries(Object.entries(bd).filter(([, v]) => v)));
    const al = kid(x, 'alignment');
    if (al) {
      const h = at(al, 'horizontal');
      if (h === 'left' || h === 'center' || h === 'right' || h === 'fill' || h === 'justify') st.align = h; else if (h === 'centerContinuous') st.align = 'ca'; else if (h === 'distributed') st.align = 'dist';
      const v = at(al, 'vertical'); if (v === 'top' || v === 'bottom' || v === 'justify') st.valign = v; else if (v === 'center') st.valign = 'middle'; else if (v === 'distributed') st.valign = 'dist';
      const rot = atn(al, 'textRotation');
      // XLSX: 1–90 = ngược chiều kim đồng hồ, 91–180 = cùng chiều (90 − giá trị), 255 = chữ xếp dọc
      if (rot) st.rot = rot === 255 ? 255 : rot > 90 ? 90 - rot : rot;
      const ro = at(al, 'readingOrder'); if (ro === '1') st.dir = 'ltr'; else if (ro === '2') st.dir = 'rtl';
      if (at(al, 'wrapText') === '1' || at(al, 'wrapText') === 'true') st.wrap = true;
      if (at(al, 'shrinkToFit') === '1' || at(al, 'shrinkToFit') === 'true') st.shrink = true;
      const ind = atn(al, 'indent'); if (ind) st.indent = ind;
    }
    const pr = kid(x, 'protection');
    if (pr) { const lk = at(pr, 'locked'); if (lk === '0' || lk === 'false') st.unlocked = true; const hd = at(pr, 'hidden'); if (hd === '1' || hd === 'true') st.fhide = true; }
    const fmt = fmtFromCode(numFmts[atn(x, 'numFmtId') ?? 0] ?? 'General');
    if (fmt) st.fmt = fmt;
    return st;
  }
  const xfs = kids(kid(root, 'cellXfs'), 'xf').map((x): XfInfo => {
    const st = styleOf(x);
    const nm = xfName.get(atn(x, 'xfId') ?? 0); if (nm) st.cs = nm;
    return { style: st, numFmt: numFmts[atn(x, 'numFmtId') ?? 0] };
  });
  // định dạng của quy tắc định dạng có điều kiện (dxf): màu chữ, đậm/nghiêng/gạch chân/gạch ngang, nền, viền
  const on = (e: Element | null) => !!e && at(e, 'val') !== '0' && at(e, 'val') !== 'false' && at(e, 'val') !== 'none';
  const dxfs = kids(kid(root, 'dxfs'), 'dxf').map((d): CfFmt => {
    const o: CfFmt = {};
    const f = kid(d, 'font');
    if (f) { const c = colorOf(kid(f, 'color'), theme); if (c) o.color = c; if (on(kid(f, 'b'))) o.b = true; if (on(kid(f, 'i'))) o.i = true; if (on(kid(f, 'u'))) o.u = true; if (on(kid(f, 'strike'))) o.s = true; }
    const pf = kid(kid(d, 'fill'), 'patternFill');
    if (pf && at(pf, 'patternType') !== 'none') { const c = colorOf(kid(pf, 'bgColor'), theme) ?? colorOf(kid(pf, 'fgColor'), theme); if (c) o.fill = c; }
    const bd = kid(d, 'border');
    if (bd) { const side = ['left', 'right', 'top', 'bottom'].map((n) => kid(bd, n)).find((e) => e && at(e, 'style') && at(e, 'style') !== 'none'); if (side) o.border = colorOf(kid(side, 'color'), theme) ?? '#000000'; }
    return o;
  });
  // kiểu bảng, kiểu PivotTable tự tạo (màu theo chủ đề giữ nguyên dạng [chỉ số, tint])
  const tsColor = (e: Element | null): TsColor | undefined => { const th = atn(e, 'theme'); if (th !== undefined) { const t = atn(e, 'tint'); return t ? [th, t] : [th]; } return colorOf(e, theme); };
  const tsEl = kid(root, 'tableStyles'), raws = [...(/<tableStyles[\s\S]*?<\/tableStyles>/.exec(xml)?.[0] ?? '').matchAll(/<tableStyle\b[^>]*?(?:\/>|>[\s\S]*?<\/tableStyle>)/g)].map((m) => m[0]);
  const dx = kids(kid(root, 'dxfs'), 'dxf');
  const tsDxf = (d?: Element): TsDxf => {
    const o: TsDxf = {}; if (!d) return o;
    const f = kid(d, 'font');
    if (f) { const c = tsColor(kid(f, 'color')); if (c) o.c = c; if (on(kid(f, 'b')) || (kid(f, 'b') && !at(kid(f, 'b'), 'val'))) o.b = 1; if (kid(f, 'i') && at(kid(f, 'i'), 'val') !== '0') o.i = 1; if (kid(f, 'u') && at(kid(f, 'u'), 'val') !== 'none') o.u = 1; if (kid(f, 'strike') && at(kid(f, 'strike'), 'val') !== '0') o.s = 1; }
    const pf = kid(kid(d, 'fill'), 'patternFill'), gf = kid(kid(d, 'fill'), 'gradientFill');
    if (pf && at(pf, 'patternType') !== 'none') { const c = at(pf, 'patternType') === 'solid' ? tsColor(kid(pf, 'fgColor')) ?? tsColor(kid(pf, 'bgColor')) : tsColor(kid(pf, 'bgColor')) ?? tsColor(kid(pf, 'fgColor')); if (c) o.f = c; }
    else if (gf) { const c = tsColor(kid(kid(gf, 'stop'), 'color')); if (c) o.f = c; }
    const bd = kid(d, 'border');
    if (bd) for (const [n, k] of TS_SIDES) { const e = kid(bd, n), st = at(e, 'style'); if (st && st !== 'none') (o.bd ??= {})[k] = [st, tsColor(kid(e, 'color')) ?? '#000000']; }
    return o;
  };
  const tstyles = kids(tsEl, 'tableStyle').map((t, i): TsDef => {
    const el: TsDef['el'] = {};
    kids(t, 'tableStyleElement').forEach((e) => { const id = atn(e, 'dxfId'), n = atn(e, 'size'); el[at(e, 'type') ?? ''] = { ...(id !== undefined ? tsDxf(dx[id]) : {}), ...(n && n > 1 ? { n } : {}) }; });
    const pv = at(t, 'pivot') !== '0', tb = at(t, 'table') !== '0';
    return { name: at(t, 'name') ?? '', kind: pv && tb ? 'both' : pv ? 'pivot' : 'table', el, raw: raws[i] };
  }).filter((t) => t.name);
  return { xfs: xfs.length ? xfs : [{ style: {} }], dxfs, defFont: f0, named, tstyles, defTs: at(tsEl, 'defaultTableStyle') ?? undefined, defPvs: at(tsEl, 'defaultPivotStyle') ?? undefined };
}

/* ---------- chuỗi dùng chung ---------- */
function readSst(xml?: string): string[] {
  if (!xml) return [];
  return kids(parseXml(xml).documentElement, 'si').map((si) => Array.from(si.getElementsByTagNameNS('*', 't')).filter((t) => t.parentElement?.localName !== 'rPh').map((t) => t.textContent ?? '').join(''));
}

/* ---------- đầu/chân trang ---------- */
const hfToP = (s: string) => s.replace(/&\[Tab\]/gi, '&A').replace(/&\[Page\]/gi, '&P').replace(/&\[Pages\]/gi, '&N').replace(/&\[Date\]/gi, '&D').replace(/&\[Time\]/gi, '&T').replace(/&\[File\]/gi, '&F').replace(/&\[Path\]/gi, '&Z').replace(/&\[(Ảnh|Picture)\]/gi, '&G');
/* Đầu/chân trang XLSX giữ nguyên ba phần trái/giữa/phải (&L &C &R) và mã phông chữ (&"Arial,Bold" &12 &B…) để mở/lưu
   không mất định dạng như Excel; mã trường đổi sang dạng dễ đọc (&P → &[Page]…). Chỉ có phần giữa thì bỏ &C. */
const HF_FIELD: Record<string, string> = { '&&': '&&', '&A': '&[Tab]', '&P': '&[Page]', '&N': '&[Pages]', '&D': '&[Date]', '&T': '&[Time]', '&F': '&[File]', '&Z': '&[Path]', '&G': '&[Ảnh]' };
const hfFromX = (s: string | undefined) => {
  if (!s) return '';
  const conv = s.replace(/&"[^"]*"|&&|&[APNDTFZG]/g, (m) => HF_FIELD[m] ?? m);
  const m = /^&C((?:(?!&[LCR]).)*)$/s.exec(conv);
  return m ? m[1] : conv;
};
const hfToX = (s: string) => (/&[LCR]/.test(s) ? hfToP(s) : '&C' + hfToP(s));
const PAPER_ID: Record<Setup['paper'], number> = { Letter: 1, A3: 8, A4: 9, A5: 11 };

/* ---------- kết quả đọc ---------- */
export interface XlsxFile {
  book: SheetData[];
  names: Record<string, string>;
  active: number;
  /** tên các thành phần chưa hỗ trợ (hiện trên thanh thông tin) */
  unsupported: string[];
  /** gói gốc để giữ nguyên các phần chưa hỗ trợ khi lưu lại */
  keep?: ArrayBuffer;
  /** Bảo vệ sổ làm việc (cấu trúc) */
  wbProt?: SheetProt;
  /** Dạng xem tùy chỉnh */
  views?: CustomView[];
  /** Giá trị lưu sẵn của sổ ngoài (xl/externalLinks): khóa '[n]tên trang' viết thường → ô → giá trị.
      Excel hiện các tham chiếu '[n]Trang'!A1 bằng giá trị này khi chưa mở sổ nguồn */
  ext?: Record<string, Record<string, ExtVal>>;
  /** các sổ ngoài theo thứ tự [n] */ extBooks?: ExtBook[];
}
export type ExtVal = number | string | boolean | { err: string };


/** Đọc tệp .xlsx / .xlsm */
const xmlUnesc = (t: string) => t.replace(/&(lt|gt|quot|apos|amp|#x([0-9a-f]+)|#(\d+));/gi, (_, n: string, h?: string, d?: string) =>
  h ? String.fromCodePoint(parseInt(h, 16)) : d ? String.fromCodePoint(+d) : ({ lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' } as Record<string, string>)[n.toLowerCase()]);
/** Đọc giá trị lưu sẵn của một sổ ngoài (đọc bằng biểu thức chính quy – sổ dự toán có hàng trăm tệp liên kết) */
function readExtLink(x: string, n: number, out: Record<string, Record<string, ExtVal>>): string[] {
  const names: string[] = [];
  const sn = x.match(/<(?:\w+:)?sheetNames>([\s\S]*?)<\/(?:\w+:)?sheetNames>/);
  if (sn) for (const m of sn[1].matchAll(/<(?:\w+:)?sheetName\s+val="([^"]*)"/g)) names.push(xmlUnesc(m[1]));
  for (const sd of x.matchAll(/<(?:\w+:)?sheetData\s+([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?sheetData>)/g)) {
    if (sd[2] === undefined) continue;
    const id = sd[1].match(/sheetId="(\d+)"/); if (!id || names[+id[1]] === undefined) continue;
    const cells: Record<string, ExtVal> = {};
    for (const c of sd[2].matchAll(/<(?:\w+:)?cell\s+([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?cell>)/g)) {
      const r = c[1].match(/\br="([A-Z]+\d+)"/); if (!r) continue;
      const t = c[1].match(/\bt="(\w+)"/)?.[1] ?? 'n';
      const v = c[2]?.match(/<(?:\w+:)?v>([\s\S]*?)<\/(?:\w+:)?v>/)?.[1]; if (v === undefined) continue;
      const tv = xmlUnesc(v);
      cells[r[1]] = t === 'n' ? (Number(tv) || 0) : t === 'b' ? tv === '1' || tv === 'true' : t === 'e' ? { err: tv } : tv;
    }
    out[`[${n}]${names[+id[1]]}`.toLowerCase()] = cells;
  }
  return names;
}
const extVal = (v: ExtVal) => (typeof v === 'object' ? ` t="e"><v>${escT(v.err)}</v>` : typeof v === 'number' ? `><v>${v}</v>` : typeof v === 'boolean' ? ` t="b"><v>${v ? 1 : 0}</v>` : ` t="str"><v>${escT(v)}</v>`);
/** giá trị lưu kèm của sổ ngoài số n */
function extData(n: number, sheets: string[], vals: ExtVals): string {
  const out = sheets.map((s, i) => {
    const rows = new Map<number, [number, string][]>(); for (const [a, v] of Object.entries(vals[vkey(n, s)] ?? {})) { const p = parseAddr(a); if (!p) continue; let l = rows.get(p[0]); if (!l) rows.set(p[0], (l = [])); l.push([p[1], `<cell r="${a}"${extVal(v)}</cell>`]); }
    return `<sheetData sheetId="${i}"${vals[vkey(n, s)] ? '' : ' refreshError="1"'}>${[...rows].sort((a, b) => a[0] - b[0]).map(([r, l]) => `<row r="${r + 1}">${l.sort((a, b) => a[0] - b[0]).map((x) => x[1]).join('')}</row>`).join('')}</sheetData>`;
  });
  return `<sheetDataSet>${out.join('')}</sheetDataSet>`;
}
/** Một ô thô trong sheetData */
const arrPart = (main: string, i: number, j: number) => `=INDEX(${main.slice(1)},${i + 1},${j + 1})`;
interface RawCell { r: string; t?: string; s?: number; v: string; f?: { t?: string; si?: string; x: string; ref?: string; dt?: string }; is?: string }
const unXml = (t: string) => (t.includes('&') ? t.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(lt|gt|amp|quot|apos));/gi, (m, h, d, n) => (h ? String.fromCodePoint(parseInt(h, 16)) : d ? String.fromCodePoint(+d) : ({ lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" } as Record<string, string>)[String(n).toLowerCase()] ?? m)) : t).replace(/\r\n?/g, '\n');
/** Thuộc tính của một thẻ, từ phần chữ giữa tên thẻ và dấu > */
const attrOf = (s: string, n: string): string | undefined => {
  for (let i = s.indexOf(n); i > 0; i = s.indexOf(n, i + 1)) {
    if (s.charCodeAt(i - 1) > 32) continue;
    let j = i + n.length; while (s.charCodeAt(j) <= 32) j++;
    if (s[j] !== '=') continue;
    j++; while (s.charCodeAt(j) <= 32) j++;
    const q = s[j]; if (q !== '"' && q !== "'") continue;
    const e = s.indexOf(q, j + 1); if (e < 0) return undefined;
    return unXml(s.slice(j + 1, e));
  }
  return undefined;
};
/** Tách phần <sheetData> khỏi XML của trang; trả null khi tệp viết khác thường (tiền tố không gian tên, chú thích, CDATA…) → đọc bằng cây XML */
function cutSheetData(xml: string): { data: string; rest: string } | null {
  const m = /<sheetData(\s[^>]*)?>/.exec(xml);
  if (!m || m[1]?.endsWith('/')) return null;
  const i = m.index + m[0].length, e = xml.indexOf('</sheetData>', i);
  if (e < 0 || xml.lastIndexOf('<!', i) > xml.indexOf('<worksheet')) return null;
  const data = xml.slice(i, e);
  if (data.includes('<!') || data.includes('<mc:') || data.includes('<?')) return null;
  return { data, rest: xml.slice(0, i) + xml.slice(e) };
}
function scanRows(d: string, onRow: (at: (n: string) => string | undefined, cells: RawCell[]) => void) {
  const ROW = /<row(\s[^>]*)?>/g, C = /<c(\s[^>]*)?>/g, F = /<f(\s[^>]*)?>/, V = /<v(?:\s[^>]*)?>/, T = /<t(\s[^>]*)?>([^<]*)<\/t>/g;
  for (let m = ROW.exec(d); m; m = ROW.exec(d)) {
    const ra = m[1] ?? '', cells: RawCell[] = [];
    if (!ra.endsWith('/')) {
      let end = d.indexOf('</row>', ROW.lastIndex); if (end < 0) end = d.length;
      const row = d.slice(ROW.lastIndex, end); ROW.lastIndex = end;
      C.lastIndex = 0;
      for (let c = C.exec(row); c; c = C.exec(row)) {
        const ca = c[1] ?? '', r = attrOf(ca, 'r'); if (!r) continue;
        const t = attrOf(ca, 't'), s = attrOf(ca, 's');
        const out: RawCell = { r, t, s: s ? +s : undefined, v: '' };
        cells.push(out);
        if (ca.endsWith('/')) continue;
        let ce = row.indexOf('</c>', C.lastIndex); if (ce < 0) ce = row.length;
        const b = row.slice(C.lastIndex, ce); C.lastIndex = ce;
        if (b.startsWith('<v>') && b.endsWith('</v>')) { out.v = unXml(b.slice(3, -4)); continue; }
        if (!b) continue;
        const f = F.exec(b);
        if (f) { const fa = f[1] ?? '', fs = f.index + f[0].length; out.f = { t: attrOf(fa, 't'), si: attrOf(fa, 'si'), ref: attrOf(fa, 'ref'), ...(attrOf(fa, 't') === 'dataTable' ? { dt: dtAttr((k) => attrOf(fa, k)) } : {}), x: fa.endsWith('/') ? '' : unXml(b.slice(fs, b.indexOf('</f>', fs))) }; }
        const v = V.exec(b);
        if (v && !v[0].endsWith('/>')) { const vs = v.index + v[0].length; out.v = unXml(b.slice(vs, b.indexOf('</v>', vs))); }
        if (t === 'inlineStr') out.is = [...b.matchAll(T)].map((x) => unXml(x[2])).join('');
      }
    }
    onRow((n) => attrOf(ra, n), cells);
  }
}

/** tệp do P.Office tạo mới trước bản 1.0.35 */
const OLD_OWN = /<Application>P\.Office Sheet<\/Application><AppVersion>1\.0000</;
export async function readXlsx(buf: ArrayBuffer): Promise<XlsxFile> {
  const zip = await JSZip.loadAsync(buf);
  const text = async (p?: string) => (p && zip.file(p) ? zip.file(p)!.async('string') : undefined);
  const rootRels = readRels(await text('_rels/.rels'));
  const wbPath = Object.values(rootRels).find((r) => r.type === REL('officeDocument'))?.target.replace(/^\//, '') ?? 'xl/workbook.xml';
  const wbXml = await text(wbPath);
  if (!wbXml) throw new Error('Không tìm thấy workbook.xml – tệp không phải định dạng XLSX.');
  const wbRels = readRels(await text(relsPath(wbPath)));
  const partOf = (type: string) => { const r = Object.values(wbRels).find((x) => x.type === REL(type)); return r ? joinPath(wbPath, r.target) : undefined; };
  const themeXmlText = await text(partOf('theme'));
  const theme = readTheme(themeXmlText);
  const { xfs, dxfs, defFont, named, tstyles, defTs, defPvs } = readStyles(await text(partOf('styles')), theme);
  await officeFontsReady([defFont?.name, ...xfs.map((x) => x.style.font)]); // phông thay thế có trước khi đo cỡ hàng, cột
  const sst = readSst(await text(partOf('sharedStrings')));
  const oldOwn = OLD_OWN.test((await text('docProps/app.xml')) ?? '');
  const unsupported = new Set<string>();
  if (zip.file('xl/vbaProject.bin')) unsupported.add('Macro VBA');
  // PivotTable do Excel tạo: hiển thị giá trị đã lưu, giữ nguyên khi lưu; PivotTable do P.Office ghi (dấu refreshedBy) đọc lại từ poffice.json
  for (const f of Object.keys(zip.files)) if (/^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/.test(f) && !((await text(f)) ?? '').includes(`refreshedBy="${PV_MARK}"`)) { unsupported.add('PivotTable'); break; }
  
  // người viết nhận xét luồng (xl/persons/person.xml)
  const persons = new Map<string, string>();
  { const pr = Object.values(wbRels).find((r) => r.type === REL_PERSON); const px = pr ? await text(joinPath(wbPath, pr.target)) : undefined;
    if (px) Array.from(parseXml(px).getElementsByTagNameNS('*', 'person')).forEach((e) => persons.set(at(e, 'id') ?? '', at(e, 'displayName') ?? '')); }

  const wb = parseXml(wbXml).documentElement;
  // sổ ngoài: thứ tự <externalReference> trong workbook.xml = số [n] trong công thức
  const ext: Record<string, Record<string, ExtVal>> = {}, extBooks: ExtBook[] = [];
  { const refs = kids(kid(wb, 'externalReferences'), 'externalReference');
    for (let i = 0; i < refs.length; i++) {
      const rid = refs[i].getAttributeNS(R_NS, 'id') ?? at(refs[i], 'r:id') ?? '';
      const rel = wbRels[rid]; const x = rel ? await text(joinPath(wbPath, rel.target)) : undefined;
      const tg = rel ? Object.values(readRels(await text(relsPath(joinPath(wbPath, rel.target))))).find((r) => /externalLinkPath/.test(r.type))?.target : undefined;
      extBooks.push({ name: tg ? baseOf(tg) : `Sổ ngoài ${i + 1}`, ...(tg ? { target: tg } : {}), ...(rid ? { rid } : {}), sheets: x ? readExtLink(x, i + 1, ext) : [] });
    } }
  const sheetsEl = kids(kid(wb, 'sheets'), 'sheet');
  const active = atn(kid(kid(wb, 'bookViews'), 'workbookView'), 'activeTab') ?? 0;
  // Bảo vệ sổ làm việc (cấu trúc)
  const wpx = kid(wb, 'workbookProtection');
  let wbProt: SheetProt | undefined;
  if (wpx && (at(wpx, 'lockStructure') === '1' || at(wpx, 'lockStructure') === 'true')) {
    wbProt = { allow: [] };
    const pw = at(wpx, 'workbookPassword'); if (pw) wbProt.pw = pw;
    const alg = at(wpx, 'workbookAlgorithmName'), hv = at(wpx, 'workbookHashValue'), sv = at(wpx, 'workbookSaltValue');
    if (alg && hv && sv) wbProt.hash = { alg, value: hv, salt: sv, spin: Number(at(wpx, 'workbookSpinCount') ?? 100000) || 100000 };
  }
  const names: Record<string, string> = {};
  const printAreas: Record<number, string> = {}, printTitles: Record<number, string> = {};
  kids(kid(wb, 'definedNames'), 'definedName').forEach((d) => {
    const n = at(d, 'name') ?? '', v = d.textContent ?? '', lid = atn(d, 'localSheetId');
    if (n === '_xlnm.Print_Area' && lid !== undefined) printAreas[lid] = v;
    else if (n === '_xlnm.Print_Titles' && lid !== undefined) printTitles[lid] = v;
    // tên vùng riêng của một trang tính (localSheetId): khóa «Tên trang!Tên»
    else if (!n.startsWith('_xlnm.') && at(d, 'hidden') !== '1' && !isSlicerName(n, v)) names[(lid === undefined ? '' : (at(sheetsEl[lid], 'name') ?? '') + '!') + n] = fromXlfn(v.replace(/^=/, ''));
  });

  const cvSheets: Record<string, { sheets: Record<string, CvSnap>; raw: Record<string, string> }> = {};
  const slPkg = await scanSlicers(zip, wbPath, sheetsEl.flatMap((e) => { const r = wbRels[e.getAttributeNS(R_NS, 'id') ?? at(e, 'r:id') ?? '']; return r ? [joinPath(wbPath, r.target)] : []; }), PV_MARK);
  const book: SheetData[] = [];
  for (let si = 0; si < sheetsEl.length; si++) {
    const sEl = sheetsEl[si];
    const rid = sEl.getAttributeNS(R_NS, 'id') ?? at(sEl, 'r:id') ?? '';
    const rel = wbRels[rid];
    const path = rel ? joinPath(wbPath, rel.target) : undefined;
    const sd: SheetData = { name: at(sEl, 'name') ?? `Trang ${si + 1}`, cells: {}, setup: defaultSetup() };
    if (at(sEl, 'state') === 'hidden' || at(sEl, 'state') === 'veryHidden') { sd.hidden = true; if (at(sEl, 'state') === 'veryHidden') sd.veryHidden = true; }
    book.push(sd);
    const xml = await text(path);
    if (!xml || !path) { if (rel?.type !== REL('worksheet')) unsupported.add('Trang biểu đồ/macro'); continue; }
    const sRels = readRels(await text(relsPath(path)));
    // bảng ô tách ra đọc thẳng từ chuỗi: dựng cây XML cho vài triệu ô mất hàng chục giây
    const cut = cutSheetData(xml);
    const ws = parseXml(cut ? cut.rest : xml).documentElement;
    // sheetPr
    const pr = kid(ws, 'sheetPr');
    const tab = colorOf(kid(pr, 'tabColor'), theme); if (tab) sd.color = tab;
    if (at(kid(pr, 'pageSetUpPr'), 'fitToPage') === '1') sd.setup.scale = 'fitSheet';
    // sheetViews
    let splitRaw: { xs: number; ys: number } | null = null;
    const sv = kid(kid(ws, 'sheetViews'), 'sheetView');
    if (sv) {
      const off = (n: string) => at(sv, n) === '0' || at(sv, n) === 'false', on = (n: string) => at(sv, n) === '1' || at(sv, n) === 'true';
      const zm = atn(sv, 'zoomScale'), md = at(sv, 'view'), raw: Record<string, string> = {};
      for (const x of Array.from(sv.attributes)) if (!['tabSelected', 'workbookViewId', 'topLeftCell'].includes(x.name) && !/^xmlns|:/.test(x.name)) raw[x.name] = x.value;
      if (Object.keys(raw).length) sd.view = { raw, ...(off('showGridLines') ? { gridlines: false } : {}), ...(off('showRowColHeaders') ? { heads: false } : {}), ...(on('showFormulas') ? { formulas: true } : {}), ...(zm ? { zoom: zm } : {}), ...(md === 'pageBreakPreview' ? { mode: 'break' as const } : md === 'pageLayout' ? { mode: 'layout' as const } : {}) };
      const pane = kid(sv, 'pane');
      if (pane && (at(pane, 'state') === 'frozen' || at(pane, 'state') === 'frozenSplit')) { const r = atn(pane, 'ySplit') ?? 0, c = atn(pane, 'xSplit') ?? 0; if (r || c) sd.freeze = { r, c }; }
      else if (pane && at(pane, 'state') === 'split') {
        const tl = parseAddr(at(pane, 'topLeftCell') ?? '');
        // cỡ ngăn tính bằng 1/20 pt từ mép cửa sổ, kể cả tiêu đề 40×24 px; ô trên trái của trang là chỗ đang xem ở ngăn trên, ngăn trái
        const xs = Math.max(0, (atn(pane, 'xSplit') ?? 0) / 15 - 40), ys = Math.max(0, (atn(pane, 'ySplit') ?? 0) / 15 - 24), at0 = parseAddr(at(sv, 'topLeftCell') ?? '') ?? [0, 0];
        if (tl && (tl[0] || tl[1]) && (xs || ys)) sd.split = { r: ys ? tl[0] : 0, c: xs ? tl[1] : 0, y: ys, x: xs, t: at0[0], l: at0[1] };
        else splitRaw = { xs: (atn(pane, 'xSplit') ?? 0) / 15 - 40, ys: (atn(pane, 'ySplit') ?? 0) / 15 - 24 }; // 1/20 pt từ mép cửa sổ, kể cả tiêu đề 40×24 px
      }
    }
    if (defFont) sd.defFont = { ...defFont };
    if (tstyles?.length) sd.tstyles = tstyles; if (defTs && defTs !== 'TableStyleMedium2') sd.defTs = defTs; if (defPvs && defPvs !== 'PivotStyleLight16') sd.defPvs = defPvs;
    if (named?.length) sd.cellStyles = named.map((x) => ({ ...x, inc: [...x.inc], s: { ...x.s } }));
    // định dạng mặc định
    const fp = kid(ws, 'sheetFormatPr');
    const defW = atn(fp, 'defaultColWidth'), colEls = kids(kid(ws, 'cols'), 'col');
    const mdw = oldOwn ? 7 : guessMdw(mdwOf(sd), [...(defW !== undefined ? [defW] : []), ...colEls.map((c) => atn(c, 'width')).filter((w): w is number => w !== undefined)]);
    if (!oldOwn && mdw !== mdwOf(sd)) sd.mdw = mdw;
    const w2px = (w: number) => (oldOwn ? Math.round(w * 7 + 5) : fw2px(w, mdw)); // tệp P.Office tạo trước 1.0.35 ghi độ rộng chưa gồm lề: đọc theo cách cũ để cột không đổi
    if (defW !== undefined) sd.defColW = w2px(defW);
    // chiều cao hàng mặc định: Excel ghi giá trị đã tính theo phông Normal (Calibri 11 → 15 pt); không ghi thì tính từ phông
    const defH = atn(fp, 'defaultRowHeight'); sd.defRowH = defH !== undefined ? pt2px(defH) : lineHeight(undefined, { name: sd.defFont?.name ?? 'Calibri', size: sd.defFont?.size ?? 11 });
    // cột
    const colW: Record<number, number> = {}; const colLv = new Map<number, number>(), colCol = new Set<number>(); const colFmt: ColFmt[] = [];
    // Excel ghi độ rộng mặc định vào <col> không đặt tay (không customWidth): tệp không có defaultColWidth thì lấy từ đó
    if (sd.defColW === undefined) { const nc = colEls.find((c) => atn(c, 'width') !== undefined && !at(c, 'customWidth') && !at(c, 'hidden')); sd.defColW = nc ? w2px(atn(nc, 'width')!) : baseColPx(mdw, atn(fp, 'baseColWidth')); }
    colEls.forEach((c) => {
      const cs = xfs[atn(c, 'style') ?? 0]?.style;
      if (cs && Object.keys(cs).length) { const m0 = (atn(c, 'min') ?? 1) - 1, m1 = (atn(c, 'max') ?? 1) - 1; const lf = colFmt[colFmt.length - 1]; if (lf && lf.c1 === m0 - 1 && JSON.stringify(lf.s) === JSON.stringify(cs)) lf.c1 = m1; else colFmt.push({ c0: m0, c1: m1, s: { ...cs } }); }
      const min = (atn(c, 'min') ?? 1) - 1, max = Math.min((atn(c, 'max') ?? 1) - 1, min + 2000);
      const hidden = at(c, 'hidden') === '1' || at(c, 'hidden') === 'true';
      const w = atn(c, 'width'); const lvl = atn(c, 'outlineLevel') ?? 0;
      // "từ cột này đến cột cuối" với độ rộng không đặt tay = độ rộng mặc định của trang, không phải 2.000 cột đặt riêng
      if ((atn(c, 'max') ?? 1) >= 16384 && !hidden && !lvl && !(at(c, 'customWidth') === '1' || at(c, 'customWidth') === 'true')) { if (w !== undefined && sd.defColW === undefined) sd.defColW = w2px(w); return; }
      for (let k = min; k <= max; k++) {
        if (hidden) { colW[k] = 0; if (w !== undefined && (at(c, 'customWidth') === '1' || at(c, 'customWidth') === 'true') && w2px(w) !== sd.defColW) (sd.hidW ??= {})[k] = w2px(w); } else if (w !== undefined && (at(c, 'customWidth') === '1' || at(c, 'customWidth') === 'true' || sd.defColW === undefined || w2px(w) !== sd.defColW)) colW[k] = w2px(w);
        if (lvl > 0) colLv.set(k, Math.min(7, lvl)); if (/^(1|true)$/.test(at(c, 'collapsed') ?? '')) colCol.add(k);
      }
    });
    if (Object.keys(colW).length) sd.colW = colW;
    if (colFmt.length) sd.colFmt = colFmt;
    if (colLv.size) {
      const left = /^(0|false)$/.test(at(kid(kid(ws, 'sheetPr'), 'outlinePr'), 'summaryRight') ?? ''), all = (g: Outline) => { for (let c = g.r0; c <= g.r1; c++) if (colW[c] !== 0) return false; return true; };
      sd.colGroups = fromLevels(colLv, (g) => all(g) && (colCol.has(summaryRow(g, left)) || colW[summaryRow(g, left)] !== 0)); if (left) sd.olLeft = true;
    }
    // ô
    const rowH: Record<number, number> = {}; const autoRows: Record<number, 1> = {}; const rowLv = new Map<number, number>(); const olCollapsed = new Set<number>();
    const arrs: string[] = [], dts: [string, string, string][] = [];
    const shared: Record<string, { f: string; r: number; c: number }> = {};
    const onRow = (at: (n: string) => string | undefined, cells: Iterable<RawCell>) => {
      const atn = (n: string) => { const v = at(n); return v === undefined || v === '' || Number.isNaN(Number(v)) ? undefined : Number(v); };
      const r = (atn('r') ?? 0) - 1;
      if (at('hidden') === '1' || at('hidden') === 'true') { rowH[r] = 0; if (atn('ht') !== undefined && (at('customHeight') === '1' || at('customHeight') === 'true')) (sd.hidH ??= {})[r] = pt2px(atn('ht')!); }
      // ht không kèm customHeight = chiều cao Excel đã tự tính (hàng xuống dòng…): vẫn dùng, nhưng nhớ là hàng tự giãn
      else if (atn('ht') !== undefined) { rowH[r] = pt2px(atn('ht')!); if (!(at('customHeight') === '1' || at('customHeight') === 'true')) autoRows[r] = 1; }
      const lvl = atn('outlineLevel') ?? 0;
      if (lvl > 0) rowLv.set(r, lvl);
      if (at('collapsed') === '1' || at('collapsed') === 'true') olCollapsed.add(r);
      const rowS = at('s');
      const rowDef = at('customFormat') === '1' && rowS ? +rowS : 0;
      for (const c of cells) {
        const p = parseAddr(c.r); if (!p) continue;
        const t = c.t ?? 'n', sIdx = c.s ?? rowDef;
        const xf = xfs[sIdx];
        const cell: Cell = { v: '' };
        let formula: string | undefined;
        if (c.f) {
          const ft = c.f.t, si2 = c.f.si, ftxt = c.f.x;
          if (ft === 'shared' && si2 !== undefined) {
            if (ftxt) { shared[si2] = { f: ftxt, r: p[0], c: p[1] }; formula = ftxt; }
            else if (shared[si2]) formula = shiftFormula('=' + shared[si2].f, p[0] - shared[si2].r, p[1] - shared[si2].c).slice(1); // công thức dùng chung: dời theo ô (shiftFormula cần dấu =)
          } else formula = ftxt;
          if (ft === 'dataTable' && c.f.dt) dts.push([c.r, c.f.ref ?? c.r, c.f.dt]);
          if (ft === 'array' && ftxt) { const q = (c.f.ref ?? c.r).replace(/\$/g, '').split(':').map((x) => parseAddr(x)), z = q[1] ?? q[0]; cell.arr = q[0] && z ? { r: z[0] - q[0][0] + 1, c: z[1] - q[0][1] + 1 } : { r: 1, c: 1 }; if (cell.arr.r * cell.arr.c > 1) arrs.push(c.r); }
        }
        const vtxt = c.v;
        let value: string;
        if (t === 's') value = sst[+vtxt] ?? '';
        else if (t === 'inlineStr') value = c.is ?? '';
        else if (t === 'b') value = vtxt === '1' ? 'TRUE' : 'FALSE';
        else if (t === 'e' || t === 'str') value = vtxt;
        else value = vtxt;
        if (formula !== undefined && formula !== '') { cell.v = '=' + fromXlfn(formula); if (value !== '') cell.cv = value; }
        else cell.v = t === 'n' || t === 'b' ? value : (/^[=+\-@']/.test(value) || ((t === 's' || t === 'str' || t === 'inlineStr') && textLooksTyped(value))) && t !== 'e' ? "'" + value : value;
        if (xf && Object.keys(xf.style).length) cell.s = { ...xf.style };
        if (cell.v === '' && !cell.s) continue;
        sd.cells[addr(p[0], p[1])] = cell;
      }
    };
    if (cut) scanRows(cut.data, onRow);
    else kids(kid(ws, 'sheetData'), 'row').forEach((row) => onRow((k) => at(row, k), kids(row, 'c').map((c): RawCell => {
      const f = kid(c, 'f');
      return { r: at(c, 'r') ?? '', t: at(c, 't'), s: atn(c, 's'), v: kid(c, 'v')?.textContent ?? '', ...(f ? { f: { t: at(f, 't'), si: at(f, 'si'), ref: at(f, 'ref'), ...(at(f, 't') === 'dataTable' ? { dt: dtAttr((k) => at(f, k)) } : {}), x: f.textContent ?? '' } } : {}),
        is: at(c, 't') === 'inlineStr' ? Array.from(c.getElementsByTagNameNS('*', 't')).map((x) => x.textContent ?? '').join('') : undefined };
    })));
    // công thức mảng nhiều ô {=TRANSPOSE(…)}: tệp chỉ ghi công thức ở ô đầu; các ô còn lại lấy phần tử của mình để vẫn tính lại được
    for (const [, ref, f] of dts) { const x = rectOf(ref); if (x) for (let r = x.r0; r <= x.r1; r++) for (let c = x.c0; c <= x.c1; c++) { const k = addr(r, c), q = sd.cells[k]; sd.cells[k] = { ...(q ?? {}), v: f, ...(q?.v ? { cv: q.v.replace(/^'/, '') } : {}) }; } }
    for (const a of arrs) {
      const m = sd.cells[a], p = parseAddr(a); if (!m?.arr || !p) continue;
      const live = m.arr.r * m.arr.c <= 2000 && canCalc(m.v), vals: string[] = [];
      for (let i = 0; i < m.arr.r; i++) for (let j = 0; j < m.arr.c; j++) {
        if (!i && !j) continue; const k = addr(p[0] + i, p[1] + j), c = sd.cells[k];
        if (live) sd.cells[k] = { ...(c ?? {}), v: arrPart(m.v, i, j), ...(c?.v ? { cv: c.v.replace(/^'/, '') } : {}) }; else vals.push(c?.v ?? '');
      }
      if (!live) m.arr = { ...m.arr, vals };
    }
    // phân cấp nhiều mức: nhóm thu gọn = hàng tổng có collapsed="1" (tệp không ghi thì: mọi hàng của nhóm ẩn mà hàng tổng hiện)
    const olPr = kid(kid(ws, 'sheetPr'), 'outlinePr');
    const above = at(olPr, 'summaryBelow') === '0' || at(olPr, 'summaryBelow') === 'false';
    if (rowLv.size) {
      const groups: Outline[] = fromLevels(rowLv, (g) => {
        const sr = summaryRow(g, above);
        if (olCollapsed.has(sr)) return true;
        for (let r = g.r0; r <= g.r1; r++) if (rowH[r] !== 0) return false;
        return rowH[sr] !== 0;
      });
      // hàng ẩn vì nhóm thu gọn: để nhóm quyết định (mở nhóm thì hiện lại), không coi là hàng bị Ẩn
      collapsedRows(groups).forEach((r) => { if (rowH[r] === 0) delete rowH[r]; });
      if (groups.length) sd.groups = groups;
      if (above) sd.olAbove = true;
    }
    if (Object.keys(rowH).length) sd.rowH = rowH;
    if (Object.keys(autoRows).length) sd.autoRows = autoRows;
    // bảo vệ, gộp ô
    const spx = kid(ws, 'sheetProtection');
    if (spx && at(spx, 'sheet') !== '0' && at(spx, 'sheet') !== 'false') { sd.protected = true; sd.prot = readProt((n) => at(spx, n) ?? null); }
    // Cho phép sửa vùng
    Object.assign(sd, readScen(kid(ws, 'scenarios')));
    const eranges = kids(kid(ws, 'protectedRanges'), 'protectedRange').map((pr) => {
      const refs = (at(pr, 'sqref') ?? '').split(/\s+/).map((x) => rectOf(x)).filter((x): x is Rect => !!x);
      const pp = readProt((n) => at(pr, n) ?? null);
      return { title: at(pr, 'name') ?? 'Vùng', refs, ...(pp.hash ? { hash: pp.hash } : {}), ...(pp.pw ? { pw: pp.pw } : {}) };
    }).filter((x) => x.refs.length);
    if (eranges.length) sd.editRanges = eranges;
    const merges = kids(kid(ws, 'mergeCells'), 'mergeCell').map((m) => rectOf(at(m, 'ref') ?? '')).filter((x): x is Rect => !!x);
    if (merges.length) sd.merges = merges;
    // hàng không ghi chiều cao: tự giãn theo ô cao nhất như Excel làm khi mở (tệp do openpyxl… sinh không ghi ht)
    autofitLoadedRows(sd, sd.defRowH ?? RH, (c: number) => sd.colW?.[c] ?? sd.defColW ?? 64);
    // lọc
    /** autoFilter (của trang tính hoặc của bảng) → vùng lọc + giá trị đang ẩn */
    const readFilter = (af: Element) => {
      const rect = rectOf(at(af, 'ref') ?? '');
      if (rect) {
        const hide: Record<number, string[]> = {};
        kids(af, 'filterColumn').forEach((fc) => {
          const col = rect.c0 + (atn(fc, 'colId') ?? 0);
          const fs = kid(fc, 'filters'), shown = new Set(kids(fs, 'filter').map((f) => at(f, 'val') ?? '')), dates = kids(fs, 'dateGroupItem').map((d) => ['year', 'month', 'day', 'hour', 'minute', 'second'].flatMap((k) => { const n = atn(d, k); return n === undefined ? [] : [n]; }));
          if (at(fs, 'blank') === '1' || at(fs, 'blank') === 'true') shown.add('');
          if (shown.size || dates.length) {
            const hid = new Set<string>();
            for (let r = rect.r0 + 1; r <= rect.r1; r++) {
              const cell = sd.cells[addr(r, col)], t = filterText(cell); if (hid.has(t) || shown.has(t) || shown.has(cell?.v ?? '')) continue;
              if (dates.length) { const p = dateParts(cell); if (p && dates.some((d) => d.every((n, i) => n === p[i]))) continue; }
              hid.add(t);
            }
            hide[col] = Array.from(hid);
          } else if (fc.children.length) unsupported.add('Điều kiện lọc nâng cao');
        });
        sd.filter = { ...rect, hide };
      }
    };
    const af = kid(ws, 'autoFilter');
    if (af) {
      readFilter(af);
    }
    // định dạng có điều kiện
    const cfs: CF[] = []; const rawCf: string[] = [];
    {
      // thanh dữ liệu Excel 2010+: kiểu tô đặc/chuyển sắc nằm ở phần mở rộng x14 của trang tính (nối bằng x14:id)
      const x14bars = new Map<string, Element>();
      Array.from(ws.getElementsByTagNameNS('*', 'cfRule')).forEach((e) => { if (e.namespaceURI !== ws.namespaceURI && at(e, 'type') === 'dataBar' && at(e, 'id')) x14bars.set(at(e, 'id')!, e); });
      const list: { prio: number; rule: CF }[] = [];
      kids(ws, 'conditionalFormatting').forEach((cfe) => {
        const areas = (at(cfe, 'sqref') ?? '').split(/\s+/).map(cfArea).filter((x): x is Rect => !!x);
        if (!areas.length) return;
        kids(cfe, 'cfRule').forEach((rule) => {
          const x = cfFromXml(rule, areas, dxfs, x14bars, (e) => colorOf(e, theme));
          if (x) list.push({ prio: atn(rule, 'priority') ?? 999, rule: x });
          else rawCf.push(`<conditionalFormatting sqref="${esc(at(cfe, 'sqref') ?? '')}">${ser(rule)}</conditionalFormatting>`);
        });
      });
      list.sort((a, b) => a.prio - b.prio).forEach((x) => cfs.push(x.rule));
    }
    if (cfs.length) sd.cf = cfs;
    // xác thực dữ liệu
    const valids: Valid[] = []; const rawDv: string[] = [];
    kids(kid(ws, 'dataValidations'), 'dataValidation').forEach((dv) => {
      const rects = (at(dv, 'sqref') ?? '').trim().split(/\s+/).map((x) => rectOf(x)); if (!rects.length || rects.some((x) => !x)) { rawDv.push(ser(dv)); return; }
      const on = (n: string) => at(dv, n) === '1' || at(dv, n) === 'true';
      const type = (at(dv, 'type') ?? 'none') as Valid['type'];
      const f1 = fromXlfn(kid(dv, 'formula1')?.textContent ?? ''), f2 = fromXlfn(kid(dv, 'formula2')?.textContent ?? '');
      let list: string[] = [];
      if (type === 'list') {
        const q = /^"(.*)"$/.exec(f1.trim());
        if (q) list = q[1].split(',').map((x) => x.trim());
        else if (!f1.includes('!')) { const rr = rectOf(f1.replace(/\$/g, '')); if (rr && rr.r1 - rr.r0 < 5000) for (let r = rr.r0; r <= rr.r1; r++) for (let c = rr.c0; c <= rr.c1; c++) { const v = sd.cells[addr(r, c)]?.v; if (v) list.push(v); } }
      }
      const v: Valid = { ...rects[0]!, list, type, f1, f2 };
      const op = at(dv, 'operator'); if (op) v.op = op;
      if (on('allowBlank')) v.allowBlank = true;
      if (!on('showInputMessage')) v.noPrompt = true; if (!on('showErrorMessage')) v.noError = true; if (on('showDropDown')) v.noDrop = true; // showDropDown="1" nghĩa là ẨN mũi tên
      ['promptTitle', 'prompt', 'errorTitle', 'error'].forEach((k) => { const x = at(dv, k); if (x) (v as unknown as Record<string, string>)[k] = x; });
      const es = at(dv, 'errorStyle'); if (es === 'warning' || es === 'information') v.errorStyle = es;
      // nhiều vùng rời: mỗi vùng một quy tắc; tham chiếu tương đối viết cho ô trên trái của vùng đầu
      rects.forEach((x) => { const dr = x!.r0 - v.r0, dc = x!.c0 - v.c0, mv = (f?: string) => (f && !f.trim().startsWith('"') ? shiftFormula('=' + f, dr, dc).slice(1) : f); valids.push(dr || dc || x !== rects[0] ? { ...v, ...x!, f1: mv(f1), f2: mv(f2) } : v); });
    });
    if (valids.length) sd.valid = valids;
    if (rawCf.length || rawDv.length) sd.raw = { ...(rawCf.length ? { cf: rawCf } : {}), ...(rawDv.length ? { dv: rawDv } : {}) };
    // liên kết
    kids(kid(ws, 'hyperlinks'), 'hyperlink').forEach((h) => {
      const ref = at(h, 'ref') ?? ''; const p = parseAddr(ref.split(':')[0]); if (!p) return;
      const rid2 = h.getAttributeNS(R_NS, 'id') ?? at(h, 'r:id');
      const target = rid2 && sRels[rid2] ? sRels[rid2].target : at(h, 'location') ? '#' + at(h, 'location') : undefined;
      if (!target) return;
      const a = addr(p[0], p[1]);
      sd.cells[a] = { ...(sd.cells[a] ?? { v: at(h, 'display') ?? target }), link: target };
    });
    // nhận xét luồng (threadedComments): bài gốc theo ô, trả lời theo parentId
    const tRelTc = Object.values(sRels).find((r) => r.type === REL_TC);
    const tcx = tRelTc ? await text(joinPath(path, tRelTc.target)) : undefined;
    if (tcx) {
      const roots = new Map<string, Thread>();
      const posts = Array.from(parseXml(tcx).getElementsByTagNameNS('*', 'threadedComment'));
      const postOf = (e: Element): CmtPost => ({ id: at(e, 'id') ?? newCmtId(), author: persons.get(at(e, 'personId') ?? '') || 'Người dùng', time: (at(e, 'dT') ?? '').slice(0, 16), text: Array.from(e.children).find((k) => k.localName === 'text')?.textContent ?? '' });
      for (const e of posts) if (!at(e, 'parentId')) { const p = parseAddr(at(e, 'ref') ?? ''); if (!p) continue; const t: Thread = { ...postOf(e), replies: [], ...(at(e, 'done') === '1' || at(e, 'done') === 'true' ? { done: true } : {}) }; roots.set(t.id, t); const a = addr(p[0], p[1]); sd.cells[a] = { ...(sd.cells[a] ?? { v: '' }), cmt: t }; }
      for (const e of posts) { const pid = at(e, 'parentId'); if (pid) roots.get(pid)?.replies.push(postOf(e)); }
    }
    // ghi chú (bỏ chú thích thay thế của nhận xét luồng: tác giả "tc={id}")
    const cRel = Object.values(sRels).find((r) => r.type === REL('comments'));
    if (cRel) {
      const cx = await text(joinPath(path, cRel.target));
      const cdoc = cx ? parseXml(cx).documentElement : null;
      const authors = kids(kid(cdoc, 'authors'), 'author').map((x) => x.textContent ?? '');
      if (cdoc) kids(kid(cdoc, 'commentList'), 'comment').forEach((cm) => {
        const p = parseAddr(at(cm, 'ref') ?? ''); if (!p) return;
        if ((authors[atn(cm, 'authorId') ?? -1] ?? '').startsWith('tc=') && tcx) return;
        const note = Array.from(cm.getElementsByTagNameNS('*', 't')).map((x) => x.textContent ?? '').join('').trim();
        const a = addr(p[0], p[1]); sd.cells[a] = { ...(sd.cells[a] ?? { v: '' }), note };
      });
    }
    // bảng
    const tParts = kids(kid(ws, 'tableParts'), 'tablePart');
    for (const tp of tParts) {
      const rid2 = tp.getAttributeNS(R_NS, 'id') ?? at(tp, 'r:id') ?? '';
      const tx = sRels[rid2] ? await text(joinPath(path, sRels[rid2].target)) : undefined;
      if (!tx) continue;
      const te = parseXml(tx).documentElement; const rect = rectOf(at(te, 'ref') ?? '');
      if (!rect) continue;
      // kiểu bảng và tùy chọn kiểu (Hàng tiêu đề/tổng, dải hàng/cột, cột đầu/cuối) – hiển thị đúng như Excel
      const tsi = kid(te, 'tableStyleInfo'); const yes = (k: string) => at(tsi, k) === '1' || at(tsi, k) === 'true';
      const t: TableDef = { ...rect, name: at(te, 'displayName') ?? at(te, 'name'), style: tsi ? at(tsi, 'name') ?? '' : '', banded: yes('showRowStripes'), total: (atn(te, 'totalsRowCount') ?? 0) > 0 };
      if (yes('showFirstColumn')) t.firstCol = true; if (yes('showLastColumn')) t.lastCol = true; if (yes('showColumnStripes')) t.bandCols = true;
      if (at(te, 'headerRowCount') === '0') { t.noHeader = true; t.hdr = kids(kid(te, 'tableColumns'), 'tableColumn').map((c) => at(c, 'name') ?? ''); }
      // nút lọc của bảng (trang tính giữ một bộ lọc: bảng đầu tiên có nút lọc)
      const taf = kid(te, 'autoFilter');
      const tfc = kids(taf, 'filterColumn'), noBtn = tfc.length > 0 && tfc.length === t.c1 - t.c0 + 1 && tfc.every((x) => !x.children.length && (at(x, 'hiddenButton') === '1' || at(x, 'hiddenButton') === 'true'));
      if (taf && !t.noHeader && !sd.filter && !noBtn) readFilter(taf);
      (sd.tables ??= []).push(t);
    }
    // in ấn
    const po = kid(ws, 'printOptions');
    if (po) { if (at(po, 'gridLines') === '1' || at(po, 'gridLines') === 'true') sd.setup.gridlines = true; if (at(po, 'headings') === '1' || at(po, 'headings') === 'true') sd.setup.headings = true; if (at(po, 'horizontalCentered') === '1') sd.setup.centerH = true; if (at(po, 'verticalCentered') === '1') sd.setup.centerV = true; }
    const pm = kid(ws, 'pageMargins');
    if (pm) {
      sd.setup.margins = [atn(pm, 'top') ?? 0.75, atn(pm, 'right') ?? 0.7, atn(pm, 'bottom') ?? 0.75, atn(pm, 'left') ?? 0.7].map((x) => Math.round(x * 2.54 * 100) / 100) as Setup['margins'];
      sd.setup.hfMargins = [atn(pm, 'header') ?? 0.3, atn(pm, 'footer') ?? 0.3].map((x) => Math.round(x * 2.54 * 100) / 100) as [number, number];
    }
    const ps = kid(ws, 'pageSetup');
    if (ps) {
      if (at(ps, 'orientation') === 'landscape') sd.setup.orient = 'landscape';
      if (at(ps, 'pageOrder') === 'overThenDown') sd.setup.pageOrder = 'overThenDown';
      const er = at(ps, 'errors'); if (er === 'blank' || er === 'dash' || er === 'NA') sd.setup.errorsAs = er;
      const pid = atn(ps, 'paperSize'); const paper = (Object.keys(PAPER_ID) as Setup['paper'][]).find((k) => PAPER_ID[k] === pid); if (paper) sd.setup.paper = paper;
      if (sd.setup.scale === 'fitSheet') {
        const fw = atn(ps, 'fitToWidth') ?? 1, fh = atn(ps, 'fitToHeight') ?? 1;
        if (fw === 1 && fh === 0) sd.setup.scale = 'fitCols'; else if (fw === 0 && fh === 1) sd.setup.scale = 'fitRows';
        else if (fw !== 1 || fh !== 1) { sd.setup.scale = 'fit'; sd.setup.fitW = fw; sd.setup.fitH = fh; }
      } else { const pct = atn(ps, 'scale'); if (pct && pct !== 100) { sd.setup.scale = 'pct'; sd.setup.pct = pct; } }
      if (at(ps, 'blackAndWhite') === '1' || at(ps, 'blackAndWhite') === 'true') sd.setup.blackWhite = true;
      if (at(ps, 'draft') === '1' || at(ps, 'draft') === 'true') sd.setup.draft = true;
      const cc = at(ps, 'cellComments'); if (cc === 'atEnd') sd.setup.comments = 'end'; else if (cc === 'asDisplayed') sd.setup.comments = 'asDisplayed';
      const fpn = at(ps, 'firstPageNumber'); if (fpn && at(ps, 'useFirstPageNumber') === '1') sd.setup.firstPage = fpn;
    }
    const hf = kid(ws, 'headerFooter');
    if (hf) {
      const tx = (n: string) => hfFromX(kid(hf, n)?.textContent ?? undefined);
      sd.setup.header = tx('oddHeader'); sd.setup.footer = tx('oddFooter');
      const on = (a: string) => at(hf, a) === '1' || at(hf, a) === 'true', off = (a: string) => at(hf, a) === '0' || at(hf, a) === 'false';
      if (on('differentOddEven')) { sd.setup.hfOddEven = true; sd.setup.evenHeader = tx('evenHeader'); sd.setup.evenFooter = tx('evenFooter'); }
      if (on('differentFirst')) { sd.setup.hfFirst = true; sd.setup.firstHeader = tx('firstHeader'); sd.setup.firstFooter = tx('firstFooter'); }
      if (off('scaleWithDoc')) sd.setup.hfScale = false;
      if (off('alignWithMargins')) sd.setup.hfAlign = false;
    } else { sd.setup.header = ''; sd.setup.footer = ''; } // tệp không có đầu/chân trang thì Excel in trống
    const rb = kids(kid(ws, 'rowBreaks'), 'brk').map((b) => (atn(b, 'id') ?? 0)).filter((x) => x > 0);
    const cb = kids(kid(ws, 'colBreaks'), 'brk').map((b) => (atn(b, 'id') ?? 0)).filter((x) => x > 0);
    if (rb.length || cb.length) sd.breaks = { rows: rb, cols: cb };
    if (printAreas[si]) sd.setup.printArea = (printAreas[si].match(/(?:'(?:[^']|'')*'|[^,'])+/g) ?? []).map((x) => x.replace(/^.*!/, '').replace(/\$/g, '')).filter((x) => !x.includes('#')).join(',');
    sd.setup.titleRows = ''; if (printTitles[si]) {
      // Print_Titles: 'Trang'!$A:$B,'Trang'!$1:$2 (cột và/hoặc hàng)
      const m = /\$?(\d+):\$?(\d+)/.exec(printTitles[si]); if (m) sd.setup.titleRows = `$${m[1]}:$${m[2]}`;
      const mc = /!\$?([A-Z]{1,3}):\$?([A-Z]{1,3})(?![\d$A-Z])/.exec(printTitles[si]); if (mc) sd.setup.titleCols = `$${mc[1]}:$${mc[2]}`;
    }
    // thành phần chưa hỗ trợ của trang
    const extra: string[] = [];
    if (splitRaw && (splitRaw.xs > 0 || splitRaw.ys > 0)) { const a = geomOf(sd).toAnchor(Math.max(0, splitRaw.xs), Math.max(0, splitRaw.ys)); sd.split = { r: splitRaw.ys > 0 ? a.row : 0, c: splitRaw.xs > 0 ? a.col : 0, y: Math.max(0, splitRaw.ys), x: Math.max(0, splitRaw.xs) }; }
    const drEl = kid(ws, 'drawing');
    if (drEl) {
      const drid = drEl.getAttributeNS(R_NS, 'id') ?? at(drEl, 'r:id') ?? '';
      const drRel = sRels[drid];
      if (drRel) { const dr = await readDrawing(zip, joinPath(path, drRel.target), sd, themeXmlText ? theme : undefined, slPkg?.mine.get(path), themeXmlText); dr.slicers.forEach(({ name, ...pos }) => (sd.slicers ??= []).push({ ...slPkg!.mine.get(path)!.get(name)!, ...pos })); if (dr.pics.length) sd.pics = dr.pics; if (dr.charts.length) sd.charts = dr.charts; dr.unsupported.forEach((u) => unsupported.add(u)); if (dr.unsupported.length) extra.push('Đối tượng vẽ: ' + Array.from(new Set(dr.unsupported)).join(', ')); }
    }
    // ảnh trong đầu, chân trang (legacyDrawingHF → VML → ảnh trong xl/media)
    { const le = kid(ws, 'legacyDrawingHF'), rel = le ? sRels[le.getAttributeNS(R_NS, 'id') ?? at(le, 'r:id') ?? ''] : undefined, vp = rel ? joinPath(path, rel.target) : '', vf = vp ? zip.file(vp) : null;
      if (vf) {
        const rl = readRels(await text(relsPath(vp))), pics: Record<string, HfPic> = {};
        for (const { id, rid, ...q } of readHfVml(await vf.async('string'))) {
          const t = rl[rid]?.target, f = t ? zip.file(joinPath(vp, t)) : null, ext = (t?.split('.').pop() ?? '').toLowerCase(); let src = '', nw = q.w, nh = q.h;
          if (f && MIME_EXT[ext] && !/emf|wmf|tif/.test(ext)) { const b = await f.async('uint8array'), z = imageSize(b); src = `data:${MIME_EXT[ext]};base64,${bytesToB64(b)}`; if (z) { nw = z[0] * 0.75; nh = z[1] * 0.75; } }
          else unsupported.add('Ảnh trong đầu, chân trang');
          pics[id] = { ...q, w: q.w || nw, h: q.h || nh, nw: nw || q.w, nh: nh || q.h, src };
        }
        if (Object.keys(pics).length) { sd.setup.hfPics = pics; sd.hfSig = hfPicSig(usedHfPics(sd.setup)); }
      } }
    // ảnh nền trang tính (<picture r:id> → ảnh trong xl/media)
    { const pe = kid(ws, 'picture'); const rid = pe ? pe.getAttributeNS(R_NS, 'id') ?? at(pe, 'r:id') ?? '' : ''; const rel = rid ? sRels[rid] : undefined;
      const f = rel ? zip.file(joinPath(path, rel.target)) : null; const ext = (rel?.target.split('.').pop() ?? '').toLowerCase();
      if (f && MIME_EXT[ext] && !/emf|wmf|tif/.test(ext)) { const bytes = await f.async('uint8array'); const [w, h] = imageSize(bytes) ?? [64, 64]; sd.bg = { src: `data:${MIME_EXT[ext]};base64,${bytesToB64(bytes)}`, w, h, rid }; }
      else if (pe) { extra.push('Ảnh nền'); unsupported.add('Ảnh nền trang tính'); } }
    if (kid(ws, 'oleObjects') || kid(ws, 'controls')) { extra.push('Đối tượng nhúng/điều khiển'); unsupported.add('Đối tượng nhúng, điều khiển biểu mẫu'); }
    // Sparkline (x14:sparklineGroups): đọc thành mô hình; nhóm có trục ngày tháng vẫn vẽ theo thứ tự điểm
    { const sp = readSparkGroups(ws, (el) => colorOf(el, theme), (a) => parseAddr(a.split(':')[0])); if (sp.length) sd.sparks = sp; }
    // dạng xem tùy chỉnh của trang (customSheetView) – ghép vào danh sách của sổ sau khi đọc xong
    for (const cv of kids(kid(ws, 'customSheetViews'), 'customSheetView')) {
      const g = at(cv, 'guid'); if (!g) continue;
      const snap: CvSnap = { zoom: atn(cv, 'scale') ?? 100, grid: at(cv, 'showGridLines') !== '0' && at(cv, 'showGridLines') !== 'false' };
      const pn = kid(cv, 'pane'); if (pn && at(pn, 'state') === 'frozen') snap.freeze = { r: atn(pn, 'ySplit') ?? 0, c: atn(pn, 'xSplit') ?? 0 }; else snap.freeze = null;
      const sq = at(kid(cv, 'selection'), 'sqref'); if (sq) snap.sel = sq.split(' ')[0];
      (cvSheets[g] ??= { sheets: {}, raw: {} }); cvSheets[g].sheets[sd.name] = snap; cvSheets[g].raw[sd.name] = ser(cv);
    }
    if (kid(ws, 'sortState')) extra.push('Trạng thái sắp xếp');
    if (extra.length) sd.extra = extra;
  }
  // siêu dữ liệu riêng của P.Office (nét vẽ tay, hộp kiểm) – không ảnh hưởng Excel
  const metaRel = Object.values(wbRels).find((r) => r.type === PO_REL);
  let poMetaViews: CustomView[] | undefined;
  if (metaRel) {
    try {
      const meta = JSON.parse((await text(joinPath(wbPath, metaRel.target))) ?? '{}') as { sheets?: Record<string, SheetMeta>; views?: CustomView[] };
      poMetaViews = meta.views;
      for (const sd of book) { const m = meta.sheets?.[sd.name]; if (!m) continue; if (m.sz?.off?.includes('full')) sd.full = false; m.sz?.on?.forEach((k) => { if (k === 'fitRows' || k === 'fitCols' || k === 'full') sd[k] = true; }); if (m.sz?.c?.length) sd.lockC = Object.fromEntries(m.sz.c.map((k) => [k, 1])); if (m.sz?.r?.length) sd.lockR = Object.fromEntries(m.sz.r.map((k) => [k, 1])); if (m.pivots?.length) sd.pivots = m.pivots; if (m.slicers?.length) sd.slicers = m.slicers; m.pch?.forEach(([i, n, b]) => { const c = sd.charts?.[i]; if (c) { c.pivot = n; delete c.refs; if (b) c.noBtn = true; } }); if (m.ink?.length) { sd.ink = m.ink; sd.pics = (sd.pics ?? []).filter((p) => p.name !== 'P.Office Ink'); if (!sd.pics.length) delete sd.pics; } m.checks?.forEach((a) => { const c = sd.cells[a] ?? (sd.cells[a] = { v: 'FALSE' }); c.s = { ...(c.s ?? {}), fmt: 'checkbox' }; }); }
    } catch { /* bỏ qua */ }
  }
  // slicer đọc từ phần chuẩn mà PivotTable không còn mô hình (thiếu poffice.json): không vận hành được
  { const pvs = new Set(book.flatMap((sd) => (sd.pivots ?? []).map((p) => p.name))); for (const sd of book) if (sd.slicers?.some((q) => q.pv && !pvs.has(q.pv))) { sd.slicers = sd.slicers.filter((q) => !q.pv || pvs.has(q.pv)); if (!sd.slicers.length) delete sd.slicers; } }
  // dạng xem tùy chỉnh: danh sách ở workbook.xml (customWorkbookViews), ảnh chụp đầy đủ của P.Office ở poffice.json
  let views: CustomView[] | undefined;
  {
    const sheetNameById = new Map(sheetsEl.map((e) => [at(e, 'sheetId') ?? '', at(e, 'name') ?? '']));
    const poViews = new Map((poMetaViews ?? []).map((v) => [v.guid, v]));
    const list = kids(kid(wb, 'customWorkbookViews'), 'customWorkbookView').map((w): CustomView => {
      const guid = at(w, 'guid') ?? '';
      const po = poViews.get(guid);
      const raw = cvSheets[guid];
      if (po) return { ...po, raw: raw?.raw };
      const flag = (n: string) => at(w, n) !== '0' && at(w, n) !== 'false';
      return { guid, name: at(w, 'name') ?? guid, active: sheetNameById.get(at(w, 'activeSheetId') ?? '') ?? book[0]?.name ?? '', print: flag('includePrintSettings'), hidden: flag('includeHiddenRowCol'), sheets: raw?.sheets ?? {}, raw: raw?.raw };
    });
    if (list.length) views = list;
  }
  resolveChartRefs(book);
  if (themeXmlText) book.forEach((sd) => (sd.theme = theme));
  return { book, names, active: Math.min(active, Math.max(0, book.length - 1)), unsupported: Array.from(unsupported), keep: buf, ...(wbProt ? { wbProt } : {}), ...(views ? { views } : {}), ...(extBooks.length ? { ext, extBooks } : {}) };
}

export function rectOf(ref: string): Rect | null {
  const [a, b] = ref.replace(/\$/g, '').split(':');
  const p = parseAddr(a); if (!p) return null;
  const q = b ? parseAddr(b) : p; if (!q) return null;
  return { r0: Math.min(p[0], q[0]), c0: Math.min(p[1], q[1]), r1: Math.max(p[0], q[0]), c1: Math.max(p[1], q[1]) };
}
const refOf = (x: Rect) => `${addr(x.r0, x.c0)}:${addr(x.r1, x.c1)}`;

/* ---------- định dạng có điều kiện ↔ cfRule ---------- */
/** "A1:B5", "A1", "A:A" (cả cột), "3:3" (cả hàng) → vùng */
function cfArea(ref: string): Rect | null {
  const s = ref.replace(/\$/g, '');
  let m = /^([A-Z]{1,3}):([A-Z]{1,3})$/i.exec(s);
  if (m) { const a = parseAddr(m[1] + '1')![1], b = parseAddr(m[2] + '1')![1]; return { r0: 0, r1: 1048575, c0: Math.min(a, b), c1: Math.max(a, b) }; }
  m = /^(\d+):(\d+)$/.exec(s);
  if (m) return { r0: Math.min(+m[1], +m[2]) - 1, r1: Math.max(+m[1], +m[2]) - 1, c0: 0, c1: 16383 };
  return rectOf(s);
}
const CELLIS: Record<string, CF['type']> = { greaterThan: 'gt', lessThan: 'lt', greaterThanOrEqual: 'ge', lessThanOrEqual: 'le', equal: 'eq', notEqual: 'ne', between: 'between', notBetween: 'notBetween' };
const PERIOD_F: Record<string, string> = {
  yesterday: 'FLOOR(@,1)=TODAY()-1', today: 'FLOOR(@,1)=TODAY()', tomorrow: 'FLOOR(@,1)=TODAY()+1',
  last7Days: 'AND(TODAY()-FLOOR(@,1)<=6,FLOOR(@,1)<=TODAY())',
  lastWeek: 'AND(TODAY()-ROUNDDOWN(@,0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(@,0)<(WEEKDAY(TODAY())+7))',
  thisWeek: 'AND(TODAY()-ROUNDDOWN(@,0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(@,0)-TODAY()<=7-WEEKDAY(TODAY()))',
  nextWeek: 'AND(ROUNDDOWN(@,0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(@,0)-TODAY()<(15-WEEKDAY(TODAY())))',
  lastMonth: 'AND(MONTH(@)=MONTH(EDATE(TODAY(),0-1)),YEAR(@)=YEAR(EDATE(TODAY(),0-1)))',
  thisMonth: 'AND(MONTH(@)=MONTH(TODAY()),YEAR(@)=YEAR(TODAY()))',
  nextMonth: 'AND(MONTH(@)=MONTH(EDATE(TODAY(),0+1)),YEAR(@)=YEAR(EDATE(TODAY(),0+1)))',
};
/** toán hạng trong tệp (công thức Excel) → cách ghi của P.Office: số giữ nguyên, "chữ" giữ ngoặc kép, còn lại thành =công thức */
const operandFromX = (f: string) => (/^-?\d+(\.\d+)?(E[+-]?\d+)?$/i.test(f.trim()) || /^".*"$/.test(f.trim()) ? f.trim() : '=' + f.trim());
const operandToX = (s: string) => { const t = s.trim(); if (t.startsWith('=')) return t.slice(1); if (t !== '' && !isNaN(+t)) return t; if (/^".*"$/.test(t)) return t; const n = cfValue(t); if (typeof n === 'number') return String(n); return `"${t.replace(/"/g, '""')}"`; };
function cfFromXml(rule: Element, areas: Rect[], dxfs: CfFmt[], x14bars: Map<string, Element>, col: (e: Element | null) => string | undefined): CF | null {
  const type = at(rule, 'type') ?? '';
  const base: CF = { ...areas[0], type: 'gt' };
  if (areas.length > 1) base.more = areas.slice(1);
  const d = atn(rule, 'dxfId'); if (d !== undefined && dxfs[d]) base.fmt = { ...dxfs[d] };
  if (at(rule, 'stopIfTrue') === '1' || at(rule, 'stopIfTrue') === 'true') base.stop = true;
  const fs = kids(rule, 'formula').map((e) => fromXlfn(e.textContent ?? ''));
  const sv = (e: Element | null) => (at(e, 'showValue') === '0' || at(e, 'showValue') === 'false' ? { showValue: false } : {});
  const cfvos = (e: Element | null) => kids(e, 'cfvo').map((v) => ({ t: at(v, 'type') ?? '', v: at(v, 'val') ?? '', gt: at(v, 'gte') === '0' || at(v, 'gte') === 'false' }));
  /** cfvo của tệp → mốc P.Office (null = loại chưa hỗ trợ, giữ nguyên quy tắc gốc) */
  const toVo = (v: { t: string; v: string; gt: boolean }[]): CfVo[] | null => {
    const out: CfVo[] = [];
    for (const c of v) {
      const t = c.t === 'autoMin' ? 'min' : c.t === 'autoMax' ? 'max' : c.t;
      if (!['min', 'max', 'num', 'percent', 'percentile', 'formula'].includes(t)) return null;
      const val = t === 'min' || t === 'max' ? undefined : t === 'formula' || (t === 'num' && isNaN(+c.v)) ? '=' + c.v : c.v;
      out.push({ t: t as CfVo['t'], ...(val !== undefined ? { v: val } : {}), ...(c.gt ? { gt: true } : {}) });
    }
    return out;
  };
  switch (type) {
    case 'cellIs': { const t = CELLIS[at(rule, 'operator') ?? '']; if (!t || !fs[0]) return null; return { ...base, type: t, a: operandFromX(fs[0]), ...(fs[1] !== undefined ? { b: operandFromX(fs[1]) } : {}) }; }
    case 'containsText': case 'notContainsText': case 'beginsWith': case 'endsWith':
      return { ...base, type: 'text', text: at(rule, 'text') ?? '', textOp: type === 'notContainsText' ? 'notContains' : type === 'beginsWith' ? 'begins' : type === 'endsWith' ? 'ends' : 'contains' };
    case 'timePeriod': { const p = at(rule, 'timePeriod'); if (!p || !PERIOD_F[p]) return null; return { ...base, type: 'date', period: p as CF['period'] }; }
    case 'duplicateValues': return { ...base, type: 'dup' };
    case 'uniqueValues': return { ...base, type: 'uniq' };
    case 'top10': { const bot = at(rule, 'bottom') === '1' || at(rule, 'bottom') === 'true'; const pc = at(rule, 'percent') === '1' || at(rule, 'percent') === 'true'; return { ...base, type: bot ? 'bottom' : 'top', rank: atn(rule, 'rank') ?? 10, ...(pc ? { pct: true } : {}) }; }
    case 'aboveAverage': { if (at(rule, 'stdDev')) return null; const below = at(rule, 'aboveAverage') === '0' || at(rule, 'aboveAverage') === 'false'; const eqv = at(rule, 'equalAverage') === '1'; return { ...base, type: below ? 'below' : 'above', ...(eqv ? { eqAvg: true } : {}) }; }
    case 'containsBlanks': return { ...base, type: 'blank' };
    case 'notContainsBlanks': return { ...base, type: 'noBlank' };
    case 'containsErrors': return { ...base, type: 'err' };
    case 'notContainsErrors': return { ...base, type: 'noErr' };
    case 'expression': return fs[0] ? { ...base, type: 'expr', formula: fs[0] } : null;
    case 'dataBar': {
      const db = kid(rule, 'dataBar'); const v = cfvos(db); const vo = toVo(v);
      if (v.length !== 2 || !vo) return null;
      const dflt = /^(min|autoMin)$/.test(v[0].t) && /^(max|autoMax)$/.test(v[1].t);
      const x: CF = { ...base, type: 'bar', barColor: col(kid(db, 'color')) ?? '#638EC6', ...sv(db), ...(dflt ? {} : { vo }) };
      delete x.fmt;
      const id = Array.from(rule.getElementsByTagNameNS('*', 'id'))[0]?.textContent ?? '';
      const ext = x14bars.get(id); if (ext) { const b = Array.from(ext.getElementsByTagNameNS('*', 'dataBar'))[0]; if (at(b, 'gradient') === '0') x.barSolid = true; x.x14id = id; }
      return x;
    }
    case 'colorScale': {
      const cs = kid(rule, 'colorScale'); const v = cfvos(cs); const cols = kids(cs, 'color').map((c) => col(c) ?? '#FFFFFF');
      const dflt = (v.length === 2 && v[0].t === 'min' && v[1].t === 'max') || (v.length === 3 && v[0].t === 'min' && v[1].t === 'percentile' && v[1].v === '50' && v[2].t === 'max');
      const vo = toVo(v);
      if (!vo || (v.length !== 2 && v.length !== 3) || cols.length !== v.length) return null;
      const x: CF = { ...base, type: 'scale', colors: cols, ...(dflt ? {} : { vo }) }; delete x.fmt; return x;
    }
    case 'iconSet': {
      const is = kid(rule, 'iconSet'); const v = cfvos(is); const set = at(is, 'iconSet') ?? '3TrafficLights1';
      const vo = toVo(v);
      if (!vo || v.length !== (Number(set[0]) || 3) || !/^(3Arrows|3ArrowsGray|4Arrows|4ArrowsGray|5Arrows|5ArrowsGray|3TrafficLights1|3TrafficLights2|3Signs|4TrafficLights|4RedToBlack|3Symbols|3Symbols2|3Flags|4Rating|5Quarters|5Rating)$/.test(set)) return null;
      const plain = v.every((c) => c.t === 'percent' && !c.gt && !isNaN(+c.v));
      const x: CF = { ...base, type: 'icons', iconSet: set, ...(plain ? { thresholds: v.map((c) => +c.v || 0) } : { vo }), ...(at(is, 'reverse') === '1' ? { reverse: true } : {}), ...sv(is) };
      delete x.fmt; return x;
    }
    default: return null;
  }
}
/** P.Office CfFmt → dxf */
function dxfXml(f?: CfFmt): string {
  if (!f) return '<dxf/>';
  const font = f.color || f.b || f.i || f.u || f.s ? `<font>${f.b ? '<b/>' : ''}${f.i ? '<i/>' : ''}${f.s ? '<strike/>' : ''}${f.u ? '<u/>' : ''}${f.color ? `<color rgb="${argb(f.color)}"/>` : ''}</font>` : '';
  const fill = f.fill ? `<fill><patternFill><bgColor rgb="${argb(f.fill)}"/></patternFill></fill>` : '';
  const side = (n: string) => `<${n} style="thin"><color rgb="${argb(f.border!)}"/></${n}>`;
  const border = f.border ? `<border>${side('left')}${side('right')}${side('top')}${side('bottom')}</border>` : '';
  return `<dxf>${font}${fill}${border}</dxf>`;
}
/** mốc P.Office → cfvo (số dạng =công thức ghi type="num" val="công thức" như Excel) */
function voXml(v: CfVo, icon = false): string {
  const val = v.v === undefined ? '' : ` val="${esc(v.v.replace(/^=/, ''))}"`;
  return `<cfvo type="${v.t}"${v.t === 'min' || v.t === 'max' ? '' : val}${icon && v.gt ? ' gte="0"' : ''}/>`;
}
const guid = () => '{' + 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (ch) => { const r = (Math.random() * 16) | 0; return (ch === 'x' ? r : (r & 3) | 8).toString(16).toUpperCase(); }) + '}';
function cfToXml(x: CF, prio: number, dxf: (f?: CfFmt) => number, canX14: boolean): { main: string; x14?: string } {
  const sq = [x, ...(x.more ?? [])].map(refOf).join(' ');
  const tl = addr(x.r0, x.c0);
  const stop = x.stop ? ' stopIfTrue="1"' : '';
  const wrap = (rule: string) => `<conditionalFormatting sqref="${sq}">${rule}</conditionalFormatting>`;
  const d = () => ` dxfId="${dxf(fmtOfRule(x))}"`;
  const fx = (f: string) => `<formula>${esc(toXlfn(f))}</formula>`;
  const p = ` priority="${prio}"${stop}`;
  switch (x.type) {
    case 'gt': case 'lt': case 'ge': case 'le': case 'eq': case 'ne': case 'between': case 'notBetween': {
      const op = Object.keys(CELLIS).find((k) => CELLIS[k] === x.type)!;
      const a = operandToX(x.a ?? String(x.v ?? 0));
      const b = x.type === 'between' || x.type === 'notBetween' ? fx(operandToX(x.b ?? '0')) : '';
      return { main: wrap(`<cfRule type="cellIs"${d()}${p} operator="${op}">${fx(a)}${b}</cfRule>`) };
    }
    case 'text': {
      const t = (x.text ?? '').replace(/"/g, '""');
      const [ty, op, f] = x.textOp === 'notContains' ? ['notContainsText', 'notContains', `ISERROR(SEARCH("${t}",${tl}))`] : x.textOp === 'begins' ? ['beginsWith', 'beginsWith', `LEFT(${tl},LEN("${t}"))="${t}"`] : x.textOp === 'ends' ? ['endsWith', 'endsWith', `RIGHT(${tl},LEN("${t}"))="${t}"`] : ['containsText', 'containsText', `NOT(ISERROR(SEARCH("${t}",${tl})))`];
      return { main: wrap(`<cfRule type="${ty}"${d()}${p} operator="${op}" text="${esc(x.text ?? '')}">${fx(f)}</cfRule>`) };
    }
    case 'date': return { main: wrap(`<cfRule type="timePeriod"${d()}${p} timePeriod="${x.period ?? 'today'}">${fx((PERIOD_F[x.period ?? 'today'] ?? PERIOD_F.today).replace(/@/g, tl))}</cfRule>`) };
    case 'dup': return { main: wrap(`<cfRule type="duplicateValues"${d()}${p}/>`) };
    case 'uniq': return { main: wrap(`<cfRule type="uniqueValues"${d()}${p}/>`) };
    case 'top': case 'bottom': return { main: wrap(`<cfRule type="top10"${d()}${p}${x.pct ? ' percent="1"' : ''}${x.type === 'bottom' ? ' bottom="1"' : ''} rank="${x.rank ?? 10}"/>`) };
    case 'above': case 'below': return { main: wrap(`<cfRule type="aboveAverage"${d()}${p}${x.type === 'below' ? ' aboveAverage="0"' : ''}${x.eqAvg ? ' equalAverage="1"' : ''}/>`) };
    case 'blank': return { main: wrap(`<cfRule type="containsBlanks"${d()}${p}>${fx(`LEN(TRIM(${tl}))=0`)}</cfRule>`) };
    case 'noBlank': return { main: wrap(`<cfRule type="notContainsBlanks"${d()}${p}>${fx(`LEN(TRIM(${tl}))>0`)}</cfRule>`) };
    case 'err': return { main: wrap(`<cfRule type="containsErrors"${d()}${p}>${fx(`ISERROR(${tl})`)}</cfRule>`) };
    case 'noErr': return { main: wrap(`<cfRule type="notContainsErrors"${d()}${p}>${fx(`NOT(ISERROR(${tl}))`)}</cfRule>`) };
    case 'expr': return { main: wrap(`<cfRule type="expression"${d()}${p}>${fx((x.formula ?? 'FALSE').replace(/^=/, ''))}</cfRule>`) };
    case 'bar': {
      const col = argb(x.barColor ?? '#638EC6');
      const sv = x.showValue === false ? ' showValue="0"' : '';
      // tô đặc cần phần mở rộng x14 (Excel 2010+); giữ liên kết x14 của tệp gốc nếu có
      const id = x.x14id ?? (x.barSolid && canX14 ? guid() : '');
      const link = id ? `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>${id}</x14:id></ext></extLst>` : '';
      const vos = x.vo?.length === 2 ? x.vo.map((v) => voXml(v)).join('') : '<cfvo type="min"/><cfvo type="max"/>';
      const main = wrap(`<cfRule type="dataBar"${p}><dataBar${sv}>${vos}<color rgb="${col}"/></dataBar>${link}</cfRule>`);
      const ext = !x.x14id && id ? `<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="${id}"><x14:dataBar minLength="0" maxLength="100" gradient="0" border="1"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="${col}"/><x14:negativeFillColor rgb="FFFF0000"/><x14:negativeBorderColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>${sq}</xm:sqref></x14:conditionalFormatting>` : undefined;
      return { main, x14: ext };
    }
    case 'scale': {
      const cols = x.colors?.length ? x.colors : ['#F8696B', '#FFEB84', '#63BE7B'];
      const vos = x.vo?.length === cols.length ? x.vo.map((v) => voXml(v)).join('') : cols.length === 2 ? '<cfvo type="min"/><cfvo type="max"/>' : '<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>';
      return { main: wrap(`<cfRule type="colorScale"${p}><colorScale>${vos}${cols.map((c) => `<color rgb="${argb(c)}"/>`).join('')}</colorScale></cfRule>`) };
    }
    case 'icons': {
      const set = x.iconSet ?? '3Arrows', n = Number(set[0]) || 3;
      const th = x.thresholds?.length === n ? x.thresholds : Array.from({ length: n }, (_, k) => Math.round((100 * k) / n));
      const vos = x.vo?.length === n ? x.vo.map((v) => voXml(v, true)).join('') : th.map((v) => `<cfvo type="percent" val="${v}"/>`).join('');
      return { main: wrap(`<cfRule type="iconSet"${p}><iconSet iconSet="${set}"${x.reverse ? ' reverse="1"' : ''}${x.showValue === false ? ' showValue="0"' : ''}>${vos}</iconSet></cfRule>`) };
    }
  }
  return { main: '' };
}
const quoteSheet = (n: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);

/* =====================================================================
   GHI
   ===================================================================== */
export type CellVal = string | number | boolean | { err: string } | undefined;
export type ValueOf = (sheet: number, a: string) => CellVal;

/** Bảng kiểu: gom phông/nền/viền/numFmt/xf không trùng; có thể nối tiếp vào styles.xml gốc để giữ chỉ số cũ. */
class StyleTable {
  fonts: string[] = []; fills: string[] = []; borders: string[] = []; numFmts = new Map<string, number>(); xfs: string[] = []; dxfs: string[] = [];
  private fontIdx = new Map<string, number>(); private fillIdx = new Map<string, number>(); private borderIdx = new Map<string, number>(); private xfIdx = new Map<string, number>();
  private nextFmt = 164;
  orig?: { xml: string };
  def = { name: 'Arial', size: 11 };
  /** Kiểu ô có tên: cellStyleXfs + cellStyles (cả mục gốc, viết lại trọn hai phần); tên (chữ thường)/builtinId → xfId */
  styleXfs: string[] = []; cellStyles: string[] = [];
  private namedIdx = new Map<string, number>(); private builtinIdx = new Map<number, number>();
  /** xfId gốc → xfId mới (kiểu tùy chỉnh đã xóa khỏi sổ bị bỏ khỏi cellStyleXfs; giữ cellStyleXfs và cellStyles khớp 1-1
      vì một số trình đọc như openpyxl coi xfId là vị trí trong danh sách cellStyles) */
  private xfMap: number[] = [];
  constructor(origXml?: string, def?: { name: string; size: number }, private resolve: (name: string) => NamedStyle | undefined = () => undefined, custom: NamedStyle[] = []) {
    if (def) this.def = def;
    if (origXml) {
      this.orig = { xml: origXml };
      const sx = /<cellStyleXfs[^>]*>([\s\S]*?)<\/cellStyleXfs>/.exec(origXml);
      const origSx = sx ? Array.from(sx[1].matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)).map((m) => m[0]) : [];
      const cs = /<cellStyles[^>]*>([\s\S]*?)<\/cellStyles>/.exec(origXml);
      const tags = cs ? Array.from(cs[1].matchAll(/<cellStyle\b[^>]*?(?:\/>|>[\s\S]*?<\/cellStyle>)/g)).map((m) => m[0]) : [];
      const keep = new Set(custom.map((x) => x.name.toLowerCase()));
      const kept: { tag: string; name: string; xid: number; bid?: number }[] = []; const drop = new Set<number>();
      for (const tag of tags) {
        const name = unesc(/\sname="([^"]*)"/.exec(tag)?.[1] ?? ''), xid = /\sxfId="(\d+)"/.exec(tag), bid = /\sbuiltinId="(\d+)"/.exec(tag);
        if (!xid) continue;
        if (!bid && !keep.has(name.toLowerCase())) { drop.add(+xid[1]); continue; }
        kept.push({ tag, name, xid: +xid[1], ...(bid ? { bid: +bid[1] } : {}) });
      }
      for (const k of kept) drop.delete(k.xid); // xf còn kiểu khác dùng chung thì giữ
      origSx.forEach((x, i) => { if (drop.has(i)) this.xfMap[i] = -1; else { this.xfMap[i] = this.styleXfs.length; this.styleXfs.push(x); } });
      const normal = kept.find((k) => k.bid === 0);
      const nIdx = normal ? Math.max(0, this.xfMap[normal.xid] ?? 0) : 0;
      this.xfMap = this.xfMap.map((v) => (v < 0 ? nIdx : v));
      for (const k of kept) {
        const nx = this.xfMap[k.xid] ?? nIdx;
        this.cellStyles.push(k.tag.replace(/\sxfId="\d+"/, ` xfId="${nx}"`));
        if (k.bid !== undefined && !this.builtinIdx.has(k.bid)) this.builtinIdx.set(k.bid, nx);
        if (!this.namedIdx.has(k.name.toLowerCase())) this.namedIdx.set(k.name.toLowerCase(), nx);
      }
      if (!this.styleXfs.length) { this.styleXfs.push('<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'); }
      if (!normal) { this.cellStyles.unshift(`<cellStyle name="Normal" xfId="${nIdx}" builtinId="0"/>`); this.builtinIdx.set(0, nIdx); }
      this.namedIdx.set('normal', this.builtinIdx.get(0) ?? nIdx);
      const cnt = (tag: string) => { const m = new RegExp(`<${tag}[^>]*count="(\\d+)"`).exec(origXml); if (m) return +m[1]; const n = (origXml.match(new RegExp(`<${tag.replace(/s$/, '')}[\\s>/]`, 'g')) ?? []).length; return n; };
      // giữ chỗ cho các mục gốc (không tái sử dụng để tránh sai lệch)
      this.fonts = new Array(cnt('fonts')).fill(''); this.fills = new Array(cnt('fills')).fill(''); this.borders = new Array(cnt('borders')).fill(''); this.xfs = new Array(cnt('cellXfs')).fill(''); this.dxfs = new Array(cnt('dxfs')).fill('');
      const ids = Array.from(origXml.matchAll(/<numFmt\s+numFmtId="(\d+)"/g)).map((m) => +m[1]);
      this.nextFmt = Math.max(164, ...ids.map((x) => x + 1));
      Array.from(origXml.matchAll(/<numFmt\s+numFmtId="(\d+)"\s+formatCode="([^"]*)"/g)).forEach((m) => this.numFmts.set(m[2].replace(/&quot;/g, '"').replace(/&amp;/g, '&'), +m[1]));
    } else {
      this.fonts.push(`<font><sz val="${this.def.size}"/><name val="${esc(this.def.name)}"/><family val="2"/></font>`);
      this.fills.push('<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>');
      this.borders.push('<border><left/><right/><top/><bottom/><diagonal/></border>');
      this.xfs.push('<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>');
      this.styleXfs.push('<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>');
      this.cellStyles.push('<cellStyle name="Normal" xfId="0" builtinId="0"/>');
      this.namedIdx.set('normal', 0); this.builtinIdx.set(0, 0);
    }
    // kiểu tùy chỉnh luôn ghi vào tệp (kể cả chưa dùng) như Excel
    for (const ns of custom) this.namedXfId(ns.name);
  }
  private fontId(s: Style) {
    const u = s.u ? (s.ul === 'double' ? '<u val="double"/>' : s.ul === 'acc' ? '<u val="singleAccounting"/>' : s.ul === 'dacc' ? '<u val="doubleAccounting"/>' : '<u/>') : '';
    const va = s.va ? `<vertAlign val="${s.va === 'sup' ? 'superscript' : 'subscript'}"/>` : '';
    return this.add(this.fonts, this.fontIdx, `<font>${s.b ? '<b/>' : ''}${s.i ? '<i/>' : ''}${s.strike ? '<strike/>' : ''}${u}${va}<sz val="${s.size ?? this.def.size}"/>${s.color ? `<color rgb="${argb(s.color)}"/>` : ''}<name val="${esc(s.font ?? this.def.name)}"/><family val="2"/></font>`);
  }
  private fillId(s: Style) {
    // mẫu tô: fgColor = màu mẫu (tự động = đen), bgColor = màu nền (không màu = trắng)
    if (s.grad) {
      const g = s.grad, bx = g.box ? (['left', 'right', 'top', 'bottom'] as const).map((k, i) => (g.box![i] ? ` ${k}="${g.box![i]}"` : '')).join('') : '';
      return this.add(this.fills, this.fillIdx, `<fill><gradientFill${g.box ? ` type="path"${bx}` : g.deg ? ` degree="${g.deg}"` : ''}>${g.st.map(([p, c]) => `<stop position="${p}"><color rgb="${argb(c)}"/></stop>`).join('')}</gradientFill></fill>`);
    }
    if (s.pat) return this.add(this.fills, this.fillIdx, `<fill><patternFill patternType="${s.pat}">${s.patC ? `<fgColor rgb="${argb(s.patC)}"/>` : '<fgColor indexed="64"/>'}${s.fill ? `<bgColor rgb="${argb(s.fill)}"/>` : '<bgColor indexed="65"/>'}</patternFill></fill>`);
    return s.fill ? this.add(this.fills, this.fillIdx, `<fill><patternFill patternType="solid"><fgColor rgb="${argb(s.fill)}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
  }
  private borderId(s: Style) {
    const side = (n: string, k?: BorderK, c?: string) => (k ? `<${n} style="${k}">${c ? `<color rgb="${argb(c)}"/>` : '<color auto="1"/>'}</${n}>` : `<${n}/>`);
    const dk = s.dgD ?? s.dgU;
    const dflags = `${s.dgU ? ' diagonalUp="1"' : ''}${s.dgD ? ' diagonalDown="1"' : ''}`;
    return s.bl || s.br || s.bt || s.bb || dk ? this.add(this.borders, this.borderIdx, `<border${dflags}>${side('left', s.bl, s.blC)}${side('right', s.br, s.brC)}${side('top', s.bt, s.btC)}${side('bottom', s.bb, s.bbC)}${side('diagonal', dk, s.dgC)}</border>`) : 0;
  }
  private alignXml(s: Style) {
    const al: string[] = [];
    if (s.align) al.push(`horizontal="${s.align === 'ca' ? 'centerContinuous' : s.align === 'dist' ? 'distributed' : s.align}"`);
    if (s.valign) al.push(`vertical="${s.valign === 'middle' ? 'center' : s.valign === 'dist' ? 'distributed' : s.valign}"`);
    if (s.rot) al.push(`textRotation="${s.rot === 255 ? 255 : s.rot < 0 ? 90 - s.rot : s.rot}"`);
    if (s.wrap) al.push('wrapText="1"'); if (s.shrink) al.push('shrinkToFit="1"'); if (s.indent) al.push(`indent="${s.indent}"`);
    if (s.dir) al.push(`readingOrder="${s.dir === 'rtl' ? 2 : 1}"`);
    return al.length ? `<alignment ${al.join(' ')}/>` : '';
  }
  /** xfId (chỉ số cellStyleXfs) của kiểu ô có tên; tạo mới khi tệp chưa có */
  namedXfId(name?: string): number {
    if (!name) return this.namedIdx.get('normal') ?? 0;
    const ns = this.resolve(name);
    if (ns?.builtin !== undefined && this.builtinIdx.has(ns.builtin)) return this.builtinIdx.get(ns.builtin)!;
    const got = this.namedIdx.get(name.toLowerCase()); if (got !== undefined) return got;
    if (!ns) return this.namedIdx.get('normal') ?? 0;
    const inc = new Set(ns.inc), st = ns.s;
    const fontId = inc.has('font') ? this.fontId(st) : 0, fillId = inc.has('fill') ? this.fillId(st) : 0, borderId = inc.has('border') ? this.borderId(st) : 0;
    const numFmtId = inc.has('num') ? this.numFmtId(codeFromFmt(st.fmt)) : 0;
    const al = inc.has('align') ? this.alignXml(st) : '';
    const pr = inc.has('prot') && (st.unlocked || st.fhide) ? `<protection${st.unlocked ? ' locked="0"' : ''}${st.fhide ? ' hidden="1"' : ''}/>` : '';
    const off = (c: StyleCat, a: string) => (inc.has(c) ? '' : ` ${a}="0"`);
    const xml = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}"${off('num', 'applyNumberFormat')}${off('font', 'applyFont')}${off('fill', 'applyFill')}${off('border', 'applyBorder')}${off('align', 'applyAlignment')}${off('prot', 'applyProtection')}${al || pr ? `>${al}${pr}</xf>` : '/>'}`;
    const id = this.styleXfs.length; this.styleXfs.push(xml);
    this.cellStyles.push(`<cellStyle name="${esc(ns.name)}" xfId="${id}"${ns.builtin !== undefined ? ` builtinId="${ns.builtin}"` : ''}/>`);
    this.namedIdx.set(ns.name.toLowerCase(), id); if (ns.builtin !== undefined) this.builtinIdx.set(ns.builtin, id);
    return id;
  }
  private add(list: string[], idx: Map<string, number>, xml: string) { let i = idx.get(xml); if (i === undefined) { i = list.length; list.push(xml); idx.set(xml, i); } return i; }
  numFmtId(code0: string) {
    const code = xlsxNumCode(code0);
    if (code === 'General') return 0;
    const b = builtinIdOf(code); if (b !== undefined) return b;
    let id = this.numFmts.get(code); if (id === undefined) { id = this.nextFmt++; this.numFmts.set(code, id); } return id;
  }
  xfFor(s?: Style): number {
    if (!s || !Object.keys(s).length) return 0;
    const key = JSON.stringify(s); const got = this.xfIdx.get(key); if (got !== undefined) return got;
    const fontId = this.fontId(s), fillId = this.fillId(s), borderId = this.borderId(s);
    const numFmtId = this.numFmtId(codeFromFmt(s.fmt));
    const al = this.alignXml(s);
    const pr = s.unlocked || s.fhide ? `<protection${s.unlocked ? ' locked="0"' : ''}${s.fhide ? ' hidden="1"' : ''}/>` : '';
    const kids = al + pr;
    const xfId = this.namedXfId(s.cs);
    const xml = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="${xfId}"${numFmtId ? ' applyNumberFormat="1"' : ''}${fontId ? ' applyFont="1"' : ''}${fillId ? ' applyFill="1"' : ''}${borderId ? ' applyBorder="1"' : ''}${al ? ' applyAlignment="1"' : ''}${pr ? ' applyProtection="1"' : ''}${kids ? `>${kids}</xf>` : '/>'}`;
    const id = this.xfs.length; this.xfs.push(xml); this.xfIdx.set(key, id); return id;
  }
  /** kiểu bảng tự tạo: kiểu chưa sửa ghi lại đúng đoạn gốc; dxf trùng với dxf gốc thì dùng lại để tệp không phình qua mỗi lần lưu */
  private ts = '';
  tableStyles(defs: TsDef[], defTs?: string, defPvs?: string) {
    const old = this.orig ? [...(/<dxfs[^>]*>([\s\S]*?)<\/dxfs>/.exec(this.orig.xml)?.[1] ?? '').matchAll(/<dxf\/>|<dxf>[\s\S]*?<\/dxf>/g)].map((m) => m[0]) : [];
    const has = this.orig && /<tableStyles\b/.test(this.orig.xml);
    if (!defs.length && !defTs && !defPvs && !has) return;
    const c = (k: string, x: TsColor) => (typeof x === 'string' ? `<${k} rgb="${argb(x)}"/>` : `<${k} theme="${x[0]}"${x[1] ? ` tint="${x[1]}"` : ''}/>`);
    const dxfOf = (d: TsDxf) => `<dxf>${d.b || d.i || d.s || d.u || d.c ? `<font>${d.b ? '<b/>' : ''}${d.i ? '<i/>' : ''}${d.s ? '<strike/>' : ''}${d.u ? '<u/>' : ''}${d.c ? c('color', d.c) : ''}</font>` : ''}${d.f ? `<fill><patternFill patternType="solid">${c('fgColor', d.f)}${c('bgColor', d.f)}</patternFill></fill>` : ''}${d.bd ? `<border>${TS_SIDES.filter(([, k]) => d.bd![k]).map(([n, k]) => `<${n} style="${d.bd![k]![0]}">${c('color', d.bd![k]![1])}</${n}>`).join('')}</border>` : ''}</dxf>`;
    const id = (d: TsDxf) => { const x = dxfOf(d), i = old.indexOf(x); return i >= 0 ? i : this.dxf(x); };
    const one = (t: TsDef) => { if (t.raw && this.orig) return t.raw; const es = Object.entries(t.el).filter(([, d]) => Object.keys(d).length); return `<tableStyle name="${esc(t.name)}"${t.kind === 'table' ? ' pivot="0"' : t.kind === 'pivot' ? ' table="0"' : ''} count="${es.length}">${es.map(([k, d]) => `<tableStyleElement type="${k}"${d.n && d.n > 1 ? ` size="${d.n}"` : ''}${Object.keys(d).some((q) => q !== 'n') ? ` dxfId="${id(d)}"` : ''}/>`).join('')}</tableStyle>`; };
    this.ts = `<tableStyles count="${defs.length}" defaultTableStyle="${esc(defTs ?? 'TableStyleMedium2')}" defaultPivotStyle="${esc(defPvs ?? 'PivotStyleLight16')}">${defs.map(one).join('')}</tableStyles>`;
  }
  dxf(xml: string) { const i = this.dxfs.length; this.dxfs.push(xml); return i; }
  toXml(): string {
    const nf = Array.from(this.numFmts.entries()).filter(([, id]) => id >= 164).map(([c, id]) => `<numFmt numFmtId="${id}" formatCode="${esc(c)}"/>`);
    if (this.orig) {
      // nối các mục mới vào từng danh sách của styles.xml gốc
      let xml = this.orig.xml;
      const append = (tag: string, items: string[], origCount: number) => {
        const news = items.slice(origCount).join('');
        if (!news) return;
        const open = new RegExp(`<${tag}(\\s[^>]*)?>`); const m = open.exec(xml);
        if (m) {
          xml = xml.replace(new RegExp(`(<${tag}(?:\\s[^>]*)?>)([\\s\\S]*?)(</${tag}>)`), (_, o: string, body: string, c: string) => o.replace(/count="\d+"/, `count="${items.length}"`) + body + news + c);
        } else {
          const after = tag === 'numFmts' ? /<fonts/ : tag === 'cellStyleXfs' ? /<cellXfs/ : tag === 'dxfs' || tag === 'cellStyles' ? (tag === 'cellStyles' ? /<dxfs|<tableStyles|<colors|<extLst|<\/styleSheet>/ : /<tableStyles|<colors|<extLst|<\/styleSheet>/) : /<cellStyles|<dxfs|<tableStyles|<\/styleSheet>/;
          xml = xml.replace(after, (s) => `<${tag} count="${items.length}">${news}</${tag}>` + s);
        }
      };
      const origFmtCount = (xml.match(/<numFmt\s/g) ?? []).length;
      append('numFmts', [...new Array(origFmtCount).fill(''), ...nf], origFmtCount);
      const origCounts = { fonts: this.fonts.filter((x) => x === '').length, fills: this.fills.filter((x) => x === '').length, borders: this.borders.filter((x) => x === '').length, cellXfs: this.xfs.filter((x) => x === '').length, dxfs: this.dxfs.filter((x) => x === '').length };
      append('fonts', this.fonts, origCounts.fonts); append('fills', this.fills, origCounts.fills); append('borders', this.borders, origCounts.borders);
      // cellXfs gốc: đánh lại xfId theo cellStyleXfs mới (trước khi nối các xf mới đã dùng chỉ số mới)
      xml = xml.replace(/(<cellXfs(?:\s[^>]*)?>)([\s\S]*?)(<\/cellXfs>)/, (_, o: string, body: string, c: string) => o + body.replace(/(<xf\b[^>]*?\sxfId=")(\d+)"/g, (_m: string, a: string, n: string) => `${a}${this.xfMap[+n] ?? 0}"`) + c);
      append('cellXfs', this.xfs, origCounts.cellXfs); append('dxfs', this.dxfs, origCounts.dxfs);
      // cellStyleXfs + cellStyles viết lại trọn (giữ mục gốc còn dùng, bỏ kiểu tùy chỉnh đã xóa, nối kiểu mới)
      const section = (tag: string, items: string[], before: RegExp) => {
        const body = `<${tag} count="${items.length}">${items.join('')}</${tag}>`;
        const re = new RegExp(`<${tag}(?:\\s[^>]*)?(?:/>|>[\\s\\S]*?</${tag}>)`);
        xml = re.test(xml) ? xml.replace(re, () => body) : xml.replace(before, (m) => body + m);
      };
      section('cellStyleXfs', this.styleXfs, /<cellXfs/);
      if (this.ts) { const re = /<tableStyles\b[^>]*?(?:\/>|>[\s\S]*?<\/tableStyles>)/; xml = re.test(xml) ? xml.replace(re, () => this.ts) : xml.replace(/<colors|<extLst|<\/styleSheet>/, (m) => this.ts + m); }
      section('cellStyles', this.cellStyles, /<dxfs|<tableStyles|<colors|<extLst|<\/styleSheet>/);
      return xml;
    }
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${nf.length ? `<numFmts count="${nf.length}">${nf.join('')}</numFmts>` : ''}<fonts count="${this.fonts.length}">${this.fonts.join('')}</fonts><fills count="${this.fills.length}">${this.fills.join('')}</fills><borders count="${this.borders.length}">${this.borders.join('')}</borders><cellStyleXfs count="${this.styleXfs.length}">${this.styleXfs.join('')}</cellStyleXfs><cellXfs count="${this.xfs.length}">${this.xfs.join('')}</cellXfs><cellStyles count="${this.cellStyles.length}">${this.cellStyles.join('')}</cellStyles><dxfs count="${this.dxfs.length}">${this.dxfs.join('')}</dxfs>${this.ts || '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'}</styleSheet>`;
  }
}

/** printOptions, pageMargins, pageSetup, headerFooter của một thiết lập trang (dùng cho trang tính và Dạng xem tùy chỉnh) */
function printPartsXml(st: Setup): Partial<Record<'printOptions' | 'pageMargins' | 'pageSetup' | 'headerFooter', string>> {
  const o: Partial<Record<'printOptions' | 'pageMargins' | 'pageSetup' | 'headerFooter', string>> = {};
  const poAttrs = [st.gridlines ? 'gridLines="1"' : '', st.headings ? 'headings="1"' : '', st.centerH ? 'horizontalCentered="1"' : '', st.centerV ? 'verticalCentered="1"' : ''].filter(Boolean);
  if (poAttrs.length) o.printOptions = `<printOptions ${poAttrs.join(' ')}/>`;
  const cm = (x: number) => Math.round((x / 2.54) * 10000) / 10000;
  const hm = st.hfMargins ?? [0.76, 0.76];
  o.pageMargins = `<pageMargins left="${cm(st.margins[3])}" right="${cm(st.margins[1])}" top="${cm(st.margins[0])}" bottom="${cm(st.margins[2])}" header="${cm(hm[0])}" footer="${cm(hm[1])}"/>`;
  const psAttrs = [`paperSize="${PAPER_ID[st.paper]}"`, `orientation="${st.orient}"`];
  const sc = scaleOf(st);
  if (sc.kind === 'fit') psAttrs.push(`fitToWidth="${sc.w}"`, `fitToHeight="${sc.h}"`); else if (sc.pct !== 100) psAttrs.push(`scale="${Math.round(sc.pct)}"`);
  if (st.blackWhite) psAttrs.push('blackAndWhite="1"');
  if (st.draft) psAttrs.push('draft="1"');
  if (st.comments === 'end') psAttrs.push('cellComments="atEnd"'); else if (st.comments === 'asDisplayed') psAttrs.push('cellComments="asDisplayed"');
  if (st.firstPage && st.firstPage !== 'Tự động' && !isNaN(+st.firstPage)) psAttrs.push(`firstPageNumber="${+st.firstPage}"`, 'useFirstPageNumber="1"');
  if (st.pageOrder === 'overThenDown') psAttrs.push('pageOrder="overThenDown"');
  if (st.errorsAs && st.errorsAs !== 'displayed') psAttrs.push(`errors="${st.errorsAs}"`);
  o.pageSetup = `<pageSetup ${psAttrs.join(' ')}/>`;
  {
    const el = (n: string, v?: string) => (v ? `<${n}>${esc(hfToX(v))}</${n}>` : '');
    const attrs = [st.hfOddEven ? ' differentOddEven="1"' : '', st.hfFirst ? ' differentFirst="1"' : '', st.hfScale === false ? ' scaleWithDoc="0"' : '', st.hfAlign === false ? ' alignWithMargins="0"' : ''].join('');
    const inner = el('oddHeader', st.header) + el('oddFooter', st.footer) + (st.hfOddEven ? el('evenHeader', st.evenHeader) + el('evenFooter', st.evenFooter) : '') + (st.hfFirst ? el('firstHeader', st.firstHeader) + el('firstFooter', st.firstFooter) : '');
    if (inner || attrs) o.headerFooter = `<headerFooter${attrs}>${inner}</headerFooter>`;
  }
  return o;
}
/** customSheetView của một dạng xem tùy chỉnh do P.Office tạo (thứ tự con: pane, selection, ngắt trang, in, autoFilter) */
function customSheetViewXml(v: CustomView, sd: SheetData): string {
  const sn = v.sheets[sd.name]; if (!sn) return '';
  const f = sn.freeze && (sn.freeze.r || sn.freeze.c) ? sn.freeze : null;
  const ap = f ? (f.r && f.c ? 'bottomRight' : f.r ? 'bottomLeft' : 'topRight') : '';
  const pane = f ? `<pane${f.c ? ` xSplit="${f.c}"` : ''}${f.r ? ` ySplit="${f.r}"` : ''} topLeftCell="${addr(f.r, f.c)}" activePane="${ap}" state="frozen"/>` : '';
  const sel = sn.sel ? `<selection${ap ? ` pane="${ap}"` : ''} activeCell="${sn.sel.split(':')[0]}" sqref="${sn.sel}"/>` : '';
  let pr = '';
  if (v.print && sn.setup) {
    const b = sn.breaks;
    if (b?.rows.length) pr += `<rowBreaks count="${b.rows.length}" manualBreakCount="${b.rows.length}">${b.rows.map((r) => `<brk id="${r}" max="16383" man="1"/>`).join('')}</rowBreaks>`;
    if (b?.cols.length) pr += `<colBreaks count="${b.cols.length}" manualBreakCount="${b.cols.length}">${b.cols.map((c) => `<brk id="${c}" max="1048575" man="1"/>`).join('')}</colBreaks>`;
    const pp = printPartsXml(sn.setup);
    pr += (pp.pageMargins ?? '') + (pp.printOptions ?? '') + (pp.pageSetup ?? '') + (pp.headerFooter ?? '');
  }
  const flt = v.hidden && sn.filter ? sn.filter : null;
  const af = flt ? `<autoFilter ref="${addr(flt.r0, flt.c0)}:${addr(flt.r1, flt.c1)}">${filterColsXml(sd, flt)}</autoFilter>` : '';
  const attrs = [`guid="${esc(v.guid)}"`, `scale="${Math.round(sn.zoom ?? 100)}"`, sn.grid === false ? 'showGridLines="0"' : '', v.hidden && sn.hidRows?.length ? 'hiddenRows="1"' : '', v.hidden && sn.hidCols?.length ? 'hiddenColumns="1"' : '', flt ? 'filter="1" showAutoFilter="1"' : '', v.print && sn.setup?.scale === 'fitSheet' ? 'fitToPage="1"' : '', 'topLeftCell="A1"'].filter(Boolean).join(' ');
  return `<customSheetView ${attrs}>${pane}${sel}${pr}${af}</customSheetView>`;
}
const SHEET_ORDER = ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];
const GENERATED = new Set(['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetProtection', 'protectedRanges', 'autoFilter', 'mergeCells', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks']);

export interface WriteOpts { /** Dạng xem tùy chỉnh (undefined = giữ nguyên phần gốc) */ views?: CustomView[]; names?: Record<string, string>; active?: number; cellValue?: ValueOf; /** ô cần ghi thành công thức mảng (hỏi sau khi đã lấy giá trị ô đó) */ needsArray?: (si: number, a: string) => boolean; keep?: ArrayBuffer; title?: string; /** Bảo vệ sổ làm việc (cấu trúc); null/không có = không bảo vệ */ wbProt?: SheetProt | null; /** sổ ngoài theo thứ tự [n] (undefined: giữ phần gốc) */ ext?: { list: ExtBook[]; vals: ExtVals } }

/** Ghi sổ làm việc thành .xlsx. Nếu có `keep` (gói gốc) thì ghi đè lên gói đó, giữ nguyên phần chưa hỗ trợ. */
/** điều kiện lọc (giá trị đang ẩn) → các filterColumn của autoFilter */
/** chữ đang hiện của ô: khóa so khớp của bộ lọc, giống chữ trong danh sách lọc và slicer của bảng */
function filterText(c?: Cell): string {
  if (!c) return ''; const v = c.v.startsWith('=') ? c.cv ?? '' : c.v; if (v === '' || !c.s?.fmt) return v.replace(/^'/, '');
  return display({ names: [''], raw: () => v }, 0, 'A1', c.s.fmt).text;
}
/** ô ngày → [năm, tháng, ngày, giờ, phút, giây]; ô khác → null */
function dateParts(c?: Cell): number[] | null {
  if (!c || (c.s?.fmt ? !(/^date/i.test(c.s.fmt) || (/^c:/.test(c.s.fmt) && /[dy]/i.test(c.s.fmt.slice(2).replace(/"[^"]*"|\[[^\]]*\]|\\./g, '')))) : c.v.startsWith('=') || c.v === '' || !isNaN(+c.v))) return null;
  const v = c.v.startsWith('=') ? c.cv ?? '' : c.v, n = v === '' ? NaN : isNaN(+v) ? parseDate(v) ?? NaN : +v; if (!Number.isFinite(n)) return null;
  const d = new Date(Math.round((n - 25569) * 86400) * 1000); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds()];
}
function filterColsXml(sd: SheetData, f: NonNullable<SheetData['filter']>): string {
  const cols: string[] = [];
  Object.entries(f.hide).forEach(([c, hidden]) => {
    if (!hidden?.length) return;
    const hid = new Set(hidden), shown = new Set<string>(), dates = new Map<string, number[]>();
    for (let r = f.r0 + 1; r <= f.r1; r++) { const cell = sd.cells[addr(r, +c)], t = filterText(cell); if (hid.has(t)) continue; const d = t ? dateParts(cell) : null; if (d) dates.set(d.slice(0, 3).join('-'), d); else shown.add(t); }
    // ngày ghi theo dateGroupItem như Excel; mọi giá trị đều ẩn thì vẫn ghi bộ lọc rỗng
    cols.push(`<filterColumn colId="${+c - f.c0}"><filters${shown.has('') ? ' blank="1"' : ''}>${[...shown].filter(Boolean).map((v) => `<filter val="${esc(v)}"/>`).join('')}${[...dates.values()].map((d) => `<dateGroupItem year="${d[0]}" month="${d[1]}" day="${d[2]}" dateTimeGrouping="day"/>`).join('')}</filters></filterColumn>`);
  });
  return cols.join('');
}
/** thuộc tính sheetView: giữ nguyên của tệp gốc, chỉ thay thứ đã đổi trong P.Office */
function viewAttrs(v: SheetViewSt | undefined): string {
  if (!v) return '';
  const o = { ...(v.raw ?? {}) }, flag = (k: string, val: boolean, def: boolean) => { if ((o[k] === undefined ? def : o[k] === '1' || o[k] === 'true') !== val) { if (val === def) delete o[k]; else o[k] = val ? '1' : '0'; } };
  flag('showFormulas', !!v.formulas, false); flag('showGridLines', v.gridlines !== false, true); flag('showRowColHeaders', v.heads !== false, true);
  const mode = v.mode === 'break' ? 'pageBreakPreview' : v.mode === 'layout' ? 'pageLayout' : undefined;
  if (mode) o.view = mode; else if (o.view !== 'normal') delete o.view;
  const z = Math.round(v.zoom ?? 100);
  if (z !== (+o.zoomScale || 100)) { o.zoomScale = String(z); o[mode === 'pageBreakPreview' ? 'zoomScaleSheetLayoutView' : mode ? 'zoomScalePageLayoutView' : 'zoomScaleNormal'] = String(z); }
  const ORD = ['windowProtection', 'showFormulas', 'showGridLines', 'showRowColHeaders', 'showZeros', 'rightToLeft', 'showRuler', 'showOutlineSymbols', 'defaultGridColor', 'showWhiteSpace', 'view', 'colorId', 'zoomScale', 'zoomScaleNormal', 'zoomScaleSheetLayoutView', 'zoomScalePageLayoutView'];
  return ORD.filter((k) => o[k] !== undefined).map((k) => ` ${k}="${esc(o[k])}"`).join('');
}

export async function writeXlsx(book: SheetData[], opts: WriteOpts = {}): Promise<Uint8Array> {
  const zip = opts.keep ? await JSZip.loadAsync(opts.keep) : new JSZip();
  const text = async (p?: string) => (p && zip.file(p) ? zip.file(p)!.async('string') : undefined);
  const put = (p: string, xml: string) => zip.file(p, xml);
  // --- vị trí các phần
  const rootRels = readRels(await text('_rels/.rels'));
  const wbPath = Object.values(rootRels).find((r) => r.type === REL('officeDocument'))?.target.replace(/^\//, '') ?? 'xl/workbook.xml';
  const xlDir = dirOf(wbPath);
  const wbRels = readRels(await text(relsPath(wbPath)));
  const partOf = (type: string) => { const r = Object.values(wbRels).find((x) => x.type === REL(type)); return r ? joinPath(wbPath, r.target) : undefined; };
  const origWb = opts.keep ? parseXml((await text(wbPath)) ?? '<workbook/>').documentElement : null;
  // content types
  let ctXml = (await text('[Content_Types].xml')) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`;
  const ensureDefault = (ext: string, ct: string) => { if (!new RegExp(`Extension="${ext}"`).test(ctXml)) ctXml = ctXml.replace('</Types>', `<Default Extension="${ext}" ContentType="${ct}"/></Types>`); };
  const ensureOverride = (part: string, ct: string) => { const pn = '/' + part; if (!ctXml.includes(`PartName="${pn}"`)) ctXml = ctXml.replace('</Types>', `<Override PartName="${pn}" ContentType="${ct}"/></Types>`); };
  const removeOverride = (part: string) => { ctXml = ctXml.replace(new RegExp(`<Override PartName="/${part.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`), ''); };
  ensureDefault('rels', 'application/vnd.openxmlformats-package.relationships+xml'); ensureDefault('xml', 'application/xml');
  // --- kiểu & chuỗi
  const stylesPath = partOf('styles') ?? xlDir + 'styles.xml';
  const styles = new StyleTable(await text(stylesPath), book[0]?.defFont ?? { name: 'Arial', size: 11 }, (n) => findStyle(book, n, book[0]?.theme), customStyles(book));
  const sstPath = partOf('sharedStrings') ?? xlDir + 'sharedStrings.xml';
  const sst: string[] = []; const sstIdx = new Map<string, number>();
  const sstId = (s: string) => { let i = sstIdx.get(s); if (i === undefined) { i = sst.length; sst.push(s); sstIdx.set(s, i); } return i; };
  // --- bỏ calcChain (Excel tự dựng lại)
  const ccRel = Object.entries(wbRels).find(([, r]) => r.type === REL('calcChain'));
  if (ccRel) { const p = joinPath(wbPath, ccRel[1].target); zip.remove(p); removeOverride(p); delete wbRels[ccRel[0]]; }
  // --- trang tính: ánh xạ sang phần gốc theo tên (giữ r:id/sheetId nếu còn)
  const origSheets = origWb ? kids(kid(origWb, 'sheets'), 'sheet').map((s) => ({ name: at(s, 'name') ?? '', sheetId: atn(s, 'sheetId') ?? 0, rid: s.getAttributeNS(R_NS, 'id') ?? at(s, 'r:id') ?? '' })) : [];
  const usedOrig = new Set<string>();
  let nextSheetId = Math.max(0, ...origSheets.map((s) => s.sheetId)) + 1;
  let nextRid = Math.max(0, ...Object.keys(wbRels).map((k) => +(k.replace(/\D/g, '') || 0))) + 1;
  const wbRelLines: string[] = [];
  const sheetLines: string[] = []; const definedNames: string[] = []; const sheetIdByName = new Map<string, number>();
  const takenPaths = new Set(Object.keys(zip.files));
  /** ảnh nền cũ đã bỏ quan hệ: xóa tệp ảnh khi không còn quan hệ nào trỏ tới */
  const dropMedia = new Set<string>();
  const freshPath = (dir: string, base: string, ext: string) => { let i = 1; while (takenPaths.has(`${dir}${base}${i}.${ext}`)) i++; const p = `${dir}${base}${i}.${ext}`; takenPaths.add(p); return p; };
  let commentsN = 0, tableN = 0;
  // người viết nhận xét luồng: giữ id của person.xml gốc theo tên hiển thị
  const personIds = new Map<string, string>(); const usedTcIds = new Set<string>(); const tcIdOf = new Map<Thread, string>();
  const personRelKey = Object.keys(wbRels).find((k) => wbRels[k].type === REL_PERSON);
  const personPath = personRelKey ? joinPath(wbPath, wbRels[personRelKey].target) : xlDir + 'persons/person.xml';
  { const px = await text(personPath); if (px) Array.from(parseXml(px).getElementsByTagNameNS('*', 'person')).forEach((e) => { const n = at(e, 'displayName'), id = at(e, 'id'); if (n && id && !personIds.has(n)) personIds.set(n, id); }); }
  const personsUsedBefore = personIds.size;
  // --- slicer: gỡ các slicer P.Office vận hành được để ghi lại theo mô hình; slicer khác giữ nguyên
  const slPkg = await scanSlicers(zip, wbPath, origSheets.flatMap((o) => (wbRels[o.rid] ? [joinPath(wbPath, wbRels[o.rid].target)] : [])), PV_MARK);
  const slDrop = slPkg ? await dropMine(zip, slPkg, removeOverride) : { wb: new Set<string>(), sheets: new Map<string, Set<string>>() };
  slDrop.wb.forEach((id) => delete wbRels[id]);
  const pvSheet = new Map(book.flatMap((sd, i) => (sd.pivots ?? []).map((p) => [p.name, i] as const))), pvByName = new Map(book.flatMap((sd) => (sd.pivots ?? []).map((p) => [p.name, p] as const)));
  const slCol = (sd: SheetData, q: Slicer) => { const t = tablesOf(sd).find((x) => x.name === q.tbl); if (!t) return null; for (let c = t.c0; c <= t.c1; c++) if (((t.noHeader ? t.hdr?.[c - t.c0] : sd.cells[addr(t.r0, c)]?.v) ?? '').replace(/^'/, '') === q.f) return { t, col: c - t.c0 + 1 }; return null; };
  const slPlan = planSlicers(book, (q, i) => (q.pv ? !!pvByName.get(q.pv)?.cache.fields.includes(q.f) : !!slCol(book[i], q)), [...Object.keys(opts.names ?? {}), ...(slPkg?.caches ?? []).filter((c) => !c.mine).map((c) => c.name)], slPkg?.others ?? []);
  const slFields = (pv: string) => [...new Set(slPlan.flat().filter((o) => o.q.pv === pv).map((o) => o.q.f))];
  const slCaches = new Map<string, string>(); // tên bộ nhớ đệm slicer → XML
  const slItems = new Map<string, { id: number; items: ReturnType<typeof pivotXml>['slicers'] }>();
  // --- PivotTable do P.Office ghi lần trước (dấu refreshedBy): gỡ hết để ghi lại theo mô hình; PivotTable của Excel giữ nguyên
  const pvDropped = new Set<string>(), pvDroppedRids = new Set<string>();
  for (const [rid, r] of Object.entries(wbRels)) {
    if (r.type !== REL('pivotCacheDefinition')) continue;
    const cp = joinPath(wbPath, r.target); const cx = await text(cp);
    if (cx && !cx.includes(`refreshedBy="${PV_MARK}"`)) continue;
    Object.values(readRels(await text(relsPath(cp)))).forEach((x) => { const q = joinPath(cp, x.target); zip.remove(q); removeOverride(q); });
    zip.remove(cp); zip.remove(relsPath(cp)); removeOverride(cp); delete wbRels[rid]; pvDroppedRids.add(rid); pvDropped.add(cp);
  }
  for (const f of Object.keys(zip.files)) {
    if (!/^xl\/pivotTables\/[^/]+\.xml$/.test(f)) continue;
    const rr = readRels(await text(relsPath(f)));
    if (Object.values(rr).some((x) => x.type === REL('pivotCacheDefinition') && pvDropped.has(joinPath(f, x.target)))) { zip.remove(f); zip.remove(relsPath(f)); removeOverride(f); pvDropped.add(f); }
  }
  // số thứ tự của phần vừa gỡ được dùng lại: lưu nhiều lần ra cùng tên phần
  takenPaths.clear(); Object.keys(zip.files).forEach((f) => takenPaths.add(f));
  const origCaches = origWb ? kids(kid(origWb, 'pivotCaches'), 'pivotCache').filter((k) => !pvDroppedRids.has(k.getAttributeNS(R_NS, 'id') ?? at(k, 'r:id') ?? '')) : [];
  // mã bộ nhớ đệm cho slicer (x14): khác 0 và không trùng mã của bộ nhớ đệm Excel
  const usedPvIds = new Set<number>(); for (const f of Object.keys(zip.files)) if (/pivotCacheDefinition[^/]*\.xml$/.test(f)) { const id = /\spivotCacheId="(\d+)"/.exec((await text(f)) ?? '')?.[1]; if (id) usedPvIds.add(+id); }
  const newPvId = () => { let i = 1; while (usedPvIds.has(i)) i++; usedPvIds.add(i); return i; };
  let nextCacheId = Math.max(0, ...origCaches.map((k) => atn(k, 'cacheId') ?? 0)) + 1;
  const pivotCacheLines = origCaches.map(ser);
  Object.keys(zip.files).forEach((f) => { const m = /xl\/comments(\d+)\.xml$/.exec(f); if (m) commentsN = Math.max(commentsN, +m[1]); const t = /xl\/tables\/table(\d+)\.xml$/.exec(f); if (t) tableN = Math.max(tableN, +t[1]); });
  // mã bảng của tệp gốc: nơi khác (slicer, truy vấn) trỏ tới bảng theo mã này
  const tableIds = new Map<string, number>();
  for (const f of Object.keys(zip.files)) if (/xl\/tables\/[^/]+\.xml$/.test(f)) { const id = +(/<(?:\w+:)?table\b[^>]*?\sid="(\d+)"/.exec((await text(f)) ?? '')?.[1] ?? 0); if (id) { tableIds.set(f, id); tableN = Math.max(tableN, id); } }

  for (let si = 0; si < book.length; si++) {
    const sd = book[si];
    const orig = origSheets.find((o) => o.name === sd.name && !usedOrig.has(o.rid) && wbRels[o.rid]?.type === REL('worksheet'));
    let path: string, rid: string, sheetId: number;
    if (orig) { usedOrig.add(orig.rid); rid = orig.rid; sheetId = orig.sheetId; path = joinPath(wbPath, wbRels[rid].target); }
    else { rid = `rId${nextRid++}`; sheetId = nextSheetId++; path = freshPath(xlDir + 'worksheets/', 'sheet', 'xml'); }
    wbRelLines.push(`<Relationship Id="${rid}" Type="${REL('worksheet')}" Target="${path.startsWith(xlDir) ? path.slice(xlDir.length) : '/' + path}"/>`);
    sheetIdByName.set(sd.name, sheetId); await progStep(0.1 + (0.5 * sheetLines.length) / book.length);
    sheetLines.push(`<sheet name="${esc(sd.name)}" sheetId="${sheetId}" r:id="${rid}"${sd.veryHidden ? ' state="veryHidden"' : sd.hidden ? ' state="hidden"' : ''}/>`);
    ensureOverride(path, CT.sheet);
    // phần ô được ghi lại từ sổ nên không cần đọc lại: bỏ sheetData trước khi phân tích, trang vài trăm nghìn ô đỡ được phần lớn thời gian lưu
    const origWs = orig ? parseXml(((await text(path)) ?? '<worksheet/>').replace(/<((?:\w+:)?)sheetData(?:\s[^>]*)?>[\s\S]*?<\/\1sheetData\s*>/, '')).documentElement : null;
    const sRelsPath = relsPath(path);
    const sRels = readRels(await text(sRelsPath));
    let nextSRid = Math.max(0, ...Object.keys(sRels).map((k) => +(k.replace(/\D/g, '') || 0))) + 1;
    Object.keys(sRels).forEach((k) => { if (sRels[k].type === REL('pivotTable') && pvDropped.has(joinPath(path, sRels[k].target))) delete sRels[k]; });
    slDrop.sheets.get(path)?.forEach((id) => delete sRels[id]);
    // bỏ các quan hệ liên kết cũ (sẽ ghi lại)
    for (const [k, r] of Object.entries(sRels)) if (r.type === REL('hyperlink')) delete sRels[k];
    const parts: Record<string, string> = {};
    const preserved: Record<string, string[]> = {};
    if (origWs) Array.from(origWs.children).forEach((ch) => { if (!GENERATED.has(ch.localName)) (preserved[ch.localName] ??= []).push(ser(ch)); });
    // --- sheetPr
    const prChildren: string[] = [];
    if (sd.color) prChildren.push(`<tabColor rgb="${argb(sd.color)}"/>`);
    {
      // outlinePr: giữ thuộc tính gốc (summaryRight, applyStyles, showOutlineSymbols…), summaryBelow theo phân cấp hiện tại
      const oa: Record<string, string> = {};
      const o0 = origWs ? kid(kid(origWs, 'sheetPr'), 'outlinePr') : null;
      if (o0) Array.from(o0.attributes).forEach((a) => { if (a.name !== 'xmlns') oa[a.name] = a.value; });
      if (sd.olAbove) oa.summaryBelow = '0'; else delete oa.summaryBelow; if (sd.olLeft) oa.summaryRight = '0'; else delete oa.summaryRight;
      if (Object.keys(oa).length) prChildren.push(`<outlinePr${Object.entries(oa).map(([k, v]) => ` ${k}="${esc(v)}"`).join('')}/>`);
    }
    if (scaleOf(sd.setup).kind === 'fit') prChildren.push('<pageSetUpPr fitToPage="1"/>');
    const prAttrs = (origWs && kid(origWs, 'sheetPr')) ? Array.from(kid(origWs, 'sheetPr')!.attributes).filter((a) => a.name !== 'xmlns').map((a) => ` ${a.name}="${esc(a.value)}"`).join('') : '';
    // chỉ khi đang lọc thật (có điều kiện ở một cột): mới bật nút lọc mà ghi filterMode thì Excel báo "Filter Mode"
    const prAttrs2 = sd.filter && filterColsXml(sd, sd.filter) && !/filterMode/.test(prAttrs) ? prAttrs + ' filterMode="1"' : prAttrs;
    if (prChildren.length || prAttrs2) parts.sheetPr = `<sheetPr${prAttrs2}>${prChildren.join('')}</sheetPr>`;
    // --- phạm vi
    let mr = 0, mc = 0; const rows = new Map<number, [number, Cell][]>();
    for (const a in sd.cells) { const p = parseAddr(a); if (!p) continue; const cell = sd.cells[a]; if (!cell.v && !cell.s && !cell.note && !cell.link) continue; mr = Math.max(mr, p[0]); mc = Math.max(mc, p[1]); (rows.get(p[0]) ?? rows.set(p[0], []).get(p[0])!).push([p[1], cell]); }
    parts.dimension = `<dimension ref="${rows.size ? `A1:${addr(mr, mc)}` : 'A1'}"/>`;
    // --- sheetViews
    const fr = sd.freeze ?? { r: 0, c: 0 };
    let pane = fr.r || fr.c ? `<pane${fr.c ? ` xSplit="${fr.c}"` : ''}${fr.r ? ` ySplit="${fr.r}"` : ''} topLeftCell="${addr(fr.r, fr.c)}" activePane="${fr.r && fr.c ? 'bottomRight' : fr.r ? 'bottomLeft' : 'topRight'}" state="frozen"/>` : '';
    let tlc = '';
    if (!pane && sd.split) {
      const g = geomOf(sd), sp = sd.split; let xs = sp.x, ys = sp.y;
      if (xs === undefined) { xs = 0; for (let c = 0; c < sp.c; c++) xs += g.cw(c); }
      if (ys === undefined) { ys = 0; for (let r = 0; r < sp.r; r++) ys += g.rh(r); }
      if (sp.t || sp.l) tlc = ` topLeftCell="${addr(sp.t ?? 0, sp.l ?? 0)}"`;
      if (xs > 0 || ys > 0) pane = `<pane${xs > 0 ? ` xSplit="${Math.round((xs + 40) * 15)}"` : ''}${ys > 0 ? ` ySplit="${Math.round((ys + 24) * 15)}"` : ''} topLeftCell="${addr(ys > 0 ? sp.r : sp.t ?? 0, xs > 0 ? sp.c : sp.l ?? 0)}" activePane="${xs > 0 && ys > 0 ? 'bottomRight' : ys > 0 ? 'bottomLeft' : 'topRight'}" state="split"/>`;
    }
    parts.sheetViews = `<sheetViews><sheetView${si === (opts.active ?? 0) ? ' tabSelected="1"' : ''}${viewAttrs(sd.view)}${tlc} workbookViewId="0">${pane}</sheetView></sheetViews>`;
    const mdw = mdwOf(sd), defW = px2fw(sd.defColW ?? 96, mdw), defH = px2pt(sd.defRowH ?? 24);
    parts.sheetFormatPr = `<sheetFormatPr defaultColWidth="${defW}" defaultRowHeight="${defH}" customHeight="1"${sd.groups?.length ? ` outlineLevelRow="${Math.min(7, maxLevel(sd.groups))}"` : ''}${sd.colGroups?.length ? ` outlineLevelCol="${Math.min(7, maxLevel(sd.colGroups))}"` : ''}/>`;
    // --- cols
    const colLines: string[] = [];
    const colKeys = new Set<number>(Object.keys(sd.colW ?? {}).map(Number)); sd.colGroups?.forEach((g) => { for (let c = g.r0; c <= g.r1; c++) colKeys.add(c); });
    const colLv = toLevels(sd.colGroups), colSum = new Set((sd.colGroups ?? []).filter((g) => g.collapsed).map((g) => summaryRow(g, sd.olLeft)).filter((c) => c >= 0)); colSum.forEach((c) => colKeys.add(c));
    // chia thành các đoạn cột liền nhau cùng thuộc tính (Excel ghi một <col min max> cho cả đoạn; định dạng mặc định của cột có thể dài tới cột cuối)
    const cuts = new Set<number>(); colKeys.forEach((c) => { cuts.add(c); cuts.add(c + 1); }); sd.colFmt?.forEach((f) => { cuts.add(f.c0); cuts.add(f.c1 + 1); });
    const cl = Array.from(cuts).sort((a, b) => a - b); let lastSeg: { c1: number; attrs: string } | null = null; const segs: { c0: number; c1: number; attrs: string }[] = [];
    for (let i = 0; i + 1 < cl.length; i++) {
      const c = cl[i], cEnd = cl[i + 1] - 1; const attrs: string[] = [];
      const w = sd.colW?.[c]; const keyed = colKeys.has(c); const lvl = colLv.get(c) ?? 0;
      const cs = colStyleOf(sd, c); const sx = cs ? styles.xfFor(cs) : 0;
      if (!keyed && !sx) { lastSeg = null; continue; }
      if (w === 0) { const hw = sd.hidW?.[c]; attrs.push(hw ? `width="${px2fw(hw, mdw)}"` : `width="${defW}"`, 'hidden="1"'); if (hw) attrs.push('customWidth="1"'); } else if (keyed && (w !== undefined || lvl)) attrs.push(`width="${px2fw(w ?? sd.defColW ?? 96, mdw)}"`, 'customWidth="1"'); else attrs.push(`width="${defW}"`);
      if (sx) attrs.push(`style="${sx}"`);
      if (lvl) attrs.push(`outlineLevel="${lvl}"`); if (colSum.has(c)) attrs.push('collapsed="1"');
      const as = attrs.join(' ');
      if (lastSeg && lastSeg.c1 === c - 1 && lastSeg.attrs === as) lastSeg.c1 = cEnd; else { lastSeg = { c0: c, c1: cEnd, attrs: as } as { c0: number; c1: number; attrs: string }; segs.push(lastSeg as { c0: number; c1: number; attrs: string }); }
    }
    segs.forEach((g) => colLines.push(`<col min="${g.c0 + 1}" max="${Math.min(16384, g.c1 + 1)}" ${g.attrs}/>`));
    if (colLines.length) parts.cols = `<cols>${colLines.join('')}</cols>`;
    // --- sheetData
    const rowKeys = new Set<number>(Array.from(rows.keys())); Object.keys(sd.rowH ?? {}).forEach((k) => rowKeys.add(+k)); sd.groups?.forEach((g) => { for (let r = g.r0; r <= g.r1; r++) rowKeys.add(r); });
    const olLv = toLevels(sd.groups), olHid = collapsedRows(sd.groups);
    const olSum = new Set<number>((sd.groups ?? []).filter((g) => g.collapsed).map((g) => summaryRow(g, sd.olAbove)).filter((r) => r >= 0));
    olSum.forEach((r) => rowKeys.add(r));
    // công thức mảng: vùng kết quả còn nguyên thì ghi lại đúng vùng, đã sửa một ô bên trong thì mỗi ô một công thức
    const arrRef = new Map<string, string>(), arrIn = new Set<string>();
    for (const [a, c] of Object.entries(sd.cells)) {
      if (!c.arr || !c.v.startsWith('=')) continue; const p = parseAddr(a)!, L: string[] = []; let ok = true, k = 0;
      for (let i = 0; i < c.arr.r && ok; i++) for (let j = 0; j < c.arr.c; j++) { if (!i && !j) continue; const q = addr(p[0] + i, p[1] + j), v = sd.cells[q]?.v ?? ''; if (v !== (c.arr.vals ? c.arr.vals[k++] : arrPart(c.v, i, j))) { ok = false; break; } L.push(q); }
      arrRef.set(a, ok && L.length ? `${a}:${addr(p[0] + c.arr.r - 1, p[1] + c.arr.c - 1)}` : a); if (ok && !c.arr.vals) L.forEach((q) => arrIn.add(q));
    }
    // bảng dữ liệu: công thức chỉ ghi ở ô đầu, các ô khác chỉ có giá trị
    const dtMap = new Map<string, string>();
    for (const { x, f } of dtBlocks(sd.cells)) { const d = parseDt(f); if (!d) continue; const a0 = addr(x.r0, x.c0); for (let r = x.r0; r <= x.r1; r++) for (let c = x.c0; c <= x.c1; c++) dtMap.set(addr(r, c), ''); dtMap.set(a0, `<f t="dataTable" ref="${a0}:${addr(x.r1, x.c1)}" dt2D="${d.row && d.col ? 1 : 0}" dtr="${d.row ? 1 : 0}" r1="${d.row ?? d.col}"${d.row && d.col ? ` r2="${d.col}"` : ''}/>`); }
    const rowXml: string[] = [];
    Array.from(rowKeys).sort((a, b) => a - b).forEach((r) => {
      const h = sd.rowH?.[r]; const attrs = [`r="${r + 1}"`];
      if (h === 0 || olHid.has(r)) { attrs.push('hidden="1"'); const hh = h || sd.hidH?.[r]; if (hh) attrs.push(`ht="${px2pt(hh)}"`, 'customHeight="1"'); } else if (h !== undefined) { attrs.push(`ht="${px2pt(h)}"`); if (!sd.autoRows?.[r]) attrs.push('customHeight="1"'); }
      const lv = olLv.get(r); if (lv) attrs.push(`outlineLevel="${Math.min(7, lv)}"`);
      if (olSum.has(r)) attrs.push('collapsed="1"');
      const cellsXml = (rows.get(r) ?? []).sort((a, b) => a[0] - b[0]).map(([c, cell]) => {
        const a = addr(r, c); const s = styles.xfFor(cell.s); const sAttr = s ? ` s="${s}"` : '';
        const v = cell.v;
        if (v.startsWith('=')) {
          const val = opts.cellValue?.(si, a), ar = arrRef.get(a) ?? (opts.needsArray?.(si, a) ? a : ''), part = arrIn.has(a);
          const dt = dtMap.get(a);
          const f = part || dt === '' ? '' : dt ?? `<f${ar ? ` t="array" ref="${ar}"` : ''}>${esc(toXlfn(v.slice(1)))}</f>`;
          if (typeof val === 'number' && isFinite(val)) return `<c r="${a}"${sAttr}>${f}<v>${val}</v></c>`;
          if (typeof val === 'boolean') return `<c r="${a}"${sAttr} t="b">${f}<v>${val ? 1 : 0}</v></c>`;
          if (val && typeof val === 'object') return /^#(N\/A|VALUE!|REF!|DIV\/0!|NUM!|NAME\?|NULL!)$/.test(val.err) ? `<c r="${a}"${sAttr} t="e">${f}<v>${esc(val.err)}</v></c>` : `<c r="${a}"${sAttr}>${f}<v>0</v></c>`; // tham chiếu vòng: Excel ghi 0, mã lỗi riêng của ứng dụng làm Excel báo tệp hỏng
          if (typeof val === 'string' && val !== '') return `<c r="${a}"${sAttr} t="str">${f}<v>${escT(val)}</v></c>`;
          if (cell.cv !== undefined) return `<c r="${a}"${sAttr}${isNaN(+cell.cv) ? ' t="str"' : ''}>${f}<v>${escT(cell.cv)}</v></c>`;
          return `<c r="${a}"${sAttr}>${f}</c>`;
        }
        if (v === '') return `<c r="${a}"${sAttr}/>`;
        if (v.startsWith("'")) return `<c r="${a}"${sAttr} t="s"><v>${sstId(v.slice(1))}</v></c>`;
        if (cell.s?.fmt === 'text' && isNaN(+v)) return `<c r="${a}"${sAttr} t="s"><v>${sstId(v)}</v></c>`;
        const n = Number(v);
        if (v.trim() !== '' && !isNaN(n) && isFinite(n)) return `<c r="${a}"${sAttr}><v>${n}</v></c>`;
        const u = v.toUpperCase(); if (u === 'TRUE' || u === 'FALSE') return `<c r="${a}"${sAttr} t="b"><v>${u === 'TRUE' ? 1 : 0}</v></c>`;
        if (cell.s?.fmt === 'checkbox') return `<c r="${a}"${sAttr} t="b"><v>${/^(1|true|x|✓)$/i.test(v) ? 1 : 0}</v></c>`;
        if (/^#(N\/A|VALUE!|REF!|DIV\/0!|NUM!|NAME\?|NULL!)$/.test(v)) return `<c r="${a}"${sAttr} t="e"><v>${v}</v></c>`;
        const d = parseDate(v);
        if (d !== null && !cell.s?.fmt) { const s2 = styles.xfFor({ ...(cell.s ?? {}), fmt: 'date' }); return `<c r="${a}" s="${s2}"><v>${d}</v></c>`; }
        return `<c r="${a}"${sAttr} t="s"><v>${sstId(v)}</v></c>`;
      }).join('');
      rowXml.push(`<row ${attrs.join(' ')}>${cellsXml}</row>`);
    });
    parts.sheetData = `<sheetData>${rowXml.join('')}</sheetData>`;
    if (sd.protected) parts.sheetProtection = protXml(sd.prot);
    if (sd.editRanges?.length) parts.protectedRanges = `<protectedRanges>${sd.editRanges.map((er) => {
      const pw = er.hash ? ` algorithmName="${er.hash.alg}" hashValue="${er.hash.value}" saltValue="${er.hash.salt}" spinCount="${er.hash.spin}"` : er.pw ? ` password="${er.pw}"` : '';
      return `<protectedRange name="${esc(er.title)}" sqref="${er.refs.map((x) => (x.r0 === x.r1 && x.c0 === x.c1 ? addr(x.r0, x.c0) : refOf(x))).join(' ')}"${pw}/>`;
    }).join('')}</protectedRanges>`;
    delete preserved.protectedRanges; delete preserved.scenarios; { const x = scenXml(sd); if (x) parts.scenarios = x; }
    delete preserved.sheetProtection;
    // --- lọc
    if (sd.filter && !tablesOf(sd).some((t) => ownsFilter(t, sd.filter))) {
      const f = sd.filter;
      parts.autoFilter = `<autoFilter ref="${refOf(f)}">${filterColsXml(sd, f)}</autoFilter>`;
      definedNames.push(`<definedName name="_xlnm._FilterDatabase" localSheetId="${si}" hidden="1">${esc(quoteSheet(sd.name))}!$${colName(f.c0)}$${f.r0 + 1}:$${colName(f.c1)}$${f.r1 + 1}</definedName>`);
    }
    if (sd.merges?.length) parts.mergeCells = `<mergeCells count="${sd.merges.length}">${sd.merges.map((m) => `<mergeCell ref="${refOf(m)}"/>`).join('')}</mergeCells>`;
    // --- định dạng có điều kiện
    const cfXml: string[] = []; let prio = 1;
    const x14: string[] = []; const canX14 = !preserved.extLst;
    (sd.cf ?? []).forEach((x) => {
      const r = cfToXml(x, prio++, (f) => styles.dxf(dxfXml(f)), canX14);
      cfXml.push(r.main); if (r.x14) x14.push(r.x14);
    });
    if (x14.length) parts.extLst = `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>${x14.join('')}</x14:conditionalFormattings></ext></extLst>`;
    (sd.raw?.cf ?? []).forEach((x) => cfXml.push(x.replace(/priority="\d+"/g, () => `priority="${prio++}"`)));
    if (cfXml.length) parts.conditionalFormatting = cfXml.join('');
    // --- xác thực
    const dvXml: string[] = [];
    (sd.valid ?? []).forEach((v) => {
      const type = v.type ?? 'list';
      const f1 = type === 'list' && !v.f1 ? `"${v.list.join(',').replace(/"/g, '""')}"` : v.f1 ?? '';
      const attrs = [`type="${type}"`, `sqref="${refOf(v)}"`, ...(v.allowBlank || !v.type ? ['allowBlank="1"'] : []), ...(v.noPrompt ? [] : ['showInputMessage="1"']), ...(v.noError ? [] : ['showErrorMessage="1"']), ...(v.noDrop ? ['showDropDown="1"'] : [])];
      if (v.op) attrs.push(`operator="${v.op}"`); if (v.errorStyle) attrs.push(`errorStyle="${v.errorStyle}"`);
      (['promptTitle', 'prompt', 'errorTitle', 'error'] as const).forEach((k) => { if (v[k]) attrs.push(`${k}="${esc(v[k]!)}"`); });
      dvXml.push(`<dataValidation ${attrs.join(' ')}>${f1 ? `<formula1>${esc(type === 'list' && !v.f1 ? f1 : toXlfn(f1))}</formula1>` : ''}${v.f2 ? `<formula2>${esc(toXlfn(v.f2))}</formula2>` : ''}</dataValidation>`);
    });
    (sd.raw?.dv ?? []).forEach((x) => dvXml.push(x));
    if (dvXml.length) parts.dataValidations = `<dataValidations count="${dvXml.length}">${dvXml.join('')}</dataValidations>`;
    // --- liên kết
    const hl: string[] = [];
    for (const a in sd.cells) {
      const link = sd.cells[a].link; if (!link) continue;
      if (link.startsWith('#')) hl.push(`<hyperlink ref="${a}" location="${esc(link.slice(1))}" display="${esc(sd.cells[a].v)}"/>`);
      else { const id = `rId${nextSRid++}`; sRels[id] = { type: REL('hyperlink'), target: link, mode: 'External' }; hl.push(`<hyperlink ref="${a}" r:id="${id}"/>`); }
    }
    if (hl.length) parts.hyperlinks = `<hyperlinks>${hl.join('')}</hyperlinks>`;
    // --- in
    const st = sd.setup;
    Object.assign(parts, printPartsXml(st));
    if (opts.views) {
      delete preserved.customSheetViews;
      const cvx = opts.views.map((v) => (!v.po && v.raw?.[sd.name] ? v.raw[sd.name] : customSheetViewXml(v, sd))).filter(Boolean);
      if (cvx.length) parts.customSheetViews = `<customSheetViews>${cvx.join('')}</customSheetViews>`;
    }
    if (sd.breaks?.rows.length) parts.rowBreaks = `<rowBreaks count="${sd.breaks.rows.length}" manualBreakCount="${sd.breaks.rows.length}">${sd.breaks.rows.map((r) => `<brk id="${r}" max="16383" man="1"/>`).join('')}</rowBreaks>`;
    if (sd.breaks?.cols.length) parts.colBreaks = `<colBreaks count="${sd.breaks.cols.length}" manualBreakCount="${sd.breaks.cols.length}">${sd.breaks.cols.map((c) => `<brk id="${c}" max="1048575" man="1"/>`).join('')}</colBreaks>`;
    if (parseAreas(st.printArea).length) definedNames.push(`<definedName name="_xlnm.Print_Area" localSheetId="${si}">${esc(parseAreas(st.printArea).map((a) => `${quoteSheet(sd.name)}!${a.r1 >= XL_ROWS - 1 ? `$${colName(a.c0)}:$${colName(a.c1)}` : a.c1 >= XL_COLS - 1 ? `$${a.r0 + 1}:$${a.r1 + 1}` : absRef(addr(a.r0, a.c0) + (a.r0 === a.r1 && a.c0 === a.c1 ? '' : ':' + addr(a.r1, a.c1)))}`).join(','))}</definedName>`);
    {
      const tt: string[] = [];
      const mc = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/i.exec(st.titleCols ?? ''); if (mc) tt.push(`${quoteSheet(sd.name)}!$${mc[1].toUpperCase()}:$${mc[2].toUpperCase()}`);
      const mr = /^\$?(\d+):\$?(\d+)$/.exec(st.titleRows ?? ''); if (mr) tt.push(`${quoteSheet(sd.name)}!$${mr[1]}:$${mr[2]}`);
      if (tt.length) definedNames.push(`<definedName name="_xlnm.Print_Titles" localSheetId="${si}">${esc(tt.join(','))}</definedName>`);
    }
    // --- ảnh nền trang tính: giữ nguyên quan hệ gốc nếu ảnh không đổi, không thì ghi ảnh mới (xl/media) + <picture r:id>
    {
      const oldRid = /:id="([^"]+)"/.exec(preserved.picture?.[0] ?? '')?.[1]; // tiền tố r: có thể bị đổi khi tuần tự hóa (ns1:id)
      if (!(sd.bg && oldRid && sd.bg.rid === oldRid && sRels[oldRid])) {
        if (oldRid && sRels[oldRid]) { dropMedia.add(joinPath(path, sRels[oldRid].target)); delete sRels[oldRid]; } // ảnh cũ có thể dùng chung → cuối cùng mới bỏ tệp nếu không còn ai dùng
        delete preserved.picture;
        const m = sd.bg ? /^data:(image\/[a-z+.-]+);base64,(.*)$/s.exec(sd.bg.src) : null;
        if (m) {
          const ext = Object.entries(MIME_EXT).find(([, v]) => v === m[1])?.[0] ?? 'png';
          const mp = freshPath(xlDir + 'media/', 'image', ext);
          zip.file(mp, b64ToBytes(m[2])); ensureDefault(ext, m[1]);
          const id = `rId${nextSRid++}`; sRels[id] = { type: REL('image'), target: relTarget(path, mp) };
          preserved.picture = [`<picture r:id="${id}"/>`];
        }
      }
    }
    // --- ảnh trong đầu, chân trang: không đổi thì giữ nguyên phần VML gốc
    const hfRid = /:id="([^"]+)"/.exec(preserved.legacyDrawingHF?.[0] ?? '')?.[1];
    {
      const pics = usedHfPics(sd.setup);
      if (!(hfRid && sRels[hfRid] && sd.hfSig === hfPicSig(pics))) {
        if (hfRid && sRels[hfRid]) { const vp = joinPath(path, sRels[hfRid].target); for (const r of Object.values(readRels(await zip.file(relsPath(vp))?.async('string')))) dropMedia.add(joinPath(vp, r.target)); zip.remove(vp); zip.remove(relsPath(vp)); delete sRels[hfRid]; }
        delete preserved.legacyDrawingHF;
        const ok = Object.entries(pics).filter(([, q]) => q.src);
        if (ok.length) {
          const vp = freshPath(xlDir + 'drawings/', 'vmlDrawing', 'vml'), rl: { id: string; type: string; target: string }[] = [], ridOf = new Map<string, string>(), seen = new Map<string, string>();
          for (const [k, q] of ok) {
            let mp = seen.get(q.src);
            if (!mp) { const m = /^data:(image\/[a-z+.-]+);base64,(.*)$/s.exec(q.src); if (!m) continue; const ext = Object.entries(MIME_EXT).find(([, v]) => v === m[1])?.[0] ?? 'png'; mp = freshPath(xlDir + 'media/', 'image', ext); zip.file(mp, b64ToBytes(m[2])); ensureDefault(ext, m[1]); seen.set(q.src, mp); }
            rl.push({ id: 'rId' + (rl.length + 1), type: REL('image'), target: relTarget(vp, mp) }); ridOf.set(k, 'rId' + rl.length);
          }
          put(vp, writeHfVml(Object.fromEntries(ok), (k) => ridOf.get(k) ?? '')); put(relsPath(vp), drawingRelsXml(rl));
          ensureDefault('vml', 'application/vnd.openxmlformats-officedocument.vmlDrawing');
          const id = `rId${nextSRid++}`; sRels[id] = { type: REL('vmlDrawing'), target: relTarget(path, vp) }; preserved.legacyDrawingHF = [`<legacyDrawingHF r:id="${id}"/>`];
        }
      }
    }
    // --- ghi chú (comments + vmlDrawing)
    // nhận xét luồng: phần threadedComments (Excel 365) + chú thích thay thế trong comments.xml (tác giả "tc={id}") cho Excel cũ, LibreOffice
    const threads = Object.entries(sd.cells).filter(([, c]) => c.cmt && !c.note).map(([a, c]) => [a, c.cmt!] as const);
    {
      const tcRelId = Object.keys(sRels).find((k) => sRels[k].type === REL_TC);
      if (threads.length) {
        const pid = (n: string) => { let g = personIds.get(n); if (!g) { g = newCmtId(); personIds.set(n, g); } return g; };
        const uid = (id: string) => { let x = id; while (usedTcIds.has(x)) x = newCmtId(); usedTcIds.add(x); return x; };
        const tm = (t: string) => (t.length === 16 ? t + ':00.00' : t);
        const xml = threads.map(([a, t]) => {
          const rid0 = uid(t.id); tcIdOf.set(t, rid0);
          return `<threadedComment ref="${a}" dT="${esc(tm(t.time))}" personId="${pid(t.author)}" id="${rid0}"${t.done ? ' done="1"' : ''}><text>${escT(t.text)}</text></threadedComment>`
            + t.replies.map((r) => `<threadedComment ref="${a}" dT="${esc(tm(r.time))}" personId="${pid(r.author)}" id="${uid(r.id)}" parentId="${rid0}"><text>${escT(r.text)}</text></threadedComment>`).join('');
        }).join('');
        const tPath = tcRelId ? joinPath(path, sRels[tcRelId].target) : freshPath(xlDir + 'threadedComments/', 'threadedComment', 'xml');
        if (!tcRelId) sRels[`rId${nextSRid++}`] = { type: REL_TC, target: relTarget(path, tPath) };
        put(tPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<ThreadedComments xmlns="${TC_NS}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${xml}</ThreadedComments>`);
        ensureOverride(tPath, 'application/vnd.ms-excel.threadedcomments+xml');
      } else if (tcRelId) { const tPath = joinPath(path, sRels[tcRelId].target); zip.remove(tPath); removeOverride(tPath); delete sRels[tcRelId]; }
    }
    const hfNow = /r:id="([^"]+)"|:id="([^"]+)"/.exec(preserved.legacyDrawingHF?.[0] ?? '')?.slice(1).find(Boolean); // phần VML của đầu trang không phải của ghi chú
    const notes = Object.entries(sd.cells).filter(([, c]) => c.note).map(([a, c]) => [a, c.note!] as const);
    const cRelId = Object.keys(sRels).find((k) => sRels[k].type === REL('comments'));
    const vRelId = Object.keys(sRels).find((k) => sRels[k].type === REL('vmlDrawing') && k !== hfNow);
    if (notes.length || threads.length) {
      let cPath = cRelId ? joinPath(path, sRels[cRelId].target) : `${xlDir}comments${++commentsN}.xml`;
      let vPath = vRelId ? joinPath(path, sRels[vRelId].target) : freshPath(xlDir + 'drawings/', 'vmlDrawing', 'vml');
      if (!cRelId) { const id = `rId${nextSRid++}`; sRels[id] = { type: REL('comments'), target: relTarget(path, cPath) }; cPath = cPath; }
      if (!vRelId) { const id = `rId${nextSRid++}`; sRels[id] = { type: REL('vmlDrawing'), target: relTarget(path, vPath) }; preserved.legacyDrawing = [`<legacyDrawing r:id="${id}"/>`]; vPath = vPath; }
      const legacy = threads.map(([a, t], i) => {
        const body = `[Nhận xét luồng]\n\nPhiên bản Excel của bạn đọc được nhận xét luồng này nhưng mọi chỉnh sửa sẽ bị bỏ khi mở bằng Excel mới hơn. Tìm hiểu thêm: https://go.microsoft.com/fwlink/?linkid=870924\n\nNhận xét:\n    ${t.text}` + t.replies.map((r) => `\nTrả lời:\n    ${r.text}`).join('');
        return [a, body, i + 1] as const;
      });
      const all = [...notes.map(([a, n]) => [a, n, 0] as const), ...legacy].sort((x, y) => { const p = parseAddr(x[0])!, q = parseAddr(y[0])!; return p[0] - q[0] || p[1] - q[1]; });
      put(cPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>P.Office</author>${threads.map(([, t]) => `<author>tc=${tcIdOf.get(t) ?? t.id}</author>`).join('')}</authors><commentList>${all.map(([a, n, au]) => `<comment ref="${a}" authorId="${au}"><text>${au ? `<t${xmlSpace(n)}>${escT(n)}</t>` : `<r><rPr><sz val="9"/><rFont val="Tahoma"/></rPr><t${xmlSpace(n)}>${escT(n)}</t></r>`}</text></comment>`).join('')}</commentList></comments>`);
      put(vPath, vmlFor(all.map(([a]) => parseAddr(a)!)));
      ensureOverride(cPath, CT.comments); ensureDefault('vml', 'application/vnd.openxmlformats-officedocument.vmlDrawing');
    } else if (cRelId) {
      // không còn ghi chú: bỏ phần comments và vml
      const cPath = joinPath(path, sRels[cRelId].target); zip.remove(cPath); removeOverride(cPath); delete sRels[cRelId];
      if (vRelId) { zip.remove(joinPath(path, sRels[vRelId].target)); delete sRels[vRelId]; delete preserved.legacyDrawing; }
    }
    // --- bảng
    const tRelIds = Object.keys(sRels).filter((k) => sRels[k].type === REL('table'));
    {
      // mỗi bảng một phần tables/tableN.xml; dùng lại phần của tệp gốc theo thứ tự, phần thừa (bảng đã chuyển về vùng thường) bị gỡ
      const tbls = tablesOf(sd);
      const ids: string[] = [];
      tbls.forEach((t, i) => {
        let tPath: string, tid: number, id: string;
        if (tRelIds[i]) { id = tRelIds[i]; tPath = joinPath(path, sRels[id].target); tid = tableIds.get(tPath) ?? ++tableN; }
        else { tid = ++tableN; tPath = `${xlDir}tables/table${tid}.xml`; id = `rId${nextSRid++}`; sRels[id] = { type: REL('table'), target: relTarget(path, tPath) }; }
        ids.push(id);
        const seen = new Set<string>(); const colsT: string[] = [];
        for (let c = t.c0; c <= t.c1; c++) {
          let n = ((t.noHeader ? t.hdr?.[c - t.c0] : sd.cells[addr(t.r0, c)]?.v) || `Cột${c - t.c0 + 1}`).replace(/^'/, '');
          let k = 2; const base = n; while (seen.has(n.toLowerCase())) n = `${base}${k++}`; seen.add(n.toLowerCase());
          colsT.push(`<tableColumn id="${c - t.c0 + 1}" name="${esc(n)}"/>`);
        }
        const name = (t.name ?? `Bang${tid}`).replace(/[^\p{L}\p{N}_.]/gu, '_');
        const st = t.style === undefined ? 'TableStyleMedium2' : t.style;
        // nút lọc của bảng: chỉ khi bảng đang giữ bộ lọc (Thiết kế bảng › Nút lọc), kèm điều kiện lọc
        // bảng có slicer mà tắt nút lọc: Excel cần autoFilter, các nút để ẩn
        const mySl = slPlan[si].filter((o) => o.q.tbl && o.q.tbl === t.name);
        const af = ownsFilter(t, sd.filter) ? `<autoFilter ref="${refOf(filterRectOf(t))}">${filterColsXml(sd, sd.filter!)}</autoFilter>` : mySl.length && !t.noHeader ? `<autoFilter ref="${refOf(filterRectOf(t))}">${colsT.map((_, k) => `<filterColumn colId="${k}" hiddenButton="1"/>`).join('')}</autoFilter>` : '';
        mySl.forEach((o) => slCaches.set(o.cache, tblCacheXml(o.cache, o.q.f, tid, slCol(sd, o.q)!.col)));
        const info = `<tableStyleInfo${st ? ` name="${esc(st)}"` : ''} showFirstColumn="${t.firstCol ? 1 : 0}" showLastColumn="${t.lastCol ? 1 : 0}" showRowStripes="${t.banded === false ? 0 : 1}" showColumnStripes="${t.bandCols ? 1 : 0}"/>`;
        put(tPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${tid}" name="${esc(name)}" displayName="${esc(name)}" ref="${refOf(t)}"${t.noHeader ? ' headerRowCount="0"' : ''}${t.total ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}>${af}<tableColumns count="${colsT.length}">${colsT.join('')}</tableColumns>${info}</table>`);
        ensureOverride(tPath, CT.table);
      });
      tRelIds.slice(tbls.length).forEach((id) => { const tp = joinPath(path, sRels[id].target); zip.remove(tp); removeOverride(tp); delete sRels[id]; });
      if (ids.length) preserved.tableParts = [`<tableParts count="${ids.length}">${ids.map((id) => `<tablePart r:id="${id}"/>`).join('')}</tableParts>`];
      else delete preserved.tableParts;
    }
    // --- PivotTable: pivotTable + pivotCacheDefinition + pivotCacheRecords (Excel làm mới khi mở)
    for (const pv of sd.pivots ?? []) {
      const cid = nextCacheId++;
      const slF = slFields(pv.name), pcId = slF.length ? newPvId() : 0;
      const x = pivotXml(pv, cid, { fields: slF, id: pcId }); slItems.set(pv.name, { id: pcId, items: x.slicers });
      const tPath = freshPath(xlDir + 'pivotTables/', 'pivotTable', 'xml');
      const cPath = freshPath(xlDir + 'pivotCache/', 'pivotCacheDefinition', 'xml');
      const rPath = freshPath(xlDir + 'pivotCache/', 'pivotCacheRecords', 'xml');
      put(tPath, x.table); put(cPath, x.cache); put(rPath, x.records);
      put(relsPath(tPath), relsXml({ rId1: { type: REL('pivotCacheDefinition'), target: relTarget(tPath, cPath) } }));
      put(relsPath(cPath), relsXml({ rId1: { type: REL('pivotCacheRecords'), target: relTarget(cPath, rPath) } }));
      ensureOverride(tPath, CT.pivotTable); ensureOverride(cPath, CT.pivotCache); ensureOverride(rPath, CT.pivotRecords);
      sRels[`rId${nextSRid++}`] = { type: REL('pivotTable'), target: relTarget(path, tPath) };
      const wid = `rId${nextRid++}`; wbRels[wid] = { type: REL('pivotCacheDefinition'), target: relTarget(wbPath, cPath) };
      pivotCacheLines.push(`<pivotCache cacheId="${cid}" r:id="${wid}"/>`);
    }
    // --- phần vẽ: ảnh, nét vẽ tay (PNG), đối tượng giữ nguyên
    const dRelId = Object.keys(sRels).find((k) => sRels[k].type === REL('drawing'));
    const dPath = dRelId ? joinPath(path, sRels[dRelId].target) : freshPath(xlDir + 'drawings/', 'drawing', 'xml');
    const dRelsOrig: Rel[] = dRelId ? Object.entries(readRels(await text(relsPath(dPath)))).map(([id, r]) => ({ id, type: r.type, target: r.target })) : [];
    const built = await buildDrawing(sd, dPath, dRelsOrig, (ext) => freshPath(xlDir + 'media/', 'image', ext), () => freshPath(xlDir + 'charts/', 'chart', 'xml'), slPlan[si], (c) => { const q = pivotChartRefs(book, c); return q && { ...q, source: `[${opts.title || 'P.Office'}.xlsx]${q.source}` }; });
    if (built) {
      put(dPath, built.xml); put(relsPath(dPath), drawingRelsXml(built.rels)); ensureOverride(dPath, CT.drawing);
      built.charts.forEach((c) => { put(c.path, c.xml); ensureOverride(c.path, CHART_CT); });
      for (const q of built.reref) { const x0 = await zip.file(q.path)?.async('string'); if (x0) put(q.path, patchChartRefs(x0, q.map)); }
      built.removeParts.forEach((rp) => { zip.remove(rp); removeOverride(rp); });
      built.media.forEach((m) => { zip.file(m.path, m.data); const ext = m.path.slice(m.path.lastIndexOf('.') + 1); ensureDefault(ext, MEDIA_CT[ext] ?? 'image/' + ext); });
      let id = dRelId; if (!id) { id = `rId${nextSRid++}`; sRels[id] = { type: REL('drawing'), target: relTarget(path, dPath) }; }
      preserved.drawing = [`<drawing r:id="${id}"/>`];
    } else if (dRelId) { zip.remove(dPath); zip.remove(relsPath(dPath)); removeOverride(dPath); delete sRels[dRelId]; delete preserved.drawing; }
    // --- ghép worksheet
    const chunks: string[] = [];
    // --- Sparkline: phần mở rộng x14 trong extLst (bỏ nhóm cũ của tệp gốc, ghi lại theo mô hình)
    {
      const dropSpk = (x: string) => x.replace(new RegExp(`<(\\w+:)?ext\\b[^>]*uri="${SPARK_EXT_URI.replace(/[{}]/g, '\\$&')}"[\\s\\S]*?</(\\w+:)?ext>`), '');
      const ext = sparkExtXml(sd.sparks ?? [], (src) => (src.includes('!') ? src : `${quoteSheet(sd.name)}!${src}`), (r, c) => addr(r, c));
      if (preserved.extLst) {
        let x = dropSpk(preserved.extLst[0]);
        if (ext) x = x.replace(/<\/(\w+:)?extLst>\s*$/, (m) => ext + m);
        if (/<(\w+:)?ext\b/.test(x)) preserved.extLst = [x]; else delete preserved.extLst;
      } else if (ext) parts.extLst = parts.extLst ? parts.extLst.replace('</extLst>', ext + '</extLst>') : `<extLst>${ext}</extLst>`;
    }
    // --- slicer của trang tính: mỗi loại nguồn (PivotTable, bảng) một phần slicers
    {
      const add = (list: typeof slPlan[0]) => { if (!list.length) return []; const p = freshPath(xlDir + 'slicers/', 'slicer', 'xml'), id = `rId${nextSRid++}`; put(p, slicersXml(list)); ensureOverride(p, CT_SLICER); sRels[id] = { type: REL_SLICER, target: relTarget(path, p) }; return [id]; };
      const a = add(slPlan[si].filter((o) => o.q.pv)), b = add(slPlan[si].filter((o) => !o.q.pv)), dropped = slDrop.sheets.get(path);
      if (a.length || b.length || dropped?.size) {
        const x = slicerExt('sheet', preserved.extLst?.[0] ?? parts.extLst, dropped ?? new Set(), a, b); delete preserved.extLst; delete parts.extLst; if (x) parts.extLst = x;
      }
    }
    for (const name of SHEET_ORDER) { if (parts[name]) chunks.push(parts[name]); if (preserved[name]) chunks.push(...preserved[name]); }
    const nsAttrs = origWs ? Array.from(origWs.attributes).map((a) => ` ${a.name}="${esc(a.value)}"`).join('') : ` xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R_NS}"`;
    const nsFix = /xmlns:r=/.test(nsAttrs) ? nsAttrs : nsAttrs + ` xmlns:r="${R_NS}"`;
    put(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet${nsFix}>${chunks.join('')}</worksheet>`);
    if (Object.keys(sRels).length) put(sRelsPath, relsXml(sRels)); else if (zip.file(sRelsPath)) zip.remove(sRelsPath);
  }
  // --- người viết nhận xét luồng (xl/persons/person.xml, quan hệ từ workbook)
  if (usedTcIds.size) {
    put(personPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<personList xmlns="${TC_NS}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${[...personIds].map(([n, id]) => `<person displayName="${esc(n)}" id="${id}" userId="${esc(n)}" providerId="None"/>`).join('')}</personList>`);
    ensureOverride(personPath, 'application/vnd.ms-excel.person+xml');
    if (!personRelKey) wbRels[`rId${nextRid++}`] = { type: REL_PERSON, target: relTarget(wbPath, personPath) };
  } else if (personRelKey && !personsUsedBefore) { /* không có người viết nào: giữ nguyên */ }
  else if (personRelKey) { zip.remove(personPath); removeOverride(personPath); delete wbRels[personRelKey]; }
  // --- xóa trang tính gốc không còn
  for (const o of origSheets) if (!usedOrig.has(o.rid) && wbRels[o.rid]) { const p = joinPath(wbPath, wbRels[o.rid].target); zip.remove(p); zip.remove(relsPath(p)); removeOverride(p); delete wbRels[o.rid]; }
  // --- bộ nhớ đệm của slicer, khai ở workbook.xml (extLst) và tên Slicer_* (#N/A) như Excel
  const slRidsPv: string[] = [], slRidsTbl: string[] = [], slDropped = new Set(slDrop.wb);
  for (const o of slPlan.flat()) if (o.q.pv && !slCaches.has(o.cache)) { const it = slItems.get(o.q.pv)!; slCaches.set(o.cache, pvCacheXml(o.cache, o.q.f, sheetIdByName.get(book[pvSheet.get(o.q.pv)!].name)!, o.q.pv, it.id, it.items.get(o.q.f)!)); }
  for (const [name, xml] of slCaches) {
    const p = freshPath(xlDir + 'slicerCaches/', 'slicerCache', 'xml'), id = `rId${nextRid++}`; put(p, xml); ensureOverride(p, CT_SLICER_CACHE);
    wbRels[id] = { type: REL_SLICER_CACHE, target: relTarget(wbPath, p) }; (xml.includes('tableSlicerCache') ? slRidsTbl : slRidsPv).push(id);
    definedNames.push(`<definedName name="${esc(name)}">#N/A</definedName>`);
  }
  for (const c of slPkg?.caches ?? []) {
    if (c.mine) continue;
    // slicer giữ nguyên: trang tính chứa nó hoặc chứa PivotTable đã xóa thì gỡ phần trỏ tới
    const sheetIds = new Set(sheetIdByName.values()), alive = c.users.some(([sp]) => zip.file(sp)) || !c.users.length;
    if (alive) { const x = await text(c.path); if (x) put(c.path, dropTabs(x, (id) => sheetIds.has(id))); definedNames.push(`<definedName name="${esc(c.name)}">#N/A</definedName>`); }
    else { zip.remove(c.path); removeOverride(c.path); delete wbRels[c.rid]; slDropped.add(c.rid); }
  }
  // --- siêu dữ liệu riêng P.Office (nét vẽ tay, hộp kiểm)
  const metaSheets: Record<string, SheetMeta> = {};
  for (const sd of book) {
    const checks = Object.entries(sd.cells).filter(([, c]) => c.s?.fmt === 'checkbox').map(([a]) => a);
    const pch = (sd.charts ?? []).flatMap((c, i): [number, string, 0 | 1][] => (c.pivot && pivotOf(book, c) ? [[i, c.pivot, c.noBtn ? 1 : 0]] : []));
    const off = (['full'] as const).filter((k) => sd[k] === false), on = (['fitRows', 'fitCols', 'full'] as const).filter((k) => sd[k] === true), kc = Object.keys(sd.lockC ?? {}).map(Number), kr = Object.keys(sd.lockR ?? {}).map(Number), sz = on.length || off.length || kc.length || kr.length ? { ...(on.length ? { on } : {}), ...(off.length ? { off } : {}), ...(kc.length ? { c: kc } : {}), ...(kr.length ? { r: kr } : {}) } : null;
    if (sd.ink?.length || checks.length || sd.pivots?.length || sd.slicers?.length || pch.length || sz) metaSheets[sd.name] = { ...(sz ? { sz } : {}), ...(pch.length ? { pch } : {}), ...(sd.ink?.length ? { ink: sd.ink } : {}), ...(checks.length ? { checks } : {}), ...(sd.pivots?.length ? { pivots: sd.pivots } : {}), ...(sd.slicers?.length ? { slicers: sd.slicers } : {}) };
  }
  const metaKey = Object.keys(wbRels).find((k) => wbRels[k].type === PO_REL);
  const metaPath = xlDir + 'poffice.json';
  const metaViews = opts.views?.filter((v) => v.po).map(({ raw: _r, ...v }) => v) ?? [];
  if (Object.keys(metaSheets).length || metaViews.length) { put(metaPath, JSON.stringify({ app: 'P.Office Sheet', sheets: metaSheets, ...(metaViews.length ? { views: metaViews } : {}) })); ensureOverride(metaPath, 'application/json'); if (!metaKey) wbRels[`rId${nextRid++}`] = { type: PO_REL, target: relTarget(wbPath, metaPath) }; }
  else if (metaKey) { zip.remove(metaPath); removeOverride(metaPath); delete wbRels[metaKey]; }
  // --- sổ mới: chủ đề Office mặc định (màu chủ đề của kiểu bảng, màu theo chủ đề) – đúng màu P.Office đã hiển thị
  if (!opts.keep) {
    put('xl/theme/theme1.xml', themeXml(book[0]?.theme ?? DEFAULT_THEME, book[0]?.defFont?.name ?? 'Calibri')); ensureOverride('xl/theme/theme1.xml', 'application/vnd.openxmlformats-officedocument.theme+xml');
    if (!Object.values(wbRels).some((r) => /\/theme$/.test(r.type))) wbRels[`rId${nextRid++}`] = { type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme', target: 'theme/theme1.xml' };
  }
  // --- liên kết sang sổ khác: phần gốc giữ nguyên, chỉ thay giá trị lưu kèm khi đã nhận giá trị mới; sổ mới thì ghi thêm phần mới
  let extRefs: string | undefined;
  if (opts.ext) {
    const T = REL('externalLink'), keepRid = new Set(opts.ext.list.map((x) => x.rid).filter(Boolean)), ids: string[] = [];
    for (const id of Object.keys(wbRels)) if (wbRels[id].type === T && !keepRid.has(id)) { const f = joinPath(wbPath, wbRels[id].target); zip.remove(f); zip.remove(relsPath(f)); ctXml = ctXml.replace(new RegExp(`<Override[^>]*PartName="/${f.replace(/[.\\/]/g, '\\$&')}"[^>]*/>`), ''); delete wbRels[id]; }
    for (let i = 0; i < opts.ext.list.length; i++) {
      const x = opts.ext.list[i], old = x.rid && wbRels[x.rid] ? joinPath(wbPath, wbRels[x.rid].target) : undefined, xml0 = old ? await text(old) : undefined;
      if (xml0 && !x.fresh) { ids.push(x.rid!); continue; }
      const path = old ?? freshPath(`${xlDir}externalLinks/`, 'externalLink', 'xml'), data = extData(i + 1, x.sheets, opts.ext.vals), names = `<sheetNames>${x.sheets.map((s) => `<sheetName val="${esc(s)}"/>`).join('')}</sheetNames>`;
      if (xml0 && /<sheetNames>/.test(xml0)) put(path, (/<sheetDataSet>/.test(xml0) ? xml0.replace(/<sheetDataSet>[\s\S]*?<\/sheetDataSet>/, () => data) : xml0.replace('</externalBook>', () => data + '</externalBook>')).replace(/<sheetNames>[\s\S]*?<\/sheetNames>/, () => names));
      else put(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="${R_NS}" r:id="rId1">${names}${data}</externalBook></externalLink>`);
      const rf = relsPath(path), r0 = readRels(await text(rf)), k = Object.keys(r0).find((q) => /externalLinkPath/.test(r0[q].type)) ?? 'rId1';
      r0[k] = { type: REL('externalLinkPath'), target: x.target ?? encodeURI(x.name), mode: 'External' }; put(rf, relsXml(r0));
      ensureOverride(path, 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml');
      let rid = x.rid && old ? x.rid : ''; if (!rid) { rid = `rId${nextRid++}`; wbRels[rid] = { type: T, target: relTarget(wbPath, path) }; } ids.push(rid);
    }
    extRefs = ids.length ? `<externalReferences>${ids.map((r) => `<externalReference r:id="${r}"/>`).join('')}</externalReferences>` : '';
  }
  // --- workbook.xml
  Object.entries(wbRels).forEach(([id, r]) => { if (r.type !== REL('worksheet') && r.type !== REL('sharedStrings') && r.type !== REL('styles')) wbRelLines.push(`<Relationship Id="${id}" Type="${r.type}" Target="${esc(r.target)}"${r.mode ? ` TargetMode="${r.mode}"` : ''}/>`); });
  const stylesRid = Object.keys(wbRels).find((k) => wbRels[k].type === REL('styles')) ?? `rId${nextRid++}`;
  const sstRid = Object.keys(wbRels).find((k) => wbRels[k].type === REL('sharedStrings')) ?? `rId${nextRid++}`;
  wbRelLines.push(`<Relationship Id="${stylesRid}" Type="${REL('styles')}" Target="${relTarget(wbPath, stylesPath)}"/>`, `<Relationship Id="${sstRid}" Type="${REL('sharedStrings')}" Target="${relTarget(wbPath, sstPath)}"/>`);
  put(relsPath(wbPath), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRelLines.join('')}</Relationships>`);
  Object.entries(opts.names ?? {}).forEach(([k, v]) => {
    const i = k.lastIndexOf('!'), si = i < 0 ? -1 : book.findIndex((s) => s.name === k.slice(0, i)); if (i >= 0 && si < 0) return;
    definedNames.push(`<definedName name="${esc(k.slice(i + 1))}"${si < 0 ? '' : ` localSheetId="${si}"`}>${esc(toXlfn(v.replace(/^=/, '')))}</definedName>`);
  });
  if (origWb) kids(kid(origWb, 'definedNames'), 'definedName').forEach((d) => {
    const n = at(d, 'name') ?? ''; if (n.startsWith('_xlnm.')) return;
    const lid = atn(d, 'localSheetId');
    if (lid !== undefined) {
      if (at(d, 'hidden') !== '1') return; // tên hiện: đã ghi từ bảng tên ở trên
      // tên riêng của một trang tính: giữ, chỉ số trang tính tính lại theo tên trang (trang đã xóa thì bỏ tên)
      const k = book.findIndex((sd) => sd.name === origSheets[lid]?.name);
      if (k >= 0) { const c = d.cloneNode(true) as Element; c.setAttribute('localSheetId', String(k)); definedNames.push(ser(c)); }
    } else if (!(n in (opts.names ?? {})) && at(d, 'hidden') === '1') definedNames.push(ser(d));
  });
  const wbParts: string[] = [];
  const origWbKids = origWb ? Array.from(origWb.children) : [];
  const wbExt0 = origWbKids.find((k) => k.localName === 'extLst'), wbExt = slRidsPv.length || slRidsTbl.length || slDropped.size ? slicerExt('book', wbExt0 && ser(wbExt0), slDropped, slRidsPv, slRidsTbl) : wbExt0 && ser(wbExt0);
  const WB_ORDER = ['fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets', 'functionGroups', 'externalReferences', 'definedNames', 'calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];
  for (const name of WB_ORDER) {
    if (name === 'sheets') wbParts.push(`<sheets>${sheetLines.join('')}</sheets>`);
    else if (name === 'definedNames') { if (definedNames.length) wbParts.push(`<definedNames>${definedNames.join('')}</definedNames>`); }
    else if (name === 'bookViews') wbParts.push(`<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="16000" activeTab="${Math.min(opts.active ?? 0, book.length - 1)}"/></bookViews>`);
    else if (name === 'calcPr') wbParts.push('<calcPr calcId="191029" fullCalcOnLoad="1"/>');
    else if (name === 'workbookProtection') {
      const w = opts.wbProt;
      if (w) wbParts.push(`<workbookProtection${w.hash ? ` workbookAlgorithmName="${w.hash.alg}" workbookHashValue="${w.hash.value}" workbookSaltValue="${w.hash.salt}" workbookSpinCount="${w.hash.spin}"` : w.pw ? ` workbookPassword="${w.pw}"` : ''} lockStructure="1"/>`);
    }
    else if (name === 'pivotCaches') { if (pivotCacheLines.length) wbParts.push(`<pivotCaches>${pivotCacheLines.join('')}</pivotCaches>`); }
    else if (name === 'customWorkbookViews' && opts.views) { if (opts.views.length) wbParts.push(`<customWorkbookViews>${opts.views.map((v) => `<customWorkbookView name="${esc(v.name)}" guid="${esc(v.guid)}"${v.print ? '' : ' includePrintSettings="0"'}${v.hidden ? '' : ' includeHiddenRowCol="0"'} maximized="1" windowWidth="1440" windowHeight="800" activeSheetId="${sheetIdByName.get(v.active) ?? sheetIdByName.values().next().value ?? 1}"/>`).join('')}</customWorkbookViews>`); }
    else if (name === 'externalReferences' && extRefs !== undefined) { if (extRefs) wbParts.push(extRefs); }
    else if (name === 'extLst') { if (wbExt) wbParts.push(wbExt); }
    else if (name === 'workbookPr') wbParts.push(origWbKids.find((k) => k.localName === name) ? ser(origWbKids.find((k) => k.localName === name)!) : '<workbookPr defaultThemeVersion="166925"/>');
    else origWbKids.filter((k) => k.localName === name).forEach((k) => wbParts.push(ser(k)));
  }
  const wbNs = origWb ? Array.from(origWb.attributes).map((a) => ` ${a.name}="${esc(a.value)}"`).join('') : ` xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R_NS}"`;
  put(wbPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook${/xmlns:r=/.test(wbNs) ? wbNs : wbNs + ` xmlns:r="${R_NS}"`}>${wbParts.join('')}</workbook>`);
  ensureOverride(wbPath, CT.wb);
  // --- styles, sst
  styles.tableStyles(tsDefs(book), book[0]?.defTs, book[0]?.defPvs);
  put(stylesPath, styles.toXml()); ensureOverride(stylesPath, CT.styles);
  put(sstPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sst.length}" uniqueCount="${sst.length}">${sst.map((s) => `<si><t${xmlSpace(s)}>${escT(s)}</t></si>`).join('')}</sst>`); ensureOverride(sstPath, CT.sst);
  // --- gói mới: rels gốc + docProps
  if (!opts.keep) {
    put('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL('officeDocument')}" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="${REL('extended-properties')}" Target="docProps/app.xml"/></Relationships>`);
    put('docProps/app.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>P.Office Sheet</Application><AppVersion>1.0035</AppVersion></Properties>`);
    ensureOverride('docProps/app.xml', CT.app);
  }
  else { const app = await text('docProps/app.xml'); if (app && OLD_OWN.test(app)) put('docProps/app.xml', app.replace('<AppVersion>1.0000<', '<AppVersion>1.0035<')); }
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const core = await text('docProps/core.xml');
  put('docProps/core.xml', core ? core.replace(/(<dcterms:modified[^>]*>)[^<]*(<\/dcterms:modified>)/, `$1${now}$2`) : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${esc(opts.title ?? '')}</dc:title><dc:creator>P.Office</dc:creator><cp:lastModifiedBy>P.Office</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
  ensureOverride('docProps/core.xml', CT.core);
  if (dropMedia.size) {
    const relTexts = await Promise.all(Object.keys(zip.files).filter((n) => n.endsWith('.rels')).map((n) => zip.file(n)!.async('string')));
    for (const mp of dropMedia) {
      const tail = mp.split('/').slice(-2).join('/'); // "media/image3.png"
      if (relTexts.some((t) => t.includes(tail + '"'))) continue;
      zip.remove(mp); removeOverride(mp);
    }
  }
  put('[Content_Types].xml', ctXml);
  for (const k of Object.keys(zip.files)) if (zip.files[k].dir) delete zip.files[k]; // không ghi mục thư mục vào gói
  return noDirs(zip).generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }, progZip(0.6));
}

const absRef = (ref: string) => ref.split(':').map((a) => a.replace(/^([A-Za-z]+)(\d+)$/, '$$$1$$$2')).join(':');
const relTarget = (from: string, to: string) => { const a = from.split('/').slice(0, -1), b = to.split('/'); while (a.length && b.length > 1 && a[0] === b[0]) { a.shift(); b.shift(); } return '../'.repeat(a.length) + b.join('/'); };
const relsXml = (rels: Rels) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${Object.entries(rels).map(([id, r]) => `<Relationship Id="${id}" Type="${r.type}" Target="${esc(r.target)}"${r.mode ? ` TargetMode="${r.mode}"` : ''}/>`).join('')}</Relationships>`;
/** VML tối thiểu để Excel hiển thị hộp ghi chú (bắt buộc đi kèm comments) */
function vmlFor(cells: [number, number][]): string {
  const shapes = cells.map(([r, c], i) => `<v:shape id="_x0000_s${1025 + i}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:${Math.max(0, r * 15 - 10)}pt;width:120pt;height:60pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${Math.max(0, r - 1)}, 10, ${c + 3}, 15, ${r + 3}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`);
  return `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes.join('')}</xml>`;
}
