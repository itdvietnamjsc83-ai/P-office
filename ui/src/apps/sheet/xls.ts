/* Đọc sổ Excel 97–2003 (.xls, BIFF8) → dựng gói XLSX tương đương rồi đọc bằng readXlsx.
   Giữ: giá trị, công thức (dịch từ mã RPN), giá trị đã tính, định dạng ô (phông, tô, viền, căn, mã số), ô gộp, độ rộng cột,
   chiều cao hàng, hàng/cột ẩn, nhóm, cố định ngăn, thu phóng, lưới, thiết lập trang, ngắt trang, vùng in, tên vùng,
   giá trị lưu sẵn của sổ liên kết ngoài. */
import JSZip from 'jszip';
import { readCfb } from '../ooxml/cfb';
import { colName } from '../formula';

const ERR: Record<number, string> = { 0x00: '#NULL!', 0x07: '#DIV/0!', 0x0f: '#VALUE!', 0x17: '#REF!', 0x1d: '#NAME?', 0x24: '#NUM!', 0x2a: '#N/A', 0x2b: '#GETTING_DATA' };
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
  // ký tự điều khiển không hợp lệ trong XML
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '');

/** Bảng màu mặc định Excel 97 (chỉ số 0–63) */
const PALETTE0 = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
const BORDER = ['', 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'];
const PATTERN = ['none', 'solid', 'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625'];
const HALIGN = ['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'];
const VALIGN = ['top', 'center', 'bottom', 'justify', 'distributed'];

/** Hàm Excel theo chỉ số BIFF (iftab) và số đối số cố định (−1 = số đối số thay đổi) */
const FN: Record<number, [string, number]> = {
  0: ['COUNT', -1], 1: ['IF', -1], 2: ['ISNA', 1], 3: ['ISERROR', 1], 4: ['SUM', -1], 5: ['AVERAGE', -1], 6: ['MIN', -1], 7: ['MAX', -1], 8: ['ROW', -1], 9: ['COLUMN', -1],
  10: ['NA', 0], 11: ['NPV', -1], 12: ['STDEV', -1], 13: ['DOLLAR', -1], 14: ['FIXED', -1], 15: ['SIN', 1], 16: ['COS', 1], 17: ['TAN', 1], 18: ['ATAN', 1], 19: ['PI', 0],
  20: ['SQRT', 1], 21: ['EXP', 1], 22: ['LN', 1], 23: ['LOG10', 1], 24: ['ABS', 1], 25: ['INT', 1], 26: ['SIGN', 1], 27: ['ROUND', 2], 28: ['LOOKUP', -1], 29: ['INDEX', -1],
  30: ['REPT', 2], 31: ['MID', 3], 32: ['LEN', 1], 33: ['VALUE', 1], 34: ['TRUE', 0], 35: ['FALSE', 0], 36: ['AND', -1], 37: ['OR', -1], 38: ['NOT', 1], 39: ['MOD', 2],
  40: ['DCOUNT', 3], 41: ['DSUM', 3], 42: ['DAVERAGE', 3], 43: ['DMIN', 3], 44: ['DMAX', 3], 45: ['DSTDEV', 3], 46: ['VAR', -1], 47: ['DVAR', 3], 48: ['TEXT', 2], 49: ['LINEST', -1],
  50: ['TREND', -1], 51: ['LOGEST', -1], 52: ['GROWTH', -1], 56: ['PV', -1], 57: ['FV', -1], 58: ['NPER', -1], 59: ['PMT', -1], 60: ['RATE', -1], 61: ['MIRR', 3], 62: ['IRR', -1],
  63: ['RAND', 0], 64: ['MATCH', -1], 65: ['DATE', 3], 66: ['TIME', 3], 67: ['DAY', 1], 68: ['MONTH', 1], 69: ['YEAR', 1], 70: ['WEEKDAY', -1], 71: ['HOUR', 1], 72: ['MINUTE', 1],
  73: ['SECOND', 1], 74: ['NOW', 0], 75: ['AREAS', 1], 76: ['ROWS', 1], 77: ['COLUMNS', 1], 78: ['OFFSET', -1], 82: ['SEARCH', -1], 83: ['TRANSPOSE', 1], 86: ['TYPE', 1],
  97: ['ATAN2', 2], 98: ['ASIN', 1], 99: ['ACOS', 1], 100: ['CHOOSE', -1], 101: ['HLOOKUP', -1], 102: ['VLOOKUP', -1], 105: ['ISREF', 1], 109: ['LOG', -1], 111: ['CHAR', 1],
  112: ['LOWER', 1], 113: ['UPPER', 1], 114: ['PROPER', 1], 115: ['LEFT', -1], 116: ['RIGHT', -1], 117: ['EXACT', 2], 118: ['TRIM', 1], 119: ['REPLACE', 4], 120: ['SUBSTITUTE', -1],
  121: ['CODE', 1], 124: ['FIND', -1], 125: ['CELL', -1], 126: ['ISERR', 1], 127: ['ISTEXT', 1], 128: ['ISNUMBER', 1], 129: ['ISBLANK', 1], 130: ['T', 1], 131: ['N', 1],
  140: ['DATEVALUE', 1], 141: ['TIMEVALUE', 1], 142: ['SLN', 3], 143: ['SYD', 4], 144: ['DDB', -1], 148: ['INDIRECT', -1], 150: ['CALL', -1], 162: ['CLEAN', 1], 163: ['MDETERM', 1],
  164: ['MINVERSE', 1], 165: ['MMULT', 2], 167: ['IPMT', -1], 168: ['PPMT', -1], 169: ['COUNTA', -1], 183: ['PRODUCT', -1], 184: ['FACT', 1], 189: ['DPRODUCT', 3], 190: ['ISNONTEXT', 1],
  193: ['STDEVP', -1], 194: ['VARP', -1], 195: ['DSTDEVP', 3], 196: ['DVARP', 3], 197: ['TRUNC', -1], 198: ['ISLOGICAL', 1], 199: ['DCOUNTA', 3], 204: ['USDOLLAR', -1],
  205: ['FINDB', -1], 206: ['SEARCHB', -1], 207: ['REPLACEB', 4], 208: ['LEFTB', -1], 209: ['RIGHTB', -1], 210: ['MIDB', 3], 211: ['LENB', 1], 212: ['ROUNDUP', 2], 213: ['ROUNDDOWN', 2],
  214: ['ASC', 1], 215: ['DBCS', 1], 216: ['RANK', -1], 219: ['ADDRESS', -1], 220: ['DAYS360', -1], 221: ['TODAY', 0], 222: ['VDB', -1], 227: ['MEDIAN', -1], 228: ['SUMPRODUCT', -1],
  229: ['SINH', 1], 230: ['COSH', 1], 231: ['TANH', 1], 232: ['ASINH', 1], 233: ['ACOSH', 1], 234: ['ATANH', 1], 235: ['DGET', 3], 244: ['INFO', 1], 247: ['DB', -1], 252: ['FREQUENCY', 2],
  261: ['ERROR.TYPE', 1], 269: ['AVEDEV', -1], 270: ['BETADIST', -1], 271: ['GAMMALN', 1], 272: ['BETAINV', -1], 273: ['BINOMDIST', 4], 274: ['CHIDIST', 2], 275: ['CHIINV', 2],
  276: ['COMBIN', 2], 277: ['CONFIDENCE', 3], 278: ['CRITBINOM', 3], 279: ['EVEN', 1], 280: ['EXPONDIST', 3], 281: ['FDIST', 3], 282: ['FINV', 3], 283: ['FISHER', 1], 284: ['FISHERINV', 1],
  285: ['FLOOR', 2], 286: ['GAMMADIST', 4], 287: ['GAMMAINV', 3], 288: ['CEILING', 2], 289: ['HYPGEOMDIST', 4], 290: ['LOGNORMDIST', 3], 291: ['LOGINV', 3], 292: ['NEGBINOMDIST', 3],
  293: ['NORMDIST', 4], 294: ['NORMSDIST', 1], 295: ['NORMINV', 3], 296: ['NORMSINV', 1], 297: ['STANDARDIZE', 3], 298: ['ODD', 1], 299: ['PERMUT', 2], 300: ['POISSON', 3],
  301: ['TDIST', 3], 302: ['WEIBULL', 4], 303: ['SUMXMY2', 2], 304: ['SUMX2MY2', 2], 305: ['SUMX2PY2', 2], 306: ['CHITEST', 2], 307: ['CORREL', 2], 308: ['COVAR', 2], 309: ['FORECAST', 3],
  310: ['FTEST', 2], 311: ['INTERCEPT', 2], 312: ['PEARSON', 2], 313: ['RSQ', 2], 314: ['STEYX', 2], 315: ['SLOPE', 2], 316: ['TTEST', 4], 317: ['PROB', -1], 318: ['DEVSQ', -1],
  319: ['GEOMEAN', -1], 320: ['HARMEAN', -1], 321: ['SUMSQ', -1], 322: ['KURT', -1], 323: ['SKEW', -1], 324: ['ZTEST', -1], 325: ['LARGE', 2], 326: ['SMALL', 2], 327: ['QUARTILE', 2],
  328: ['PERCENTILE', 2], 329: ['PERCENTRANK', -1], 330: ['MODE', -1], 331: ['TRIMMEAN', 2], 332: ['TINV', 2], 336: ['CONCATENATE', -1], 337: ['POWER', 2], 342: ['RADIANS', 1],
  343: ['DEGREES', 1], 344: ['SUBTOTAL', -1], 345: ['SUMIF', -1], 346: ['COUNTIF', 2], 347: ['COUNTBLANK', 1], 350: ['ISPMT', 4], 351: ['DATEDIF', 3], 352: ['DATESTRING', 1],
  353: ['NUMBERSTRING', 2], 354: ['ROMAN', -1], 358: ['GETPIVOTDATA', -1], 359: ['HYPERLINK', -1], 360: ['PHONETIC', 1], 361: ['AVERAGEA', -1], 362: ['MAXA', -1], 363: ['MINA', -1],
  364: ['STDEVPA', -1], 365: ['VARPA', -1], 366: ['STDEVA', -1], 367: ['VARA', -1],
};

/** Bộ đọc bản ghi BIFF (gộp các bản ghi CONTINUE; giữ ranh giới để đọc chuỗi bị cắt ngang như Excel ghi) */
class Rec {
  pos = 0; seg = 0;
  constructor(public type: number, public segs: Uint8Array[]) {}
  private joined?: Uint8Array;
  /** cả bản ghi nối liền (không đổi segs – chuỗi bị cắt ở ranh giới CONTINUE cần ranh giới để đọc byte cờ) */
  get data() { if (this.segs.length === 1) return this.segs[0]; if (this.joined) return this.joined; const n = this.segs.reduce((a, s) => a + s.length, 0); const o = new Uint8Array(n); let p = 0; for (const s of this.segs) { o.set(s, p); p += s.length; } return (this.joined = o); }
  private cur() { while (this.seg < this.segs.length - 1 && this.pos >= this.segs[this.seg].length) { this.seg++; this.pos = 0; } return this.segs[this.seg]; }
  left() { let n = this.segs[this.seg].length - this.pos; for (let i = this.seg + 1; i < this.segs.length; i++) n += this.segs[i].length; return n; }
  u8() { const s = this.cur(); return s[this.pos++] ?? 0; }
  u16() { return this.u8() | (this.u8() << 8); }
  u32() { return (this.u16() | (this.u16() << 16)) >>> 0; }
  skip(n: number) { while (n > 0) { const s = this.cur(); const k = Math.min(n, s.length - this.pos); if (k <= 0) break; this.pos += k; n -= k; } }
  /** chuỗi XLUnicodeRichExtendedString (SST, LABEL, STRING): cch đã đọc; ở ranh giới CONTINUE có lại một byte cờ */
  chars(cch: number, flags: number): string {
    let hi = flags & 1, out = '';
    while (cch > 0) {
      let s = this.segs[this.seg];
      if (this.pos >= s.length) { if (this.seg >= this.segs.length - 1) break; this.seg++; this.pos = 0; s = this.segs[this.seg]; hi = s[this.pos++] & 1; }
      const sz = hi ? 2 : 1; const n = Math.min(cch, Math.floor((s.length - this.pos) / sz));
      if (n <= 0) { this.pos = s.length; continue; }
      if (hi) { for (let i = 0; i < n; i++) out += String.fromCharCode(s[this.pos + i * 2] | (s[this.pos + i * 2 + 1] << 8)); }
      else { for (let i = 0; i < n; i++) out += String.fromCharCode(s[this.pos + i]); }
      this.pos += n * sz; cch -= n;
    }
    return out;
  }
  str16() { const cch = this.u16(), f = this.u8(); let runs = 0, ext = 0; if (f & 8) runs = this.u16(); if (f & 4) ext = this.u32(); const t = this.chars(cch, f); this.skip(runs * 4 + ext); return t; }
  str8() { const cch = this.u8(), f = this.u8(); return this.chars(cch, f); }
}

/** Các bản ghi của một luồng con (BOF … EOF); bỏ qua luồng con lồng bên trong (biểu đồ nhúng trong trang) */
function* records(b: Uint8Array, start: number): Generator<Rec> {
  let p = start, depth = 0;
  while (p + 4 <= b.length) {
    const t = b[p] | (b[p + 1] << 8), n = b[p + 2] | (b[p + 3] << 8);
    const segs = [b.subarray(p + 4, p + 4 + n)]; p += 4 + n;
    // CONTINUE gộp vào bản ghi trước (trừ sau bản ghi hình vẽ – CONTINUE ở đó thuộc khung chữ)
    while (p + 4 <= b.length && (b[p] | (b[p + 1] << 8)) === 0x003c) { const m = b[p + 2] | (b[p + 3] << 8); segs.push(b.subarray(p + 4, p + 4 + m)); p += 4 + m; }
    if (t === 0x0809) { depth++; if (depth > 1) continue; }
    if (t === 0x000a) { depth--; if (depth <= 0) { yield new Rec(t, segs); return; } continue; }
    if (depth > 1) continue;
    yield new Rec(t, segs);
  }
}

const f64 = (d: Uint8Array, o: number) => new DataView(d.buffer, d.byteOffset + o, 8).getFloat64(0, true);
const rk = (v: number) => {
  let x: number;
  if (v & 2) x = v >> 2;
  else { const dv = new DataView(new ArrayBuffer(8)); dv.setUint32(4, v & 0xfffffffc, true); dv.setUint32(0, 0, true); x = dv.getFloat64(0, true); }
  return v & 1 ? x / 100 : x;
};
const num = (x: number) => (Number.isFinite(x) ? String(x) : '0');

type SupBook = { self: boolean; addin: boolean; sheets: string[]; names: string[]; ext: number; crn: Map<number, Map<string, string>> };

export async function xlsToXlsx(buf: ArrayBuffer): Promise<{ xlsx: ArrayBuffer; notes: string[] }> {
  const cfb = readCfb(buf);
  const wbS = cfb.read('Workbook') ?? cfb.read('Book');
  if (!wbS) throw new Error('Tệp .xls không có luồng Workbook.');
  const notes = new Set<string>();
  const palette = PALETTE0.slice();
  const fonts: string[] = [];
  const fmts = new Map<number, string>();
  const xfs: { font: number; fmt: number; fill: string; border: string; align: string; prot: string }[] = [];
  const sst: string[] = [];
  const sheets: { name: string; pos: number; state: number; dt: number }[] = [];
  const supbooks: SupBook[] = [];
  const xti: [number, number, number][] = [];
  const names: { name: string; local: number; hidden: boolean; rgce: Uint8Array; extra: Uint8Array; builtin: boolean }[] = [];
  let date1904 = false, activeTab = 0, biff5 = false;
  const colorOf = (icv: number) => (icv >= 64 || icv < 0 ? '' : palette[icv]);

  // ---------- phần chung của sổ ----------
  const rawFonts: { h: number; it: boolean; st: boolean; icv: number; bold: boolean; sss: number; uls: number; name: string }[] = [];
  const rawXf: Uint8Array[] = [];
  let curSup: SupBook | undefined, crnSheet = -1;
  for (const r of records(wbS, 0)) {
    const d = r.data;
    switch (r.type) {
      case 0x0809: if ((d[0] | (d[1] << 8)) !== 0x0600) biff5 = true; break;
      case 0x002f: throw new Error('Tệp .xls được đặt mật khẩu mở – hãy bỏ mật khẩu trong Excel rồi mở lại.');
      case 0x0022: date1904 = (d[0] | (d[1] << 8)) === 1; break;
      case 0x003d: activeTab = d[10] | (d[11] << 8); break;
      case 0x0092: { const n = r.u16(); for (let i = 0; i < n && i + 8 < 64; i++) { const a = r.u8(), g = r.u8(), b = r.u8(); r.u8(); palette[8 + i] = [a, g, b].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase(); } break; }
      case 0x0031: {
        const h = r.u16(), gr = r.u16(), icv = r.u16(), bls = r.u16(), sss = r.u16(), uls = r.u8(); r.skip(3);
        rawFonts.push({ h, it: !!(gr & 2), st: !!(gr & 8), icv, bold: bls >= 700, sss, uls, name: biff5 ? '' : r.str8() });
        break;
      }
      case 0x041e: { const id = r.u16(); fmts.set(id, r.str16()); break; }
      case 0x00e0: rawXf.push(d.slice()); break;
      case 0x00fc: { r.u32(); const n = r.u32(); for (let i = 0; i < n && r.left() > 0; i++) sst.push(r.str16()); break; }
      case 0x0085: { const pos = r.u32(), state = r.u8(), dt = r.u8(); sheets.push({ pos, state, dt, name: r.str8() }); break; }
      case 0x01ae: {
        const ctab = r.u16(), cch = r.u16();
        if (cch === 0x0401) { curSup = { self: true, addin: false, sheets: [], names: [], ext: 0, crn: new Map() }; }
        else if (cch === 0x3a01) { curSup = { self: false, addin: true, sheets: [], names: [], ext: 0, crn: new Map() }; }
        else {
          const f = r.u8(); r.chars(cch, f);
          const sh: string[] = []; for (let i = 0; i < ctab; i++) sh.push(r.str16());
          curSup = { self: false, addin: false, sheets: sh, names: [], ext: 0, crn: new Map() };
        }
        supbooks.push(curSup); break;
      }
      case 0x0023: if (curSup) { r.u16(); r.u32(); curSup.names.push(r.str8()); } break;
      case 0x0059: crnSheet = (d[2] | (d[3] << 8)); break;
      case 0x005a: if (curSup && crnSheet >= 0) {
        const last = r.u8(), first = r.u8(), rw = r.u16();
        let m = curSup.crn.get(crnSheet); if (!m) curSup.crn.set(crnSheet, (m = new Map()));
        for (let c = first; c <= last && r.left() > 0; c++) { const v = serAr(r); if (v !== null) m.set(colName(c) + (rw + 1), v); }
        break;
      }
      case 0x0017: { const n = r.u16(); for (let i = 0; i < n; i++) xti.push([r.u16(), (r.u16() << 16) >> 16, (r.u16() << 16) >> 16]); break; }
      case 0x0018: {
        const gr = r.u16(); r.u8(); const cch = r.u8(), cce = r.u16(); r.u16(); const itab = r.u16(); r.skip(4);
        const f = r.u8(); const nm = r.chars(cch, f);
        const builtin = !!(gr & 0x20);
        const o = 15 + cch * (f & 1 ? 2 : 1); const rg = d.slice(o, o + cce), extra = d.slice(o + cce);
        names.push({ name: builtin ? ({ 0x06: '_xlnm.Print_Area', 0x07: '_xlnm.Print_Titles', 0x0d: '_xlnm._FilterDatabase', 0x05: '_xlnm.Extract', 0x04: '_xlnm.Criteria', 0x01: '_xlnm.Auto_Open' } as Record<number, string>)[nm.charCodeAt(0)] ?? nm : nm, local: itab, hidden: !!(gr & 1), rgce: rg, extra, builtin });
        break;
      }
    }
  }
  if (biff5) throw new Error('Tệp .xls định dạng Excel 5.0/95 quá cũ – hãy mở bằng Excel và lưu lại.');
  // số thứ tự sổ ngoài [n] theo thứ tự xuất hiện
  let extN = 0; for (const s of supbooks) if (!s.self && !s.addin) s.ext = ++extN;

  // phông: BIFF bỏ chỉ số 4
  const fontXml = rawFonts.map((f) => `<font>${f.bold ? '<b/>' : ''}${f.it ? '<i/>' : ''}${f.st ? '<strike/>' : ''}${f.uls ? `<u${({ 2: ' val="double"', 0x21: ' val="singleAccounting"', 0x22: ' val="doubleAccounting"' } as Record<number, string>)[f.uls] ?? ''}/>` : ''}${f.sss ? `<vertAlign val="${f.sss === 1 ? 'superscript' : 'subscript'}"/>` : ''}<sz val="${f.h / 20}"/>${colorOf(f.icv) ? `<color rgb="FF${colorOf(f.icv)}"/>` : ''}<name val="${esc(f.name || 'Arial')}"/></font>`);
  fonts.push(...fontXml);
  const fontIdx = (i: number) => Math.max(0, Math.min(fonts.length - 1, i >= 4 ? i - 1 : i));
  const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
  const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const idxOf = (arr: string[], x: string) => { let i = arr.indexOf(x); if (i < 0) { i = arr.length; arr.push(x); } return i; };
  for (const d of rawXf) {
    const dv = new DataView(d.buffer, d.byteOffset, d.byteLength);
    const ifnt = dv.getUint16(0, true), ifmt = dv.getUint16(2, true), fl = dv.getUint16(4, true);
    const a = d[6], trot = d[7], ind = d[8], b1 = dv.getUint32(10, true), b2 = dv.getUint32(14, true), c = dv.getUint16(18, true);
    const side = (k: string, dg: number, icv: number) => { const s = BORDER[dg] ?? ''; return s ? `<${k} style="${s}">${colorOf(icv) ? `<color rgb="FF${colorOf(icv)}"/>` : '<color auto="1"/>'}</${k}>` : `<${k}/>`; };
    const diag = (b1 >>> 30) & 3, dgD = (b2 >>> 21) & 15;
    const bx = `<border${diag & 1 ? ' diagonalDown="1"' : ''}${diag & 2 ? ' diagonalUp="1"' : ''}>${side('left', b1 & 15, (b1 >>> 16) & 0x7f)}${side('right', (b1 >>> 4) & 15, (b1 >>> 23) & 0x7f)}${side('top', (b1 >>> 8) & 15, b2 & 0x7f)}${side('bottom', (b1 >>> 12) & 15, (b2 >>> 7) & 0x7f)}${diag ? side('diagonal', dgD, (b2 >>> 14) & 0x7f) : '<diagonal/>'}</border>`;
    const fls = (b2 >>> 26) & 0x3f, fore = c & 0x7f, back = (c >>> 7) & 0x7f;
    const pat = PATTERN[fls] ?? 'none';
    const fx = fls ? `<fill><patternFill patternType="${pat}">${colorOf(fore) ? `<fgColor rgb="FF${colorOf(fore)}"/>` : ''}${colorOf(back) ? `<bgColor rgb="FF${colorOf(back)}"/>` : ''}</patternFill></fill>` : fills[0];
    const al = a & 7, wrap = (a >> 3) & 1, av = (a >> 4) & 7, indent = ind & 15, shrink = (ind >> 4) & 1;
    const align = `<alignment${al ? ` horizontal="${HALIGN[al]}"` : ''}${av !== 2 ? ` vertical="${VALIGN[av] ?? 'bottom'}"` : ''}${wrap ? ' wrapText="1"' : ''}${trot ? ` textRotation="${trot}"` : ''}${indent ? ` indent="${indent}"` : ''}${shrink ? ' shrinkToFit="1"' : ''}/>`;
    const prot = `<protection${fl & 1 ? '' : ' locked="0"'}${fl & 2 ? ' hidden="1"' : ''}/>`;
    xfs.push({ font: fontIdx(ifnt), fmt: ifmt, fill: String(idxOf(fills, fx)), border: String(idxOf(borders, bx)), align, prot });
  }
  if (!fonts.length) fonts.push('<font><sz val="10"/><name val="Arial"/></font>');
  if (!xfs.length) xfs.push({ font: 0, fmt: 0, fill: '0', border: '0', align: '<alignment/>', prot: '<protection/>' });

  // ---------- dịch công thức ----------
  const sheetRef = (ixti: number): string => {
    const x = xti[ixti]; if (!x) return '#REF!';
    const sb = supbooks[x[0]]; if (!sb) return '#REF!';
    const q = (s: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(s) && !/^[A-Z]{1,3}\d+$/i.test(s) ? s : `'${s.replace(/'/g, "''")}'`);
    if (sb.self) {
      if (x[1] < 0 || !sheets[x[1]]) return '#REF!';
      const a = sheets[x[1]].name, b = sheets[x[2]]?.name ?? a;
      return x[2] !== x[1] ? q(a + ':' + b) + '!' : q(a) + '!';
    }
    if (sb.addin) return '';
    const s = sb.sheets[x[1]] ?? '';
    return `'[${sb.ext}]${s.replace(/'/g, "''")}'!`;
  };
  const cell = (rw: number, cw: number, base?: [number, number], rel = false) => {
    let r = rw, c = cw & 0xff;
    const cr = !!(cw & 0x4000), rr = !!(cw & 0x8000);
    if (rel && base) { if (rr) r = (base[0] + ((rw << 16) >> 16)) & 0xffff; if (cr) c = (base[1] + ((c << 24) >> 24)) & 0xff; }
    return (cr ? '' : '$') + colName(c) + (rr ? '' : '$') + (r + 1);
  };
  /** RPN → chữ; base = ô chứa (cho ptgRefN/AreaN của công thức dùng chung) */
  const decompile = (g: Uint8Array, base?: [number, number], extra?: Uint8Array, shr = false): string => {
    const dv = new DataView(g.buffer, g.byteOffset, g.byteLength);
    const st: string[] = [];
    let p = 0, xp = 0;
    const xv = extra ? new DataView(extra.buffer, extra.byteOffset, extra.byteLength) : undefined;
    const pop = (n: number) => st.splice(st.length - n, n);
    const bin = (op: string) => { const [a, b] = pop(2); st.push(a + op + b); };
    while (p < g.length) {
      const id = g[p++];
      if (id < 0x20) {
        switch (id) {
          case 0x01: case 0x02: throw new Error('exp');
          case 0x03: bin('+'); break; case 0x04: bin('-'); break; case 0x05: bin('*'); break; case 0x06: bin('/'); break; case 0x07: bin('^'); break;
          case 0x08: bin('&'); break; case 0x09: bin('<'); break; case 0x0a: bin('<='); break; case 0x0b: bin('='); break; case 0x0c: bin('>='); break; case 0x0d: bin('>'); break;
          case 0x0e: bin('<>'); break; case 0x0f: bin(' '); break; case 0x10: bin(','); break; case 0x11: bin(':'); break;
          case 0x12: st.push('+' + st.pop()); break; case 0x13: st.push('-' + st.pop()); break; case 0x14: st.push(st.pop() + '%'); break; case 0x15: st.push('(' + st.pop() + ')'); break;
          case 0x16: st.push(''); break;
          case 0x17: { const cch = g[p], f = g[p + 1]; p += 2; let s = ''; if (f & 1) { for (let i = 0; i < cch; i++) s += String.fromCharCode(dv.getUint16(p + i * 2, true)); p += cch * 2; } else { for (let i = 0; i < cch; i++) s += String.fromCharCode(g[p + i]); p += cch; } st.push('"' + s.replace(/"/g, '""') + '"'); break; }
          case 0x18: throw new Error('elf');
          case 0x19: {
            const gr = g[p], w = dv.getUint16(p + 1, true); p += 3;
            if (gr & 0x04) p += (w + 1) * 2;
            if (gr & 0x10) st.push('SUM(' + st.pop() + ')');
            break;
          }
          case 0x1c: st.push(ERR[g[p++]] ?? '#N/A'); break;
          case 0x1d: st.push(g[p++] ? 'TRUE' : 'FALSE'); break;
          case 0x1e: st.push(String(dv.getUint16(p, true))); p += 2; break;
          case 0x1f: st.push(num(dv.getFloat64(p, true))); p += 8; break;
          default: throw new Error('ptg ' + id);
        }
        continue;
      }
      const t = 0x20 | (id & 0x1f);
      switch (t) {
        case 0x20: {
          p += 7;
          if (!xv || !extra) throw new Error('arr');
          const cols = extra[xp] + 1, rows = xv.getUint16(xp + 1, true) + 1; xp += 3;
          const rr: string[] = [];
          for (let i = 0; i < rows; i++) {
            const cc: string[] = [];
            for (let j = 0; j < cols; j++) {
              const k = extra[xp++];
              if (k === 0x01) { cc.push(num(xv.getFloat64(xp, true))); xp += 8; }
              else if (k === 0x02) { const n = xv.getUint16(xp, true), f = extra[xp + 2]; xp += 3; let s = ''; for (let q = 0; q < n; q++) { s += String.fromCharCode(f & 1 ? xv.getUint16(xp + q * 2, true) : extra[xp + q]); } xp += n * (f & 1 ? 2 : 1); cc.push('"' + s.replace(/"/g, '""') + '"'); }
              else if (k === 0x04) { cc.push(extra[xp] ? 'TRUE' : 'FALSE'); xp += 8; }
              else if (k === 0x10) { cc.push(ERR[extra[xp]] ?? '#N/A'); xp += 8; }
              else { cc.push(''); xp += 8; }
            }
            rr.push(cc.join(','));
          }
          st.push('{' + rr.join(';') + '}');
          break;
        }
        case 0x21: case 0x22: {
          let argc: number, ix: number;
          if (t === 0x21) { ix = dv.getUint16(p, true); p += 2; argc = FN[ix]?.[1] ?? 1; if (argc < 0) argc = 1; }
          else { argc = g[p] & 0x7f; ix = dv.getUint16(p + 1, true) & 0x7fff; p += 3; }
          const args = pop(argc);
          if (ix === 255) { const nm = args.shift() ?? ''; st.push(nm.replace(/^_xlfn\./i, '') + '(' + args.join(',') + ')'); }
          else st.push((FN[ix]?.[0] ?? '_UNKNOWN' + ix) + '(' + args.join(',') + ')');
          if (!FN[ix] && ix !== 255) notes.add('hàm lạ');
          break;
        }
        case 0x23: { const i = dv.getUint32(p, true); p += 4; st.push(names[i - 1]?.name ?? '#NAME?'); break; }
        case 0x24: { const rw = dv.getUint16(p, true), cw = dv.getUint16(p + 2, true); p += 4; st.push(cell(rw, cw)); break; }
        case 0x25: { const r1 = dv.getUint16(p, true), r2 = dv.getUint16(p + 2, true), c1 = dv.getUint16(p + 4, true), c2 = dv.getUint16(p + 6, true); p += 8; st.push(area(r1, r2, c1, c2)); break; }
        case 0x26: case 0x27: case 0x28: case 0x29: {
          if (t === 0x29) p += 2; else p += 6;
          if (t === 0x26 && xv && extra) { const n = xv.getUint16(xp, true); xp += 2 + n * 8; }
          break;
        }
        case 0x2a: p += 4; st.push('#REF!'); break;
        case 0x2b: p += 8; st.push('#REF!'); break;
        case 0x2c: { const rw = dv.getUint16(p, true), cw = dv.getUint16(p + 2, true); p += 4; st.push(cell(rw, cw, base, true)); break; }
        case 0x2d: { const r1 = dv.getUint16(p, true), r2 = dv.getUint16(p + 2, true), c1 = dv.getUint16(p + 4, true), c2 = dv.getUint16(p + 6, true); p += 8; st.push(area(r1, r2, c1, c2, base, true)); break; }
        case 0x39: {
          const ixti = dv.getUint16(p, true), ni = dv.getUint16(p + 2, true); p += 6;
          const sb = supbooks[xti[ixti]?.[0] ?? -1];
          const nm = sb?.addin || sb?.self ? (sb.names[ni - 1] ?? names[ni - 1]?.name ?? '#NAME?') : sb ? `[${sb.ext}]!${sb.names[ni - 1] ?? ''}` : '#NAME?';
          st.push(nm); break;
        }
        case 0x3a: { const ix = dv.getUint16(p, true), rw = dv.getUint16(p + 2, true), cw = dv.getUint16(p + 4, true); p += 6; st.push(sheetRef(ix) + cell(rw, cw, base, shr)); break; }
        case 0x3b: { const ix = dv.getUint16(p, true); const r1 = dv.getUint16(p + 2, true), r2 = dv.getUint16(p + 4, true), c1 = dv.getUint16(p + 6, true), c2 = dv.getUint16(p + 8, true); p += 10; st.push(sheetRef(ix) + area(r1, r2, c1, c2, base, shr)); break; }
        case 0x3c: { const ix = dv.getUint16(p, true); p += 6; st.push(sheetRef(ix) + '#REF!'); break; }
        case 0x3d: { const ix = dv.getUint16(p, true); p += 10; st.push(sheetRef(ix) + '#REF!'); break; }
        default: throw new Error('ptg ' + id);
      }
    }
    return st.join('');
  };
  const area = (r1: number, r2: number, c1: number, c2: number, base?: [number, number], rel = false) => {
    // cả cột / cả hàng
    if (!rel && r1 === 0 && r2 === 0xffff) return (c1 & 0x4000 ? '' : '$') + colName(c1 & 0xff) + ':' + (c2 & 0x4000 ? '' : '$') + colName(c2 & 0xff);
    if (!rel && (c1 & 0xff) === 0 && (c2 & 0xff) === 0xff) return (c1 & 0x8000 ? '' : '$') + (r1 + 1) + ':' + (c2 & 0x8000 ? '' : '$') + (r2 + 1);
    return cell(r1, c1, base, rel) + ':' + cell(r2, c2, base, rel);
  };
  const safe = (g: Uint8Array, base?: [number, number], extra?: Uint8Array, shr = false) => { try { return decompile(g, base, extra, shr); } catch { notes.add('công thức chưa dịch được'); return undefined; } };

  // ---------- các trang ----------
  const zip = new JSZip();
  const wsXml: string[] = [];
  const sheetMeta: { name: string; state: number }[] = [];
  for (let si = 0; si < sheets.length; si++) {
    const sh = sheets[si];
    if (sh.dt !== 0) { notes.add('trang biểu đồ/macro'); }
    const rows = new Map<number, Map<number, string>>();
    const put = (r: number, c: number, x: string) => { let m = rows.get(r); if (!m) rows.set(r, (m = new Map())); m.set(c, x); };
    const rowInfo = new Map<number, string>();
    const cols: string[] = [], merges: string[] = [], rbrk: number[] = [], cbrk: number[] = [];
    let tabColor = '', paneRaw: number[] | undefined;
    let defColW = 8, defRowH = 0, sheetView = '', pane = '', zoom = 0, frozen = false, grid = true, pbv = false, selected = false, fitToPage = false, outlineBelow = true, outlineRight = true;
    const setup: Record<string, string> = {}; const margins: Record<string, number> = {}; let hdr = '', ftr = '', hc = false, vc = false;
    const shared = new Map<string, { r1: number; r2: number; c1: number; c2: number; g: Uint8Array; extra?: Uint8Array }>();
    const arrays = new Map<string, { ref: string; g: Uint8Array; extra?: Uint8Array }>();
    /** ô công thức: ar/ac = ô gốc của công thức dùng chung/mảng (ptgExp), f = công thức đã dịch */
    type FC = { r: number; c: number; s: number; v: string; t: string; f?: string; ar?: number; ac?: number };
    const fcells: FC[] = [];
    let lastF: FC | undefined;
    const fcell = (r: number, c: number, s: number, f: string | undefined, v: string, t: string, arr?: string) => {
      put(r, c, `<c r="${colName(c)}${r + 1}" s="${s}"${t ? ` t="${t}"` : ''}>${f !== undefined ? `<f${arr ? ` t="array" ref="${arr}"` : ''}>${esc(f)}</f>` : ''}${v !== '' || t === 'str' ? `<v>${esc(v)}</v>` : ''}</c>`);
    };
    const val = (r: number, c: number, s: number, v: string, t = '') => put(r, c, `<c r="${colName(c)}${r + 1}" s="${s}"${t ? ` t="${t}"` : ''}><v>${esc(v)}</v></c>`);
    for (const rec of records(wbS, sh.pos)) {
      const d = rec.data;
      if (d.length < 2 && rec.type !== 0x000a) continue;
      const dv = new DataView(d.buffer, d.byteOffset, d.byteLength);
      const u16 = (o: number) => (o + 2 <= d.length ? dv.getUint16(o, true) : 0);
      switch (rec.type) {
        case 0x0203: val(u16(0), u16(2), u16(4), num(f64(d, 6))); break;
        case 0x027e: val(u16(0), u16(2), u16(4), num(rk(dv.getUint32(6, true)))); break;
        case 0x00bd: { const r = u16(0), c0 = u16(2); const n = (d.length - 6) / 6; for (let i = 0; i < n; i++) val(r, c0 + i, u16(4 + i * 6), num(rk(dv.getUint32(6 + i * 6, true)))); break; }
        case 0x00fd: { const i = dv.getUint32(6, true); put(u16(0), u16(2), `<c r="${colName(u16(2))}${u16(0) + 1}" s="${u16(4)}" t="s"><v>${i}</v></c>`); break; }
        case 0x0204: { rec.pos = 6; const t = rec.str16(); put(u16(0), u16(2), `<c r="${colName(u16(2))}${u16(0) + 1}" s="${u16(4)}" t="inlineStr"><is><t xml:space="preserve">${esc(t)}</t></is></c>`); break; }
        case 0x00d6: { rec.pos = 6; const t = rec.str16(); put(u16(0), u16(2), `<c r="${colName(u16(2))}${u16(0) + 1}" s="${u16(4)}" t="inlineStr"><is><t xml:space="preserve">${esc(t)}</t></is></c>`); break; }
        case 0x0201: put(u16(0), u16(2), `<c r="${colName(u16(2))}${u16(0) + 1}" s="${u16(4)}"/>`); break;
        case 0x00be: { const r = u16(0), c0 = u16(2); const n = (d.length - 6) / 2; for (let i = 0; i < n; i++) put(r, c0 + i, `<c r="${colName(c0 + i)}${r + 1}" s="${u16(4 + i * 2)}"/>`); break; }
        case 0x0205: { const b = d[6], e = d[7]; val(u16(0), u16(2), u16(4), e ? ERR[b] ?? '#N/A' : String(b ? 1 : 0), e ? 'e' : 'b'); break; }
        case 0x0006: {
          const r = u16(0), c = u16(2), s = u16(4);
          let v = '', t = '';
          if (d[12] === 0xff && d[13] === 0xff) {
            if (d[6] === 0) t = 'str'; else if (d[6] === 1) { t = 'b'; v = d[8] ? '1' : '0'; } else if (d[6] === 2) { t = 'e'; v = ERR[d[8]] ?? '#N/A'; } else { t = 'str'; v = ''; }
          } else v = num(f64(d, 6));
          const cce = u16(20); const g = d.subarray(22, 22 + cce), extra = d.subarray(22 + cce);
          lastF = { r, c, s, v, t };
          if (g[0] === 0x01 || g[0] === 0x02) { lastF.ar = dv.getUint16(23, true); lastF.ac = dv.getUint16(25, true); }
          else lastF.f = safe(g, [r, c], extra);
          fcells.push(lastF);
          break;
        }
        case 0x0207: if (lastF && lastF.t === 'str') { rec.pos = 0; lastF.v = rec.str16(); } break;
        case 0x04bc: { const r1 = u16(0), r2 = u16(2), c1 = d[4], c2 = d[5]; const cce = u16(8); shared.set(`${r1}:${c1}`, { r1, r2, c1, c2, g: d.slice(10, 10 + cce), extra: d.slice(10 + cce) }); break; }
        case 0x0221: { const r1 = u16(0), r2 = u16(2), c1 = d[4], c2 = d[5]; const cce = u16(12); arrays.set(`${r1}:${c1}`, { ref: `${colName(c1)}${r1 + 1}:${colName(c2)}${r2 + 1}`, g: d.slice(14, 14 + cce), extra: d.slice(14 + cce) }); break; }
        case 0x00e5: { const n = u16(0); for (let i = 0; i < n; i++) { const o = 2 + i * 8; merges.push(`${colName(u16(o + 4))}${u16(o) + 1}:${colName(u16(o + 6))}${u16(o + 2) + 1}`); } break; }
        case 0x007d: {
          const c1 = u16(0), c2 = Math.min(u16(2), 255), w = u16(4), xf = u16(6), fl = u16(8);
          cols.push(`<col min="${c1 + 1}" max="${c2 + 1}" width="${(w / 256).toFixed(4)}" style="${xf}"${fl & 1 ? ' hidden="1"' : ''} customWidth="1"${(fl >> 8) & 7 ? ` outlineLevel="${(fl >> 8) & 7}"` : ''}${fl & 0x1000 ? ' collapsed="1"' : ''}/>`);
          break;
        }
        case 0x0055: defColW = u16(0); break;
        case 0x0225: defRowH = u16(2); break;
        case 0x0208: {
          const r = u16(0), h = u16(6) & 0x7fff, fl = u16(12), xf = u16(14) & 0xfff;
          rowInfo.set(r, ` ht="${h / 20}"${fl & 0x40 ? ' customHeight="1"' : ''}${fl & 0x20 ? ' hidden="1"' : ''}${fl & 7 ? ` outlineLevel="${fl & 7}"` : ''}${fl & 0x10 ? ' collapsed="1"' : ''}${fl & 0x80 ? ` s="${xf}" customFormat="1"` : ''}`);
          break;
        }
        case 0x023e: { const gr = u16(0);  frozen = !!(gr & 8); grid = !!(gr & 2); selected = !!(gr & 0x200); pbv = !!(gr & 0x800); sheetView = `${colName(u16(4))}${u16(2) + 1}`; if (d.length >= 14) { const zn = u16(12), zb = u16(10); if (pbv && zb) zoom = zb; else if (zn) zoom = zn; } break; }
        case 0x00a0: { const n = u16(0), dd = u16(2); if (dd) zoom = Math.round((n / dd) * 100); break; }
        case 0x0041: { const x = u16(0), y = u16(2), rt = u16(4), cl = u16(6); paneRaw = [x, y, rt, cl]; break; }
        case 0x0081: { const w = u16(0); fitToPage = !!(w & 0x100); outlineBelow = !!(w & 0x40); outlineRight = !!(w & 0x80); break; }
        case 0x00a1: {
          const fl = u16(10);
          if (!(fl & 4)) { setup.paperSize = String(u16(0)); setup.scale = String(u16(2)); setup.fitToWidth = String(u16(6)); setup.fitToHeight = String(u16(8)); setup.orientation = fl & 2 ? 'portrait' : 'landscape'; if (fl & 1) setup.pageOrder = 'overThenDown'; }
          margins.header = f64(d, 16); margins.footer = f64(d, 24); break;
        }
        case 0x0026: margins.left = f64(d, 0); break;
        case 0x0027: margins.right = f64(d, 0); break;
        case 0x0028: margins.top = f64(d, 0); break;
        case 0x0029: margins.bottom = f64(d, 0); break;
        case 0x0014: if (d.length) { rec.pos = 0; hdr = rec.str16(); } break;
        case 0x0015: if (d.length) { rec.pos = 0; ftr = rec.str16(); } break;
        case 0x0083: hc = !!u16(0); break;
        case 0x0084: vc = !!u16(0); break;
        case 0x001b: { const n = u16(0); for (let i = 0; i < n; i++) rbrk.push(u16(2 + i * 6)); break; }
        case 0x001a: { const n = u16(0); for (let i = 0; i < n; i++) cbrk.push(u16(2 + i * 6)); break; }
        case 0x0862: if (d.length >= 20) { const icv = dv.getUint32(16, true) & 0x7f; if (colorOf(icv)) tabColor = colorOf(icv); } break;
        case 0x00ec: case 0x005d: notes.add('ảnh, hình vẽ, biểu đồ'); break;
        case 0x001c: notes.add('ghi chú ô'); break;
        case 0x01b0: notes.add('định dạng có điều kiện'); break;
      }
    }
    // công thức dùng chung / mảng
    for (const p of fcells) {
      if (p.ar === undefined) { fcell(p.r, p.c, p.s, p.f, p.v, p.t); continue; }
      const sh2 = shared.get(`${p.ar}:${p.ac}`);
      if (sh2) { fcell(p.r, p.c, p.s, safe(sh2.g, [p.r, p.c], sh2.extra, true), p.v, p.t); continue; }
      const ar = arrays.get(`${p.ar}:${p.ac}`);
      if (ar && p.r === p.ar && p.c === p.ac) { fcell(p.r, p.c, p.s, safe(ar.g, [p.r, p.c], ar.extra), p.v, p.t, ar.ref); continue; }
      fcell(p.r, p.c, p.s, undefined, p.v, p.t);
    }
    if (frozen && paneRaw && (paneRaw[0] || paneRaw[1])) { const [x, y, rt, cl] = paneRaw; pane = `<pane${x ? ` xSplit="${x}"` : ''}${y ? ` ySplit="${y}"` : ''} topLeftCell="${colName(cl)}${rt + 1}" activePane="${x && y ? 'bottomRight' : y ? 'bottomLeft' : 'topRight'}" state="frozen"/>`; }
    if (selected && !activeTab) activeTab = si;
    const rowKeys = Array.from(new Set([...rows.keys(), ...rowInfo.keys()])).sort((a, b) => a - b);
    const sd = rowKeys.map((r) => { const m = rows.get(r); const cs = m ? Array.from(m.entries()).sort((a, b) => a[0] - b[0]).map((x) => x[1]).join('') : ''; return `<row r="${r + 1}"${rowInfo.get(r) ?? ''}>${cs}</row>`; }).join('');
    const mg = (k: string, dflt: number) => (margins[k] ?? dflt);
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
      + `<sheetPr>${tabColor ? `<tabColor rgb="FF${tabColor}"/>` : ''}${!outlineBelow || !outlineRight ? `<outlinePr${outlineBelow ? '' : ' summaryBelow="0"'}${outlineRight ? '' : ' summaryRight="0"'}/>` : ''}${fitToPage ? '<pageSetUpPr fitToPage="1"/>' : ''}</sheetPr>`
      + `<sheetViews><sheetView workbookViewId="0"${grid ? '' : ' showGridLines="0"'}${pbv ? ' view="pageBreakPreview"' : ''}${zoom && zoom !== 100 ? ` zoomScale="${zoom}"` : ''}${pbv && zoom ? ` zoomScaleSheetLayoutView="${zoom}"` : ''}${sheetView && sheetView !== 'A1' && !pane ? ` topLeftCell="${sheetView}"` : ''}${selected ? ' tabSelected="1"' : ''}>${pane}</sheetView></sheetViews>`
      + `<sheetFormatPr baseColWidth="${defColW}"${defRowH ? ` defaultRowHeight="${defRowH / 20}"` : ' defaultRowHeight="12.75"'}/>`
      + (cols.length ? `<cols>${cols.join('')}</cols>` : '')
      + `<sheetData>${sd}</sheetData>`
      + (merges.length ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : '')
      + (hc || vc ? `<printOptions${hc ? ' horizontalCentered="1"' : ''}${vc ? ' verticalCentered="1"' : ''}/>` : '')
      + `<pageMargins left="${mg('left', 0.75)}" right="${mg('right', 0.75)}" top="${mg('top', 1)}" bottom="${mg('bottom', 1)}" header="${mg('header', 0.5)}" footer="${mg('footer', 0.5)}"/>`
      + (Object.keys(setup).length ? `<pageSetup ${Object.entries(setup).map(([k, v]) => `${k}="${v}"`).join(' ')}/>` : '')
      + (hdr || ftr ? `<headerFooter>${hdr ? `<oddHeader>${esc(hdr)}</oddHeader>` : ''}${ftr ? `<oddFooter>${esc(ftr)}</oddFooter>` : ''}</headerFooter>` : '')
      + (rbrk.length ? `<rowBreaks count="${rbrk.length}" manualBreakCount="${rbrk.length}">${rbrk.map((r) => `<brk id="${r}" max="16383" man="1"/>`).join('')}</rowBreaks>` : '')
      + (cbrk.length ? `<colBreaks count="${cbrk.length}" manualBreakCount="${cbrk.length}">${cbrk.map((c) => `<brk id="${c}" max="1048575" man="1"/>`).join('')}</colBreaks>` : '')
      + '</worksheet>';
    wsXml.push(xml); sheetMeta.push({ name: sh.name, state: sh.state });
  }

  // ---------- tên vùng ----------
  const dn: string[] = [];
  for (const n of names) {
    if (!n.rgce.length) continue;
    const f = safe(n.rgce, undefined, n.extra);
    if (f === undefined) continue;
    dn.push(`<definedName name="${esc(n.name)}"${n.local ? ` localSheetId="${n.local - 1}"` : ''}${n.hidden ? ' hidden="1"' : ''}>${esc(f)}</definedName>`);
  }

  // ---------- sổ ngoài ----------
  const extParts: string[] = [];
  for (const sb of supbooks) {
    if (sb.self || sb.addin) continue;
    const sd = sb.sheets.map((_, i) => { const m = sb.crn.get(i); if (!m) return `<sheetData sheetId="${i}"/>`; const byRow = new Map<number, string[]>(); for (const [a, v] of m) { const r = +a.replace(/^[A-Z]+/, ''); const l = byRow.get(r) ?? []; l.push(`<cell r="${a}"${v}`); byRow.set(r, l); } return `<sheetData sheetId="${i}">${Array.from(byRow.entries()).sort((a, b) => a[0] - b[0]).map(([r, l]) => `<row r="${r}">${l.join('')}</row>`).join('')}</sheetData>`; }).join('');
    extParts.push(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook><sheetNames>${sb.sheets.map((s) => `<sheetName val="${esc(s)}"/>`).join('')}</sheetNames><sheetDataSet>${sd}</sheetDataSet></externalBook></externalLink>`);
  }

  // ---------- gói XLSX ----------
  const numFmts = Array.from(fmts.entries()).filter(([id]) => id >= 5);
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
    + (numFmts.length ? `<numFmts count="${numFmts.length}">${numFmts.map(([id, c]) => `<numFmt numFmtId="${id}" formatCode="${esc(c)}"/>`).join('')}</numFmts>` : '')
    + `<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="${borders.length}">${borders.join('')}</borders>`
    + `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`
    + `<cellXfs count="${xfs.length}">${xfs.map((x) => `<xf numFmtId="${x.fmt}" fontId="${x.font}" fillId="${x.fill}" borderId="${x.border}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1">${x.align}${x.prot}</xf>`).join('')}</cellXfs>`
    + `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  const wb = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
    + (date1904 ? '<workbookPr date1904="1"/>' : '<workbookPr/>')
    + `<bookViews><workbookView activeTab="${Math.min(activeTab, Math.max(0, sheetMeta.length - 1))}"/></bookViews>`
    + `<sheets>${sheetMeta.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}"${s.state === 1 ? ' state="hidden"' : s.state === 2 ? ' state="veryHidden"' : ''} r:id="rId${i + 1}"/>`).join('')}</sheets>`
    + (extParts.length ? `<externalReferences>${extParts.map((_, i) => `<externalReference r:id="rIdE${i + 1}"/>`).join('')}</externalReferences>` : '')
    + (dn.length ? `<definedNames>${dn.join('')}</definedNames>` : '') + '</workbook>';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + sheetMeta.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')
    + extParts.map((_, i) => `<Relationship Id="rIdE${i + 1}" Type="${REL}externalLink" Target="externalLinks/externalLink${i + 1}.xml"/>`).join('')
    + `<Relationship Id="rIdS" Type="${REL}styles" Target="styles.xml"/><Relationship Id="rIdT" Type="${REL}sharedStrings" Target="sharedStrings.xml"/></Relationships>`;
  const ct = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>`
    + sheetMeta.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')
    + extParts.map((_, i) => `<Override PartName="/xl/externalLinks/externalLink${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>`).join('') + '</Types>';
  zip.file('[Content_Types].xml', ct);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file('xl/workbook.xml', wb);
  zip.file('xl/_rels/workbook.xml.rels', wbRels);
  zip.file('xl/styles.xml', styles);
  zip.file('xl/sharedStrings.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sst.length}" uniqueCount="${sst.length}">${sst.map((s) => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join('')}</sst>`);
  wsXml.forEach((x, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, x));
  extParts.forEach((x, i) => zip.file(`xl/externalLinks/externalLink${i + 1}.xml`, x));
  const out = await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
  return { xlsx: out, notes: Array.from(notes) };
}

/** Giá trị của bản ghi CRN (SerAr) → phần đuôi của thẻ <cell …> trong externalLink */
function serAr(r: Rec): string | null {
  const k = r.u8();
  if (k === 0x01) { const b = new Uint8Array(8); for (let i = 0; i < 8; i++) b[i] = r.u8(); return `><v>${num(new DataView(b.buffer).getFloat64(0, true))}</v></cell>`; }
  if (k === 0x02) { const t = r.str16(); return ` t="str"><v>${esc(t)}</v></cell>`; }
  if (k === 0x04) { const v = r.u8(); r.skip(7); return ` t="b"><v>${v ? 1 : 0}</v></cell>`; }
  if (k === 0x10) { const v = r.u8(); r.skip(7); return ` t="e"><v>${ERR[v] ?? '#N/A'}</v></cell>`; }
  r.skip(8); return null;
}
