/* =====================================================================
   DOCX – phần dùng chung cho bộ đọc và bộ ghi: kiểu dữ liệu, tiện ích XML,
   đơn vị đo, bảng màu tô sáng, kiểu đánh số.
   ===================================================================== */
import type { Protect } from './protect';
import type { BibSource, BibStyle } from './biblio';
import type { HeadNumSpec } from './textfmt';
import type { StyleDef as UserStyle } from './styles';
import type { PageBorder } from './borders';
import type { Watermark } from './design';
import type { PageSetup } from './layout';
import type { NumFmt } from './textfmt';
import type { HfLn, HfShape, HfTbl } from './hf-design';

export type Slots = [string, string, string];
/** Dải nền và đường kẻ của đầu/chân trang đúng như tệp ghi: nền, màu chữ mặc định trên nền, đường kẻ [w:val, w:sz (1/8 pt), w:space (pt), màu] */
export type HfDeco = {
  fill?: string; ink?: string; bd?: [string, number, number, string];
  /** thiết kế tự do trong P.Office (hf-design.tsx): v = dựng theo thiết kế, pad = chừa trên dưới (pt), wide = dải màu hết bề ngang giấy, cols = số cột chữ (0 = chỉ có bảng) */
  v?: 1; ln?: HfLn; pad?: number; wide?: 1; cols?: 0 | 1 | 2 | 3; tb?: HfTbl;
  /** hình vẽ của phần này (có thể đi kèm kiểu của tệp, không cần v) */
  sh?: HfShape[];
  /** độ đậm nhạt 0–1: f = dải màu, l = đường kẻ và khung, b = bảng */
  op?: { f?: number; l?: number; b?: number };
};
export type HF = { hdr: Slots; ftr: Slots; hs: 'plain' | 'line' | 'band'; fs: 'plain' | 'line' | 'band'; hx?: HfDeco; fx?: HfDeco };
/** màu chữ Tự động trên nền: nền đậm chữ trắng, nền nhạt chữ đen – như Word */
export const inkOn = (fill: string): string => { const n = parseInt(fill.replace('#', ''), 16); return 0.299 * (n >> 16) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255) < 96 ? '#FFFFFF' : '#000000'; };
/** kiểu CSS của dải nền, đường kẻ theo tệp (đè lớp st-line, st-band) */
export function hfDecoCss(x: HfDeco | undefined, isHeader: boolean): Record<string, string> {
  if (!x) return {};
  const o: Record<string, string> = {};
  if (x.fill) Object.assign(o, { background: x.fill, color: x.ink ?? inkOn(x.fill), padding: '0', borderRadius: '0' });
  if (x.bd) {
    const st = BORDER_VAL_TO_CSS[x.bd[0]] ?? 'solid', w = Math.max(1, Math.round((x.bd[1] / 8) * (96 / 72) * (st === 'double' ? 3 : 1)));
    if (st !== 'none') o[isHeader ? 'borderBottom' : 'borderTop'] = `${w}px ${st} ${x.bd[3]}`;
  }
  return o;
}
export type HFAll = { def: HF; first: HF; even: HF };
export type DocComment = { id: string; quote: string; text: string; resolved: boolean; author: string; time: string };

/** Mô hình tài liệu trao đổi giữa Writer và bộ đọc/ghi DOCX */
/** headNumId: numId của danh sách nhiều cấp trong tệp mà Đánh số đề mục (headNum) đọc ra – chưa đổi cách đánh số thì ghi lại đúng danh sách đó */
export interface DocxSrc { bytes: Uint8Array; html: string; headNum: HeadNumSpec | null; headNumId?: string; base?: Map<string, number> }
export interface DocxModel {
  html: string; // HTML thân tài liệu theo quy ước của Writer
  cover?: string; // HTML trang bìa (nếu có)
  setup: PageSetup;
  hf: HFAll;
  comments: DocComment[];
  footnotes: string[];
  numFmts?: NumFmt[]; // kiểu đánh số tùy chỉnh (data-nf)
  track?: boolean;
  /** Hạn chế chỉnh sửa (w:documentProtection) + thẻ gốc lúc mở (giữ mã băm mật khẩu) – writer/protect.ts */
  protect?: Protect; protectOrig?: string;
  title?: string;
  /** Phần giữ nguyên khi lưu lại tệp đã mở */
  keep?: Uint8Array;
  /** Tệp lúc mở: gói gốc + HTML vừa đọc (base: bảng mốc đã tính) – phần không sửa ghi lại đúng XML gốc của Word (docx-keep.ts).
      Khác keep: keep đổi thành tệp vừa lưu sau mỗi lần lưu, src giữ suốt phiên mở */
  src?: DocxSrc;
  objs?: Record<string, string>; // XML gốc của đối tượng chưa hỗ trợ, khóa = data-kobj
  xsrc?: Record<string, Uint8Array>; // đối tượng dán từ tài liệu khác: khóa → gói nguồn chứa phần mà XML trỏ tới (objs-carry.ts)
  hfOrig?: HFAll; // đầu/chân trang lúc đọc, để biết có cần ghi lại không
  hfRefs?: string; // XML các headerReference/footerReference gốc
  hfSig0?: string; // chữ ký đầu/chân trang + số trang của section cuối lúc mở tệp (sections.ts › secSig)
  lastSect?: string; // sectPr cuối gốc (giữ nguyên nếu không đổi thiết lập trang)
  setupOrig?: PageSetup;
  fnOrig?: string[];
  cmtOrig?: DocComment[];
  /** Viền trang section cuối (w:pgBorders) và viền trang bìa của P.Office */
  pageBorder?: PageBorder | null;
  coverBorder?: PageBorder | null;
  /** Tab Thiết kế: hình mờ, màu trang (watermark.ts), sáu màu nhấn và cặp phông của chủ đề (design-apply.ts); …Orig = lúc mở tệp */
  watermark?: Watermark | null; wmOrig?: Watermark | null; pageColor?: string | null; accents?: string[]; accentsOrig?: string[]; themeFonts?: { head: string; body: string };
  pageBorderOrig?: PageBorder | null; // viền lúc đọc – không đổi thì ghi lại nguyên văn khối gốc
  /** Đánh số đề mục tự động (Heading 1–3 nối với danh sách nhiều cấp của Word) */
  headNum?: HeadNumSpec | null;
  /** chế độ tương thích Word của tệp (compatibilityMode; 0 = không ghi). ≥ 15: dòng căn đều được co khoảng trắng như Word 2013+ */
  compat?: number;
  /** kiểu mặc định (Normal) của tệp tắt kiểm soát dòng mồ côi/góa → đoạn gõ thêm cũng tắt */
  wcOff?: boolean;
  /** tệp ghi w:useFELayout (bố cục Đông Á): dấu phẩy/dấu chấm cuối dòng căn đều được nới (dấu câu treo) – xem layout.ts fixJustify */
  fe?: boolean;
  /** w:defaultTabStop (twip) – điểm dừng tab mặc định */
  defTab?: number;
  /** Kiểu (Style) dùng trong tài liệu: kiểu dựng sẵn đã sửa + kiểu người dùng; mod = cần ghi vào styles.xml */
  styles?: UserStyle[];
  /** Mọi kiểu đoạn/ký tự có trong tệp (mã → tên), kể cả kiểu không hiện trong danh sách kiểu: dán từ tài liệu khác không được đè lên */
  fileStyles?: Record<string, string>;
  /** Kiểu người dùng đã xóa (bỏ khỏi styles.xml khi lưu) */
  stylesDeleted?: string[];
  /** Nguồn trích dẫn (b:Sources trong customXml như Word), kiểu trích dẫn, phần customXml gốc chứa nguồn */
  sources?: BibSource[];
  bibStyle?: BibStyle;
  bibPart?: string;
}

/** Chú thích cuối trang của tệp: cỡ chữ kiểu Footnote Text (pt), kiểu số và chỗ đánh số lại – mặc định của tài liệu và riêng từng
 *  section (theo thứ tự w:sectPr). restart: 'page' = mỗi trang đánh lại từ 1, 'sect' = mỗi section, 'cont' = liên tục */
export interface FnOpts { size: number; fmt: string; restart: 'page' | 'sect' | 'cont'; secs: { fmt?: string; restart?: 'page' | 'sect' | 'cont' }[] }

export interface DocxFile extends DocxModel {
  unsupported: string[]; // mô tả thành phần hiển thị thay thế, giữ nguyên khi lưu
  defaults: { font: string; size: number; before: number; after: number; lh: number; ti?: number; align?: string; /** co cặp chữ theo mặc định tài liệu (w:kern) */ kern?: boolean; /** cỡ chữ của kiểu Header khi mọi đầu/chân trang do P.Office dựng */ hfSize?: number };
  hasCover: boolean;
  numFmts: NumFmt[];
  fnOpts?: FnOpts;
}

/* ---------- XML ---------- */
export const parseXml = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml');
// gọi hàng triệu lần khi mở tệp dài: đi thẳng theo anh em, không dựng mảng trung gian
export const kids = (el: Element | null | undefined, name: string): Element[] => { const o: Element[] = []; for (let k = el?.firstElementChild ?? null; k; k = k.nextElementSibling) if (k.localName === name) o.push(k); return o; };
export const kid = (el: Element | null | undefined, name: string): Element | null => { for (let k = el?.firstElementChild ?? null; k; k = k.nextElementSibling) if (k.localName === name) return k; return null; };
export const at = (el: Element | null | undefined, name: string): string | undefined => {
  if (!el) return undefined;
  // thuộc tính có tiền tố (w:val, r:id…) – tìm theo tên cục bộ
  const l = el.attributes; for (let i = 0; i < l.length; i++) if (l[i].localName === name) return l[i].value;
  return undefined;
};
export const atn = (el: Element | null | undefined, name: string): number | undefined => { const v = at(el, name); return v === undefined || v === '' || isNaN(+v) ? undefined : +v; };
export const onOff = (el: Element | null | undefined): boolean | undefined => {
  if (!el) return undefined;
  const v = at(el, 'val');
  return v === undefined || v === '1' || v === 'true' || v === 'on';
};
export const ser = (el: Element) => new XMLSerializer().serializeToString(el);
export const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const escT = (s: string) => esc(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
export const xmlSpace = (s: string) => (/^\s|\s$|\s\s/.test(s) ? ' xml:space="preserve"' : '');
export const escHtml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

export const joinPath = (base: string, target: string) => {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/'); parts.pop();
  for (const t of target.split('/')) { if (t === '..') parts.pop(); else if (t !== '.') parts.push(t); }
  return parts.join('/');
};
export const dirOf = (p: string) => p.slice(0, p.lastIndexOf('/') + 1);
export const relsPath = (part: string) => dirOf(part) + '_rels/' + part.slice(part.lastIndexOf('/') + 1) + '.rels';
export const REL = (t: string) => `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${t}`;
export type Rel = { id: string; type: string; target: string; mode?: string };
export const readRels = (xml?: string): Rel[] => {
  if (!xml) return [];
  const d = parseXml(xml);
  return Array.from(d.getElementsByTagName('Relationship')).map((r) => ({ id: r.getAttribute('Id') ?? '', type: r.getAttribute('Type') ?? '', target: r.getAttribute('Target') ?? '', mode: r.getAttribute('TargetMode') ?? undefined }));
};
export const writeRels = (rels: Rel[]) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.map((r) => `<Relationship Id="${esc(r.id)}" Type="${esc(r.type)}" Target="${esc(r.target)}"${r.mode ? ` TargetMode="${r.mode}"` : ''}/>`).join('')}</Relationships>`;

/* ---------- đơn vị ---------- */
export const TW_PT = 20; // twips trên 1 pt
export const twToPt = (tw: number) => tw / TW_PT;
export const twToMm = (tw: number) => (tw * 25.4) / 1440;
export const mmToTw = (mm: number) => Math.round((mm * 1440) / 25.4);
export const ptToTw = (pt: number) => Math.round(pt * TW_PT);
export const pxToPt = (px: number) => (px * 72) / 96;
export const ptToPx = (pt: number) => (pt * 96) / 72;
export const emuToPx = (emu: number) => emu / 9525;
export const pxToEmu = (px: number) => Math.round(px * 9525);
/** Độ dài CSS (px/pt/cm/mm/in/em) → pt */
/** chiều cao đặt cho hàng, ô bảng (pt); hàng của tệp ghi dạng calc(số pt + bề dày đường kẻ), trình duyệt có thể đã cộng lại thành calc(số px) */
export const rowLenPt = (el: HTMLElement): number => {
  const v = el.style.height; if (!v.startsWith('calc(')) return cssLenPt(v) ?? 0;
  const pt = /([\d.]+)pt/.exec(v), px = /([\d.]+)px/.exec(v);
  return pt ? +pt[1] : px ? Math.max(0, Math.round((+px[1] - (parseFloat(el.dataset.hbw ?? '') || 0)) * 15) / 20) : 0;
};
export function cssLenPt(v: string | null | undefined, basePt = 13): number | undefined {
  if (!v) return undefined;
  const m = v.trim().match(/^(-?[\d.]+)\s*(px|pt|cm|mm|in|em|rem|%)?$/);
  if (!m) return undefined;
  const n = parseFloat(m[1]);
  switch (m[2]) {
    case 'pt': return n;
    case 'cm': return (n * 72) / 2.54;
    case 'mm': return (n * 72) / 25.4;
    case 'in': return n * 72;
    case 'em': case 'rem': return n * basePt;
    case '%': return undefined;
    default: return pxToPt(n);
  }
}
/** Màu CSS (#rgb, #rrggbb, rgb(), tên cơ bản) → RRGGBB hoa, hoặc undefined */
export function cssColorHex(v: string | null | undefined): string | undefined {
  if (!v) return undefined;
  v = v.trim().toLowerCase();
  if (v === 'transparent' || v === 'inherit' || v === 'initial' || v === 'none') return undefined;
  let m = v.match(/^#([0-9a-f]{3})$/);
  if (m) return m[1].split('').map((c) => c + c).join('').toUpperCase();
  m = v.match(/^#([0-9a-f]{6})([0-9a-f]{2})?$/);
  if (m) return m[1].toUpperCase();
  m = v.match(/^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)/);
  if (m) return [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('').toUpperCase();
  const named: Record<string, string> = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500', purple: '800080', navy: '000080', silver: 'C0C0C0', maroon: '800000', teal: '008080', olive: '808000', lime: '00FF00', aqua: '00FFFF', cyan: '00FFFF', fuchsia: 'FF00FF', magenta: 'FF00FF' };
  return named[v];
}

export const HIGHLIGHTS: Record<string, string> = {
  yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', blue: '0000FF', red: 'FF0000', darkBlue: '000080', darkCyan: '008080', darkGreen: '008000',
  darkMagenta: '800080', darkRed: '800000', darkYellow: '808000', darkGray: '808080', lightGray: 'C0C0C0', black: '000000', white: 'FFFFFF',
};
export const nearestHighlight = (hex: string): string => {
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
  let best = 'yellow', bd = 1e9;
  for (const [k, v] of Object.entries(HIGHLIGHTS)) {
    const [r2, g2, b2] = [0, 2, 4].map((i) => parseInt(v.slice(i, i + 2), 16));
    const d = (r - r2) ** 2 + (g - g2) ** 2 + (b - b2) ** 2;
    if (d < bd) { bd = d; best = k; }
  }
  return best;
};

/* ---------- kiểu đánh số ---------- */
export const NUMFMT_TO_CSS: Record<string, string> = { decimal: 'decimal', lowerLetter: 'lower-alpha', upperLetter: 'upper-alpha', lowerRoman: 'lower-roman', upperRoman: 'upper-roman', decimalZero: 'decimal-leading-zero', bullet: 'disc', none: 'none' };
export const CSS_TO_NUMFMT: Record<string, string> = { decimal: 'decimal', 'lower-alpha': 'lowerLetter', 'upper-alpha': 'upperLetter', 'lower-roman': 'lowerRoman', 'upper-roman': 'upperRoman', 'decimal-leading-zero': 'decimalZero' };

export const BORDER_VAL_TO_CSS: Record<string, string> = { single: 'solid', thick: 'solid', double: 'double', dashed: 'dashed', dashSmallGap: 'dashed', dotted: 'dotted', dotDash: 'dashed', dotDotDash: 'dashed', triple: 'double', wave: 'solid', threeDEmboss: 'ridge', threeDEngrave: 'groove', outset: 'outset', inset: 'inset', nil: 'none', none: 'none' };
export const CSS_TO_BORDER_VAL: Record<string, string> = { solid: 'single', double: 'double', dashed: 'dashed', dotted: 'dotted', ridge: 'threeDEmboss', groove: 'threeDEngrave', outset: 'outset', inset: 'inset', none: 'nil', hidden: 'nil' };

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const NS_DECL = `xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" mc:Ignorable="w14 w15"`;

/** Kích thước ảnh từ dữ liệu base64 (PNG, JPEG, GIF) → px, hoặc undefined */
export function imageSize(bytes: Uint8Array): [number, number] | undefined {
  if (bytes.length > 24 && bytes[0] === 0x89 && bytes[1] === 0x50) { const v = new DataView(bytes.buffer, bytes.byteOffset); return [v.getUint32(16), v.getUint32(20)]; }
  if (bytes.length > 10 && bytes[0] === 0x47 && bytes[1] === 0x49) return [bytes[6] | (bytes[7] << 8), bytes[8] | (bytes[9] << 8)];
  if (bytes.length > 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let i = 2;
    while (i + 9 < bytes.length) {
      if (bytes[i] !== 0xff) { i++; continue; }
      const m = bytes[i + 1];
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return [(bytes[i + 7] << 8) | bytes[i + 8], (bytes[i + 5] << 8) | bytes[i + 6]];
      i += 2 + ((bytes[i + 2] << 8) | bytes[i + 3]);
    }
  }
  return undefined;
}
export { b64ToBytes, bytesToB64 } from '../../shell/blobs';
export const MIME: Record<string, string> = { glb: 'model/gltf.binary', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', emf: 'image/x-emf', wmf: 'image/x-wmf', tif: 'image/tiff', tiff: 'image/tiff', webp: 'image/webp' };

/** Bỏ các khai báo xmlns trong đoạn XML gốc TRÙNG với khai báo ở gốc tài liệu đích (decl); giữ lại các khai báo khác
 * (vd. tiền tố riêng của LibreOffice hoặc tiền tố ns1 do XMLSerializer sinh) để XML vẫn hợp lệ. */
export function dropNs(xml: string, decl: string): string {
  const known = new Map(Array.from(decl.matchAll(/xmlns:(\w+)="([^"]*)"/g)).map((m) => [m[1], m[2]]));
  return xml.replace(/\s+xmlns:(\w+)="([^"]*)"/g, (m, p: string, u: string) => (known.get(p) === u ? '' : m));
}
