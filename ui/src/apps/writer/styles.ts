/* Kiểu (Style) như Word: kiểu dựng sẵn (Normal, Heading 1–3, Title, Caption, Quote) sửa được; kiểu người dùng tạo mới, sửa, xóa,
   dựa trên kiểu khác. Loại kiểu: đoạn văn, ký tự, liên kết. Mỗi kiểu gồm phông chữ, hiệu ứng chữ, bố cục đoạn (căn lề, thụt lề,
   thụt dòng đầu/treo, giãn cách, khoảng cách dòng, tab), viền và tô nền, đánh số/dấu đầu dòng, ngôn ngữ, phím tắt, tự động cập nhật.
   Kiểu đoạn gắn vào đoạn bằng data-ps="<id>", kiểu ký tự bằng span[data-cs="<id>"] (trùng styleId khi đọc/ghi DOCX). */
import { frameDecl, type StyleFrame } from './frame';
import { bgOf } from './shade-cut';
import { clearNumMark } from './num-mark';
import { borderOut } from './pborder';
import { lhCss, fontTouched, dropLineHeight } from './lineh';
import type { TabStop } from './textfmt';

export type StyleFont = {
  family?: string; size?: number; bold?: boolean; italic?: boolean; underline?: boolean; color?: string; spacing?: number;
  caps?: boolean; smallCaps?: boolean; strike?: boolean; shadow?: boolean; /** co cặp chữ (w:kern) */ kern?: boolean;
};
export type StyleBorder = { sides: 'box' | 'top' | 'bottom' | 'topbottom' | 'left'; style: 'solid' | 'double' | 'dashed' | 'dotted'; width: number; color: string;
  /** khoảng cách chữ – viền trên, dưới (pt, w:space); không có = 1 */ sp?: [number, number] };
/** Đánh số/dấu đầu dòng gắn với kiểu (như Format › Numbering của Word) */
export type StyleNum = { kind: 'bullet' | 'number'; sym?: string;
  /** dấu đầu dòng dùng phông Symbol (mặc định của Word): phông cao hơn Times nên dòng đầu đoạn cao thêm */ tall?: boolean; fmt?: string; before?: string; after?: string; start?: number;
  /** danh sách nhiều cấp của tệp Word dùng chung giữa nhiều kiểu: mã danh sách, cấp (0–8), mẫu số Word (%1.%2.), định dạng/bắt đầu từng cấp */
  list?: string; lvl?: number; text?: string; lv?: (NumLv | undefined)[];
  /** căn số như w:lvlJc của Word: phải = số kết thúc tại vị trí dòng đầu, giữa = số nằm giữa vị trí đó (không ghi = trái) */
  jc?: 'right' | 'center';
  /** sau số là dấu cách ('space') hay không có gì ('nothing') – w:suff của Word; không ghi = dấu tab */
  suff?: 'space' | 'nothing';
  /** số danh sách (w:numId) của kiểu trong tệp đang mở và dấu của định nghĩa lúc đọc (numKey): đánh số chưa sửa thì khi lưu vẫn trỏ đúng danh sách đó */
  nid?: string; sig?: string };
/** Dấu của một định nghĩa đánh số (không tính nid, sig) */
export function numKey(n: StyleNum): string {
  const s = JSON.stringify([n.kind, n.sym, n.fmt, n.before, n.after, n.start, n.list, n.lvl ?? 0, n.text, n.lv?.map((l) => (l ? [l.fmt, l.start, l.text, l.sym] : 0)), n.jc, ...(n.suff ? [n.suff] : [])]);
  let h = 5381; for (let i = 0; i < s.length; i++) h = (Math.imul(h, 33) ^ s.charCodeAt(i)) >>> 0;
  return s.length.toString(36) + h.toString(36);
}
/** Một cấp của đánh số theo kiểu (như một cấp của danh sách nhiều cấp trong Word): mẫu số %1.%2., ký hiệu dấu đầu dòng, thụt (cm) */
export type NumLv = { fmt: string; start: number; text?: string; sym?: string; left?: number; hang?: number };
/** Đơn vị: thụt lề cm (first < 0 = thụt treo), giãn cách pt, ls = bội số dòng theo Word (1 = một dòng), exact = khoảng cách dòng chính xác (pt).
    undefined = theo kiểu gốc; null (viền, nền, đánh số) = bỏ hẳn */
export type StylePara = {
  align?: string; left?: number; right?: number; first?: number; before?: number; after?: number; ls?: number; exact?: number; keepNext?: boolean; tabs?: TabStop[];
  border?: StyleBorder | null; shade?: string | null; num?: StyleNum | null;
  /** khung chứa đoạn (null = bỏ khung của kiểu gốc) */
  frame?: StyleFrame | null;
  /** cấp đề mục 1–9 (vào mục lục, ngăn Dẫn hướng, đánh số đề mục); 0 = văn bản thường */
  outline?: number;
};
export type StyleKind = 'para' | 'char' | 'linked';
/** mod: đã tạo/sửa trong P.Office → ghi định nghĩa vào styles.xml khi lưu DOCX (kiểu đọc từ tệp mà chưa sửa thì giữ nguyên bản gốc)
    auto: tự động cập nhật kiểu khi định dạng trực tiếp đoạn dùng kiểu; key: phím tắt (vd "Ctrl+Alt+K"); lang: vi-VN | en-US | none */
export type StyleDef = {
  id: string; name: string; type?: StyleKind; base?: string; next?: string; builtin?: boolean; font: StyleFont; para: StylePara;
  quick?: boolean; /** kiểu riêng của tệp có đoạn đang dùng (không qFormat): vẫn hiện ở bộ sưu tập Kiểu để biết đoạn đang ở kiểu nào; không ghi vào tệp */ inDoc?: boolean; mod?: boolean; /** cờ Tự động cập nhật của tệp, giữ khi lưu */ auto?: boolean; /** người dùng tự bật trong phiên này: xem autoLive */ autoOn?: boolean; key?: string; lang?: string;
  /** kiểu đọc từ tệp: định nghĩa đã gộp đủ phần thừa hưởng (base để nguyên Normal) – up = kiểu nó dựa trên trong tệp,
      own = thuộc tính ghi ngay ở kiểu; còn lại đổi theo kiểu up (inheritChange) */
  up?: string; own?: string[];
};
/** Kiểu mà kiểu s dựa trên (theo tệp nếu có) */
export const parentOf = (s: StyleDef): string | undefined => s.up ?? s.base;

export const BUILTIN: StyleDef[] = [
  { id: 'Normal', name: 'Normal', builtin: true, font: {}, para: {}, quick: true },
  { id: 'Heading1', name: 'Heading 1', builtin: true, base: 'Normal', next: 'Normal', font: {}, para: {}, quick: true },
  { id: 'Heading2', name: 'Heading 2', builtin: true, base: 'Normal', next: 'Normal', font: {}, para: {}, quick: true },
  { id: 'Heading3', name: 'Heading 3', builtin: true, base: 'Normal', next: 'Normal', font: {}, para: {}, quick: true },
  ...[4, 5, 6, 7, 8, 9].map((n): StyleDef => ({ id: 'Heading' + n, name: 'Heading ' + n, builtin: true, base: 'Normal', next: 'Normal', font: {}, para: {}, quick: false })),
  { id: 'Title', name: 'Title', builtin: true, base: 'Normal', next: 'Normal', font: {}, para: {}, quick: true },
  { id: 'Caption', name: 'Caption', builtin: true, base: 'Normal', next: 'Normal', font: {}, para: {}, quick: false },
  { id: 'Quote', name: 'Quote', builtin: true, base: 'Normal', next: 'Normal', font: {}, para: {}, quick: false },
];
const TAG: Record<string, string> = { Normal: 'p', Heading1: 'h1', Heading2: 'h2', Heading3: 'h3', Title: 'title', Caption: 'caption', Quote: 'blockquote' };
// Heading 4–9: đoạn p có cấp dàn ý (data-outline) – cùng cách bộ đọc DOCX biểu diễn
for (let n = 4; n <= 9; n++) TAG['Heading' + n] = 'outline';
const SEL: Record<string, string> = {
  Normal: 'p:not([data-ps]):not(.caption)', Heading1: 'h1:not(.title):not([data-ps])', Heading2: 'h2:not([data-ps])', Heading3: 'h3:not([data-ps])',
  Title: 'h1.title:not([data-ps])', Caption: 'p.caption:not([data-ps])', Quote: 'blockquote:not([data-ps])',
};
for (let n = 4; n <= 9; n++) SEL['Heading' + n] = `p[data-outline="${n}"]:not([data-ps]):not([data-olp])`;
/** Cấp đề mục của kiểu dựng sẵn Heading N */
export const headingLevel = (id: string): number | undefined => { const m = /^Heading([1-9])$/.exec(id); return m ? +m[1] : undefined; };
/** Hình dạng mặc định của kiểu dựng sẵn (xem trước trong hộp thoại) */
export const BASE_LOOK: Record<string, StyleFont & { align?: string }> = {
  Heading1: { size: 15, bold: true }, Heading2: { size: 13.5, bold: true }, Heading3: { size: 13, bold: true, italic: true },
  Title: { size: 22, bold: true }, Caption: { size: 11, italic: true }, Quote: { italic: true },
  Heading4: { size: 13, bold: true, italic: true }, Heading5: { size: 13, bold: true }, Heading6: { size: 13, italic: true },
  Heading7: { italic: true }, Heading8: { italic: true }, Heading9: { italic: true },
};
export const isBuiltinId = (id: string) => !!TAG[id];
export const kindOf = (s: StyleDef | undefined): StyleKind => s?.type ?? 'para';

/** Danh sách đầy đủ: kiểu dựng sẵn (có thể đã sửa) + kiểu người dùng */
export function allStyles(user: StyleDef[]): StyleDef[] {
  const byId = new Map(user.map((s) => [s.id, s]));
  return [...BUILTIN.map((b) => ({ ...b, ...(byId.get(b.id) ?? {}), builtin: true, type: 'para' as const })), ...user.filter((s) => !TAG[s.id])];
}
/** Gốc dựng sẵn của kiểu đoạn (theo chuỗi Dựa trên) */
export function rootOf(id: string, all: StyleDef[]): string {
  const seen = new Set<string>();
  for (let s = all.find((x) => x.id === id); s && !seen.has(s.id); s = all.find((x) => x.id === s!.base)) { seen.add(s.id); if (TAG[s.id]) return s.id; }
  return 'Normal';
}
/** Thẻ đoạn gốc của kiểu (theo chuỗi Dựa trên) */
export const tagOf = (id: string, all: StyleDef[]): string => TAG[rootOf(id, all)] ?? 'p';
/** Gộp bỏ qua giá trị undefined (undefined = theo kiểu gốc) */
export const mergeDef = <T extends object>(a: T, b: T): T => { const o = { ...a } as Record<string, unknown>; for (const [k, v] of Object.entries(b)) if (v !== undefined) o[k] = v; return o as T; };
/** Định dạng thực của kiểu người dùng: gộp theo chuỗi Dựa trên (phần dựng sẵn do thẻ đoạn mang) */
export function effective(id: string, all: StyleDef[]): StyleDef | undefined {
  const own = all.find((x) => x.id === id);
  if (!own) return undefined;
  const chain: StyleDef[] = [];
  const seen = new Set<string>();
  for (let s: StyleDef | undefined = own; s && !seen.has(s.id); s = all.find((x) => x.id === s!.base)) { seen.add(s.id); chain.unshift(s); if (s.builtin && s !== own) break; }
  return chain.reduce<StyleDef>((a, s) => ({ ...own, font: mergeDef(a.font, s.font), para: mergeDef(a.para, s.para), lang: s.lang ?? a.lang }), { ...own, font: {}, para: {}, lang: undefined });
}
const q = (s: string) => '"' + s.replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/\n/g, ' ') + '"';
const cssId = (s: string) => s.replace(/[^A-Za-z0-9_-]/g, '_');
export const fontDecl = (f: StyleFont): string[] => {
  const d: string[] = [];
  if (f.family) d.push(`font-family:"${f.family.replace(/"/g, '')}"`);
  if (f.size) d.push(`font-size:${f.size}pt`);
  if (f.bold !== undefined) d.push(`font-weight:${f.bold ? 700 : 400}`);
  if (f.italic !== undefined) d.push(`font-style:${f.italic ? 'italic' : 'normal'}`);
  if (f.underline !== undefined || f.strike !== undefined) d.push(`text-decoration-line:${[f.underline && 'underline', f.strike && 'line-through'].filter(Boolean).join(' ') || 'none'}`);
  if (f.color) d.push(`color:${f.color}`);
  if (f.caps !== undefined) d.push(`text-transform:${f.caps ? 'uppercase' : 'none'}`);
  if (f.smallCaps !== undefined) d.push(`font-variant-caps:${f.smallCaps ? 'small-caps' : 'normal'}`);
  if (f.shadow !== undefined) d.push(`text-shadow:${f.shadow ? '1px 1px 2px rgba(0,0,0,.35)' : 'none'}`);
  if (f.spacing) d.push(`letter-spacing:${f.spacing}pt`);
  if (f.kern !== undefined) d.push(`font-kerning:${f.kern ? 'normal' : 'none'}`);
  return d;
};
export const paraDecl = (p: StylePara): string[] => {
  const d: string[] = [];
  if (p.align) d.push(`text-align:${p.align}`);
  if (p.left !== undefined) d.push(`margin-left:${p.left}cm`);
  if (p.right !== undefined) d.push(`margin-right:${p.right}cm`);
  // Thụt lề như Word: lề trái = vị trí chữ (các dòng sau), thụt treo đẩy dòng đầu (và dấu đầu dòng) ra trái lề đó
  const box = p.border && (p.border.sides === 'box' || p.border.sides === 'left');
  if (p.first !== undefined) d.push(`text-indent:${p.first}cm`);
  if (p.border !== undefined) d.push(`padding-left:${box ? '4pt' : '0'}`);
  if (p.before !== undefined) d.push(`margin-top:${p.before}pt`);
  if (p.after !== undefined) d.push(`margin-bottom:${p.after}pt`);
  if (p.exact) d.push(`line-height:${p.exact}pt`); else if (p.ls) d.push(`line-height:${lhCss(p.ls)}`);
  if (p.border === null) d.push('border:0 none');
  else if (p.border) {
    const b = p.border, v = `${b.width}pt ${b.style} ${b.color}`;
    const sides = b.sides === 'box' ? ['top', 'right', 'bottom', 'left'] : b.sides === 'topbottom' ? ['top', 'bottom'] : [b.sides];
    for (const s of sides) d.push(`border-${s}:${v}`);
    if (sides.includes('top')) d.push(`padding-top:${b.sp?.[0] ?? 1}pt`);
    if (sides.includes('bottom')) d.push(`padding-bottom:${b.sp?.[1] ?? 1}pt`);
    if (sides.includes('right')) d.push('padding-right:4pt');
  }
  if (p.shade === null) d.push('background-color:transparent'); else if (p.shade) d.push(`background-color:${p.shade}`);
  if (p.frame) d.push(...frameDecl(p.frame, p, !!box));
  return d;
};
const LV_FMT = ['decimal', 'lower-alpha', 'lower-roman'];
const LV_SYM = ['◦', '▪', '•'];
const rd = (v: number) => Math.round(v * 100) / 100;
/** Đủ 9 cấp của đánh số theo kiểu – cấp chưa định nghĩa lấy mặc định như Word (1. → a. → i. …, • → ◦ → ▪, mỗi cấp lùi 0,63 cm).
    Cấp của chính kiểu (lvl) luôn theo thụt lề của kiểu. */
export type FullLv = { fmt: string; start: number; text: string; left: number; hang: number; sym?: string };
export function numLevels(n: StyleNum, p: StylePara): FullLv[] {
  const base = n.lvl ?? 0;
  const left0 = p.left ?? 0.63, hang0 = p.first !== undefined ? Math.max(0, -p.first) : 0.63;
  return Array.from({ length: 9 }, (_, k) => {
    const o = n.lv?.[k], d = k - base, ad = Math.abs(d);
    const left = k === base ? left0 : o?.left ?? Math.max(0, rd(left0 + d * 0.63));
    const hang = k === base ? hang0 : o?.hang ?? hang0;
    if (n.kind === 'bullet') return { fmt: 'bullet', start: 1, text: '', sym: k === base ? n.sym || '•' : o?.sym ?? LV_SYM[(ad - 1) % 3], left, hang };
    if (k === base) return { fmt: n.fmt || 'decimal', start: n.start ?? o?.start ?? 1, text: n.text ?? `${(n.before ?? '').replace(/%/g, '')}%${k + 1}${(n.after ?? '.').replace(/%/g, '')}`, left, hang };
    if (o?.fmt === 'bullet') return { fmt: 'bullet', start: 1, text: '', sym: o.sym || '•', left, hang };
    return { fmt: o?.fmt ?? LV_FMT[ad % 3], start: o?.start ?? 1, text: o?.text ?? `%${k + 1}.`, left, hang };
  });
}
/** Kiểu đánh số/dấu đầu dòng (kiểu tự tạo, không phải mục danh sách) của một đoạn – null nếu đoạn không đánh số theo kiểu */
export function styleNumOf(el: HTMLElement, all: StyleDef[]): { n: StyleNum; levels: FullLv[]; base: number; lvl: number } | null {
  if (el.tagName === 'LI' || !el.dataset.ps || el.hasAttribute('data-nonum') || el.closest('.toc')) return null;
  const s = all.find((x) => x.id === el.dataset.ps);
  if (!s || s.builtin) return null;
  const e = effective(s.id, all);
  const n = e?.para.num;
  if (!n) return null;
  const base = n.lvl ?? 0, v = el.dataset.nlvl !== undefined ? parseInt(el.dataset.nlvl, 10) : NaN;
  return { n, levels: numLevels(n, e!.para), base, lvl: v >= 0 && v <= 8 ? v : base };
}
/** Tăng/Giảm cấp của đoạn đánh số theo kiểu (như Tăng/Giảm thụt lề trên đoạn danh sách của Word); bỏ thụt lề tại đoạn để theo cấp mới */
export function setStyleNumLevel(el: HTMLElement, all: StyleDef[], to: number): boolean {
  const i = styleNumOf(el, all);
  if (!i) return false;
  const v = Math.max(0, Math.min(8, to));
  if (v === i.lvl) return false;
  if (v === i.base) delete el.dataset.nlvl; else el.dataset.nlvl = String(v);
  for (const k of ['margin-left', 'text-indent', '--hang', '--hgap', 'padding-left']) el.style.removeProperty(k);
  if (!el.getAttribute('style')) el.removeAttribute('style');
  return true;
}
/** Nội dung ::before của đánh số/dấu đầu dòng theo kiểu */
export function numContent(n: StyleNum, counter: string): string {
  if (n.kind === 'bullet') return q(n.sym || '•');
  return [n.before ? q(n.before) : '', `counter(${counter},${n.fmt || 'decimal'})`, q(n.after ?? '.')].filter(Boolean).join(' ');
}
/** Chữ mẫu của đánh số (xem trước) */
export function numSample(n: StyleNum, i = 1): string {
  if (n.kind === 'bullet') return n.sym || '•';
  const f = n.fmt || 'decimal';
  const k = (n.start ?? 1) + i - 1;
  const roman = (x: number) => { let r = ''; for (const [v, t] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as [number, string][]) while (x >= v) { r += t; x -= v; } return r; };
  const alpha = (x: number) => { let r = ''; while (x > 0) { x--; r = String.fromCharCode(97 + (x % 26)) + r; x = Math.floor(x / 26); } return r; };
  const v = f === 'upper-roman' ? roman(k) : f === 'lower-roman' ? roman(k).toLowerCase() : f === 'upper-alpha' ? alpha(k).toUpperCase() : f === 'lower-alpha' ? alpha(k) : f === 'decimal-leading-zero' ? String(k).padStart(2, '0') : String(k);
  return (n.before ?? '') + v + (n.after ?? '.');
}
/** Dấu đầu dòng/số mẫu của kiểu (kể cả kế thừa từ kiểu gốc) để vẽ trước tên kiểu trong bộ Kiểu và ngăn Kiểu */
export function styleMarker(id: string, all: StyleDef[]): string {
  const n = effective(id, all)?.para.num;
  return n ? numSample(n) : '';
}
const R = ':root .ed.ed';
/** Các kiểu đoạn có khung: bộ chọn phần tử và khung */
export function frameStyles(user: StyleDef[]): { sel: string; f: StyleFrame }[] {
  if (!user.some((s) => s.para.frame)) return [];
  const all = allStyles(user);
  return all.flatMap((s) => { const f = kindOf(s) === 'char' ? null : effective(s.id, all)?.para.frame; return f ? [{ sel: s.builtin ? SEL[s.id] : `[data-ps="${s.id.replace(/["\\]/g, '')}"]`, f }] : []; });
}
/** CSS của các kiểu: kiểu dựng sẵn đã sửa theo thẻ; kiểu đoạn người dùng theo data-ps; kiểu ký tự theo data-cs */
export function styleCss(user: StyleDef[]): string {
  const all = allStyles(user);
  const out: string[] = [];
  const counters: string[] = [];
  /** sau số là dấu cách hoặc không gì (w:suff): khoảng này không đổi theo thụt treo riêng của đoạn (--hgap).
      ô số/dấu đầu đoạn: căn trái – ô rộng bằng thụt treo; căn phải/giữa – ô rộng 0, số tràn sang trái (hoặc hai bên), sau ô cách một thụt treo */
  const numBox = (hang: string, jc?: string, suff?: 'space' | 'nothing') => (jc
    ? `display:inline-flex;justify-content:${jc === 'right' ? 'flex-end' : 'center'};width:0;min-width:0;white-space:pre;margin-right:var(--hang,${hang === '0px' ? '.4em' : hang});text-indent:0`
    : suff ? `display:inline-block;margin-right:${suff === 'space' ? 'calc(.25em + .41pt)' : '0px'};text-indent:0`
    : `display:inline-block;min-width:var(--hnt,var(--hang,${hang}));margin-right:var(--hnp,var(--hgap,${hang === '0px' ? '.4em' : '0px'}));text-indent:0`);
  const numRule = (sel: string, id: string, p: StylePara, own = false) => {
    if (!p.num) return;
    if (own) { // kiểu tự tạo: các cấp con của đoạn (data-nlvl) – thụt lề và dấu/số riêng từng cấp
      const lv = numLevels(p.num, p), base = p.num.lvl ?? 0;
      lv.forEach((l, k) => {
        if (k === base) return;
        const s2 = `${R} ${sel}[data-nlvl="${k}"]`;
        out.push(`${s2}{margin-left:${l.left}cm;text-indent:${-l.hang}cm}`);
        out.push(`${s2}:not(li,[data-nonum])::before{min-width:var(--hnt,var(--hang,${l.hang}cm));margin-right:var(--hnp,var(--hgap,${l.hang ? '0px' : '.4em'}))${p.num!.kind === 'bullet' ? `;content:${q(l.sym || '•')}` : ''}}`);
      });
    }
    if (p.num.kind === 'number' && (p.num.list !== undefined || own)) { // số tính sẵn theo cả danh sách nhiều cấp (stampStyleNums)
      const hang = p.first !== undefined && p.first < 0 ? `${-p.first}cm` : '0px';
      // data-snx: đoạn tự đặt danh sách khác danh sách của kiểu → căn số, khoảng sau số theo danh sách đó (styles.css), không theo kiểu (góp ý 26/12)
      out.push(`${R} ${sel}:not(li,[data-nonum],[data-snx])[data-sn]::before{content:attr(data-sn);${numBox(hang, p.num.jc, p.num.suff)}}`);
      return;
    }
    const c = 'ps-' + cssId(id);
    counters.push(`${c} ${(p.num.start ?? 1) - 1}`);
    // dấu/số rộng bằng khoảng thụt treo → chữ bắt đầu đúng ở lề trái (vị trí chữ); đoạn chỉnh riêng vị trí dấu/chữ đặt --hang
    const hang = p.first !== undefined && p.first < 0 ? `${-p.first}cm` : '0px';
    out.push(`${R} ${sel}:not(li,[data-nonum]){counter-increment:${c}}`, `${R} ${sel}:not(li,[data-nonum])::before{content:${numContent(p.num, c)};${numBox(hang, p.num.jc, p.num.suff)}}`);
    if (p.num.tall) out.push(`${R} ${sel}:not(li,[data-nonum],[data-nlvl]){padding-top:${(0.0675 * (effective(id, all)?.para.ls ?? 1.1)).toFixed(4)}em}`);
  };
  for (const s of all) {
    if (s.builtin) {
      const own = user.find((x) => x.id === s.id);
      if (!own) continue;
      if (s.id === 'Normal') {
        // Normal: phông áp cho cả vùng soạn thảo (các kiểu khác thừa hưởng), bố cục đoạn cho đoạn thường
        const fd = fontDecl(own.font); if (fd.length) out.push(`${R}{${fd.join(';')}}`);
        const pd = paraDecl(own.para); if (pd.length) out.push(`${R} ${SEL.Normal}{${pd.join(';')}}`);
      } else { const d = [...fontDecl(own.font), ...paraDecl(own.para)]; if (d.length) out.push(`${R} ${SEL[s.id]}{${d.join(';')}}`); }
      numRule(SEL[s.id], s.id, own.para);
      continue;
    }
    const e = effective(s.id, all);
    if (!e) continue;
    const sid = s.id.replace(/["\\]/g, '');
    const fd = fontDecl(e.font);
    // kiểu ký tự và kiểu liên kết (bôi đen một phần đoạn) gắn vào chữ bằng data-cs
    if (kindOf(e) !== 'para' && fd.length) out.push(`${R} [data-cs="${sid}"]{${fd.join(';')}}`);
    if (kindOf(e) === 'char') continue;
    const d = [...fontDecl(e.font), ...paraDecl(e.para)];
    if (d.length) out.push(`${R} [data-ps="${sid}"]{${d.join(';')}}`);
    numRule(`[data-ps="${sid}"]`, s.id, e.para, true);
  }
  // các đoạn liền nhau cùng kiểu có khung là một khung: xếp chồng, đoạn sau không lùi xuống lần nữa
  for (const { sel, f } of frameStyles(user)) out.push(`${R} ${sel}+${sel}{${f.wrap ? 'clear:both;' : ''}margin-top:0;min-height:0}`);
  if (counters.length) out.unshift(`body,.po-print-doc{counter-reset:${counters.join(' ')}}`);
  return out.join('\n');
}
/** Số của các kiểu dùng chung một danh sách nhiều cấp của Word (vd. *H1 → 1., *H2 → 1.1., *H3 → 1.1.1.): đếm theo thứ tự trong
    tài liệu như Word – cấp trên mới bắt đầu lại các cấp dưới; ghi vào data-sn để trang, Dẫn hướng, mục lục cùng một số. */
const snCache = new WeakMap<StyleDef[], Map<string, { list: string; base: number; levels: FullLv[] }>>();
export function stampStyleNums(root: HTMLElement, all: StyleDef[]) {
  let nums = snCache.get(all);
  if (!nums) {
    nums = new Map();
    // kiểu tự tạo có đánh số: kiểu nối danh sách của tệp Word dùng chung bộ đếm danh sách đó; kiểu P.Office tự có danh sách riêng
    for (const s of all) {
      // kiểu dựng sẵn: chỉ đề mục của tệp Word đánh số theo danh sách gắn trong kiểu (list)
      if (s.builtin && !(/^Heading\d$/.test(s.id) && s.para.num?.list !== undefined)) continue;
      const e = effective(s.id, all), n = e?.para.num;
      if (n?.kind === 'number') nums.set(s.id, { list: n.list ?? 'ps:' + s.id, base: n.lvl ?? 0, levels: numLevels(n, e!.para) });
    }
    snCache.set(all, nums);
  }
  // data-snx: số của danh sách riêng mà đề mục tự đặt (numPr tại đoạn) – tính khi mở tệp, giữ nguyên; đoạn tách ra bằng Enter mang
  // theo thuộc tính của đoạn gốc → bỏ ở đoạn sau để không hiện hai số giống nhau
  const sx = new Set<string>();
  root.querySelectorAll<HTMLElement>('[data-snx]').forEach((el) => {
    const k = `${el.dataset.pnum}|${el.dataset.pilvl}|${el.dataset.sn}`;
    if (!sx.has(k)) { sx.add(k); return; }
    for (const a of ['snx', 'sn', 'pnum', 'pilvl']) delete el.dataset[a];
  });
  if (!nums.size) { root.querySelectorAll<HTMLElement>('[data-sn]:not([data-snx])').forEach((e) => { delete e.dataset.sn; }); return; }
  const cnt = new Map<string, number[]>();
  // Đánh số lại từ đầu (data-nstart) giữa danh sách theo kiểu: các đoạn từ đó trở đi cùng danh sách mang nhóm data-nrg
  // (khi lưu DOCX: một w:num mới cùng abstractNum, startOverride – như Word)
  const grp = new Map<string, number>(); let gid = 0;
  root.querySelectorAll<HTMLElement>('[data-ps], h1:not(.title), h2, h3, p[data-outline]').forEach((el) => {
    if (el.dataset.snx !== undefined) return;
    const n = el.tagName === 'LI' || el.hasAttribute('data-nonum') || el.closest('.toc') ? undefined : nums!.get(styleOfEl(el));
    if (!n) { if (el.dataset.sn !== undefined) delete el.dataset.sn; if (el.dataset.nrg !== undefined) { delete el.dataset.nrg; delete el.dataset.nlv; } return; }
    const lv = n.levels;
    const v = el.dataset.nlvl !== undefined ? parseInt(el.dataset.nlvl, 10) : NaN, L = v >= 0 && v <= 8 ? v : n.base;
    let c = cnt.get(n.list); if (!c) { c = lv.map((x) => x.start - 1); cnt.set(n.list, c); }
    const rs = el.dataset.nstart !== undefined ? parseInt(el.dataset.nstart, 10) : NaN;
    if (rs >= 0) { c[L] = rs - 1; grp.set(n.list, ++gid); }
    const g = grp.get(n.list);
    if (g) { if (el.dataset.nrg !== String(g)) el.dataset.nrg = String(g); if (el.dataset.nlv !== String(L)) el.dataset.nlv = String(L); }
    else if (el.dataset.nrg !== undefined) { delete el.dataset.nrg; delete el.dataset.nlv; }
    c[L]++; for (let i = L + 1; i < c.length; i++) c[i] = lv[i].start - 1;
    // cấp trên chưa có đoạn nào (vd. đoạn đầu đã ở cấp 2) → số cấp trên là số bắt đầu của cấp đó, như Word
    const label = lv[L].fmt === 'bullet' ? lv[L].sym ?? '•' : lv[L].text.replace(/%(\d)/g, (_, d: string) => { const k = +d - 1; return numSample({ kind: 'number', fmt: lv[k]?.fmt, before: '', after: '', start: Math.max(c![k] ?? 0, k < L ? lv[k].start : 0) }, 1); });
    if (el.dataset.sn !== label) el.dataset.sn = label;
  });
}
const CM_PX = 96 / 2.54;
const cssPx = (v: string) => { const n = parseFloat(v); return isNaN(n) ? null : /pt$/.test(v) ? n / 0.75 : /cm$/.test(v) ? n * CM_PX : /px$/.test(v) || n === 0 ? n : null; };
const snTabSig = new WeakMap<HTMLElement, string>();
let snTabAll: StyleDef[] | null = null, snTabRun = 0;
const snTabKey = (el: HTMLElement) => { const st = el.style; return [snTabRun, document.fonts?.status, el.dataset.sn, el.dataset.ps, el.dataset.nlvl, el.dataset.tabs, el.dataset.nj, st.marginLeft, st.textIndent, st.fontSize, st.getPropertyValue('--nmz'), st.getPropertyValue('--nmb'), st.getPropertyValue('--hang'), st.getPropertyValue('--hgap'), st.getPropertyValue('--hnt')].join('|'); };
/** Số theo kiểu (data-sn) có dấu tab theo sau: chữ bắt đầu ở điểm dừng kế tiếp sau số – điểm dừng của đoạn, vị trí thụt treo, hết thì
    theo bước tab mặc định (Word dàn dòng từ lề trái rồi mới căn giữa/phải cả dòng, nên bề rộng này không đổi theo căn lề).
    --hnt = khoảng từ đầu số tới chữ, --hnp = 0; chỉ ghi khi khác bề rộng CSS mặc định của ô số */
export function stampSnTabs(ed: HTMLElement, all: StyleDef[]) {
  if (snTabAll !== all) { snTabAll = all; snTabRun++; } // kiểu vừa đổi: tính lại mọi đoạn
  let dt = 0, cv: CanvasRenderingContext2D | null = null;
  const set = (el: HTMLElement, v: string) => { if (el.style.getPropertyValue('--hnt') === v) return; if (v) { el.style.setProperty('--hnt', v); el.style.setProperty('--hnp', '0px'); } else { el.style.removeProperty('--hnt'); el.style.removeProperty('--hnp'); } };
  const jobs: [HTMLElement, string][] = [];
  ed.querySelectorAll<HTMLElement>('[data-sn]:not(li):not([data-nonum])').forEach((el) => {
    if (snTabSig.get(el) === snTabKey(el)) return;
    const st = el.style;
    const e = effective(styleOfEl(el), all), n = e?.para.num, snx = el.dataset.snx !== undefined;
    // số căn phải/giữa, sau số là dấu cách hoặc không có gì: không có dấu tab
    if (el.dataset.nj || (snx ? !st.getPropertyValue('--hang') && !!st.getPropertyValue('--hgap') : !n || !!n.jc || !!n.suff)) { jobs.push([el, '']); return; }
    cv ??= document.createElement('canvas').getContext('2d'); if (!cv) return;
    dt ||= parseFloat(getComputedStyle(ed).getPropertyValue('--dtab')) || 48;
    const cs = getComputedStyle(el), bf = getComputedStyle(el, '::before'), F = parseFloat(cs.textIndent) || 0;
    const lvl = el.dataset.nlvl !== undefined && n && e ? numLevels(n, e.para)[+el.dataset.nlvl] : undefined;
    // lề trái theo định dạng (lề đang tính có thể gồm phần dời của trang ngang)
    const L = cssPx(st.marginLeft) ?? (lvl ? lvl.left * CM_PX : (e?.para.left ?? 0) * CM_PX), x0 = L + F;
    cv.font = `${bf.fontStyle} ${bf.fontWeight} ${bf.fontSize} ${bf.fontFamily}`;
    if ('fontKerning' in cv) cv.fontKerning = (bf.fontKerning || 'none') as CanvasFontKerning; // canvas mặc định co cặp chữ ("11", "V."): số đo hụt thì chọn nhầm điểm dừng tab, chữ dính vào số
    const w = cv.measureText(el.dataset.sn!).width, end = x0 + w;
    let stops: number[] = [];
    try { stops = (JSON.parse(el.dataset.tabs ?? '[]') as { pos: number }[]).map((t) => t.pos * CM_PX).filter((x) => x > end + 0.01); } catch { /* bỏ qua */ }
    if (F < 0 && L > end + 0.01) stops.push(L);
    const T = (stops.length ? Math.min(...stops) : (Math.floor(end / dt + 1e-6) + 1) * dt) - x0;
    const hang = cssPx(st.getPropertyValue('--hang')) ?? Math.max(0, -F), hg = st.getPropertyValue('--hgap');
    const now = Math.max(w, hang) + (hg ? (/em$/.test(hg) ? parseFloat(hg) * parseFloat(bf.fontSize) : cssPx(hg) ?? 0) : hang ? 0 : 0.4 * parseFloat(bf.fontSize));
    jobs.push([el, Math.abs(T - now) > 0.3 ? T.toFixed(2) + 'px' : '']);
  });
  for (const [el, v] of jobs) { set(el, v); snTabSig.set(el, snTabKey(el)); }
}
/** Đoạn đánh số theo kiểu (data-sn): số bắt đầu của cấp đó (để Đánh số lại từ đầu) – null nếu không phải */
export function styleNumStart(el: HTMLElement, all: StyleDef[]): number | null {
  if (el.dataset.sn === undefined) return null;
  const i = styleNumOf(el, all);
  if (!i || i.n.kind !== 'number') return null;
  return i.levels[i.lvl].start;
}
/** Kiểu đoạn của một khối đoạn */
export function styleOfEl(b: HTMLElement | null): string {
  if (!b) return 'Normal';
  if (b.dataset.ps) return b.dataset.ps;
  const t = b.tagName;
  if (t === 'P' && b.dataset.outline && +b.dataset.outline >= 4 && !b.dataset.olp) return 'Heading' + Math.min(9, +b.dataset.outline);
  if (t === 'H1') return b.classList.contains('title') ? 'Title' : 'Heading1';
  if (t === 'H2') return 'Heading2';
  if (t === 'H3') return 'Heading3';
  if (t === 'BLOCKQUOTE') return 'Quote';
  if (b.classList.contains('caption')) return 'Caption';
  return 'Normal';
}
const PARA_INLINE = ['text-align', 'margin-left', 'margin-right', 'text-indent', 'padding-left', '--hang', '--hgap', 'margin-top', 'margin-bottom', 'line-height'];
const FONT_INLINE = ['font-family', 'font-size', 'font-weight', 'font-style', 'color', 'text-transform', 'letter-spacing', 'text-decoration-line', 'font-variant-caps', 'text-shadow'];
/** Bỏ định dạng đoạn trực tiếp (như Word khi áp kiểu) để kiểu hiện đúng */
export function clearDirect(el: HTMLElement, font = false) {
  for (const k of PARA_INLINE) el.style.removeProperty(k);
  if (font) for (const k of FONT_INLINE) el.style.removeProperty(k);
  if (!el.getAttribute('style')) el.removeAttribute('style');
}
/** Áp kiểu đoạn cho các khối đoạn; trả về các khối sau khi áp (khối có thể được thay thẻ) */
export function applyStyle(blocks: HTMLElement[], id: string, all: StyleDef[]): HTMLElement[] {
  const tag = tagOf(id, all);
  const e = effective(id, all);
  const want = tag === 'title' || tag === 'h1' ? 'H1' : tag === 'caption' || tag === 'outline' ? 'P' : tag.toUpperCase();
  // cấp đề mục: Heading N dựng sẵn theo số; kiểu tự tạo theo thuộc tính "Cấp đề mục" (gộp theo Dựa trên)
  const hl = headingLevel(id);
  const outline = hl && hl >= 4 ? hl : hl ? 0 : e?.para.outline ?? (tag === 'outline' ? headingLevel(rootOf(id, all)) : 0) ?? 0;
  return blocks.map((b) => {
    let el = b;
    if (b.tagName !== 'LI' && b.tagName !== want) {
      el = document.createElement(want.toLowerCase());
      for (const a of Array.from(b.attributes)) el.setAttribute(a.name, a.value);
      while (b.firstChild) el.appendChild(b.firstChild);
      b.replaceWith(el);
    }
    if (el.tagName !== 'LI') { el.classList.toggle('title', tag === 'title'); el.classList.toggle('caption', tag === 'caption'); if (!el.className) el.removeAttribute('class'); }
    if (TAG[id]) el.removeAttribute('data-ps'); else el.setAttribute('data-ps', id);
    if (el.tagName !== 'LI') { delete el.dataset.olp; if (outline && (el.tagName === 'P' || el.tagName === 'BLOCKQUOTE')) el.dataset.outline = String(outline); else delete el.dataset.outline; }
    clearDirect(el, true); clearNumMark(el);
    for (const k of ['border-top', 'border-right', 'border-bottom', 'border-left', 'background-color', 'padding-top', 'padding-bottom', 'padding-right']) if (e?.para.border !== undefined || (k === 'background-color' && e?.para.shade !== undefined)) el.style.removeProperty(k);
    if (!el.getAttribute('style')) el.removeAttribute('style');
    const tabs = e?.para.tabs;
    if (tabs?.length) el.dataset.tabs = JSON.stringify(tabs); else if (!TAG[id] || e?.para.tabs) delete el.dataset.tabs;
    if (e?.para.keepNext !== undefined) { if (e.para.keepNext) el.dataset.keep = '1'; else delete el.dataset.keep; }
    // ngôn ngữ / không soát chính tả
    if (e?.lang === 'none') { el.removeAttribute('lang'); el.spellcheck = false; }
    else { el.removeAttribute('spellcheck'); if (e?.lang) el.lang = e.lang; else el.removeAttribute('lang'); }
    return el;
  });
}
/** Áp kiểu ký tự cho các span đã bọc vùng chọn (Writer bọc bằng execCommand rồi gọi hàm này) */
export function markCharStyle(spans: HTMLElement[], id: string | null) {
  for (const el of spans) {
    el.querySelectorAll<HTMLElement>('[data-cs]').forEach((x) => { x.removeAttribute('data-cs'); unwrapBare(x); });
    if (id) el.dataset.cs = id; else el.removeAttribute('data-cs');
    unwrapBare(el);
  }
}
/** Gỡ span không còn thuộc tính nào */
export function unwrapBare(el: HTMLElement) {
  if (el.tagName !== 'SPAN' || el.attributes.length || !el.parentNode) return;
  while (el.firstChild) el.parentNode.insertBefore(el.firstChild, el);
  el.remove();
}
/** Các khối đang dùng một kiểu đoạn (hoặc các đoạn chữ dùng kiểu ký tự) trong vùng soạn thảo */
export function blocksWithStyle(root: ParentNode, id: string, kind: StyleKind = 'para', idx?: StyleIndex): HTMLElement[] {
  const spans = kind === 'para' ? [] : Array.from(root.querySelectorAll<HTMLElement>(`[data-cs="${id.replace(/["\\]/g, '')}"]`));
  if (kind === 'char') return spans;
  if (idx) {
    let m = idx.get(root);
    if (!m) { idx.set(root, (m = new Map())); for (const b of root.querySelectorAll<HTMLElement>(STYLED)) { const k = styleOfEl(b), l = m.get(k); if (l) l.push(b); else m.set(k, [b]); } }
    return [...(m.get(id) ?? []).filter((b) => !b.closest('.toc, .toc-row, .brk')), ...spans];
  }
  return [...Array.from(root.querySelectorAll<HTMLElement>(STYLED)).filter((b) => styleOfEl(b) === id && !b.closest('.toc, .toc-row, .brk')), ...spans];
}
/** đoạn theo kiểu, quét tài liệu một lần dùng cho cả loạt kiểu đổi cùng lúc (đổi Chủ đề: hàng chục kiểu × hàng nghìn đoạn) */
export type StyleIndex = Map<ParentNode, Map<string, HTMLElement[]>>;
const STYLED = 'p, h1, h2, h3, li, blockquote';
/** Mã kiểu mới từ tên (bỏ dấu, không trùng) – dùng làm data-ps và styleId trong DOCX */
export function makeStyleId(name: string, all: StyleDef[]): string {
  const base = name.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').replace(/[^A-Za-z0-9]+/g, '') || 'Kieu';
  let id = base, n = 1;
  while (all.some((x) => x.id.toLowerCase() === id.toLowerCase()) || TAG[id]) id = base + ++n;
  return id;
}
/** Tên chưa dùng: "Kiểu 1", "Kiểu 2"… */
export function freshName(all: StyleDef[], prefix = 'Kiểu'): string {
  let n = 1;
  while (all.some((x) => x.name.toLowerCase() === `${prefix} ${n}`.toLowerCase())) n++;
  return `${prefix} ${n}`;
}
const px2cm = (v: string) => Math.round((parseFloat(v) / 96) * 2.54 * 100) / 100;
const px2pt = (v: string) => Math.round(parseFloat(v) * 0.75 * 10) / 10;
const rgbHex = (c: string) => { const m = c.match(/\d+(\.\d+)?/g); return m ? '#' + m.slice(0, 3).map((x) => Math.round(+x).toString(16).padStart(2, '0')).join('') : undefined; };
/** Định dạng đoạn trực tiếp (style của thẻ đoạn) → thuộc tính kiểu */
export function directPara(b: HTMLElement): StylePara {
  const cs = getComputedStyle(b), st = b.style;
  const para: StylePara = {};
  if (st.textAlign) para.align = cs.textAlign === 'start' ? 'left' : cs.textAlign;
  if (st.marginLeft) para.left = px2cm(parseFloat(cs.marginLeft) + borderOut(b, 'left') + 'px');
  if (st.marginRight) para.right = px2cm(parseFloat(cs.marginRight) + borderOut(b, 'right') + 'px');
  if (st.textIndent) para.first = px2cm(cs.textIndent);
  if (st.marginTop) para.before = px2pt(cs.marginTop);
  if (st.marginBottom) para.after = px2pt(cs.marginBottom);
  if (st.lineHeight) { const m = st.lineHeight.match(/\*\s*([\d.]+)\)/); if (m) para.ls = +m[1]; else if (/pt$/.test(st.lineHeight)) para.exact = parseFloat(st.lineHeight); else if (/^[\d.]+$/.test(st.lineHeight)) para.ls = Math.round((+st.lineHeight / 1.15) * 100) / 100; }
  if (st.backgroundColor && !/transparent|rgba\(0, 0, 0, 0\)/.test(st.backgroundColor)) para.shade = rgbHex(bgOf(b));
  if (b.dataset.tabs) { try { para.tabs = JSON.parse(b.dataset.tabs); } catch { /* bỏ qua */ } }
  if (b.dataset.keep) para.keepNext = b.dataset.keep === '1';
  return para;
}
/** Phông: định dạng trực tiếp của đoạn hoặc của chữ đầu đoạn (khác với đoạn) */
export function directFont(b: HTMLElement, runs = true): StyleFont {
  const cs = getComputedStyle(b), st = b.style;
  const font: StyleFont = {};
  let ch: HTMLElement = b;
  if (runs) {
    const w = document.createTreeWalker(b, NodeFilter.SHOW_TEXT);
    let t = w.nextNode(); while (t && !(t.textContent ?? '').trim()) t = w.nextNode();
    ch = (t?.parentElement ?? b) as HTMLElement;
  }
  const cc = getComputedStyle(ch);
  const fam = (v: string) => v.split(',')[0].replace(/["']/g, '').trim();
  if (st.fontFamily || fam(cc.fontFamily) !== fam(cs.fontFamily)) font.family = fam(cc.fontFamily);
  if (st.fontSize || cc.fontSize !== cs.fontSize) font.size = Math.round(parseFloat(cc.fontSize) * 0.75 * 2) / 2;
  if (st.fontWeight || cc.fontWeight !== cs.fontWeight) font.bold = +cc.fontWeight >= 600 || cc.fontWeight === 'bold';
  if (st.fontStyle || cc.fontStyle !== cs.fontStyle) font.italic = cc.fontStyle === 'italic';
  if (st.color || cc.color !== cs.color) font.color = rgbHex(cc.color);
  if (runs && ch.closest('u') && b.contains(ch.closest('u'))) font.underline = true;
  if (runs && ch.closest('s, strike') && b.contains(ch.closest('s, strike'))) font.strike = true;
  if (st.textTransform || cc.textTransform !== cs.textTransform) font.caps = cc.textTransform === 'uppercase';
  return font;
}
/** Kiểu mới theo định dạng của đoạn đang chọn (như "Create New Style from Formatting" của Word) */
export function defFromBlock(b: HTMLElement, all: StyleDef[]): StyleDef {
  const base = styleOfEl(b);
  return { id: '', name: freshName(all), type: 'para', base, next: undefined, font: directFont(b), para: directPara(b), quick: true };
}
const KEY_CSS: Record<string, string[]> = {
  align: ['text-align'], left: ['margin-left', '--hang', '--hgap'], right: ['margin-right'], first: ['text-indent', 'padding-left', '--hang', '--hgap'],  before: ['margin-top'], after: ['margin-bottom'], ls: ['line-height'], exact: ['line-height'],
  outline: [], frame: [],
  border: ['border-top', 'border-right', 'border-bottom', 'border-left', 'padding-top', 'padding-bottom', 'padding-right', 'padding-left'], shade: ['background-color'], num: [],
  family: ['font-family'], size: ['font-size'], bold: ['font-weight'], italic: ['font-style'], underline: ['text-decoration', 'text-decoration-line'], strike: ['text-decoration', 'text-decoration-line'],
  color: ['color'], caps: ['text-transform'], smallCaps: ['font-variant-caps', 'font-variant'], shadow: ['text-shadow'], spacing: ['letter-spacing'],
};
const EXTRA_KEYS = ['tabs', 'keepNext', 'lang'];
/** Các thuộc tính kiểu đã đổi giữa hai định nghĩa (đổi "Dựa trên" = coi như đổi hết) */
export function changedKeys(a: StyleDef | undefined, b: StyleDef): string[] {
  const keys = Object.keys(KEY_CSS).concat(EXTRA_KEYS);
  if (!a || a.base !== b.base) return keys;
  const val = (s: StyleDef, k: string) => (k === 'lang' ? s.lang : (s.para as Record<string, unknown>)[k] ?? (s.font as Record<string, unknown>)[k]);
  return keys.filter((k) => JSON.stringify(val(a, k)) !== JSON.stringify(val(b, k)));
}
/** Các kiểu nhận định dạng từ kiểu id (chính nó và các kiểu dựa trên nó) */
export function descendants(id: string, all: StyleDef[]): string[] {
  return all.filter((s) => { const seen = new Set<string>(); for (let x: StyleDef | undefined = s; x && !seen.has(x.id); x = all.find((y) => y.id === parentOf(x!))) { seen.add(x.id); if (x.id === id) return true; } return false; }).map((s) => s.id);
}
const FONT_KEYS = ['family', 'size', 'bold', 'italic', 'underline', 'strike', 'color', 'caps', 'smallCaps', 'shadow', 'spacing'];
/** Kiểu def vừa đổi các thuộc tính keys: kiểu dựa trên nó (theo tệp) mà không tự đặt thuộc tính đó thì đổi theo ngay, như Word.
    Trả về danh sách kiểu mới và thuộc tính đổi ở từng kiểu (kiểu con không có trong map = nhận qua chuỗi base như cũ) */
export function inheritChange(user: StyleDef[], def: StyleDef, keys: string[]): { user: StyleDef[]; keys: Map<string, string[]> } {
  const out = new Map(user.map((s) => [s.id, s])), ks = new Map([[def.id, keys]]);
  for (const queue = [def.id]; queue.length;) {
    const pid = queue.shift()!, from = out.get(pid);
    if (!from) continue;
    for (const s of user) {
      if (s.up !== pid || !s.own || ks.has(s.id)) continue;
      const take = ks.get(pid)!.filter((k) => k !== 'num' && k !== 'outline' && !s.own!.includes(k));
      ks.set(s.id, take);
      if (!take.length) continue;
      const font = { ...s.font } as Record<string, unknown>, para = { ...s.para } as Record<string, unknown>;
      let lang = s.lang;
      for (const k of take) {
        if (k === 'lang') lang = from.lang;
        else if (FONT_KEYS.includes(k)) font[k] = (from.font as Record<string, unknown>)[k];
        else para[k] = (from.para as Record<string, unknown>)[k];
      }
      out.set(s.id, { ...s, font, para, lang });
      queue.push(s.id);
    }
  }
  return { user: user.map((s) => out.get(s.id)!), keys: ks };
}
/** Sửa kiểu → cập nhật mọi đoạn dùng kiểu (và kiểu dựa trên nó): bỏ định dạng trực tiếp ở những thuộc tính vừa đổi */
export function refreshStyled(roots: ParentNode[], id: string, changed: string[], all: StyleDef[], per?: Map<string, string[]>, idx: StyleIndex = new Map()): number {
  let n = 0;
  const kind = kindOf(all.find((x) => x.id === id));
  for (const r of roots) for (const sid of descendants(id, all)) for (const b of blocksWithStyle(r, sid, kind, idx)) {
    const keys = per?.get(sid) ?? changed;
    if (!keys.length) continue;
    n++;
    if (keys.includes('family')) fontTouched.add(b.closest<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6') ?? b);
    if (kind === 'char') continue; // kiểu ký tự: định dạng trực tiếp của chữ vẫn được giữ như Word
    const e = effective(sid, all), lh = !!b.style.lineHeight;
    for (const k of keys) for (const css of KEY_CSS[k] ?? []) b.style.removeProperty(css);
    if (lh && !b.style.lineHeight) dropLineHeight(b);
    if (!b.getAttribute('style')) b.removeAttribute('style');
    if (keys.includes('tabs')) { if (e?.para.tabs?.length) b.dataset.tabs = JSON.stringify(e.para.tabs); else delete b.dataset.tabs; }
    if (keys.includes('keepNext') && e?.para.keepNext !== undefined) { if (e.para.keepNext) b.dataset.keep = '1'; else delete b.dataset.keep; }
    if (keys.includes('outline') && !TAG[sid] && b.tagName !== 'LI') { const o = e?.para.outline; if (o) b.dataset.outline = String(o); else delete b.dataset.outline; }
    if (keys.includes('lang')) { if (e?.lang === 'none') { b.removeAttribute('lang'); b.spellcheck = false; } else { b.removeAttribute('spellcheck'); if (e?.lang) b.lang = e.lang; else b.removeAttribute('lang'); } }
  }
  // dòng mục lục của tệp ghi sẵn giãn cách tại dòng: kiểu toc nhận thay đổi từ kiểu nó dựa vào thì ghi lại theo kiểu
  for (const r of roots) for (const sid of descendants(id, all)) {
    const keys = (per?.get(sid) ?? changed).filter((k) => /^(ls|exact|before|after|family|size|color)$/.test(k)); if (!keys.length || kind === 'char') continue;
    const rows = r.querySelectorAll<HTMLElement>(`.toc-row[data-ps="${cssId(sid)}"]`); if (!rows.length) continue;
    const e = effective(sid, all), css = e ? [...fontDecl(e.font), ...paraDecl(e.para)] : [], want = new Set(keys.flatMap((k) => KEY_CSS[k] ?? []));
    rows.forEach((b) => { for (const k of want) if (b.style.getPropertyValue(k)) b.style.removeProperty(k); for (const x of css) { const i = x.indexOf(':'); if (want.has(x.slice(0, i))) b.style.setProperty(x.slice(0, i), x.slice(i + 1)); } });
    n += rows.length;
  }
  return n;
}
/** Tự động cập nhật (Automatically update) như Word: chỉ định dạng trực tiếp người dùng VỪA đặt cho đoạn (khác với lúc trước lệnh – seen)
 *  mới gom vào kiểu; trả về kiểu mới hoặc null. Định dạng trực tiếp có sẵn trong tệp không bị gom: tệp Word thường ghi căn lề, khoảng
 *  cách… riêng ở từng đoạn của kiểu có bật Tự động cập nhật, gom hết thì một lệnh bôi đậm vài chữ cũng đổi cả loạt đoạn khác. */
export type DirectSeen = { p: StylePara; f: StyleFont };
export function directSeen(b: HTMLElement): DirectSeen { return { p: directPara(b), f: directFont(b, false) }; }
/** Tự động cập nhật có đang chạy không. Tệp Word thường bật sẵn cờ này cho hàng trăm kiểu (cả kiểu chữ trong bảng): căn đều một bảng thì mọi bảng dùng
 *  chung kiểu đổi theo (W177, 31/12 20:27). Sửa chỗ nào chỉ đổi đúng chỗ đó: chỉ chạy khi người dùng tự bật trong hộp Kiểu, riêng kiểu mục lục giữ như cũ. */
export const autoLive = (s: StyleDef | undefined): boolean => !!s?.auto && (!!s.autoOn || /^toc\s?\d/i.test(s.id) || /^toc\s?\d/i.test(s.name));
export function foldDirect(b: HTMLElement, all: StyleDef[], seen: DirectSeen | null): StyleDef | null {
  const id = styleOfEl(b);
  const s = all.find((x) => x.id === id);
  if (!s || !autoLive(s) || !seen) return null;
  const now = directSeen(b);
  const diff = (a: object, was: object) => Object.fromEntries(Object.entries(a).filter(([k, v]) => v !== undefined && JSON.stringify(v) !== JSON.stringify((was as Record<string, unknown>)[k])));
  const p = diff(now.p, seen.p) as StylePara, f = diff(now.f, seen.f) as StyleFont;
  if (!Object.keys(p).length && !Object.keys(f).length) return null;
  return { ...s, para: { ...s.para, ...p }, font: { ...s.font, ...f }, mod: true };
}
/** Mô tả định dạng của kiểu (dòng mô tả dưới khung xem trước, như Word) */
export function describeStyle(s: StyleDef, all: StyleDef[]): string {
  const f = s.font, p = s.para, out: string[] = [];
  const n = (v: number) => String(v).replace('.', ',');
  if (f.family) out.push(`Phông: ${f.family}`);
  if (f.size) out.push(`${n(f.size)} pt`);
  if (f.bold !== undefined) out.push(f.bold ? 'Đậm' : 'Không đậm');
  if (f.italic !== undefined) out.push(f.italic ? 'Nghiêng' : 'Không nghiêng');
  if (f.underline) out.push('Gạch chân');
  if (f.strike) out.push('Gạch ngang');
  if (f.caps) out.push('Chữ in hoa');
  if (f.smallCaps) out.push('Chữ hoa nhỏ');
  if (f.shadow) out.push('Đổ bóng');
  if (f.color) out.push(`Màu ${f.color}`);
  if (f.spacing) out.push(`Giãn chữ ${n(f.spacing)} pt`);
  if (p.align) out.push({ left: 'Căn trái', center: 'Căn giữa', right: 'Căn phải', justify: 'Căn đều' }[p.align] ?? p.align);
  if (p.left !== undefined) out.push(`Thụt trái ${n(p.left)} cm`);
  if (p.right !== undefined) out.push(`Thụt phải ${n(p.right)} cm`);
  if (p.first) out.push(p.first < 0 ? `Thụt treo ${n(-p.first)} cm` : `Thụt dòng đầu ${n(p.first)} cm`);
  if (p.exact) out.push(`Dòng chính xác ${n(p.exact)} pt`); else if (p.ls) out.push(`Giãn dòng ${n(p.ls)}`);
  if (p.before !== undefined) out.push(`Trước ${n(p.before)} pt`);
  if (p.after !== undefined) out.push(`Sau ${n(p.after)} pt`);
  if (p.keepNext) out.push('Giữ với đoạn sau');
  if (p.tabs?.length) out.push(`Tab: ${p.tabs.map((t) => n(Math.round(t.pos * 100) / 100) + ' cm').join(', ')}`);
  if (p.border) out.push(`Viền ${{ box: 'khung', top: 'trên', bottom: 'dưới', topbottom: 'trên và dưới', left: 'trái' }[p.border.sides]}`);
  if (p.shade) out.push(`Tô nền ${p.shade}`);
  if (p.num) out.push(p.num.kind === 'bullet' ? `Dấu đầu dòng ${p.num.sym ?? '•'}` : `Đánh số ${numSample(p.num)}`);
  if (p.frame) out.push(`Khung ${p.frame.w ? n(p.frame.w) + ' cm' : 'tự động'}${p.frame.wrap ? ', chữ chạy quanh' : ''}`);
  if (p.outline) out.push(`Cấp đề mục ${p.outline}`);
  if (s.lang) out.push(s.lang === 'none' ? 'Không soát chính tả' : `Ngôn ngữ ${s.lang === 'vi-VN' ? 'Tiếng Việt' : 'Tiếng Anh'}`);
  const meta: string[] = [];
  if (s.quick) meta.push('Hiện trong bộ sưu tập Kiểu');
  if (autoLive(s)) meta.push('Tự động cập nhật');
  if (s.key) meta.push(`Phím tắt ${s.key}`);
  const up = parentOf(s), baseName = up ? all.find((x) => x.id === up)?.name ?? up : kindOf(s) === 'char' ? 'Phông đoạn mặc định' : '';
  const nextName = s.next ? all.find((x) => x.id === s.next)?.name ?? s.next : '';
  return [out.join(', '), [meta.length ? `Kiểu: ${meta.join(', ')}` : '', baseName ? `Dựa trên: ${baseName}` : '', nextName && s.next !== s.id ? `Kiểu tiếp theo: ${nextName}` : ''].filter(Boolean).join('; ')].filter(Boolean).join('\n') || 'Theo kiểu gốc';
}
/** Mô tả kiểu + định dạng trực tiếp của đoạn (Kiểm tra kiểu) */
export function inspectBlock(b: HTMLElement | null, all: StyleDef[]): string {
  if (!b) return 'Chưa chọn đoạn nào.';
  const id = styleOfEl(b);
  const s = all.find((x) => x.id === id);
  const cs = b.querySelector<HTMLElement>('[data-cs]')?.dataset.cs;
  const direct = (b.getAttribute('style') ?? '').split(';').map((x) => x.trim()).filter(Boolean);
  return `Kiểu đoạn: ${s?.name ?? id}${s && parentOf(s) ? ` (dựa trên ${all.find((x) => x.id === parentOf(s))?.name ?? parentOf(s)})` : ''}. ` + (cs ? `Có kiểu ký tự: ${all.find((x) => x.id === cs)?.name ?? cs}. ` : '') + (direct.length ? `Định dạng trực tiếp: ${direct.join('; ')}.` : 'Không có định dạng đoạn trực tiếp.');
}
/** Kiểu cho tài liệu mới ("Tài liệu mới dựa trên mẫu này") */
const TPL_KEY = 'poffice.writer.styles';
export function templateStyles(): StyleDef[] {
  try { const v = JSON.parse(localStorage.getItem(TPL_KEY) ?? '[]'); return Array.isArray(v) ? v : []; } catch { return []; }
}
export function saveTemplateStyle(s: StyleDef | null, removeId?: string) {
  const cur = templateStyles().filter((x) => x.id !== (s?.id ?? removeId));
  try { localStorage.setItem(TPL_KEY, JSON.stringify(s ? [...cur, { ...s, mod: true }] : cur)); } catch { /* bộ nhớ đầy */ }
}
/** Chuỗi phím tắt từ sự kiện bàn phím: "Ctrl+Alt+K" */
export function keyCombo(e: { ctrlKey: boolean; metaKey: boolean; altKey: boolean; shiftKey: boolean; key: string; code?: string }): string | null {
  if (['Control', 'Shift', 'Alt', 'Meta'].includes(e.key)) return null;
  const k = e.code?.startsWith('Key') ? e.code.slice(3) : e.code?.startsWith('Digit') ? e.code.slice(5) : /^F\d+$/.test(e.key) ? e.key : e.key.length === 1 ? e.key.toUpperCase() : null;
  if (!k) return null;
  const mods = [(e.ctrlKey || e.metaKey) && 'Ctrl', e.altKey && 'Alt', e.shiftKey && 'Shift'].filter(Boolean);
  if (!mods.length && !/^F\d+$/.test(k)) return null;
  return [...mods, k].join('+');
}

