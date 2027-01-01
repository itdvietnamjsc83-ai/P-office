/* Tab Thiết kế: chủ đề, bộ kiểu, bảng màu, cặp phông và giãn đoạn đổi thẳng vào kiểu của tài liệu (Normal, Heading…) như Word, nên
   lưu vào tệp, mở lại và mở bằng Word vẫn đúng; màu chủ đề đang dùng ở chữ, bảng, hình vẽ đổi theo bảng màu mới. */
import { dropLineHeight } from './lineh';
import { allStyles, headingLevel, type StyleDef, type StyleFont, type StylePara } from './styles';

/** phông ký hiệu, công thức, mã lệnh: không đổi theo cặp phông của tài liệu */
const SYMBOL_FONT = /symbol|wingdings|webdings|mt extra|cambria math|dingbats|marlett|emoji|courier|consolas|mono/i;
const firstFont = (v: string) => v.split(',')[0].replace(/["']|&quot;/g, '').trim();
export const isTextFont = (f: string | undefined) => !!f && !SYMBOL_FONT.test(f);
/** kiểu thuộc nhóm đề mục (dùng phông tiêu đề) */
export const isHeadStyle = (s: StyleDef) => !!headingLevel(s.id) || !!s.para.outline || /^(title|subtitle|toc heading)$/i.test(s.name) || s.id === 'Title';
/** kiểu có khoảng cách riêng theo vai trò: đầu/chân trang, mục lục, chú thích… không theo Giãn đoạn */
const OWN_SPACE = /^(toc|header|footer|footnote|endnote|caption|title|subtitle|heading|table|balloon|annotation|comment)/i;

export type StylePatch = { id: string; font?: Partial<StyleFont>; para?: Partial<StylePara> };
type SetSpec = { h1: [StyleFont, StylePara]; h2: [StyleFont, StylePara]; h3: [StyleFont, StylePara]; title: [StyleFont, StylePara]; body: { before: number; after: number; ls: number } };
/** Định nghĩa từng bộ kiểu; c = sáu màu nhấn của chủ đề */
function setSpec(id: string, c: string[]): SetSpec {
  const F = (f: StyleFont): StyleFont => ({ size: 13, bold: true, italic: false, caps: false, smallCaps: false, spacing: 0, color: '#000000', ...f });
  const P = (before: number, after: number, p: StylePara = {}): StylePara => ({ align: 'left', before, after, border: null, ...p });
  const base: SetSpec = {
    h1: [F({ size: 15, color: c[0] }), P(10.5, 4.5)], h2: [F({ size: 13.5 }), P(7.5, 3)], h3: [F({ italic: true }), P(6, 3)],
    title: [F({ size: 22, color: c[0] }), P(10.5, 4.5, { align: 'center' })], body: { before: 6, after: 6, ls: 1.25 },
  };
  switch (id) {
    case 'hanhchinh': return { ...base, h1: [F({ size: 14, caps: true }), P(12, 6)], h2: [F({}), P(6, 6)], h3: [F({ italic: true }), P(6, 6)], title: [F({ size: 16, caps: true }), P(12, 12, { align: 'center' })] };
    case 'formal': return { ...base, h1: [F({ size: 15, smallCaps: true, spacing: 0.75, color: c[0] }), P(14, 8, { align: 'center' })], h2: [F({ size: 13.5, italic: true }), P(10, 4)], body: { before: 0, after: 8, ls: 1.3 } };
    case 'modern': return { ...base, h1: [F({ size: 15, color: c[0] }), P(14, 6, { border: { sides: 'left', style: 'solid', width: 3.75, color: c[0] } })], h2: [F({ size: 13.5, color: c[1] }), P(10, 4)], body: { before: 0, after: 8, ls: 1.15 } };
    case 'minimal': return { ...base, h1: [F({ size: 17, bold: false, color: c[0] }), P(12, 4)], h2: [F({ size: 13.5, bold: false, color: c[0] }), P(8, 3)], h3: [F({ bold: false, italic: true }), P(6, 3)], title: [F({ size: 24, bold: false, color: c[0] }), P(10.5, 4.5, { align: 'center' })], body: { before: 0, after: 6, ls: 1.15 } };
    case 'lined': return { ...base, h1: [F({ size: 15, color: c[0] }), P(12, 6, { border: { sides: 'bottom', style: 'solid', width: 1.5, color: c[0] } })], h2: [F({ size: 13.5, color: c[1] }), P(8, 4)] };
    default: return base;
  }
}
export function styleSetPatches(id: string, c: string[]): { patches: StylePatch[]; body: { before: number; after: number; ls: number } } {
  const s = setSpec(id, c), k = (i: string, [font, para]: [StyleFont, StylePara]): StylePatch => ({ id: i, font, para });
  return { patches: [k('Heading1', s.h1), k('Heading2', s.h2), k('Heading3', s.h3), k('Title', s.title)], body: s.body };
}
/** Cặp phông: mọi kiểu đang đặt phông chữ (và Normal, Heading 1–9, Title) */
export function fontPatches(user: StyleDef[], head: string, body: string): StylePatch[] {
  return allStyles(user).filter((s) => s.id === 'Normal' || s.id === 'Title' || headingLevel(s.id) || isTextFont(s.font.family)).map((s) => ({ id: s.id, font: { family: isHeadStyle(s) ? head : body } }));
}
export function spacingPatches(user: StyleDef[], v: { before: number; after: number; ls: number }): StylePatch[] {
  const para = { before: v.before, after: v.after, ls: v.ls, exact: undefined };
  return allStyles(user).filter((s) => s.id === 'Normal' || (!s.builtin && s.type !== 'char' && !isHeadStyle(s) && !OWN_SPACE.test(s.name) && (s.para.before !== undefined || s.para.after !== undefined || s.para.ls !== undefined || s.para.exact !== undefined)))
    .map((s) => ({ id: s.id, para }));
}

/* ---------- định dạng đặt trực tiếp trong bài ---------- */
/** Bỏ phông đặt trực tiếp để chữ theo phông của kiểu. Trả về số chỗ đã bỏ */
export function clearDirectFonts(roots: ParentNode[]): number {
  let n = 0;
  for (const r of roots) r.querySelectorAll<HTMLElement>('[style*="font-family"]').forEach((e) => {
    if (e.closest('.eq, svg, .kobj') || !isTextFont(firstFont(e.style.fontFamily))) return;
    e.style.removeProperty('font-family'); if (!e.getAttribute('style')) e.removeAttribute('style'); n++;
  });
  return n;
}
/** Bỏ khoảng cách đoạn, giãn dòng đặt trực tiếp ở đoạn thường ngoài bảng */
export function clearDirectSpacing(roots: ParentNode[], all: StyleDef[]): number {
  let n = 0;
  const byId = new Map(all.map((s) => [s.id, s]));
  for (const r of roots) r.querySelectorAll<HTMLElement>('p, li').forEach((b) => {
    if (b.closest('td, th, .toc, .wsp, [contenteditable="false"]') || b.matches('.caption, .toc-row, .cv-agency, .cv-kicker, .cv-sub, .cv-place') || b.dataset.outline) return;
    const s = b.dataset.ps ? byId.get(b.dataset.ps) : undefined; if (s && (isHeadStyle(s) || OWN_SPACE.test(s.name))) return;
    const push = b.dataset.push !== undefined, own = push ? !!b.dataset.omt : !!b.style.marginTop;
    if (!own && !b.style.marginBottom && !b.style.lineHeight) return;
    if (push) b.dataset.omt = ''; else b.style.removeProperty('margin-top');
    b.style.removeProperty('margin-bottom'); if (b.style.lineHeight) dropLineHeight(b); if (!b.getAttribute('style')) b.removeAttribute('style'); n++;
  });
  return n;
}

/* ---------- màu chủ đề ---------- */
const rgb = (h: string) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16));
const hex = (v: number[]) => '#' + v.map((x) => Math.round(Math.max(0, Math.min(255, x))).toString(16).padStart(2, '0')).join('').toUpperCase();
const mix = (h: string, to: number, t: number) => hex(rgb(h).map((x) => x + (to - x) * t));
/** sắc độ như Word: nhân/cộng độ sáng trong hệ HSL */
function lum(h: string, mod: number, off: number): string {
  const [r, g, b] = rgb(h).map((x) => x / 255), mx = Math.max(r, g, b), mn = Math.min(r, g, b), d = mx - mn; let l = (mx + mn) / 2;
  const s = d ? d / (1 - Math.abs(2 * l - 1)) : 0;
  let H = 0; if (d) { H = mx === r ? ((g - b) / d) % 6 : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; H *= 60; if (H < 0) H += 360; }
  l = Math.min(1, l * mod + off);
  const C = (1 - Math.abs(2 * l - 1)) * s, X = C * (1 - Math.abs(((H / 60) % 2) - 1)), m = l - C / 2;
  const t = H < 60 ? [C, X, 0] : H < 120 ? [X, C, 0] : H < 180 ? [0, C, X] : H < 240 ? [0, X, C] : H < 300 ? [X, 0, C] : [C, 0, X];
  return hex(t.map((x) => (x + m) * 255));
}
const variants = (h: string) => [h.toUpperCase(), mix(h, 255, 0.8), mix(h, 255, 0.6), mix(h, 255, 0.4), mix(h, 0, 0.25), mix(h, 0, 0.5), lum(h, 0.2, 0.8), lum(h, 0.4, 0.6), lum(h, 0.6, 0.4), lum(h, 0.75, 0), lum(h, 0.5, 0)];
export function colorMap(from: string[], to: string[]): Map<string, string> {
  const m = new Map<string, string>();
  for (let v = 0; v < 11; v++) from.forEach((c, i) => { if (!to[i]) return; const a = variants(c)[v], b = variants(to[i])[v]; if (a !== b && a !== '#000000' && a !== '#FFFFFF' && !m.has(a)) m.set(a, b); });
  return m;
}
export const mapColors = (s: string, m: Map<string, string>) => s.replace(/#[0-9a-f]{6}\b|rgb\(\s*(\d+),\s*(\d+),\s*(\d+)\s*\)/gi, (x, r, g, b) => m.get(x[0] === '#' ? x.toUpperCase() : hex([+r, +g, +b])) ?? x);
/** Đổi màu chủ đề cũ → mới ở mọi thuộc tính hiển thị trong bài (chữ, nền ô, viền, hình vẽ). Đối tượng giữ nguyên từ Word không đụng */
export function recolor(roots: ParentNode[], m: Map<string, string>): number {
  let n = 0; if (!m.size) return 0;
  for (const r of roots) r.querySelectorAll('*').forEach((e) => {
    if (e.closest('[data-kobj]')) return;
    for (const a of Array.from(e.attributes)) {
      if (!/^(style|fill|stroke|color|bgcolor|stop-color|data-(?!ox|omt|push|orig|kobj|chart).*)$/i.test(a.name) || !/#|rgb\(/.test(a.value)) continue;
      const v = mapColors(a.value, m); if (v !== a.value) { e.setAttribute(a.name, v); n++; }
    }
  });
  return n;
}
export function recolorPatches(user: StyleDef[], m: Map<string, string>): StylePatch[] {
  const o: StylePatch[] = [];
  for (const s of user) {
    const p: StylePatch = { id: s.id };
    const c = s.font.color && m.get(s.font.color.toUpperCase()); if (c) p.font = { color: c };
    const b = s.para.border && m.get(s.para.border.color.toUpperCase()), sh = s.para.shade && m.get(s.para.shade.toUpperCase());
    if (b || sh) p.para = { ...(b ? { border: { ...s.para.border!, color: b } } : {}), ...(sh ? { shade: sh } : {}) };
    if (p.font || p.para) o.push(p);
  }
  return o;
}

/* ---------- chủ đề trong gói DOCX ---------- */
/** Ghi sáu màu nhấn (và cặp phông) vào theme1.xml của tệp */
export function patchTheme(xml: string, accents: string[], fonts?: { head: string; body: string }): string {
  let x = xml;
  accents.forEach((c, i) => { x = x.replace(new RegExp(`(<a:accent${i + 1}>)[\\s\\S]*?(</a:accent${i + 1}>)`), `$1<a:srgbClr val="${c.replace('#', '').toUpperCase()}"/>$2`); });
  const f = (tag: string, name: string) => { x = x.replace(new RegExp(`(<a:${tag}>[\\s\\S]*?<a:latin\\b[^>]*?typeface=")[^"]*`), (_m, a: string) => a + name.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')); };
  if (fonts) { f('majorFont', fonts.head); f('minorFont', fonts.body); }
  return x;
}
