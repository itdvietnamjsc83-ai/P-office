/* =====================================================================
   DrawingML dùng chung cho Slide: màu (chủ đề, bản đồ màu, lumMod/tint/shade/alpha…),
   tô (đặc, chuyển sắc, ảnh, theo kiểu chủ đề fillRef), đường viền, bóng đổ,
   hình dạng có sẵn (prstGeom) → đường SVG. Mục tiêu: mở tệp PowerPoint trông như PowerPoint.
   ===================================================================== */
import { at, atn, kid, kids } from '../writer/docx-common';
import { parseColor } from '../../shell/color-alpha';

export type Theme = { name?: string;
  colors: Record<string, string>; major: string; minor: string;
  /** a:fmtScheme – kiểu tô/đường/hiệu ứng/nền theo chỉ số (fillRef, lnRef, effectRef, bgRef) */
  fills: Element[]; lines: Element[]; effects: Element[]; bgFills: Element[];
};
export type ClrMap = Record<string, string>;
export interface DCtx { theme: Theme; clrMap?: ClrMap; /** EMU → px canvas */ scale: number; /** r:embed → data URL */ img?: (rid: string) => string | undefined; /** a:hlinkClick của đoạn chữ → đích liên kết */ link?: (h: Element) => string | undefined }

export const DEFAULT_THEME_COLORS: Record<string, string> = { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' };

/** Màu nhấn accent1..6 (#RRGGBB) của bảng màu chủ đề – thứ tự màu chuỗi biểu đồ của Office */
export const accentsOf = (colors: Record<string, string>): string[] => [1, 2, 3, 4, 5, 6].map((k) => '#' + (colors['accent' + k] ?? DEFAULT_THEME_COLORS['accent' + k]));
export function loadTheme(doc: Document | null): Theme {
  const t: Theme = { colors: { ...DEFAULT_THEME_COLORS }, major: 'Calibri Light', minor: 'Calibri', fills: [], lines: [], effects: [], bgFills: [] };
  if (!doc) return t;
  t.name = doc.documentElement.getAttribute('name') ?? undefined;
  const cs = doc.getElementsByTagNameNS('*', 'clrScheme')[0];
  if (cs) for (const k of Array.from(cs.children)) {
    const v = at(kid(k, 'srgbClr'), 'val') ?? at(kid(k, 'sysClr'), 'lastClr') ?? ({ windowText: '000000', window: 'FFFFFF' } as Record<string, string>)[at(kid(k, 'sysClr'), 'val') ?? ''];
    if (v) t.colors[k.localName] = v.toUpperCase();
  }
  const lat = (e?: Element) => (e ? at(kid(e, 'latin'), 'typeface') : undefined);
  t.major = lat(doc.getElementsByTagNameNS('*', 'majorFont')[0]) || t.major;
  t.minor = lat(doc.getElementsByTagNameNS('*', 'minorFont')[0]) || t.minor;
  const lst = (n: string) => Array.from(doc.getElementsByTagNameNS('*', n)[0]?.children ?? []);
  t.fills = lst('fillStyleLst'); t.lines = lst('lnStyleLst'); t.effects = lst('effectStyleLst'); t.bgFills = lst('bgFillStyleLst');
  return t;
}

/* ---------- màu ---------- */
const PRST_CLR: Record<string, string> = { black: '000000', white: 'FFFFFF', red: 'FF0000', blue: '0000FF', green: '008000', yellow: 'FFFF00', gray: '808080', grey: '808080', silver: 'C0C0C0', orange: 'FFA500', purple: '800080', navy: '000080', darkBlue: '00008B', darkRed: '8B0000', darkGreen: '006400', lightGray: 'D3D3D3', ltGray: 'D3D3D3', dkGray: 'A9A9A9', cyan: '00FFFF', magenta: 'FF00FF', maroon: '800000', olive: '808000', teal: '008080', lime: '00FF00', aqua: '00FFFF', fuchsia: 'FF00FF', brown: 'A52A2A', pink: 'FFC0CB', gold: 'FFD700' };
const SCHEME_ALIAS: Record<string, string> = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
export const COLOR_TAGS = ['srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'hslClr', 'scrgbClr'];

function rgb2hsl(r: number, g: number, b: number): [number, number, number] {
  const max = Math.max(r, g, b), min = Math.min(r, g, b); const l = (max + min) / 2; const d = max - min;
  const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1));
  let h = 0; if (d) { if (max === r) h = ((g - b) / d) % 6; else if (max === g) h = (b - r) / d + 2; else h = (r - g) / d + 4; h *= 60; if (h < 0) h += 360; }
  return [h, s, l];
}
function hsl2rgb(h: number, s: number, l: number): [number, number, number] {
  const C = (1 - Math.abs(2 * l - 1)) * s, X = C * (1 - Math.abs(((h / 60) % 2) - 1)), m = l - C / 2;
  const [r, g, b] = h < 60 ? [C, X, 0] : h < 120 ? [X, C, 0] : h < 180 ? [0, C, X] : h < 240 ? [0, X, C] : h < 300 ? [X, 0, C] : [C, 0, X];
  return [r + m, g + m, b + m];
}
const clamp01 = (v: number) => Math.max(0, Math.min(1, v));
const toLin = (c: number) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
const toSrgb = (l: number) => clamp01(l <= 0.0031308 ? 12.92 * l : 1.055 * l ** (1 / 2.4) - 0.055);
/** áp các biến đổi màu DrawingML lên màu gốc (0..1) → [r,g,b,alpha] */
function applyMods(rgb: [number, number, number], el: Element): [number, number, number, number] {
  let [r, g, b] = rgb; let a = 1;
  for (const m of Array.from(el.children)) {
    const v = (atn(m, 'val') ?? 0) / 100000;
    switch (m.localName) {
      case 'alpha': a = clamp01(v); break;
      case 'alphaMod': a = clamp01(a * v); break;
      // tint/shade tính trong không gian RGB tuyến tính (như PowerPoint: đen tint 75% = #898989)
      case 'tint': [r, g, b] = [r, g, b].map((c) => toSrgb(toLin(c) * v + (1 - v))) as [number, number, number]; break;
      case 'shade': [r, g, b] = [r, g, b].map((c) => toSrgb(toLin(c) * v)) as [number, number, number]; break;
      case 'lumMod': case 'lumOff': case 'satMod': case 'satOff': case 'hueMod': case 'hueOff': case 'lum': case 'sat': case 'hue': {
        let [h, s, l] = rgb2hsl(r, g, b);
        if (m.localName === 'lumMod') l = clamp01(l * v); else if (m.localName === 'lumOff') l = clamp01(l + v); else if (m.localName === 'lum') l = clamp01(v);
        else if (m.localName === 'satMod') s = clamp01(s * v); else if (m.localName === 'satOff') s = clamp01(s + v); else if (m.localName === 'sat') s = clamp01(v);
        else if (m.localName === 'hueMod') h = (h * v) % 360; else if (m.localName === 'hueOff') h = (h + (atn(m, 'val') ?? 0) / 60000) % 360; else h = (atn(m, 'val') ?? 0) / 60000;
        [r, g, b] = hsl2rgb(h, s, l); break;
      }
      case 'gray': { const y = 0.3 * r + 0.59 * g + 0.11 * b; r = g = b = y; break; }
      case 'inv': [r, g, b] = [1 - r, 1 - g, 1 - b]; break;
      case 'comp': { const [h, s, l] = rgb2hsl(r, g, b); [r, g, b] = hsl2rgb((h + 180) % 360, s, l); break; }
    }
  }
  return [clamp01(r), clamp01(g), clamp01(b), a];
}
const hexRgb = (h: string): [number, number, number] => [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16) / 255 || 0) as [number, number, number];
const toCss = ([r, g, b, a]: [number, number, number, number]) => (a < 0.999 ? `rgba(${Math.round(r * 255)},${Math.round(g * 255)},${Math.round(b * 255)},${+a.toFixed(3)})` : '#' + [r, g, b].map((c) => Math.round(c * 255).toString(16).padStart(2, '0')).join('').toUpperCase());

/** màu của một phần tử màu (srgbClr, schemeClr…) */
export function colorEl(el: Element, ctx: DCtx, phClr?: string): string | undefined {
  let base: string | undefined;
  switch (el.localName) {
    case 'srgbClr': base = (at(el, 'val') ?? '000000').toUpperCase(); break;
    case 'schemeClr': {
      let v = at(el, 'val') ?? 'tx1';
      if (v === 'phClr') { if (!phClr) return undefined; const p = phClr.replace('#', ''); if (/^[0-9a-f]{6}$/i.test(p)) { base = p; break; } return phClr; }
      v = ctx.clrMap?.[v] ?? SCHEME_ALIAS[v] ?? v;
      base = ctx.theme.colors[v] ?? '000000'; break;
    }
    case 'sysClr': base = at(el, 'lastClr') ?? (at(el, 'val') === 'window' ? 'FFFFFF' : '000000'); break;
    case 'prstClr': base = PRST_CLR[at(el, 'val') ?? ''] ?? '000000'; break;
    case 'hslClr': { const [r, g, b] = hsl2rgb((atn(el, 'hue') ?? 0) / 60000, (atn(el, 'sat') ?? 0) / 100000, (atn(el, 'lum') ?? 0) / 100000); return toCss(applyMods([r, g, b], el)); }
    case 'scrgbClr': return toCss(applyMods([(atn(el, 'r') ?? 0) / 100000, (atn(el, 'g') ?? 0) / 100000, (atn(el, 'b') ?? 0) / 100000], el));
    default: return undefined;
  }
  return toCss(applyMods(hexRgb(base), el));
}
/** màu đầu tiên bên trong phần tử cha (solidFill, fillRef, gs, buClr…) */
export function colorIn(parent: Element | null | undefined, ctx: DCtx, phClr?: string): string | undefined {
  if (!parent) return undefined;
  for (const k of Array.from(parent.children)) if (COLOR_TAGS.includes(k.localName)) return colorEl(k, ctx, phClr);
  return undefined;
}

/* ---------- tô ---------- */
export type Fill =
  | { kind: 'none' }
  | { kind: 'solid'; c: string }
  | { kind: 'grad'; stops: [number, string][]; ang: number; path?: 'circle' | 'rect' | 'shape' }
  | { kind: 'img'; src: string; tile?: boolean };
const FILL_TAGS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
/** phần tử tô trực tiếp trong spPr/bgPr/tcPr… (bỏ qua a:ln) */
export const fillElIn = (parent: Element | null | undefined): Element | null => (parent ? Array.from(parent.children).find((k) => FILL_TAGS.includes(k.localName)) ?? null : null);
export function fillOfEl(el: Element | null | undefined, ctx: DCtx, phClr?: string): Fill | undefined {
  if (!el) return undefined;
  switch (el.localName) {
    case 'noFill': return { kind: 'none' };
    case 'solidFill': { const c = colorIn(el, ctx, phClr); return c ? { kind: 'solid', c } : undefined; }
    case 'gradFill': {
      const stops = Array.from(el.getElementsByTagNameNS('*', 'gs')).map((gs): [number, string] => [(atn(gs, 'pos') ?? 0) / 100000, colorIn(gs, ctx, phClr) ?? '#000000']).sort((a, b) => a[0] - b[0]);
      if (!stops.length) return undefined;
      const lin = kid(el, 'lin'), path = kid(el, 'path');
      return { kind: 'grad', stops, ang: (atn(lin, 'ang') ?? 5400000) / 60000, ...(path ? { path: (at(path, 'path') as 'circle' | 'rect' | 'shape') ?? 'circle' } : {}) };
    }
    case 'blipFill': {
      const blip = kid(el, 'blip'); const rid = blip ? Array.from(blip.attributes).find((a) => a.localName === 'embed')?.value : undefined;
      const src = rid ? ctx.img?.(rid) : undefined;
      return src ? { kind: 'img', src, tile: !!kid(el, 'tile') } : undefined;
    }
    case 'pattFill': { const c = colorIn(kid(el, 'fgClr'), ctx, phClr) ?? colorIn(kid(el, 'bgClr'), ctx, phClr); return c ? { kind: 'solid', c } : undefined; }
    default: return undefined;
  }
}
/** tô theo kiểu chủ đề (fillRef idx=1..3 → fillStyleLst; ≥1001 → bgFillStyleLst), màu phClr lấy từ phần tử ref */
export function fillOfRef(ref: Element | null | undefined, ctx: DCtx): Fill | undefined {
  if (!ref) return undefined;
  const idx = atn(ref, 'idx') ?? 0; if (!idx) return { kind: 'none' };
  const ph = colorIn(ref, ctx);
  const st = idx >= 1001 ? ctx.theme.bgFills[idx - 1001] : ctx.theme.fills[idx - 1];
  return st ? fillOfEl(st, ctx, ph) ?? (ph ? { kind: 'solid', c: ph } : undefined) : ph ? { kind: 'solid', c: ph } : undefined;
}
/** màu đại diện (cho Ribbon/bảng chọn): màu đặc hoặc điểm giữa của chuyển sắc */
export const fillColor = (f?: Fill): string | undefined => (!f ? undefined : f.kind === 'solid' ? f.c : f.kind === 'grad' ? f.stops[Math.floor(f.stops.length / 2)][1] : f.kind === 'none' ? 'transparent' : undefined);
/** CSS background cho nền trang chiếu/khung HTML */
export function fillCss(f?: Fill): string | undefined {
  if (!f) return undefined;
  if (f.kind === 'none') return 'transparent';
  if (f.kind === 'solid') return f.c;
  if (f.kind === 'img') return `url("${f.src}") ${f.tile ? 'repeat' : 'center / 100% 100% no-repeat'}`;
  const st = f.stops.map(([p, c]) => `${c} ${Math.round(p * 1000) / 10}%`).join(', ');
  return f.path ? `radial-gradient(circle at 50% 50%, ${st})` : `linear-gradient(${Math.round(f.ang + 90)}deg, ${st})`;
}

/* ---------- đường viền ---------- */
export type Line = { c: string; w: number; /** nét ghép: hai, ba vạch song song */ cm?: 'dbl' | 'tri' | 'thickThin' | 'thinThick'; dash?: string; /** tên kiểu nét đứt của DrawingML */ pd?: string; head?: string; tail?: string; cap?: 'round' | 'square' | 'butt' };
const DASH: Record<string, number[]> = { dash: [4, 3], dashDot: [4, 3, 1, 3], dot: [1, 3], lgDash: [8, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1] };
/** đường SVG (ô 1000×1000, lệnh M L C Q A Z) → a:custGeom: ghi hình tự vẽ khi không còn XML gốc */
export function custGeomXml(d: string): string {
  const K = 100, P = (x: number, y: number) => `<a:pt x="${Math.round(x * K)}" y="${Math.round(y * K)}"/>`;
  const out: string[] = []; let cur: [number, number] = [0, 0];
  for (const m of d.matchAll(/([MLCQAZ])([^MLCQAZ]*)/gi)) {
    const n = (m[2].match(/-?\d*\.?\d+(?:e-?\d+)?/gi) ?? []).map(Number);
    switch (m[1].toUpperCase()) {
      case 'M': case 'L': for (let i = 0; i + 1 < n.length; i += 2) { out.push(m[1].toUpperCase() === 'M' && !i ? `<a:moveTo>${P(n[i], n[i + 1])}</a:moveTo>` : `<a:lnTo>${P(n[i], n[i + 1])}</a:lnTo>`); cur = [n[i], n[i + 1]]; } break;
      case 'C': for (let i = 0; i + 5 < n.length; i += 6) { out.push(`<a:cubicBezTo>${P(n[i], n[i + 1])}${P(n[i + 2], n[i + 3])}${P(n[i + 4], n[i + 5])}</a:cubicBezTo>`); cur = [n[i + 4], n[i + 5]]; } break;
      case 'Q': for (let i = 0; i + 3 < n.length; i += 4) { out.push(`<a:quadBezTo>${P(n[i], n[i + 1])}${P(n[i + 2], n[i + 3])}</a:quadBezTo>`); cur = [n[i + 2], n[i + 3]]; } break;
      case 'A': {
        // cung elip theo điểm cuối → tâm, góc đầu, góc quét
        const [rx0, ry0, , large, sweep, ex, ey] = n; if (n.length < 7 || !rx0 || !ry0) { if (n.length >= 7) out.push(`<a:lnTo>${P(ex, ey)}</a:lnTo>`); cur = [ex ?? cur[0], ey ?? cur[1]]; break; }
        const dx = (cur[0] - ex) / 2, dy = (cur[1] - ey) / 2; const grow = Math.max(1, Math.sqrt((dx / rx0) ** 2 + (dy / ry0) ** 2)); const rx = rx0 * grow, ry = ry0 * grow;
        const q = (dx / rx) ** 2 + (dy / ry) ** 2; if (!q) break;
        const k = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, 1 / q - 1)); const ux = (k * rx * dy) / ry, uy = (-k * ry * dx) / rx;
        const a0 = Math.atan2((dy - uy) / ry, (dx - ux) / rx), a1 = Math.atan2((-dy - uy) / ry, (-dx - ux) / rx);
        let sw = a1 - a0; if (sweep && sw < 0) sw += 2 * Math.PI; if (!sweep && sw > 0) sw -= 2 * Math.PI;
        const deg = (a: number) => Math.round((((a * 180) / Math.PI) * 60000));
        out.push(`<a:arcTo wR="${Math.round(rx * K)}" hR="${Math.round(ry * K)}" stAng="${(deg(a0) + 21600000) % 21600000}" swAng="${deg(sw)}"/>`); cur = [ex, ey]; break;
      }
      case 'Z': out.push('<a:close/>'); break;
    }
  }
  return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="${1000 * K}" h="${1000 * K}">${out.join('')}</a:path></a:pathLst></a:custGeom>`;
}
export function lineOfEl(ln: Element | null | undefined, ctx: DCtx, phClr?: string, base?: Line): Line | null | undefined {
  if (!ln) return base;
  if (kid(ln, 'noFill')) return null;
  const w = atn(ln, 'w'); const wpx = w !== undefined ? Math.max(0.5, w * ctx.scale) : base?.w ?? Math.max(0.75, 12700 * ctx.scale);
  const fe = fillElIn(ln); const f = fe ? fillOfEl(fe, ctx, phClr) : undefined;
  const c = f ? fillColor(f) : base?.c;
  if (!c || c === 'transparent') return fe ? null : base;
  const d = at(kid(ln, 'prstDash'), 'val');
  const head = at(kid(ln, 'headEnd'), 'type'), tail = at(kid(ln, 'tailEnd'), 'type');
  const cap = at(ln, 'cap'), cm = at(ln, 'cmpd') ?? (ln.hasAttribute('w') || fe ? undefined : base?.cm);
  return { c, w: wpx, ...(cm === 'dbl' || cm === 'tri' || cm === 'thickThin' || cm === 'thinThick' ? { cm } : {}), ...(d && DASH[d] ? { dash: DASH[d].map((x) => +(x * wpx).toFixed(2)).join(' '), pd: d } : base?.dash ? { dash: base.dash, pd: base.pd } : {}), ...(head && head !== 'none' ? { head } : {}), ...(tail && tail !== 'none' ? { tail } : {}), ...(cap === 'rnd' ? { cap: 'round' as const } : cap === 'sq' ? { cap: 'square' as const } : {}) };
}
/** phần khoét của nét ghép [bề dày, có vẽ] theo thứ tự chồng lên nhau; nét mỏng vẫn chừa được khe 1 px */
export const cmCuts = (l: Pick<Line, 'cm' | 'w'>): [number, string][] => { const w = Math.max(3, l.w); return l.cm === 'tri' ? [[w * 0.7, '#000'], [w * 0.36, '#fff']] : [[w / 3, '#000']]; };
export function lineOfRef(ref: Element | null | undefined, ctx: DCtx): Line | null | undefined {
  if (!ref) return undefined;
  const idx = atn(ref, 'idx') ?? 0; if (!idx) return null;
  const ph = colorIn(ref, ctx);
  const st = ctx.theme.lines[idx - 1];
  return st ? lineOfEl(st, ctx, ph) : ph ? { c: ph, w: Math.max(0.75, 12700 * ctx.scale) } : undefined;
}

/* ---------- bóng đổ ---------- */
export function shadowOf(effectLst: Element | null | undefined, ctx: DCtx, phClr?: string): string | undefined {
  const sh = effectLst ? kid(effectLst, 'outerShdw') : null; if (!sh) return undefined;
  const blur = (atn(sh, 'blurRad') ?? 0) * ctx.scale, dist = (atn(sh, 'dist') ?? 0) * ctx.scale, dir = ((atn(sh, 'dir') ?? 0) / 60000) * (Math.PI / 180);
  const c = colorIn(sh, ctx, phClr) ?? 'rgba(0,0,0,.35)';
  return `drop-shadow(${(Math.cos(dir) * dist).toFixed(1)}px ${(Math.sin(dir) * dist).toFixed(1)}px ${(blur / 2).toFixed(1)}px ${c})`;
}
export function shadowOfRef(ref: Element | null | undefined, ctx: DCtx): string | undefined {
  if (!ref) return undefined; const idx = atn(ref, 'idx') ?? 0; if (!idx) return undefined;
  const st = ctx.theme.effects[idx - 1]; return st ? shadowOf(kid(st, 'effectLst'), ctx, colorIn(ref, ctx)) : undefined;
}

/** bóng đổ: lệch (px), độ nhòe (px) và màu → CSS drop-shadow, cùng dạng với shadowOf */
export const shadowCss = (dx: number, dy: number, blur: number, c: string) => `drop-shadow(${dx.toFixed(1)}px ${dy.toFixed(1)}px ${(blur / 2).toFixed(1)}px ${c})`;
/** CSS drop-shadow → a:effectLst; không có bóng thì ghi danh sách trống (bỏ cả bóng của kiểu hình) */
export function shadowXml(css: string | undefined, emu: (px: number) => number): string {
  const m = /^drop-shadow\((-?[\d.]+)px (-?[\d.]+)px ([\d.]+)px (.+)\)$/.exec(css ?? ''); if (!m) return '<a:effectLst/>';
  const dx = +m[1], dy = +m[2], p = parseColor(m[4]), dir = Math.round((((Math.atan2(dy, dx) * 180) / Math.PI + 360) % 360) * 60000);
  const h = [p.r, p.g, p.b].map((v) => Math.round(v).toString(16).padStart(2, '0')).join('').toUpperCase();
  return `<a:effectLst><a:outerShdw blurRad="${emu(+m[3] * 2)}" dist="${emu(Math.hypot(dx, dy))}" dir="${dir}" algn="${dx || dy ? 'tl' : 'ctr'}" rotWithShape="0"><a:srgbClr val="${h}"><a:alpha val="${Math.round(p.a * 100000)}"/></a:srgbClr></a:outerShdw></a:effectLst>`;
}

/* ---------- hình dạng có sẵn → đường SVG ---------- */
import { MORE_ADJ, morePath, type Geo } from './presets';
const DEF_ADJ: Record<string, number[]> = {
  roundRect: [16667], snip1Rect: [16667], snip2SameRect: [16667, 0], snipRoundRect: [16667, 16667], round1Rect: [16667], round2SameRect: [16667, 0], round2DiagRect: [16667, 0], snip2DiagRect: [0, 16667],
  triangle: [50000], parallelogram: [25000], trapezoid: [25000], hexagon: [25000], octagon: [29289], plus: [25000], homePlate: [50000], chevron: [50000],
  rightArrow: [50000, 50000], leftArrow: [50000, 50000], upArrow: [50000, 50000], downArrow: [50000, 50000], leftRightArrow: [50000, 50000], upDownArrow: [50000, 50000], notchedRightArrow: [50000, 50000],
  star4: [12500], star5: [19098], star6: [28868], star7: [34601], star8: [38268], star10: [42533], star12: [37500], star16: [37500], star24: [37500], star32: [37500],
  donut: [25000], can: [25000], cube: [25000], frame: [12500], halfFrame: [33333, 33333], corner: [50000, 50000], foldedCorner: [16667], bevel: [12500],
  wedgeRectCallout: [-20833, 62500], wedgeRoundRectCallout: [-20833, 62500, 16667], wedgeEllipseCallout: [-20833, 62500], cloudCallout: [-20833, 62500],
  leftBracket: [8333], rightBracket: [8333], leftBrace: [8333, 50000], rightBrace: [8333, 50000], bracketPair: [16667],
  diagStripe: [50000], pie: [0, 16200000], arc: [16200000, 0], blockArc: [10800000, 0, 25000], moon: [50000], smileyFace: [4653], teardrop: [100000], plaque: [16667], ...MORE_ADJ,
};
const f = (n: number) => +n.toFixed(2);
const poly = (pts: [number, number][]) => 'M' + pts.map(([x, y]) => `${f(x)},${f(y)}`).join(' L') + ' Z';
const ell = (cx: number, cy: number, rx: number, ry: number) => `M${f(cx - rx)},${f(cy)} A${f(rx)},${f(ry)} 0 1 0 ${f(cx + rx)},${f(cy)} A${f(rx)},${f(ry)} 0 1 0 ${f(cx - rx)},${f(cy)} Z`;
/** lỗ thủng: vẽ ngược chiều để phần trong không bị tô */
const hole = (cx: number, cy: number, rx: number, ry: number) => ell(cx, cy, rx, ry).replace(/0 1 0/g, '0 1 1');
const rrect = (w: number, h: number, r: number) => (r <= 0 ? poly([[0, 0], [w, 0], [w, h], [0, h]]) : `M${f(r)},0 H${f(w - r)} A${f(r)},${f(r)} 0 0 1 ${f(w)},${f(r)} V${f(h - r)} A${f(r)},${f(r)} 0 0 1 ${f(w - r)},${f(h)} H${f(r)} A${f(r)},${f(r)} 0 0 1 0,${f(h - r)} V${f(r)} A${f(r)},${f(r)} 0 0 1 ${f(r)},0 Z`);
/** đa giác, ngôi sao: kéo vừa khít khung như Office */
const fitted = (p: [number, number][], w: number, h: number) => { const X = p.map((q) => q[0]), Y = p.map((q) => q[1]), x0 = Math.min(...X), y0 = Math.min(...Y), kx = w / (Math.max(...X) - x0 || 1), ky = h / (Math.max(...Y) - y0 || 1); return poly(p.map(([x, y]) => [(x - x0) * kx, (y - y0) * ky])); };
const regular = (n: number, w: number, h: number, rot = -90) => fitted(Array.from({ length: n }, (_, i) => { const a = ((rot + (360 / n) * i) * Math.PI) / 180; return [w / 2 + (w / 2) * Math.cos(a), h / 2 + (h / 2) * Math.sin(a)] as [number, number]; }), w, h);
const star = (n: number, w: number, h: number, inner: number) => poly(Array.from({ length: n * 2 }, (_, i) => { const a = -Math.PI / 2 + (Math.PI / n) * i; const r = i % 2 ? inner : 1; return [w / 2 + (w / 2) * r * Math.cos(a), h / 2 + (h / 2) * r * Math.sin(a)] as [number, number]; }));

/** đám mây: chuỗi cung như hình mẫu PPTX [bán kính ngang, dọc, góc đầu, góc quét] trên lưới 43200 */
const CLOUD: [number, number, number, number][] = [[6753, 9190, -11429249, 7426832], [5333, 7267, -8646143, 5396714], [4365, 5945, -8748475, 5983381], [4857, 6595, -7859164, 7034504], [5333, 7273, -4722533, 6541615], [6775, 9220, -2776035, 7816140], [5785, 7867, 37501, 6842000], [6752, 9215, 1347096, 6910353], [7720, 10543, 3974558, 4542661], [4360, 5918, -16496525, 8804134], [4345, 5945, -14809710, 9151131]];
function cloudPath(w: number, h: number): string {
  let x = 3900, y = 14370; const sx = w / 43200, sy = h / 43200; let d = `M${f(x * sx)},${f(y * sy)}`;
  for (const [rx, ry, st, sw] of CLOUD) {
    // góc trong tệp là góc nhìn thấy; đổi sang tham số của elip
    const par = (a: number) => { const r = (a / 60000) * (Math.PI / 180); return Math.atan2(rx * Math.sin(r), ry * Math.cos(r)); };
    const a = par(st), b = par(st + sw); const cx = x - rx * Math.cos(a), cy = y - ry * Math.sin(a);
    x = cx + rx * Math.cos(b); y = cy + ry * Math.sin(b);
    d += ` A${f(rx * sx)},${f(ry * sy)} 0 ${Math.abs(sw) > 180 * 60000 ? 1 : 0} ${sw > 0 ? 1 : 0} ${f(x * sx)},${f(y * sy)}`;
  }
  return d + ' Z';
}
/** khung chú thích có mũi nhọn chỉ tới (tâm + dx, dy) – một đường viền liền như PowerPoint */
function calloutPath(prst: string, w: number, h: number, dx: number, dy: number): string {
  const tx = w / 2 + dx, ty = h / 2 + dy;
  if (prst === 'cloudCallout') {
    // đám mây và ba bong bóng nhỏ dần về phía đầu chỉ
    const ss = Math.min(w, h), L = Math.hypot(dx, dy) || 1, ux = dx / L, uy = dy / L;
    const edge = 1 / Math.sqrt((ux / (w * 0.46)) ** 2 + (uy / (h * 0.46)) ** 2 || 1);
    const gap = Math.max(0, L - edge);
    return cloudPath(w, h) + ([[1800, 0.25], [1200, 0.62], [600, 1]] as const).map(([r, k]) => { const R = (ss * r) / 21600, t = edge + gap * k; return ` ${ell(w / 2 + ux * t, h / 2 + uy * t, R, R)}`; }).join('');
  }
  if (prst === 'wedgeEllipseCallout') {
    const a = Math.atan2(dy * w, dx * h), d = (11 * Math.PI) / 180; const pt = (t: number) => `${f(w / 2 + (w / 2) * Math.cos(t))},${f(h / 2 + (h / 2) * Math.sin(t))}`;
    return `M${f(tx)},${f(ty)} L${pt(a + d)} A${f(w / 2)},${f(h / 2)} 0 1 1 ${pt(a - d)} Z`;
  }
  const r = prst === 'wedgeRoundRectCallout' ? Math.min(w, h) * 0.16667 : 0;
  const vert = Math.abs(dy) > Math.abs((dx * h) / w); // mũi nhọn ở cạnh trên/dưới hay trái/phải
  const [x1, x2] = dx > 0 ? [(w * 7) / 12, (w * 10) / 12] : [(w * 2) / 12, (w * 5) / 12], [y1, y2] = dy > 0 ? [(h * 7) / 12, (h * 10) / 12] : [(h * 2) / 12, (h * 5) / 12];
  const tip = `L${f(tx)},${f(ty)}`; const arc = (x: number, y: number) => (r ? ` A${f(r)},${f(r)} 0 0 1 ${f(x)},${f(y)}` : '');
  return `M${f(r)},0${vert && dy < 0 ? ` L${f(x1)},0 ${tip} L${f(x2)},0` : ''} L${f(w - r)},0${arc(w, r)}${!vert && dx > 0 ? ` L${f(w)},${f(y1)} ${tip} L${f(w)},${f(y2)}` : ''} L${f(w)},${f(h - r)}${arc(w - r, h)}`
    + `${vert && dy > 0 ? ` L${f(x2)},${f(h)} ${tip} L${f(x1)},${f(h)}` : ''} L${f(r)},${f(h)}${arc(0, h - r)}${!vert && dx < 0 ? ` L0,${f(y2)} ${tip} L0,${f(y1)}` : ''} L0,${f(r)}${arc(r, 0)} Z`;
}
/** prstGeom → đường SVG (d) trong hộp w×h; adj theo thứ tự adj/adj1, adj2… (đơn vị 1/100000) */
export function prstPath(prst: string, w: number, h: number, adj: number[] = []): Geo {
  const A = (i: number) => adj[i] ?? DEF_ADJ[prst]?.[i] ?? 0;
  const ss = Math.min(w, h);
  switch (prst) {
    case 'rect': case 'flowChartProcess': case 'actionButtonBlank': return { d: poly([[0, 0], [w, 0], [w, h], [0, h]]) };
    case 'roundRect': case 'flowChartAlternateProcess': return { d: rrect(w, h, Math.min(ss / 2, (ss * A(0)) / 100000)) };
    case 'plaque': { const r = (ss * A(0)) / 100000; return { d: `M${r},0 H${w - r} A${r},${r} 0 0 0 ${w},${r} V${h - r} A${r},${r} 0 0 0 ${w - r},${h} H${r} A${r},${r} 0 0 0 0,${h - r} V${r} A${r},${r} 0 0 0 ${r},0 Z` }; }
    case 'round1Rect': { const r = (ss * A(0)) / 100000; return { d: `M0,0 H${f(w - r)} A${f(r)},${f(r)} 0 0 1 ${f(w)},${f(r)} V${h} H0 Z` }; }
    case 'round2SameRect': { const r = (ss * A(0)) / 100000, r2 = (ss * A(1)) / 100000; return { d: `M${f(r)},0 H${f(w - r)} A${f(r)},${f(r)} 0 0 1 ${f(w)},${f(r)} V${f(h - r2)} A${f(r2)},${f(r2)} 0 0 1 ${f(w - r2)},${f(h)} H${f(r2)} A${f(r2)},${f(r2)} 0 0 1 0,${f(h - r2)} V${f(r)} A${f(r)},${f(r)} 0 0 1 ${f(r)},0 Z` }; }
    case 'round2DiagRect': { const r = (ss * A(0)) / 100000; return { d: `M${f(r)},0 H${w} V${f(h - r)} A${f(r)},${f(r)} 0 0 1 ${f(w - r)},${h} H0 V${f(r)} A${f(r)},${f(r)} 0 0 1 ${f(r)},0 Z` }; }
    case 'snip1Rect': { const s = (ss * A(0)) / 100000; return { d: poly([[0, 0], [w - s, 0], [w, s], [w, h], [0, h]]) }; }
    case 'snip2SameRect': { const s = (ss * A(0)) / 100000, s2 = (ss * A(1)) / 100000; return { d: poly([[s, 0], [w - s, 0], [w, s], [w, h - s2], [w - s2, h], [s2, h], [0, h - s2], [0, s]]) }; }
    case 'snip2DiagRect': { const s = (ss * A(1)) / 100000; return { d: poly([[0, 0], [w - s, 0], [w, s], [w, h], [s, h], [0, h - s]]) }; }
    case 'snipRoundRect': { const r = (ss * A(0)) / 100000, s = (ss * A(1)) / 100000; return { d: `M${f(r)},0 H${f(w - s)} L${w},${f(s)} V${h} H0 V${f(r)} A${f(r)},${f(r)} 0 0 1 ${f(r)},0 Z` }; }
    case 'ellipse': case 'flowChartConnector': return { d: ell(w / 2, h / 2, w / 2, h / 2) };
    case 'triangle': case 'flowChartExtract': case 'flowChartMerge': { const x = prst === 'triangle' ? (w * A(0)) / 100000 : w / 2; return prst === 'flowChartMerge' ? { d: poly([[0, 0], [w, 0], [w / 2, h]]) } : { d: poly([[x, 0], [w, h], [0, h]]) }; }
    case 'rtTriangle': return { d: poly([[0, 0], [w, h], [0, h]]) };
    case 'parallelogram': case 'flowChartInputOutput': { const x = prst === 'parallelogram' ? (ss * A(0)) / 100000 : w / 5; return { d: poly([[x, 0], [w, 0], [w - x, h], [0, h]]) }; }
    case 'trapezoid': case 'flowChartManualOperation': { const x = prst === 'trapezoid' ? (ss * A(0)) / 100000 : w / 5; return prst === 'trapezoid' ? { d: poly([[x, 0], [w - x, 0], [w, h], [0, h]]) } : { d: poly([[0, 0], [w, 0], [w - x, h], [x, h]]) }; }
    case 'diamond': case 'flowChartDecision': return { d: poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]) };
    case 'pentagon': return { d: regular(5, w, h) };
    case 'hexagon': { const x = (ss * A(0)) / 100000; return { d: poly([[x, 0], [w - x, 0], [w, h / 2], [w - x, h], [x, h], [0, h / 2]]) }; }
    case 'heptagon': return { d: regular(7, w, h) };
    case 'octagon': { const x = (ss * A(0)) / 100000; return { d: poly([[x, 0], [w - x, 0], [w, x], [w, h - x], [w - x, h], [x, h], [0, h - x], [0, x]]) }; }
    case 'decagon': return { d: regular(10, w, h, 0) };
    case 'dodecagon': return { d: regular(12, w, h, 15) };
    case 'homePlate': case 'flowChartOffpageConnector': { const x = prst === 'homePlate' ? w - (ss * A(0)) / 100000 : w; return prst === 'homePlate' ? { d: poly([[0, 0], [x, 0], [w, h / 2], [x, h], [0, h]]) } : { d: poly([[0, 0], [w, 0], [w, h * 0.8], [w / 2, h], [0, h * 0.8]]) }; }
    case 'chevron': { const x = (ss * A(0)) / 100000; return { d: poly([[0, 0], [w - x, 0], [w, h / 2], [w - x, h], [0, h], [x, h / 2]]) }; }
    case 'rightArrow': case 'leftArrow': case 'upArrow': case 'downArrow': case 'notchedRightArrow': {
      const vert = prst === 'upArrow' || prst === 'downArrow';
      const L = vert ? h : w, T = vert ? w : h; const sh = (T * A(0)) / 100000, hl = (Math.min(w, h) * A(1)) / 100000;
      const y0 = (T - sh) / 2, y1 = (T + sh) / 2;
      let pts: [number, number][] = [[0, y0], [L - hl, y0], [L - hl, 0], [L, T / 2], [L - hl, T], [L - hl, y1], [0, y1]];
      if (prst === 'notchedRightArrow') pts = [[0, y0], [L - hl, y0], [L - hl, 0], [L, T / 2], [L - hl, T], [L - hl, y1], [0, y1], [(sh / 2) * (hl / (T / 2)), T / 2]];
      if (prst === 'leftArrow' || prst === 'upArrow') pts = pts.map(([x, y]) => [L - x, y]);
      return { d: poly(vert ? pts.map(([x, y]) => [y, x]) : pts) };
    }
    case 'leftRightArrow': case 'upDownArrow': {
      const vert = prst === 'upDownArrow'; const L = vert ? h : w, T = vert ? w : h; const sh = (T * A(0)) / 100000, hl = (Math.min(w, h) * A(1)) / 100000;
      const y0 = (T - sh) / 2, y1 = (T + sh) / 2;
      const pts: [number, number][] = [[0, T / 2], [hl, 0], [hl, y0], [L - hl, y0], [L - hl, 0], [L, T / 2], [L - hl, T], [L - hl, y1], [hl, y1], [hl, T]];
      return { d: poly(vert ? pts.map(([x, y]) => [y, x]) : pts) };
    }
    case 'star4': case 'star5': case 'star6': case 'star7': case 'star8': case 'star10': case 'star12': case 'star16': case 'star24': case 'star32': {
      const n = +prst.slice(4); const inner = prst === 'star5' ? 0.382 * (A(0) / 19098) : (A(0) / 50000);
      return { d: star(n, w, h, Math.max(0.05, Math.min(0.95, inner))) };
    }
    case 'plus': case 'flowChartPredefinedProcess': {
      if (prst === 'flowChartPredefinedProcess') return { d: poly([[0, 0], [w, 0], [w, h], [0, h]]), inner: `M${f(w / 8)},0 V${h} M${f(w * 7 / 8)},0 V${h}` };
      const x = (ss * A(0)) / 100000; return { d: poly([[x, 0], [w - x, 0], [w - x, x], [w, x], [w, h - x], [w - x, h - x], [w - x, h], [x, h], [x, h - x], [0, h - x], [0, x], [x, x]]) };
    }
    case 'flowChartTerminator': return { d: rrect(w, h, Math.min(w, h) / 2) };
    case 'flowChartManualInput': return { d: poly([[0, h * 0.2], [w, 0], [w, h], [0, h]]) };
    case 'flowChartPreparation': return { d: poly([[w * 0.2, 0], [w * 0.8, 0], [w, h / 2], [w * 0.8, h], [w * 0.2, h], [0, h / 2]]) };
    case 'flowChartPunchedCard': return { d: poly([[w * 0.2, 0], [w, 0], [w, h], [0, h], [0, h * 0.2]]) };
    case 'flowChartMagneticDisk': case 'can': { const ry = prst === 'can' ? (ss * A(0)) / 200000 : h / 6; return { d: `M0,${f(ry)} A${f(w / 2)},${f(ry)} 0 0 1 ${w},${f(ry)} V${f(h - ry)} A${f(w / 2)},${f(ry)} 0 0 1 0,${f(h - ry)} Z`, inner: `M0,${f(ry)} A${f(w / 2)},${f(ry)} 0 0 0 ${w},${f(ry)}` }; }
    case 'cube': { const d = (ss * A(0)) / 100000; return { d: poly([[0, d], [d, 0], [w, 0], [w, h - d], [w - d, h], [0, h]]), inner: `M0,${f(d)} H${f(w - d)} L${w},0 M${f(w - d)},${f(d)} V${h}` }; }
    case 'frame': { const t = (ss * A(0)) / 100000; return { d: `${poly([[0, 0], [w, 0], [w, h], [0, h]])} ${poly([[t, t], [t, h - t], [w - t, h - t], [w - t, t]])}` }; }
    case 'donut': { const t = (ss * A(0)) / 100000; return { d: `${ell(w / 2, h / 2, w / 2, h / 2)} ${hole(w / 2, h / 2, Math.max(1, w / 2 - t), Math.max(1, h / 2 - t))}` }; }
    case 'bevel': { const t = (ss * A(0)) / 100000; return { d: poly([[0, 0], [w, 0], [w, h], [0, h]]), inner: `M${t},${t} H${w - t} V${h - t} H${t} Z M0,0 L${t},${t} M${w},0 L${w - t},${t} M${w},${h} L${w - t},${h - t} M0,${h} L${t},${h - t}` }; }
    case 'foldedCorner': { const t = (ss * A(0)) / 100000; return { d: poly([[0, 0], [w, 0], [w, h - t], [w - t, h], [0, h]]), inner: `M${w - t},${h} L${w - t * 0.8},${h - t * 0.8} L${w},${h - t}` }; }
    case 'wedgeRectCallout': case 'wedgeRoundRectCallout': case 'wedgeEllipseCallout': case 'cloudCallout': return { d: calloutPath(prst, w, h, (w * A(0)) / 100000, (h * A(1)) / 100000) };
    case 'cloud': return { d: cloudPath(w, h) };
    case 'heart': return { d: `M${w / 2},${f(h * 0.25)} C${f(w * 0.5)},0 0,0 0,${f(h * 0.3)} C0,${f(h * 0.6)} ${f(w * 0.4)},${f(h * 0.75)} ${w / 2},${h} C${f(w * 0.6)},${f(h * 0.75)} ${w},${f(h * 0.6)} ${w},${f(h * 0.3)} C${w},0 ${f(w * 0.5)},0 ${w / 2},${f(h * 0.25)} Z` };
    case 'lightningBolt': return { d: poly([[0.39, 0], [0.62, 0.32], [0.53, 0.36], [0.82, 0.63], [0.73, 0.67], [1, 1], [0.45, 0.72], [0.56, 0.68], [0.17, 0.43], [0.29, 0.38], [0, 0.18]].map(([x, y]) => [x * w, y * h])) };
    case 'moon': { const t = (w * A(0)) / 100000; return { d: `M${w},0 A${w},${h / 2} 0 0 0 ${w},${h} A${f(w - t)},${h / 2} 0 0 1 ${w},0 Z` }; }
    case 'teardrop': { const k = Math.max(0, A(0)) / 100000, x = w / 2 + (w / 2) * k, y = h / 2 - (h / 2) * k, a = `A${f(w / 2)},${f(h / 2)} 0 0 1 `; return { d: `M0,${f(h / 2)} ${a}${f(w / 2)},0 Q${f((w / 2 + x) / 2)},0 ${f(x)},${f(y)} Q${f(w)},${f((h / 2 + y) / 2)} ${f(w)},${f(h / 2)} ${a}${f(w / 2)},${f(h)} ${a}0,${f(h / 2)} Z` }; }
    case 'pie': case 'blockArc': case 'arc': {
      const a1 = ((A(0) / 60000) * Math.PI) / 180, a2 = ((A(1) / 60000) * Math.PI) / 180;
      const p = (a: number, k = 1): [number, number] => [w / 2 + (w / 2) * k * Math.cos(a), h / 2 + (h / 2) * k * Math.sin(a)];
      let sweep = a2 - a1; if (sweep <= 0) sweep += Math.PI * 2;
      const large = sweep > Math.PI ? 1 : 0; const [x1, y1] = p(a1), [x2, y2] = p(a1 + sweep);
      if (prst === 'arc') return { d: `M${f(x1)},${f(y1)} A${w / 2},${h / 2} 0 ${large} 1 ${f(x2)},${f(y2)}`, open: true };
      if (prst === 'blockArc') { const k = 1 - (A(2) / 50000); const [x3, y3] = p(a1 + sweep, k), [x4, y4] = p(a1, k); return { d: `M${f(x1)},${f(y1)} A${w / 2},${h / 2} 0 ${large} 1 ${f(x2)},${f(y2)} L${f(x3)},${f(y3)} A${f((w / 2) * k)},${f((h / 2) * k)} 0 ${large} 0 ${f(x4)},${f(y4)} Z` }; }
      return { d: `M${w / 2},${h / 2} L${f(x1)},${f(y1)} A${w / 2},${h / 2} 0 ${large} 1 ${f(x2)},${f(y2)} Z` };
    }
    case 'line': case 'straightConnector1': return { d: `M0,0 L${w},${h}`, open: true };
    case 'bentConnector2': return { d: `M0,0 H${w} V${h}`, open: true };
    case 'bentConnector3': case 'bentConnector4': case 'bentConnector5': {
      const x = (w * (adj[0] ?? 50000)) / 100000, y = (h * (adj[1] ?? 50000)) / 100000, x3 = (w * (adj[2] ?? 50000)) / 100000;
      return { d: `M0,0 H${f(x)} ${prst === 'bentConnector3' ? `V${h} H${w}` : prst === 'bentConnector4' ? `V${f(y)} H${w} V${h}` : `V${f(y)} H${f(x3)} V${h} H${w}`}`, open: true };
    }
    case 'curvedConnector2': return { d: `M0,0 C${f(w / 2)},0 ${w},${f(h / 2)} ${w},${h}`, open: true };
    case 'curvedConnector3': case 'curvedConnector4': case 'curvedConnector5': {
      const c = (...p: number[]) => ' C' + p.map(f).join(','); const x = (w * (adj[0] ?? 50000)) / 100000, y = (h * (adj[1] ?? 50000)) / 100000, x3 = (w * (adj[2] ?? 50000)) / 100000;
      if (prst === 'curvedConnector3') return { d: 'M0,0' + c(x / 2, 0, x, h / 4, x, h / 2) + c(x, h * 0.75, (w + x) / 2, h, w, h), open: true };
      const y1 = y / 2, y5 = (h + y) / 2; const head = 'M0,0' + c(x / 2, 0, x, y1 / 2, x, y1);
      if (prst === 'curvedConnector4') { const m = (w + x) / 2; return { d: head + c(x, (y1 + y) / 2, (x + m) / 2, y, m, y) + c((m + w) / 2, y, w, y5, w, h), open: true }; }
      const m = (x + x3) / 2; return { d: head + c(x, (y1 + y) / 2, (x + m) / 2, y, m, y) + c((m + x3) / 2, y, x3, (y5 + y) / 2, x3, y5) + c(x3, (y5 + h) / 2, (x3 + w) / 2, h, w, h), open: true };
    }
    case 'leftBracket': return { d: `M${w},0 Q0,0 0,${h * 0.1} V${h * 0.9} Q0,${h} ${w},${h}`, open: true };
    case 'rightBracket': return { d: `M0,0 Q${w},0 ${w},${h * 0.1} V${h * 0.9} Q${w},${h} 0,${h}`, open: true };
    case 'leftBrace': return { d: `M${w},0 Q${w / 2},0 ${w / 2},${h * 0.1} V${h * 0.4} Q${w / 2},${h / 2} 0,${h / 2} Q${w / 2},${h / 2} ${w / 2},${h * 0.6} V${h * 0.9} Q${w / 2},${h} ${w},${h}`, open: true };
    case 'rightBrace': return { d: `M0,0 Q${w / 2},0 ${w / 2},${h * 0.1} V${h * 0.4} Q${w / 2},${h / 2} ${w},${h / 2} Q${w / 2},${h / 2} ${w / 2},${h * 0.6} V${h * 0.9} Q${w / 2},${h} 0,${h}`, open: true };
    case 'bracketPair': { const r = (ss * A(0)) / 100000; return { d: `M${r},${h} A${r},${r} 0 0 1 0,${h - r} V${r} A${r},${r} 0 0 1 ${r},0 M${w - r},0 A${r},${r} 0 0 1 ${w},${r} V${h - r} A${r},${r} 0 0 1 ${w - r},${h}`, open: true }; }
    case 'diagStripe': { const x = (ss * A(0)) / 100000; return { d: poly([[0, x], [x, 0], [w, 0], [0, h]]) }; }
    case 'corner': { const x = (ss * A(1)) / 100000, y = (ss * A(0)) / 100000; return { d: poly([[0, 0], [x, 0], [x, h - y], [w, h - y], [w, h], [0, h]]) }; }
    case 'halfFrame': { const t = (ss * A(0)) / 100000; return { d: poly([[0, 0], [w, 0], [w - t, t], [t, t], [t, h - t], [0, h]]) }; }
    case 'smileyFace': return { d: ell(w / 2, h / 2, w / 2, h / 2), inner: `${ell(w * 0.35, h * 0.38, w * 0.05, h * 0.05)} ${ell(w * 0.65, h * 0.38, w * 0.05, h * 0.05)} M${w * 0.28},${h * 0.65} Q${w / 2},${h * 0.85} ${w * 0.72},${h * 0.65}` };
    default: return morePath(prst, w, h, adj) ?? { d: poly([[0, 0], [w, 0], [w, h], [0, h]]) };
  }
}
/** các hình đã vẽ đúng hình dạng (không cần nhãn "hiển thị gần đúng") */
export const isKnownPrst = (prst: string) => prst === 'rect' || prstPath(prst, 100, 100).d !== prstPath('rect', 100, 100).d || prst === 'flowChartProcess' || prst === 'actionButtonBlank' || !!morePath(prst, 100, 100, []);

/** đọc a:avLst → [adj, adj2…] */
export function adjOf(prstGeom: Element | null | undefined): number[] {
  const out: number[] = [];
  for (const gd of kids(kid(prstGeom, 'avLst'), 'gd')) {
    const n = at(gd, 'name') ?? ''; const m = /^adj(\d*)$/.exec(n); const v = /val\s+(-?\d+)/.exec(at(gd, 'fmla') ?? '');
    if (m && v) out[m[1] ? +m[1] - 1 : 0] = +v[1];
  }
  return out;
}

/* ---------- hình tự vẽ (custGeom) → đường SVG ---------- */
export function custPath(custGeom: Element, w: number, h: number): string {
  const out: string[] = [];
  for (const path of kids(kid(custGeom, 'pathLst'), 'path')) {
    const pw = atn(path, 'w') || w, ph = atn(path, 'h') || h; const sx = w / pw, sy = h / ph;
    const pt = (e: Element | null) => `${f((atn(e, 'x') ?? 0) * sx)},${f((atn(e, 'y') ?? 0) * sy)}`;
    let cur: [number, number] = [0, 0];
    for (const c of Array.from(path.children)) {
      const pts = kids(c, 'pt');
      switch (c.localName) {
        case 'moveTo': out.push('M' + pt(pts[0])); cur = [(atn(pts[0], 'x') ?? 0) * sx, (atn(pts[0], 'y') ?? 0) * sy]; break;
        case 'lnTo': out.push('L' + pt(pts[0])); cur = [(atn(pts[0], 'x') ?? 0) * sx, (atn(pts[0], 'y') ?? 0) * sy]; break;
        case 'cubicBezTo': out.push('C' + pts.map(pt).join(' ')); cur = [(atn(pts[2], 'x') ?? 0) * sx, (atn(pts[2], 'y') ?? 0) * sy]; break;
        case 'quadBezTo': out.push('Q' + pts.map(pt).join(' ')); cur = [(atn(pts[1], 'x') ?? 0) * sx, (atn(pts[1], 'y') ?? 0) * sy]; break;
        case 'arcTo': {
          const wR = (atn(c, 'wR') ?? 0) * sx, hR = (atn(c, 'hR') ?? 0) * sy; const st = ((atn(c, 'stAng') ?? 0) / 60000) * (Math.PI / 180), sw = ((atn(c, 'swAng') ?? 0) / 60000) * (Math.PI / 180);
          const cx = cur[0] - wR * Math.cos(st), cy = cur[1] - hR * Math.sin(st); const ex = cx + wR * Math.cos(st + sw), ey = cy + hR * Math.sin(st + sw);
          out.push(`A${f(wR)},${f(hR)} 0 ${Math.abs(sw) > Math.PI ? 1 : 0} ${sw > 0 ? 1 : 0} ${f(ex)},${f(ey)}`); cur = [ex, ey]; break;
        }
        case 'close': out.push('Z'); break;
      }
    }
  }
  return out.join(' ');
}
