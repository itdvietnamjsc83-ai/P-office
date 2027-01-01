/* =====================================================================
   Viền trang của Word (w:pgBorders) ↔ PageBorder của Writer
   - Đường: single, double, thickThinSmallGap… → kiểu nét tương ứng
   - Họa tiết (art, vd. basicWideInline): ánh xạ về kiểu nét gần nhất để vẽ,
     khi lưu ghi lại nguyên văn khối gốc nếu người dùng không sửa viền
   ===================================================================== */
import type { LineStyle, PageBorder } from './borders';
import { WORD_ART_IDS } from './border-arts';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
type Side = 't' | 'r' | 'b' | 'l';
const SIDE_TAG: Record<Side, string> = { t: 'top', r: 'right', b: 'bottom', l: 'left' };

/** w:val kiểu đường → kiểu nét Writer */
export const LINE_FROM_WORD: Record<string, LineStyle> = {
  single: 'single', thick: 'single', hairline: 'single', dotted: 'dotted', dashed: 'dashed', dashSmallGap: 'dashSmall',
  dotDash: 'dashDot', dotDotDash: 'dashDotDot', double: 'double', triple: 'triple',
  thickThinSmallGap: 'thickThinS', thinThickSmallGap: 'thinThickS', thinThickThinSmallGap: 'thinThickThinS',
  thickThinMediumGap: 'thickThinM', thinThickMediumGap: 'thinThickM', thinThickThinMediumGap: 'thinThickThinM',
  thickThinLargeGap: 'thickThinL', thinThickLargeGap: 'thinThickL', thinThickThinLargeGap: 'thinThickThinL',
  wave: 'wave', doubleWave: 'doubleWave', dashDotStroked: 'dashStroked', threeDEmboss: 'emboss3d', threeDEngrave: 'engrave3d',
  outset: 'outset', inset: 'inset',
};
export const LINE_TO_WORD: Record<LineStyle, string> = Object.fromEntries(
  Object.entries(LINE_FROM_WORD).filter(([k]) => k !== 'thick' && k !== 'hairline').map(([k, v]) => [v, k]),
) as Record<LineStyle, string>;

/** Viền họa tiết của Word (art) → nét gần nhất: [kiểu nét, tỷ lệ bề dày nét so với w:sz (pt)] */
const ART_AS_LINE: Record<string, [LineStyle, number]> = {
  basicWideInline: ['thickThinM', 1 / 3.2], basicWideOutline: ['thinThickM', 1 / 3.2], basicWideMidline: ['double', 1 / 3],
  basicThinLines: ['triple', 1 / 6], basicBlackDots: ['dotted', 1 / 2], basicWhiteDots: ['dotted', 1 / 3],
  basicBlackDashes: ['dashed', 1 / 2.5], basicWhiteDashes: ['dashed', 1 / 3], basicBlackSquares: ['dashSmall', 1 / 2], basicWhiteSquares: ['dashSmall', 1 / 3],
  doubleD: ['double', 1 / 3], doubleDiamonds: ['double', 1 / 3], thinThickThin: ['thinThickThinM', 1 / 3.5], twistedLines1: ['doubleWave', 1 / 4], twistedLines2: ['doubleWave', 1 / 4],
  waveline: ['wave', 1 / 3], zigZag: ['wave', 1 / 3], zigZagStitch: ['wave', 1 / 3], dashDotStroked: ['dashStroked', 1 / 3], shadowedSquares: ['dashSmall', 1 / 2],
  checkedBarBlack: ['dashSmall', 1 / 2], checkedBarColor: ['dashSmall', 1 / 2], triangleParty: ['dashSmall', 1 / 2], triangles: ['dashSmall', 1 / 2],
};
/** Họa tiết Word có hình gần với họa tiết riêng của P.Office */
const ART_AS_ART: Record<string, string> = {
  stars: 'sao', starsBlack: 'sao', stars3d: 'sao', starsShadowed: 'sao', starsTop: 'sao', hearts: 'tim', heartBalloon: 'tim', heartGray: 'tim',
  flowersDaisies: 'hoa', flowersTiny: 'hoa', flowersModern1: 'hoa', flowersModern2: 'hoa', flowersBlockPrint: 'hoa', flowersPansy: 'hoa', flowersRedRose: 'hoa', flowersRoses: 'hoa', flowersTeacup: 'hoa',
  diamondsGray: 'thoi', triangle1: 'rangcua', triangle2: 'rangcua', sawtooth: 'rangcua', sawtoothGray: 'rangcua', vine: 'la', tribal1: 'la', tribal2: 'la', palmsColor: 'la', palmsBlack: 'la',
  chainLink: 'xich', circlesLines: 'cham', circlesRectangles: 'cham', confetti: 'cham', confettiDots: 'cham', confettiOutline: 'cham', dotDot: 'cham', sun: 'trongdong', weavingBraid: 'xich', weavingRibbon: 'xich',
};
/** Họa tiết riêng của P.Office → họa tiết Word gần nhất khi lưu */
const ART_TO_WORD: Record<string, string> = { sao: 'stars', tim: 'hearts', hoa: 'flowersDaisies', hoamai: 'flowersDaisies', sen: 'flowersTiny', la: 'vine', cham: 'confettiDots', thoi: 'diamondsGray', rangcua: 'sawtooth', xich: 'chainLink', trongdong: 'sun', song: 'waveline', may: 'twistedLines1', meander: 'weavingAngles' };

/* Nét ghép dày–mảnh: tên của Word tính theo CHIỀU TỪ PHẢI SANG TRÁI / TỪ DƯỚI LÊN TRÊN – cạnh trên/trái ghi thinThick… và cạnh dưới/phải ghi
   thickThin… đều là nét DÀY ở ngoài (đo trên bản in PDF). LineStyle của P.Office gọi theo thứ tự từ mép ngoài vào trong */
export const flipPair = (v: string) => (/^thickThin(?!Thick)/.test(v) ? v.replace('thickThin', 'thinThick') : /^thinThick(?!Thin)/.test(v) ? v.replace('thinThick', 'thickThin') : v);

const attr = (el: Element | null, name: string) => el?.getAttributeNS(W_NS, name) ?? el?.getAttribute('w:' + name) ?? null;

export const artSig = (b: PageBorder) => `${b.line}|${b.width}|${b.art}|${b.artWidth}`;

export const isLineVal = (v: string) => v in LINE_FROM_WORD;

/** Đọc w:pgBorders (phần tử) → PageBorder; null nếu không có cạnh nào */
export function readPgBorders(pg: Element | null | undefined): PageBorder | null {
  if (!pg) return null;
  const sideEl = (sd: Side) => Array.from(pg.children).find((c) => c.localName === SIDE_TAG[sd]) ?? null;
  const present = (['t', 'r', 'b', 'l'] as Side[]).filter((sd) => { const v = attr(sideEl(sd), 'val'); return !!v && v !== 'none' && v !== 'nil'; });
  if (!present.length) return null;
  const main = sideEl(present.includes('t') ? 't' : present[0])!;
  const val = attr(main, 'val')!;
  const sz = +(attr(main, 'sz') ?? 4);
  const colRaw = attr(main, 'color');
  const color = colRaw && /^[0-9a-f]{6}$/i.test(colRaw) ? '#' + colRaw.toUpperCase() : '#000000';
  const offsetFrom = attr(pg, 'offsetFrom') === 'page' ? 'edge' : 'text';
  const space = (sd: Side) => { const v = attr(sideEl(sd), 'space'); return v === null ? (offsetFrom === 'edge' ? 24 : 4) : Math.min(31, +v || 0); };
  const offsets = { t: space('t'), r: space('r'), b: space('b'), l: space('l') };
  const disp = attr(pg, 'display');
  const b: PageBorder = {
    setting: present.length < 4 ? 'custom' : attr(main, 'shadow') === '1' || attr(main, 'shadow') === 'true' ? 'shadow' : 'box',
    line: 'single', color, width: Math.max(0.25, sz / 8), art: null, artWidth: Math.max(1, Math.min(31, sz)), corner: null,
    sides: { t: present.includes('t'), r: present.includes('r'), b: present.includes('b'), l: present.includes('l') },
    measure: offsetFrom, offset: offsets.t, offsets, pages: disp === 'firstPage' ? 'first' : disp === 'notFirstPage' ? 'notFirst' : 'all',
  };
  if (val in LINE_FROM_WORD) {
    b.line = LINE_FROM_WORD[present[0] === 't' || present[0] === 'l' ? flipPair(val) : val];
    if (val === 'thick') b.width = Math.max(b.width, 2.25);
  } else if (WORD_ART_IDS.has(val)) { b.art = val; b.wordArt = { val, sz, sig: artSig(b) };
  } else if (val in ART_AS_ART) {
    b.art = ART_AS_ART[val]; b.wordArt = { val, sz, sig: artSig(b) };
  } else {
    // viền họa tiết: w:sz là bề rộng (pt) của dải họa tiết → vẽ bằng nét gần nhất có cùng bề rộng
    const [ls, k] = ART_AS_LINE[val] ?? ['double', 1 / 3];
    b.line = ls; b.width = Math.max(0.5, sz * k); b.wordArt = { val, sz, sig: artSig(b) };
  }
  return b;
}

export function readPgBordersXml(sectXml: string | undefined | null): PageBorder | null {
  if (!sectXml || !sectXml.includes('pgBorders')) return null;
  const m = sectXml.match(/<w:pgBorders[\s\S]*?<\/w:pgBorders>/);
  if (!m) return null;
  const doc = new DOMParser().parseFromString(`<r xmlns:w="${W_NS}">${m[0]}</r>`, 'application/xml');
  return readPgBorders(doc.documentElement.firstElementChild);
}

/** Viền trang của section kết thúc tại một dấu ngắt: viền đặt trong P.Office (data-pgb) trước, không có thì viền trong sectPr gốc (data-sect) */
export function brkBorder(el: Element | null | undefined): PageBorder | null {
  const v = el?.getAttribute('data-pgb');
  if (v) { try { return JSON.parse(v) as PageBorder; } catch { /* hỏng → dùng sectPr gốc */ } }
  return readPgBordersXml(el?.getAttribute('data-sect'));
}

/** PageBorder → <w:pgBorders>…</w:pgBorders> ('' nếu không viền) */
export function pgBordersXml(b: PageBorder | undefined | null): string {
  if (!b || b.setting === 'none') return '';
  const sides = b.setting === 'custom' ? b.sides : { t: true, r: true, b: true, l: true };
  const col = (b.color || '#000000').replace('#', '').toUpperCase().slice(0, 6) || 'auto';
  // họa tiết gốc của Word còn nguyên (người dùng chưa đổi nét) → ghi lại đúng mã và bề rộng gốc
  const keepArt = b.wordArt && b.wordArt.sig === artSig(b) ? b.wordArt : null;
  const val = keepArt ? keepArt.val : b.art ? ART_TO_WORD[b.art] ?? (WORD_ART_IDS.has(b.art) ? b.art : 'stars') : LINE_TO_WORD[b.line] ?? 'single';
  const sz = keepArt ? keepArt.sz : b.art ? Math.round(Math.max(1, Math.min(31, b.artWidth))) : Math.round(Math.max(2, Math.min(96, b.width * 8)));
  const off = (sd: Side) => Math.round(Math.max(0, Math.min(31, b.offsets ? b.offsets[sd] : b.offset)));
  const shadow = b.setting === 'shadow' ? ' w:shadow="1"' : '';
  const disp = b.pages === 'first' ? ' w:display="firstPage"' : b.pages === 'notFirst' ? ' w:display="notFirstPage"' : '';
  const from = b.measure === 'edge' ? ' w:offsetFrom="page"' : '';
  const one = (sd: Side) => (sides[sd] ? `<w:${SIDE_TAG[sd]} w:val="${sd === 't' || sd === 'l' ? flipPair(val) : val}" w:sz="${sz}" w:space="${off(sd)}" w:color="${col}"${shadow}/>` : '');
  return `<w:pgBorders${disp}${from}>${one('t')}${one('l')}${one('b')}${one('r')}</w:pgBorders>`;
}

/** Thay/xóa khối w:pgBorders trong sectPr thô (giữ đúng thứ tự phần tử theo lược đồ) */
export function withPgBorders(sectXml: string, pgb: string): string {
  let x = sectXml.replace(/<w:pgBorders[\s\S]*?<\/w:pgBorders>|<w:pgBorders[^>]*\/>/g, '');
  if (!pgb) return x;
  const after = x.match(/<w:paperSrc[^>]*\/>/) ?? x.match(/<w:pgMar[^>]*\/>/) ?? x.match(/<w:pgSz[^>]*\/>/);
  if (after && after.index !== undefined) x = x.slice(0, after.index + after[0].length) + pgb + x.slice(after.index + after[0].length);
  else x = x.replace(/^(<w:sectPr[^>]*>)/, `$1${pgb}`);
  return x;
}

export const sameBorder = (a: PageBorder | null | undefined, b: PageBorder | null | undefined) =>
  JSON.stringify(a && a.setting !== 'none' ? a : null) === JSON.stringify(b && b.setting !== 'none' ? b : null);
