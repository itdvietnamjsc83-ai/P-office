/* =====================================================================
   Bộ đọc DOCX → HTML theo quy ước của Writer.
   Nguyên tắc: thành phần chưa hỗ trợ vẫn hiển thị (giữ chỗ hoặc nội dung chữ),
   không báo lỗi, XML gốc được giữ để ghi lại nguyên vẹn.
   ===================================================================== */
import type { HeadNumSpec } from './textfmt';
import type { StyleDef as UserStyle, StyleFont, StylePara } from './styles';
import { lhCss, lhWord } from './lineh';
import { readPgBorders } from './pgborders';
import { VARIANTS, buildSecs, hfTypes, linkNone, secSig, type SecData } from './sections';
import JSZip from 'jszip';
import { DEFAULT_SETUP_BASE, PAPERS } from './layout';
import type { PageSetup } from './layout';
import type { NumFmt } from './textfmt';
import { CHART_REL, readChart } from '../ooxml/chart-xml';
import { chartSvg, encodeSpec } from './chart';
import {
  type DocComment, type DocxFile, type HF, type HFAll, type Rel, type Slots,
  BORDER_VAL_TO_CSS, HIGHLIGHTS, MIME, NUMFMT_TO_CSS, REL, at, atn, bytesToB64, dirOf, emuToPx, escHtml, joinPath, kid, kids, onOff, parseXml, readRels, relsPath, ser, twToMm, twToPt,
} from './docx-common';

type StyleDef = { id: string; type: string; basedOn?: string; name?: string; pPr: Element | null; rPr: Element | null; tblPr?: Element | null; next?: string; outline?: number; custom?: boolean; quick?: boolean; link?: string; auto?: boolean };
type Lvl = { fmt: string; text: string; start: number; left: number; hanging: number; rPr: Element | null };
type Ctx = {
  zip: JSZip; rels: Rel[]; partDir: string;
  styles: Map<string, StyleDef>; defRPr: Element | null; defPPr: Element | null; theme: { major: string; minor: string };
  nums: Map<string, Lvl[]>; // numId → levels
  headNum?: HeadNumSpec | null; // đánh số đề mục lấy từ danh sách nhiều cấp nối với Heading 1–3
  footnotes: Map<string, string>; endnotes: Map<string, string>; fnOrder: string[];
  comments: Map<string, DocComment>; openCmts: Set<string>; cmtQuote: Map<string, string>;
  authors: Map<string, number>;
  objs: Record<string, string>; unsupported: Map<string, number>;
  numFmts: Map<string, NumFmt>;
  images: Map<string, string>; // rId → data URL
  charts: Map<string, string>; // rId → XML phần biểu đồ
  normal: { font: string; size: number; before: number; after: number; lh: number };
  fnCounter: number;
  styleNums: Map<string, { numId: string; ilvl: number }>; // kiểu người dùng có đánh số trong định nghĩa kiểu
  secEls: Element[]; // sectPr của các dấu ngắt section theo thứ tự xuất hiện
};

const SEC_TYPES: Record<string, string> = { nextPage: 'sec-next', continuous: 'sec-cont', evenPage: 'sec-even', oddPage: 'sec-odd' };

/* ---------- tiện ích ---------- */
const unsup = (c: Ctx, k: string) => c.unsupported.set(k, (c.unsupported.get(k) ?? 0) + 1);
const keepObj = (c: Ctx, el: Element, kind: string, label: string, extra = ''): string => {
  const id = 'k' + (Object.keys(c.objs).length + 1);
  c.objs[id] = ser(el);
  unsup(c, kind);
  return `<span class="kobj" contenteditable="false" data-kobj="${id}" title="${escHtml(kind)} – giữ nguyên khi lưu"${extra}>${label}</span>`;
};
const styleCss = (m: Record<string, string>) => Object.entries(m).filter(([, v]) => v !== '' && v !== undefined).map(([k, v]) => `${k}:${v}`).join(';');

/* ---------- kiểu (styles.xml) ---------- */
function loadStyles(xml: string | undefined, c: Ctx) {
  if (!xml) return;
  const d = parseXml(xml);
  const root = d.documentElement;
  const dd = kid(root, 'docDefaults');
  c.defRPr = kid(kid(dd, 'rPrDefault'), 'rPr');
  c.defPPr = kid(kid(dd, 'pPrDefault'), 'pPr');
  for (const s of kids(root, 'style')) {
    const id = at(s, 'styleId') ?? '';
    const pPr = kid(s, 'pPr');
    c.styles.set(id, { id, type: at(s, 'type') ?? 'paragraph', basedOn: at(kid(s, 'basedOn'), 'val'), name: at(kid(s, 'name'), 'val'), pPr, rPr: kid(s, 'rPr'), tblPr: kid(s, 'tblPr'), next: at(kid(s, 'next'), 'val'), outline: atn(kid(pPr, 'outlineLvl'), 'val'), custom: at(s, 'customStyle') === '1', quick: !!kid(s, 'qFormat'), link: at(kid(s, 'link'), 'val'), auto: !!kid(s, 'autoRedefine') });
  }
}
const chain = (c: Ctx, id?: string): StyleDef[] => { const out: StyleDef[] = []; const seen = new Set<string>(); while (id && !seen.has(id)) { seen.add(id); const s = c.styles.get(id); if (!s) break; out.unshift(s); id = s.basedOn; } return out; };
const defaultParaStyle = (c: Ctx) => { for (const s of c.styles.values()) if (s.type === 'paragraph' && (s.id === 'Normal' || (s as unknown as { def?: boolean }).def)) return s.id; return 'Normal'; };

/* ---------- rPr → CSS ---------- */
type RunCss = Record<string, string>;
function fontName(rf: Element | null, c: Ctx): string | undefined {
  if (!rf) return undefined;
  const th = at(rf, 'asciiTheme') ?? at(rf, 'hAnsiTheme');
  if (th) return /major/i.test(th) ? c.theme.major : c.theme.minor;
  return at(rf, 'ascii') ?? at(rf, 'hAnsi') ?? at(rf, 'cs') ?? at(rf, 'eastAsia');
}
function applyRPr(rPr: Element | null, css: RunCss, c: Ctx) {
  if (!rPr) return;
  const b = kid(rPr, 'b'); if (b) css['font-weight'] = onOff(b) ? 'bold' : 'normal';
  const i = kid(rPr, 'i'); if (i) css['font-style'] = onOff(i) ? 'italic' : 'normal';
  const u = kid(rPr, 'u'); if (u) { const v = at(u, 'val'); css['text-decoration-u'] = v && v !== 'none' ? 'underline' : 'none'; }
  const st = kid(rPr, 'strike') ?? kid(rPr, 'dstrike'); if (st) css['text-decoration-s'] = onOff(st) ? 'line-through' : 'none';
  const va = at(kid(rPr, 'vertAlign'), 'val'); if (va) css['vertical-align'] = va === 'superscript' ? 'super' : va === 'subscript' ? 'sub' : 'baseline';
  const sz = atn(kid(rPr, 'sz'), 'val'); if (sz) css['font-size'] = sz / 2 + 'pt';
  const col = at(kid(rPr, 'color'), 'val'); if (col && col !== 'auto') css.color = '#' + col;
  const f = fontName(kid(rPr, 'rFonts'), c); if (f) css['font-family'] = f;
  const hl = at(kid(rPr, 'highlight'), 'val'); if (hl) css['background-color'] = hl === 'none' ? '' : '#' + (HIGHLIGHTS[hl] ?? 'FFFF00');
  const shd = kid(rPr, 'shd'); if (shd) { const fill = at(shd, 'fill'); if (fill && fill !== 'auto') css['background-color'] = '#' + fill; }
  const caps = kid(rPr, 'caps'); if (caps) css['text-transform'] = onOff(caps) ? 'uppercase' : 'none';
  const sc = kid(rPr, 'smallCaps'); if (sc) css['font-variant'] = onOff(sc) ? 'small-caps' : 'normal';
  const sp = atn(kid(rPr, 'spacing'), 'val'); if (sp) css['letter-spacing'] = twToPt(sp) + 'pt';
  const van = kid(rPr, 'vanish'); if (van && onOff(van)) css.display = 'none';
}
function runCss(c: Ctx, pStyle: string | undefined, rStyle: string | undefined, rPr: Element | null, base: RunCss): RunCss {
  const css: RunCss = {};
  for (const s of chain(c, pStyle)) applyRPr(s.rPr, css, c);
  for (const s of chain(c, rStyle)) applyRPr(s.rPr, css, c);
  applyRPr(rPr, css, c);
  // chỉ giữ khác biệt so với nền (mặc định tài liệu + kiểu đoạn)
  const out: RunCss = {};
  for (const [k, v] of Object.entries(css)) if (base[k] !== v) out[k] = v;
  return out;
}
const runCssToHtml = (css: RunCss): { open: string; close: string } => {
  const dec = [css['text-decoration-u'], css['text-decoration-s']].filter((x) => x && x !== 'none');
  const m: RunCss = { ...css };
  delete m['text-decoration-u']; delete m['text-decoration-s'];
  if (dec.length) m['text-decoration'] = dec.join(' ');
  else if (css['text-decoration-u'] === 'none' || css['text-decoration-s'] === 'none') m['text-decoration'] = 'none';
  let open = '', close = '';
  if (m['font-weight'] === 'bold') { open += '<b>'; close = '</b>' + close; delete m['font-weight']; }
  if (m['font-style'] === 'italic') { open += '<i>'; close = '</i>' + close; delete m['font-style']; }
  if (m['vertical-align'] === 'super') { open += '<sup>'; close = '</sup>' + close; delete m['vertical-align']; }
  if (m['vertical-align'] === 'sub') { open += '<sub>'; close = '</sub>' + close; delete m['vertical-align']; }
  if (m['text-decoration'] === 'underline') { open += '<u>'; close = '</u>' + close; delete m['text-decoration']; }
  if (m['text-decoration'] === 'line-through') { open += '<s>'; close = '</s>' + close; delete m['text-decoration']; }
  if (m['font-size']) m['font-size'] = m['font-size'];
  const s = styleCss(m);
  if (s) { open += `<span style="${escHtml(s)}">`; close = '</span>' + close; }
  return { open, close };
};

/* ---------- pPr → CSS ---------- */
type ParaInfo = { css: Record<string, string>; tag: string; cls: string[]; attrs: Record<string, string>; numId?: string; ilvl: number; style?: string; sect?: Element | null };
function applyPPr(pPr: Element | null, p: ParaInfo) {
  if (!pPr) return;
  const jc = at(kid(pPr, 'jc'), 'val');
  if (jc) p.css['text-align'] = jc === 'both' || jc === 'distribute' ? 'justify' : jc === 'center' ? 'center' : jc === 'right' || jc === 'end' ? 'right' : 'left';
  const ind = kid(pPr, 'ind');
  if (ind) {
    const l = atn(ind, 'left') ?? atn(ind, 'start'); if (l !== undefined) p.css['margin-left'] = twToPt(l) + 'pt';
    const r = atn(ind, 'right') ?? atn(ind, 'end'); if (r !== undefined) p.css['margin-right'] = twToPt(r) + 'pt';
    const fl = atn(ind, 'firstLine'); if (fl !== undefined) p.css['text-indent'] = twToPt(fl) + 'pt';
    const hg = atn(ind, 'hanging'); if (hg !== undefined) p.css['text-indent'] = -twToPt(hg) + 'pt';
  }
  const sp = kid(pPr, 'spacing');
  if (sp) {
    const b = atn(sp, 'before'); if (b !== undefined) p.css['margin-top'] = twToPt(b) + 'pt';
    const a = atn(sp, 'after'); if (a !== undefined) p.css['margin-bottom'] = twToPt(a) + 'pt';
    const ln = atn(sp, 'line'); const rule = at(sp, 'lineRule') ?? 'auto';
    // bội số (auto) theo đơn vị Word: dòng đơn = chiều cao tự nhiên của phông (--lhf), không bằng cỡ chữ
    if (ln !== undefined) p.css['line-height'] = rule === 'auto' ? lhCss(ln / 240) : rule === 'atLeast' ? `max(1.2em, ${twToPt(ln)}pt)` : twToPt(ln) + 'pt';
  }
  if (kid(pPr, 'keepNext') && onOff(kid(pPr, 'keepNext'))) p.attrs['data-keep'] = '1';
  const tabs = kid(pPr, 'tabs');
  if (tabs) {
    const list = kids(tabs, 'tab').filter((t) => at(t, 'val') !== 'clear' && atn(t, 'pos') !== undefined).map((t) => {
      const v = at(t, 'val'), ld = at(t, 'leader');
      return { pos: Math.round(((atn(t, 'pos') ?? 0) / 566.929) * 100) / 100, align: v === 'center' ? 'center' : v === 'right' || v === 'end' || v === 'decimal' ? 'right' : 'left', leader: ld === 'dot' || ld === 'middleDot' ? 'dots' : ld === 'hyphen' ? 'dash' : ld === 'underscore' || ld === 'heavy' ? 'line' : 'none' };
    });
    if (list.length) p.attrs['data-tabs'] = JSON.stringify(list); else delete p.attrs['data-tabs'];
  }
  if (kid(pPr, 'pageBreakBefore') && onOff(kid(pPr, 'pageBreakBefore'))) p.attrs['data-pbb'] = '1';
  const shd = kid(pPr, 'shd'); if (shd) { const fill = at(shd, 'fill'); if (fill && fill !== 'auto') p.css['background-color'] = '#' + fill; }
  const bdr = kid(pPr, 'pBdr');
  if (bdr) for (const side of ['top', 'bottom', 'left', 'right']) { const b = kid(bdr, side); if (b) { const v = BORDER_VAL_TO_CSS[at(b, 'val') ?? 'single'] ?? 'solid'; if (v !== 'none') p.css['border-' + side] = `${Math.max(1, Math.round((atn(b, 'sz') ?? 4) / 8 * 1.33))}px ${v} #${(at(b, 'color') ?? '000000').replace('auto', '000000')}`; } }
  const numPr = kid(pPr, 'numPr');
  if (numPr) { const id = at(kid(numPr, 'numId'), 'val'); if (id && id !== '0') { p.numId = id; p.ilvl = atn(kid(numPr, 'ilvl'), 'val') ?? 0; } else if (id === '0') { p.numId = undefined; } }
  const ol = atn(kid(pPr, 'outlineLvl'), 'val'); if (ol !== undefined && ol < 9) p.attrs['data-ol'] = String(ol + 1);
  const sect = kid(pPr, 'sectPr'); if (sect) p.sect = sect;
}
function paraInfo(c: Ctx, pPr: Element | null): ParaInfo {
  const p: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 };
  const styleId = at(kid(pPr, 'pStyle'), 'val');
  p.style = styleId;
  const st = chain(c, styleId);
  for (const s of st) applyPPr(s.pPr, p);
  const styleNum = p.numId;
  applyPPr(pPr, p);
  // kiểu người dùng có đánh số trong định nghĩa kiểu (không do đoạn tự đặt) → đánh số theo kiểu của P.Office, không đổi thành danh sách
  if (styleId && styleNum && p.numId === styleNum && !kid(kid(pPr, 'numPr'), 'numId') && c.styles.get(styleId)?.custom && c.nums.has(styleNum)) {
    if (!c.styleNums.has(styleId)) c.styleNums.set(styleId, { numId: styleNum, ilvl: p.ilvl });
    p.numId = undefined;
  }
  // bỏ giá trị trùng với mặc định của Normal (đã đưa vào biến tài liệu)
  const norm = chain(c, defaultParaStyle(c));
  const nd: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 };
  applyPPr(c.defPPr, nd); for (const s of norm) applyPPr(s.pPr, nd);
  for (const k of Object.keys(p.css)) if (nd.css[k] === p.css[k] && !styleId) delete p.css[k];
  const name = (st[st.length - 1]?.name ?? styleId ?? '').toLowerCase().replace(/\s+/g, '');
  const m = name.match(/^heading(\d)$/) ?? (styleId ?? '').toLowerCase().match(/^heading(\d)$/);
  const outline = m ? +m[1] : st.find((s) => s.outline !== undefined)?.outline !== undefined ? (st.find((s) => s.outline !== undefined)!.outline! + 1) : undefined;
  if (name === 'title' || styleId === 'Title') { p.tag = 'h1'; p.cls.push('title'); }
  else if (outline !== undefined && outline >= 1 && outline <= 9 && (m || name.startsWith('heading'))) { if (outline <= 3) p.tag = 'h' + outline; else p.attrs['data-outline'] = String(Math.min(9, outline)); }
  else if (name === 'caption') p.cls.push('caption');
  // kiểu tự tạo có cấp dàn ý (đề mục tự đặt) → vào mục lục, dẫn hướng, đánh số đề mục
  else if (outline !== undefined && outline >= 1 && outline <= 9 && styleId && c.styles.get(styleId)?.custom) p.attrs['data-outline'] = String(outline);
  else if (styleId === 'Quote') p.tag = 'blockquote';
  if (styleId && !['Normal', 'Title', 'Caption', 'ListParagraph', 'Quote'].includes(styleId) && !m) p.attrs['data-ps'] = styleId;
  delete p.attrs['data-ol'];
  return p;
}
const paraBaseCss = (c: Ctx, pStyle: string | undefined): RunCss => {
  const css: RunCss = {};
  applyRPr(c.defRPr, css, c);
  for (const s of chain(c, defaultParaStyle(c))) applyRPr(s.rPr, css, c);
  // nền của đoạn: kiểu đoạn áp dụng cho mọi run → đưa lên thẻ đoạn
  const pc: RunCss = { ...css };
  for (const s of chain(c, pStyle)) applyRPr(s.rPr, pc, c);
  return pc;
};

/* ---------- kiểu người dùng → định nghĩa kiểu của P.Office (ngăn Kiểu, bộ sưu tập) ---------- */
const BUILTIN_STYLE_IDS = new Set(['Normal', 'Heading1', 'Heading2', 'Heading3', 'Title', 'Caption', 'Quote']);
const ptOf = (v?: string) => (v && /pt$/.test(v) ? parseFloat(v) : undefined);
const r2 = (n: number) => Math.round(n * 100) / 100;
function styleParaOf(p: ParaInfo): StylePara {
  const o: StylePara = {}, css = p.css;
  if (css['text-align']) o.align = css['text-align'];
  const ml = ptOf(css['margin-left']); if (ml !== undefined) o.left = r2(ml / 28.3465);
  const mr = ptOf(css['margin-right']); if (mr !== undefined) o.right = r2(mr / 28.3465);
  const ti = ptOf(css['text-indent']); if (ti !== undefined) o.first = r2(ti / 28.3465);
  const mt = ptOf(css['margin-top']); if (mt !== undefined) o.before = mt;
  const mb = ptOf(css['margin-bottom']); if (mb !== undefined) o.after = mb;
  const lh = css['line-height'];
  if (lh) { const m = lh.match(/\*\s*([\d.]+)\)/); if (m) o.ls = +m[1]; else { const least = lh.match(/,\s*([\d.]+)pt\)/); const e = least ? +least[1] : ptOf(lh); if (e) o.exact = e; } }
  if (p.attrs['data-keep']) o.keepNext = true;
  if (p.attrs['data-tabs']) { try { o.tabs = JSON.parse(p.attrs['data-tabs']); } catch { /* bỏ qua */ } }
  const bd = parseBorder(css); if (bd) o.border = bd;
  if (css['background-color']) o.shade = css['background-color'];
  return o;
}
function styleFontOf(r: RunCss): StyleFont {
  const o: StyleFont = {};
  if (r['font-family']) o.family = r['font-family'];
  const sz = ptOf(r['font-size']); if (sz) o.size = sz;
  if (r['font-weight']) o.bold = r['font-weight'] === 'bold';
  if (r['font-style']) o.italic = r['font-style'] === 'italic';
  if (r['text-decoration-u']) o.underline = r['text-decoration-u'] === 'underline';
  if (r.color) o.color = r.color;
  if (r['text-transform']) o.caps = r['text-transform'] === 'uppercase';
  if (r['text-decoration-s']) o.strike = r['text-decoration-s'] === 'line-through';
  if (r['font-variant']) o.smallCaps = r['font-variant'] === 'small-caps';
  const ls = ptOf(r['letter-spacing']); if (ls) o.spacing = ls;
  return o;
}
/** Kiểu ký tự người dùng của run: kiểu ký tự tự tạo, hoặc phần ký tự của kiểu liên kết ("…Char" → kiểu đoạn) */
function userCharStyle(c: Ctx, rStyle: string | undefined): string | undefined {
  const s = rStyle ? c.styles.get(rStyle) : undefined;
  if (!s || s.type !== 'character') return undefined;
  if (s.link) { const ps = c.styles.get(s.link); return ps?.custom && ps.type === 'paragraph' ? ps.id : undefined; }
  return s.custom ? s.id : undefined;
}
const parseBorder = (css: Record<string, string>): StylePara['border'] => {
  const side = (k: string) => css['border-' + k]?.match(/^([\d.]+)px\s+(\w+)\s+(#[0-9a-fA-F]{6})/);
  const t = side('top'), b = side('bottom'), l = side('left'), r = side('right');
  const any = t ?? b ?? l ?? r;
  if (!any) return undefined;
  const sides = t && b && l && r ? 'box' : t && b ? 'topbottom' : t ? 'top' : b ? 'bottom' : 'left';
  const st = any[2] === 'double' || any[2] === 'dashed' || any[2] === 'dotted' ? any[2] : 'solid';
  return { sides, style: st, width: Math.round((+any[1] / 1.33) * 4) / 4 || 0.75, color: any[3].toLowerCase() };
};
const numOf = (c: Ctx, n: { numId: string; ilvl: number } | undefined): StylePara['num'] => {
  const l = n ? c.nums.get(n.numId)?.[n.ilvl] : undefined;
  if (!l) return undefined;
  if (l.fmt === 'bullet') return { kind: 'bullet', sym: bulletOf(l.text) ?? l.text ?? '•' };
  const [before, after] = (l.text || '%1.').split(/%\d/);
  return { kind: 'number', fmt: NUMFMT_TO_CSS[l.fmt] && NUMFMT_TO_CSS[l.fmt] !== 'disc' ? NUMFMT_TO_CSS[l.fmt] : 'decimal', before: before ?? '', after: after ?? '', start: l.start };
};
/** Kiểu đoạn của tệp mà tài liệu dùng (data-ps) hoặc kiểu người dùng hiện trong bộ sưu tập (qFormat) */
function userStylesOf(c: Ctx, html: string): UserStyle[] {
  const unesc = (v: string) => v.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
  const used = new Set([...Array.from(html.matchAll(/data-ps="([^"]+)"/g)), ...Array.from(html.matchAll(/data-cs="([^"]+)"/g))].map((m) => unesc(m[1])));
  const norm = defaultParaStyle(c);
  const linkedChar = (s: StyleDef) => (s.link ? c.styles.get(s.link)?.type === 'character' : false);
  const list = Array.from(c.styles.values()).filter((s) => !BUILTIN_STYLE_IDS.has(s.id) && s.id !== norm && (
    (s.type === 'paragraph' && (used.has(s.id) || (s.custom && s.quick))) ||
    (s.type === 'character' && s.custom && !s.link && (used.has(s.id) || s.quick))));
  const ids = new Set(list.map((s) => s.id));
  return list.map((s): UserStyle => {
    const r: RunCss = {};
    if (s.type === 'character') {
      for (const x of chain(c, s.id)) applyRPr(x.rPr, r, c);
      return { id: s.id, name: s.name ?? s.id, type: 'char', font: styleFontOf(r), para: {}, quick: !!s.quick };
    }
    const p: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 };
    for (const x of chain(c, s.id)) { if (x.id === norm) continue; applyPPr(x.pPr, p); applyRPr(x.rPr, r, c); }
    const para = styleParaOf(p);
    const num = numOf(c, c.styleNums.get(s.id)); if (num) para.num = num;
    const ol = chain(c, s.id).reduce<number | undefined>((a, x) => (x.outline !== undefined ? x.outline : a), undefined);
    if (ol !== undefined) para.outline = ol >= 0 && ol <= 8 ? ol + 1 : 0;
    return { id: s.id, name: s.name ?? s.id, type: s.custom && s.custom && linkedChar(s) ? 'linked' : 'para', base: 'Normal', next: s.next && (s.next === s.id || ids.has(s.next) || BUILTIN_STYLE_IDS.has(s.next)) ? s.next : undefined, font: styleFontOf(r), para, quick: !!s.quick, auto: s.auto || undefined };
  });
}

/* ---------- đánh số (numbering.xml) ---------- */
function loadNumbering(xml: string | undefined, c: Ctx) {
  if (!xml) return;
  const d = parseXml(xml);
  const root = d.documentElement;
  const abs = new Map<string, Lvl[]>();
  for (const a of kids(root, 'abstractNum')) {
    const lv: Lvl[] = [];
    for (const l of kids(a, 'lvl')) {
      const ind = kid(kid(l, 'pPr'), 'ind');
      lv[atn(l, 'ilvl') ?? 0] = { fmt: at(kid(l, 'numFmt'), 'val') ?? 'decimal', text: at(kid(l, 'lvlText'), 'val') ?? '', start: atn(kid(l, 'start'), 'val') ?? 1, left: atn(ind, 'left') ?? 720, hanging: atn(ind, 'hanging') ?? 360, rPr: kid(l, 'rPr') };
    }
    abs.set(at(a, 'abstractNumId') ?? '', lv);
  }
  for (const n of kids(root, 'num')) {
    const aid = at(kid(n, 'abstractNumId'), 'val') ?? '';
    const lv = (abs.get(aid) ?? []).map((l) => ({ ...l }));
    for (const o of kids(n, 'lvlOverride')) { const i = atn(o, 'ilvl') ?? 0; const so = atn(kid(o, 'startOverride'), 'val'); if (so !== undefined && lv[i]) lv[i].start = so; const l = kid(o, 'lvl'); if (l && lv[i]) { const f = at(kid(l, 'numFmt'), 'val'); if (f) lv[i].fmt = f; const t = at(kid(l, 'lvlText'), 'val'); if (t) lv[i].text = t; } }
    c.nums.set(at(n, 'numId') ?? '', lv);
  }
}
/** Ký hiệu dấu đầu dòng của Word → ký tự Unicode (phông Symbol/Wingdings dùng vùng riêng F0xx) */
const PUA_BULLET: Record<number, string> = { 0xf0b7: '•', 0xf0a7: '▪', 0xf0d8: '➢', 0xf0fc: '✓', 0xf076: '❖', 0xf06e: '■', 0xf071: '❑', 0xf0a8: '◆', 0xf0e0: '→', 0xf0f0: '⇒', 0xf0d2: '•', 0xf02d: '-', 0xf02b: '+', 0xf02a: '*', 0xf0be: '–', 0xf0a4: '●', 0xf075: '◆', 0xf0f8: '✗' };
function bulletOf(text: string): string | null {
  if (!text) return null;
  const cp = text.codePointAt(0)!;
  if (cp >= 0xf000 && cp <= 0xf0ff) return PUA_BULLET[cp] ?? '•';
  if (text === 'o') return '◦';
  if (text === '§') return '▪';
  return text;
}
/** Tạo NumFmt của Writer từ một cấp đánh số; trả về id data-nf (hoặc '' cho bullet / nhiều cấp) */
function numFmtFor(c: Ctx, numId: string, ilvl: number): { kind: 'ul' | 'ol'; nf: string; multi: boolean; start: number } {
  const lvls = c.nums.get(numId) ?? [];
  const lv = lvls[ilvl];
  if (!lv || lv.fmt === 'bullet') return { kind: 'ul', nf: '', multi: false, start: 1 };
  // danh sách nhiều cấp kiểu 1. / 1.1. / 1.1.1.: cấp dưới có nhiều %n
  const multi = lvls.some((l, i) => l && i >= 1 && i <= 2 && /%\d.*%\d/.test(l.text)) && lvls[0]?.fmt === 'decimal';
  if (multi) return { kind: 'ol', nf: '', multi: true, start: lv.start };
  const m = lv.text.match(/^(.*?)%\d(.*)$/);
  const style = NUMFMT_TO_CSS[lv.fmt] ?? 'decimal';
  const id = `d${numId}-${ilvl}`;
  if (!c.numFmts.has(id)) c.numFmts.set(id, { id, style, before: m?.[1] ?? '', after: m?.[2] ?? '.', bold: !!(lv.rPr && kid(lv.rPr, 'b') && onOff(kid(lv.rPr, 'b'))), color: '', align: 'left' });
  return { kind: 'ol', nf: id, multi: false, start: lv.start };
}

/* ---------- run, hyperlink, field ---------- */
type Flow = { out: string[]; breakPage: () => void };
function convertRuns(c: Ctx, nodes: Element[], pStyle: string | undefined, base: RunCss, flow: Flow, state: { fld: null | { instr: string; depth: number; result: string[] }; ins: Element | null; del: Element | null }) {
  for (const n of nodes) {
    const ln = n.localName;
    if (ln === 'r') { convertRun(c, n, pStyle, base, flow, state); continue; }
    if (ln === 'hyperlink') {
      const rid = at(n, 'id'); const anchor = at(n, 'anchor');
      const rel = rid ? c.rels.find((r) => r.id === rid) : undefined;
      const href = rel ? rel.target : anchor ? '#' + anchor : '#';
      flow.out.push(`<a href="${escHtml(href)}">`); convertRuns(c, Array.from(n.children), pStyle, base, flow, state); flow.out.push('</a>'); continue;
    }
    if (ln === 'ins' || ln === 'del' || ln === 'moveTo' || ln === 'moveFrom') {
      const kind = ln === 'ins' || ln === 'moveTo' ? 'ins' : 'del';
      const au = at(n, 'author') ?? ''; if (au && !c.authors.has(au)) c.authors.set(au, c.authors.size + 1);
      flow.out.push(`<${kind} class="tc au-${c.authors.get(au) ?? 1}" data-author="${escHtml(au)}" data-time="${escHtml((at(n, 'date') ?? '').slice(0, 16))}">`);
      const prev = state[kind]; state[kind] = n; convertRuns(c, Array.from(n.children), pStyle, base, flow, state); state[kind] = prev;
      flow.out.push(`</${kind}>`); continue;
    }
    if (ln === 'commentRangeStart') { const id = at(n, 'id') ?? ''; c.openCmts.add(id); c.cmtQuote.set(id, ''); continue; }
    if (ln === 'commentRangeEnd') { c.openCmts.delete(at(n, 'id') ?? ''); continue; }
    if (ln === 'bookmarkStart') { const nm = at(n, 'name') ?? ''; if (nm && nm !== '_GoBack') flow.out.push(`<a id="${escHtml(nm)}" class="bm"></a>`); continue; }
    if (ln === 'fldSimple') {
      const instr = (at(n, 'instr') ?? '').trim();
      const inner: string[] = [];
      const f2: Flow = { out: inner, breakPage: flow.breakPage };
      convertRuns(c, Array.from(n.children), pStyle, base, f2, state);
      flow.out.push(fieldHtml(instr, inner.join('')));
      continue;
    }
    if (ln === 'sdt' || ln === 'smartTag' || ln === 'customXml' || ln === 'dir' || ln === 'bdo') {
      if (ln === 'sdt') unsup(c, 'Điều khiển nội dung (hiển thị nội dung bên trong)');
      const content = ln === 'sdt' ? kid(n, 'sdtContent') : n;
      convertRuns(c, Array.from((content ?? n).children), pStyle, base, flow, state); continue;
    }
    if (ln === 'oMath' || ln === 'oMathPara') { flow.out.push(keepObj(c, n, 'Công thức toán', `<i>${escHtml(n.textContent ?? '')}</i>`)); continue; }
    if (ln === 'AlternateContent') { flow.out.push(altContentHtml(c, n)); continue; }
    if (ln === 'proofErr' || ln === 'bookmarkEnd' || ln === 'commentReference' || ln === 'rPr' || ln === 'pPr' || ln === 'permStart' || ln === 'permEnd') continue;
    if (ln === 'subDoc' || ln === 'contentPart') { flow.out.push(keepObj(c, n, 'Thành phần khác', '▫')); continue; }
  }
}
function fieldHtml(instr: string, result: string): string {
  const key = instr.split(/\s+/)[0]?.toUpperCase() ?? '';
  if (key === 'HYPERLINK') { const m = instr.match(/HYPERLINK\s+(?:\\l\s+)?"([^"]+)"/i); return `<a href="${escHtml(m ? (instr.includes('\\l') ? '#' : '') + m[1] : '#')}">${result}</a>`; }
  if (key === 'PAGE' || key === 'NUMPAGES' || key === 'DATE' || key === 'TITLE' || key === 'TIME' || key === 'AUTHOR') return `<span class="fld" data-f="${key === 'NUMPAGES' ? 'PAGES' : key}" data-instr="${escHtml(instr)}" contenteditable="false">${result || '#'}</span>`;
  if (key === 'TOC') { const tof = /\\c\s+"([^"]+)"/.exec(instr); return `<div class="toc${tof ? ' tof' : ''}" contenteditable="false" data-toc="3"${tof ? ` data-tof="${escHtml(tof[1])}"` : ''} data-instr="${escHtml(instr)}"></div>`; }
  return `<span class="fld" data-instr="${escHtml(instr)}">${result}</span>`;
}
function convertRun(c: Ctx, r: Element, pStyle: string | undefined, base: RunCss, flow: Flow, state: { fld: null | { instr: string; depth: number; result: string[] }; ins: Element | null; del: Element | null }) {
  const rPr = kid(r, 'rPr');
  const rStyle = at(kid(rPr, 'rStyle'), 'val');
  const csId = userCharStyle(c, rStyle);
  // kiểu ký tự người dùng: gắn data-cs, chỉ giữ định dạng trực tiếp của run (phần của kiểu do CSS kiểu cung cấp)
  const css = runCss(c, pStyle, csId ? undefined : rStyle, rPr, base);
  const h0 = runCssToHtml(css);
  const open = csId ? `<span data-cs="${escHtml(csId)}">${h0.open}` : h0.open;
  const close = csId ? `${h0.close}</span>` : h0.close;
  const push = (html: string) => {
    if (state.fld) { if (state.fld.depth === 2) state.fld.result.push(html); return; }
    let h = html;
    for (const id of c.openCmts) { h = `<mark class="cmt" data-cid="c${escHtml(id)}">${h}</mark>`; }
    flow.out.push(h);
  };
  let buf = '';
  const flush = () => { if (buf) { push(open + buf + close); buf = ''; } };
  for (const n of Array.from(r.children)) {
    const ln = n.localName;
    if (ln === 't' || ln === 'delText' || ln === 'instrText' || ln === 'delInstrText') {
      if (ln === 'instrText' || ln === 'delInstrText') { if (state.fld && state.fld.depth === 1) state.fld.instr += n.textContent ?? ''; continue; }
      const t = n.textContent ?? '';
      for (const id of c.openCmts) c.cmtQuote.set(id, (c.cmtQuote.get(id) ?? '') + t);
      buf += escHtml(t).replace(/ {2}/g, ' &nbsp;');
      continue;
    }
    if (ln === 'tab') { buf += '<span class="tabst none" contenteditable="false" style="width:36px">&nbsp;</span>'; continue; }
    if (ln === 'br') { const type = at(n, 'type'); if (type === 'page') { flush(); flow.breakPage(); } else if (type === 'column') { buf += '<br>'; } else buf += '<br>'; continue; }
    if (ln === 'cr') { buf += '<br>'; continue; }
    if (ln === 'noBreakHyphen') { buf += '‑'; continue; }
    if (ln === 'softHyphen') { buf += '­'; continue; }
    if (ln === 'sym') { const ch = at(n, 'char'); if (ch) buf += `<span style="font-family:${escHtml(at(n, 'font') ?? 'Symbol')}">${String.fromCharCode(parseInt(ch, 16) & 0xff)}</span>`; continue; }
    if (ln === 'fldChar') {
      const t = at(n, 'fldCharType');
      if (t === 'begin') { flush(); if (!state.fld) state.fld = { instr: '', depth: 1, result: [] }; else state.fld.depth++; }
      else if (t === 'separate') { if (state.fld && state.fld.depth === 1) state.fld.depth = 2; }
      else if (t === 'end') { if (state.fld) { if (state.fld.depth <= 2) { const f = state.fld; state.fld = null; flow.out.push(fieldHtml(f.instr.trim(), f.result.join(''))); } else state.fld.depth--; } }
      continue;
    }
    if (ln === 'footnoteReference' || ln === 'endnoteReference') {
      const id = at(n, 'id') ?? '';
      const txt = (ln === 'footnoteReference' ? c.footnotes : c.endnotes).get(id);
      if (txt !== undefined) { c.fnOrder.push(txt); const num = c.fnOrder.length; flush(); push(`<sup class="fnref">${num}</sup>`); }
      continue;
    }
    if (ln === 'footnoteRef' || ln === 'endnoteRef' || ln === 'annotationRef' || ln === 'lastRenderedPageBreak' || ln === 'rPr' || ln === 'separator' || ln === 'continuationSeparator') continue;
    if (ln === 'drawing') { flush(); push(drawingHtml(c, n)); continue; }
    if (ln === 'pict' || ln === 'object') { flush(); const img = n.getElementsByTagNameNS('*', 'imagedata')[0]; const rid = img ? at(img, 'id') : undefined; const src = rid ? c.images.get(rid) : undefined; push(keepObj(c, n, ln === 'object' ? 'Đối tượng nhúng' : 'Hình vẽ VML', src ? `<img src="${src}" style="max-width:100%">` : '▫')); continue; }
    if (ln === 'ruby') { buf += escHtml(n.textContent ?? ''); continue; }
    if (ln === 'AlternateContent') { flush(); push(altContentHtml(c, n)); continue; }
  }
  flush();
}
function drawingHtml(c: Ctx, d: Element): string {
  const box = kid(d, 'inline') ?? kid(d, 'anchor');
  const ext = kid(box, 'extent');
  const w = emuToPx(atn(ext, 'cx') ?? 0), h = emuToPx(atn(ext, 'cy') ?? 0);
  const gd = box?.getElementsByTagNameNS('*', 'graphicData')[0];
  const uri = gd?.getAttribute('uri') ?? '';
  const anchored = box?.localName === 'anchor';
  const floatCss = (() => {
    if (!anchored) return '';
    const wrap = Array.from(box!.children).find((k) => k.localName.startsWith('wrap'))?.localName;
    if (wrap === 'wrapNone' || !wrap) return '';
    const ph = kid(box, 'positionH'); const align = at(kid(ph, 'align'), 'val') ?? kid(ph, 'align')?.textContent;
    const off = +(kid(ph, 'posOffset')?.textContent ?? 0);
    const right = align === 'right' || align === 'outside' || (!align && emuToPx(off) > 200);
    return `float:${right ? 'right' : 'left'};margin:4px ${right ? 0 : 10}px 4px ${right ? 10 : 0}px;`;
  })();
  if (uri.endsWith('/picture')) {
    const blip = gd!.getElementsByTagNameNS('*', 'blip')[0];
    const rid = blip ? (at(blip, 'embed') ?? at(blip, 'link')) : undefined;
    const src = rid ? c.images.get(rid) : undefined;
    const id = 'k' + (Object.keys(c.objs).length + 1);
    c.objs[id] = ser(d);
    if (src) return `<img src="${src}" data-kobj="${id}" data-w="${Math.round(w)}" data-h="${Math.round(h)}" style="width:${Math.round(w)}px;height:${Math.round(h)}px;${floatCss}max-width:100%">`;
    unsup(c, 'Ảnh không đọc được');
    return `<span class="kobj" contenteditable="false" data-kobj="${id}" style="display:inline-block;width:${Math.round(w)}px;height:${Math.round(h)}px;${floatCss}">Ảnh</span>`;
  }
  const style = ` style="display:inline-block;width:${Math.max(40, Math.round(w))}px;height:${Math.max(20, Math.round(h))}px;${floatCss}"`;
  if (uri.endsWith('/chart')) {
    // biểu đồ Word → biểu đồ P.Office sửa được; giữ XML gốc để ghi lại nguyên vẹn khi không sửa
    const cEl = gd!.getElementsByTagNameNS('*', 'chart')[0]; const rid = cEl ? at(cEl, 'id') : undefined;
    const xml = rid ? c.charts.get(rid) : undefined; const spec = xml ? readChart(xml) : null;
    if (spec) {
      const id = 'k' + (Object.keys(c.objs).length + 1); c.objs[id] = ser(d);
      const sp = { ...spec, w: Math.max(120, Math.round(w)), h: Math.max(80, Math.round(h)) }; const enc = encodeSpec(sp);
      return `<span class="chart" contenteditable="false" data-chart="${enc}" data-kobj="${id}" data-orig="${enc}" title="Bấm đúp để sửa biểu đồ" style="${floatCss}">${chartSvg(sp)}</span>`;
    }
    return keepObj(c, d, 'Biểu đồ', 'Biểu đồ', style);
  }
  if (uri.includes('/diagram')) return keepObj(c, d, 'Sơ đồ SmartArt', 'Sơ đồ', style);
  if (uri.includes('wordprocessingShape') || uri.includes('wordprocessingGroup') || uri.includes('wordprocessingCanvas')) {
    const txt = Array.from(gd!.getElementsByTagNameNS('*', 'p')).map((p) => p.textContent ?? '').filter(Boolean);
    return keepObj(c, d, txt.length ? 'Hộp văn bản / hình vẽ' : 'Hình vẽ', txt.length ? `<span class="kobj-txt">${txt.map(escHtml).join('<br>')}</span>` : '', style);
  }
  return keepObj(c, d, 'Đối tượng đồ họa', '', style);
}
function altContentHtml(c: Ctx, ac: Element): string {
  const choice = kid(ac, 'Choice') ?? kid(ac, 'Fallback');
  const d = choice?.getElementsByTagNameNS('*', 'drawing')[0];
  if (d) {
    const gd = d.getElementsByTagNameNS('*', 'graphicData')[0];
    const uri = gd?.getAttribute('uri') ?? '';
    if (uri.endsWith('/picture')) return drawingHtml(c, d);
    const txt = Array.from(d.getElementsByTagNameNS('*', 'txbxContent')).flatMap((t) => Array.from(t.getElementsByTagNameNS('*', 'p')).map((p) => p.textContent ?? '')).filter(Boolean);
    const box = kid(d, 'inline') ?? kid(d, 'anchor'); const ext = kid(box, 'extent');
    const w = emuToPx(atn(ext, 'cx') ?? 0), h = emuToPx(atn(ext, 'cy') ?? 0);
    const style = ` style="display:inline-block;width:${Math.max(40, Math.round(w))}px;min-height:${Math.max(20, Math.round(h))}px;vertical-align:top"`;
    return keepObj(c, ac, txt.length ? 'Hộp văn bản' : 'Hình vẽ', txt.length ? `<span class="kobj-txt">${txt.map(escHtml).join('<br>')}</span>` : '', style);
  }
  return keepObj(c, ac, 'Thành phần khác', '▫');
}

/* ---------- đoạn ---------- */
type ListFrame = { numId: string; ilvl: number; tag: string };
class Builder {
  out: string[] = [];
  stack: ListFrame[] = [];
  constructor(private c: Ctx) {}
  closeLists(to = 0) { while (this.stack.length > to) { const f = this.stack.pop()!; this.out.push(`</li></${f.tag}>`); } }
  openList(numId: string, ilvl: number) {
    const f = numFmtFor(this.c, numId, ilvl);
    let ulAttrs = '';
    if (f.kind === 'ul') { // dấu đầu dòng riêng của Word (+ - * ✓ ➢ …) → data-bu
      const lv = this.c.nums.get(numId)?.[ilvl];
      const bu = lv ? bulletOf(lv.text) : null;
      const col = lv?.rPr ? at(kid(lv.rPr, 'color'), 'val') : undefined;
      const st = [bu && !['•', '◦', '▪'].includes(bu) ? `--bu:"${bu.replace(/"/g, '\\"')}"` : '', col && col !== 'auto' ? `--buc:#${col}` : ''].filter(Boolean).join(';');
      if (st) ulAttrs = `${bu && !['•', '◦', '▪'].includes(bu) ? ` data-bu="${escHtml(bu)}"` : ''}${col && col !== 'auto' ? ` data-buc="#${col}"` : ''} style="${escHtml(st)}"`;
    }
    const attrs = f.kind === 'ol' ? ` data-num="${numId}" data-ilvl="${ilvl}"${f.nf ? ` data-nf="${f.nf}"` : ''}${f.multi ? ' class="ml-dec"' : ''}${f.start !== 1 ? ` style="--start:${f.start - 1}" start="${f.start}"` : ''}` : ` data-num="${numId}" data-ilvl="${ilvl}"${ulAttrs}`;
    this.out.push(`<${f.kind}${attrs}>`);
    this.stack.push({ numId, ilvl, tag: f.kind });
  }
  para(p: ParaInfo, inner: string) {
    // đề mục 1–3 có đánh số (danh sách nhiều cấp nối với Heading) → giữ là đề mục, số do Writer tự sinh (Đánh số đề mục)
    if (p.numId !== undefined && (/^h[1-3]$/.test(p.tag) || p.attrs['data-outline']) && !p.cls.includes('title') && this.c.nums.has(p.numId)) {
      const lv = this.c.nums.get(p.numId)!;
      if (this.c.headNum === undefined && lv[0] && lv[0].fmt !== 'bullet' && lv[0].fmt !== 'none') {
        this.c.headNum = { id: 'docx', name: 'Theo tệp', lv: [0, 1, 2, 3, 4, 5, 6, 7, 8].map((i) => ({ fmt: NUMFMT_TO_CSS[lv[i]?.fmt ?? 'decimal'] ?? 'decimal', text: lv[i]?.text || Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join('.') + '.', start: lv[i]?.start ?? 1 })) };
      }
      p.numId = undefined;
    }
    if (p.numId !== undefined && this.c.nums.has(p.numId)) {
      // danh sách: lồng theo ilvl
      const top = this.stack[this.stack.length - 1];
      if (top && top.numId === p.numId && top.ilvl === p.ilvl) this.out.push('</li>');
      else if (top && top.numId === p.numId && p.ilvl > top.ilvl) { /* lồng vào li hiện tại */ this.openList(p.numId, p.ilvl); }
      else if (top && top.numId === p.numId && p.ilvl < top.ilvl) { const k = this.stack.findIndex((s) => s.ilvl === p.ilvl); if (k >= 0) { this.closeLists(k + 1); this.out.push('</li>'); } else { this.closeLists(0); this.openList(p.numId, p.ilvl); } }
      else { this.closeLists(0); this.openList(p.numId, p.ilvl); }
      delete p.css['margin-left']; delete p.css['text-indent'];
      const st = styleCss(p.css);
      this.out.push(`<li${st ? ` style="${escHtml(st)}"` : ''}${attrStr(p.attrs)}>${inner || '<br>'}`);
      return;
    }
    this.closeLists(0);
    const st = styleCss(p.css);
    this.out.push(`<${p.tag}${p.cls.length ? ` class="${p.cls.join(' ')}"` : ''}${st ? ` style="${escHtml(st)}"` : ''}${attrStr(p.attrs)}>${inner || '<br>'}</${p.tag}>`);
  }
  raw(html: string) { this.closeLists(0); this.out.push(html); }
  html() { this.closeLists(0); return this.out.join(''); }
}
const attrStr = (a: Record<string, string>) => Object.entries(a).map(([k, v]) => ` ${k}="${escHtml(v)}"`).join('');

function convertParagraph(c: Ctx, p: Element, b: Builder) {
  const pPr = kid(p, 'pPr');
  const info = paraInfo(c, pPr);
  const base = paraBaseCss(c, info.style);
  // thuộc tính run của kiểu đoạn → đưa lên thẻ đoạn (khác với Normal)
  const normBase = paraBaseCss(c, undefined);
  const pRun: RunCss = {};
  for (const [k, v] of Object.entries(base)) if (normBase[k] !== v) pRun[k] = v;
  // đề mục/tiêu đề: giao diện đã có kiểu riêng → chỉ giữ màu
  if (info.tag !== 'p') for (const k of Object.keys(pRun)) if (k !== 'color') delete pRun[k];
  const pr = runCssToHtml(pRun);
  // dấu đoạn có rPr riêng (vd. cả đoạn đậm) không ảnh hưởng chữ → bỏ qua
  const parts: string[][] = [[]];
  const flow: Flow = { out: parts[0], breakPage: () => { parts.push([]); flow.out = parts[parts.length - 1]; } };
  const state = { fld: null as null | { instr: string; depth: number; result: string[] }, ins: null as Element | null, del: null as Element | null };
  convertRuns(c, Array.from(p.children), info.style, base, flow, state);
  if (state.fld) flow.out.push(state.fld.result.join(''));
  parts.forEach((part, i) => {
    if (i > 0) b.raw('<div class="brk" data-brk="page" contenteditable="false"><span>Ngắt trang</span></div>');
    const inner = part.join('');
    if (info.sect && !inner.trim() && parts.length === 1) return; // đoạn rỗng chỉ mang ngắt section
    // ảnh/đối tượng khối đứng một mình trong đoạn: giữ nguyên đoạn
    b.para({ ...info, css: { ...info.css } }, pr.open && inner ? pr.open + inner + pr.close : inner);
  });
  if (info.sect) {
    const type = at(kid(info.sect, 'type'), 'val') ?? 'nextPage';
    b.raw(`<div class="brk" data-brk="${SEC_TYPES[type] ?? 'sec-next'}" contenteditable="false" data-sect="${escHtml(ser(info.sect))}" data-si="${c.secEls.length}"><span>Ngắt section</span></div>`);
    c.secEls.push(info.sect);
  }
}

/* ---------- bảng ---------- */
function borderCss(b: Element | null): string | undefined {
  if (!b) return undefined;
  const v = BORDER_VAL_TO_CSS[at(b, 'val') ?? 'single'] ?? 'solid';
  if (v === 'none') return 'none';
  const sz = atn(b, 'sz') ?? 4; // 1/8 pt
  const px = Math.max(1, Math.round((sz / 8) * (96 / 72) * 2) / 2);
  const col = (at(b, 'color') ?? '000000').replace('auto', '000000');
  return `${px}px ${v} #${col}`;
}
function convertTable(c: Ctx, t: Element, b: Builder) {
  const tblPr = kid(t, 'tblPr');
  const styleId = at(kid(tblPr, 'tblStyle'), 'val');
  const st = chain(c, styleId);
  const css: Record<string, string> = { 'border-collapse': 'collapse' };
  const tw = kid(tblPr, 'tblW');
  if (tw) { const type = at(tw, 'type'); const w = atn(tw, 'w') ?? 0; if (type === 'pct') css.width = w / 50 + '%'; else if (type === 'dxa' && w > 0) css.width = twToPt(w) + 'pt'; }
  const jc = at(kid(tblPr, 'jc'), 'val'); if (jc === 'center') { css['margin-left'] = 'auto'; css['margin-right'] = 'auto'; } else if (jc === 'right' || jc === 'end') css['margin-left'] = 'auto';
  const ind = atn(kid(tblPr, 'tblInd'), 'w'); if (ind) css['margin-left'] = twToPt(ind) + 'pt';
  // viền bảng: từ kiểu rồi tới bảng
  const tb: Record<string, string | undefined> = {};
  const sides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
  for (const s of st) { const bd = kid(s.tblPr ?? null, 'tblBorders'); if (bd) for (const k of sides) { const v = borderCss(kid(bd, k)); if (v !== undefined) tb[k] = v; } }
  const bd = kid(tblPr, 'tblBorders'); if (bd) for (const k of sides) { const v = borderCss(kid(bd, k)); if (v !== undefined) tb[k] = v; }
  const shd = at(kid(tblPr, 'shd'), 'fill'); if (shd && shd !== 'auto') css['background-color'] = '#' + shd;
  const grid = kids(kid(t, 'tblGrid'), 'gridCol').map((g) => atn(g, 'w') ?? 0);
  const rows = kids(t, 'tr');
  const rowspans: Record<number, { el: number; n: number }> = {}; // gridCol → ô đang mở rộng
  const cellsHtml: string[][] = [];
  const spanRefs: { r: number; k: number; rows: number }[] = [];
  rows.forEach((tr, ri) => {
    const trPr = kid(tr, 'trPr');
    const hdr = !!kid(trPr, 'tblHeader');
    const rh = kid(trPr, 'trHeight'); const rhv = atn(rh, 'val');
    const cells: string[] = [];
    let col = 0;
    for (const tc of kids(tr, 'tc')) {
      const tcPr = kid(tc, 'tcPr');
      const span = atn(kid(tcPr, 'gridSpan'), 'val') ?? 1;
      const vm = kid(tcPr, 'vMerge');
      if (vm && (at(vm, 'val') ?? 'continue') === 'continue') { const open = rowspans[col]; if (open) { spanRefs[open.el].rows++; } col += span; continue; }
      const ccss: Record<string, string> = {};
      const w = kid(tcPr, 'tcW'); if (w) { const type = at(w, 'type'); const v = atn(w, 'w') ?? 0; if (type === 'dxa' && v) ccss.width = twToPt(v) + 'pt'; else if (type === 'pct' && v) ccss.width = v / 50 + '%'; }
      else if (grid.length) { let s = 0; for (let i = 0; i < span; i++) s += grid[col + i] ?? 0; if (s) ccss.width = twToPt(s) + 'pt'; }
      const sh = at(kid(tcPr, 'shd'), 'fill'); if (sh && sh !== 'auto') ccss['background-color'] = '#' + sh;
      const va = at(kid(tcPr, 'vAlign'), 'val'); if (va) ccss['vertical-align'] = va === 'center' ? 'middle' : va;
      // viền ô: mặc định từ bảng (ngoài/trong), rồi tcBorders
      const isLast = (ri === rows.length - 1);
      const edge = { top: ri === 0 ? tb.top : tb.insideH, bottom: isLast ? tb.bottom : tb.insideH, left: col === 0 ? tb.left : tb.insideV, right: col + span >= (grid.length || 1e9) ? tb.right : tb.insideV };
      for (const [k, v] of Object.entries(edge)) if (v) ccss['border-' + k] = v;
      const cb = kid(tcPr, 'tcBorders'); if (cb) for (const k of ['top', 'left', 'bottom', 'right']) { const v = borderCss(kid(cb, k)); if (v !== undefined) ccss['border-' + k] = v; }
      const dg = (k: string) => { const e = kid(cb, k); const v = e ? at(e, 'val') : null; return !!v && v !== 'nil' && v !== 'none'; };
      const diag = cb ? (dg('tl2br') ? 'down' : dg('tr2bl') ? 'up' : '') : '';
      const mar = kid(tcPr, 'tcMar'); if (mar) { const p = ['top', 'right', 'bottom', 'left'].map((k) => { const m = kid(mar, k); return m ? twToPt(atn(m, 'w') ?? 0) + 'pt' : '0.1pt'; }); ccss.padding = p.join(' '); }
      if (rhv) ccss.height = twToPt(rhv) + 'pt';
      const inner = new Builder(c);
      convertBlocks(c, Array.from(tc.children), inner);
      const idx = spanRefs.length;
      spanRefs.push({ r: ri, k: cells.length, rows: 1 });
      if (vm) rowspans[col] = { el: idx, n: 1 }; else delete rowspans[col];
      const attrs = (span > 1 ? ` colspan="${span}"` : '') + (hdr ? ' data-hdr="1"' : '') + (diag ? ` data-diag="${diag}"` : '') + ` data-rs="${idx}"`;
      cells.push(`<td${attrs} style="${escHtml(styleCss(ccss))}">${inner.html() || '<p><br></p>'}</td>`);
      col += span;
    }
    cellsHtml.push(cells);
  });
  // ghi rowspan
  const html = cellsHtml.map((cells) => '<tr>' + cells.map((h) => h.replace(/ data-rs="(\d+)"/, (_m, i) => { const rs = spanRefs[+i].rows; return rs > 1 ? ` rowspan="${rs}"` : ''; })).join('') + '</tr>').join('');
  const colgroup = grid.length ? `<colgroup>${grid.map((g) => `<col style="width:${twToPt(g)}pt">`).join('')}</colgroup>` : '';
  b.raw(`<table class="tb"${styleId ? ` data-tblstyle="${escHtml(styleId)}"` : ''} style="${escHtml(styleCss(css))}">${colgroup}<tbody>${html}</tbody></table>`);
}

function convertBlocks(c: Ctx, nodes: Element[], b: Builder) {
  for (const n of nodes) {
    const ln = n.localName;
    if (ln === 'p') convertParagraph(c, n, b);
    else if (ln === 'tbl') convertTable(c, n, b);
    else if (ln === 'sdt') { unsup(c, 'Điều khiển nội dung (hiển thị nội dung bên trong)'); convertBlocks(c, Array.from(kid(n, 'sdtContent')?.children ?? []), b); }
    else if (ln === 'customXml' || ln === 'smartTag') convertBlocks(c, Array.from(n.children), b);
    else if (ln === 'oMathPara' || ln === 'oMath') b.raw(`<p>${keepObj(c, n, 'Công thức toán', `<i>${escHtml(n.textContent ?? '')}</i>`)}</p>`);
    else if (ln === 'AlternateContent') b.raw(`<p>${altContentHtml(c, n)}</p>`);
    else if (ln === 'bookmarkStart') { const nm = at(n, 'name'); if (nm && nm !== '_GoBack') b.raw(`<a id="${escHtml(nm)}" class="bm"></a>`); }
    else if (ln === 'sectPr' || ln === 'bookmarkEnd' || ln === 'tcPr' || ln === 'tblPr' || ln === 'tblGrid' || ln === 'trPr' || ln === 'proofErr' || ln === 'permStart' || ln === 'permEnd' || ln === 'commentRangeStart' || ln === 'commentRangeEnd') { if (ln === 'commentRangeStart') { const id = at(n, 'id') ?? ''; c.openCmts.add(id); c.cmtQuote.set(id, ''); } if (ln === 'commentRangeEnd') c.openCmts.delete(at(n, 'id') ?? ''); }
    else if (ln === 'ins' || ln === 'del' || ln === 'moveTo' || ln === 'moveFrom') convertBlocks(c, Array.from(n.children), b);
    else b.raw(`<p>${keepObj(c, n, 'Thành phần khác', '▫')}</p>`);
  }
}

/* ---------- đầu/chân trang ---------- */
function hfRead(c: Ctx, xml: string | undefined, isHeader: boolean): { slots: Slots; st: HF['hs'] } {
  const slots: Slots = ['', '', ''];
  if (!xml) return { slots, st: 'plain' };
  const d = parseXml(xml);
  const ps = Array.from(d.documentElement.children).filter((k) => k.localName === 'p');
  let st: HF['hs'] = 'plain';
  for (const p of ps) {
    // kiểu trình bày P.Office ghi ra: đường kẻ (pBdr dưới/trên) hoặc dải màu (shd)
    const ppr = kid(p, 'pPr');
    const fill = at(kid(ppr, 'shd'), 'fill');
    if (fill && fill !== 'auto' && fill.toUpperCase() !== 'FFFFFF') st = 'band';
    else if (kid(kid(ppr, 'pBdr'), isHeader ? 'bottom' : 'top') && st === 'plain') st = 'line';
    const jc = at(kid(kid(p, 'pPr'), 'jc'), 'val');
    const chunks: string[] = [''];
    const walk = (el: Element) => {
      for (const n of Array.from(el.children)) {
        const ln = n.localName;
        if (ln === 't') chunks[chunks.length - 1] += n.textContent ?? '';
        else if (ln === 'tab') chunks.push('');
        else if (ln === 'ptab') chunks.push('');
        else if (ln === 'fldSimple') { const i = (at(n, 'instr') ?? '').trim().split(/\s+/)[0]?.toUpperCase(); chunks[chunks.length - 1] += i === 'PAGE' ? '{PAGE}' : i === 'NUMPAGES' ? '{PAGES}' : i === 'DATE' ? '{DATE}' : i === 'TITLE' ? '{TITLE}' : (n.textContent ?? ''); }
        else if (ln === 'instrText') { const i = (n.textContent ?? '').trim().split(/\s+/)[0]?.toUpperCase(); if (i === 'PAGE') chunks[chunks.length - 1] += '{PAGE}'; else if (i === 'NUMPAGES') chunks[chunks.length - 1] += '{PAGES}'; else if (i === 'DATE') chunks[chunks.length - 1] += '{DATE}'; else if (i === 'TITLE') chunks[chunks.length - 1] += '{TITLE}'; }
        else if (ln === 'fldChar' || ln === 'rPr' || ln === 'pPr') { /* bỏ */ }
        else if (ln === 'drawing' || ln === 'pict') unsup(c, 'Ảnh trong đầu/chân trang (giữ nguyên nếu không sửa đầu/chân trang)');
        else walk(n);
      }
    };
    walk(p);
    // kết quả trường đã nằm trong w:t sau separate → trùng với {PAGE}; bỏ số đứng ngay sau token
    const clean = chunks.map((s) => s.replace(/\{(PAGE|PAGES)\}\s*\d+/g, '{$1}').replace(/\{DATE\}[^{]*?(?=\{|$)/g, '{DATE}').trim());
    const nonEmpty = clean.filter(Boolean);
    if (!nonEmpty.length) continue;
    const add = (i: number, s: string) => { if (!s) return; slots[i] = slots[i] ? slots[i] + ' ' + s : s; };
    if (clean.length >= 3) { add(0, clean[0]); add(1, clean[1]); add(2, clean.slice(2).join(' ')); }
    else if (clean.length === 2) { if (jc === 'center') { add(1, clean[0]); add(2, clean[1]); } else { add(0, clean[0]); add(2, clean[1]); } }
    else add(jc === 'center' ? 1 : jc === 'right' || jc === 'end' ? 2 : 0, clean[0]);
  }
  return { slots, st: slots.some(Boolean) ? st : 'plain' };
}

/* ---------- thiết lập trang ---------- */
function setupFrom(sect: Element | null, settings: Element | null): PageSetup {
  const s: PageSetup = { ...DEFAULT_SETUP_BASE, m: { ...DEFAULT_SETUP_BASE.m } };
  if (!sect) return s;
  const sz = kid(sect, 'pgSz');
  if (sz) {
    const w = twToMm(atn(sz, 'w') ?? 11906), h = twToMm(atn(sz, 'h') ?? 16838);
    const land = at(sz, 'orient') === 'landscape' || w > h;
    const [pw, ph] = land ? [h, w] : [w, h];
    const name = Object.entries(PAPERS).find(([, [a, b]]) => Math.abs(a - pw) < 1.5 && Math.abs(b - ph) < 1.5)?.[0];
    s.paper = name ?? 'Tùy chỉnh'; s.custom = [Math.round(pw * 10) / 10, Math.round(ph * 10) / 10]; s.landscape = land;
  }
  const mar = kid(sect, 'pgMar');
  if (mar) {
    const mm = (k: string, d: number) => { const v = atn(mar, k); return v === undefined ? d : Math.round(twToMm(v) * 10) / 10; };
    s.m = { t: mm('top', 20), b: mm('bottom', 20), l: mm('left', 30), r: mm('right', 15), gutter: mm('gutter', 0) };
    s.hdrDist = mm('header', 12.5); s.ftrDist = mm('footer', 12.5);
  }
  if (kid(sect, 'titlePg') && onOff(kid(sect, 'titlePg'))) s.diffFirst = true;
  const pn = kid(sect, 'pgNumType');
  if (pn) { const st = atn(pn, 'start'); if (st !== undefined) s.start = st; const f = at(pn, 'fmt'); s.numFmt = f === 'lowerRoman' ? 'i' : f === 'upperRoman' ? 'I' : f === 'lowerLetter' ? 'a' : f === 'upperLetter' ? 'A' : '1'; }
  const ln = kid(sect, 'lnNumType');
  if (ln) { const r = at(ln, 'restart'); s.lineNums = r === 'newPage' ? 'page' : r === 'newSection' ? 'section' : 'continuous'; }
  const va = at(kid(sect, 'vAlign'), 'val'); if (va) s.vAlignBody = va === 'both' ? 'justify' : (va as PageSetup['vAlignBody']);
  if (settings) { if (kid(settings, 'evenAndOddHeaders') && onOff(kid(settings, 'evenAndOddHeaders'))) s.diffOddEven = true; if (kid(settings, 'mirrorMargins') && onOff(kid(settings, 'mirrorMargins'))) s.multi = 'mirror'; if (kid(settings, 'gutterAtTop') && onOff(kid(settings, 'gutterAtTop'))) s.gutterPos = 'top'; if (kid(settings, 'autoHyphenation') && onOff(kid(settings, 'autoHyphenation'))) s.hyphen = true; }
  return s;
}

/* ---------- chú thích, nhận xét ---------- */
function loadNotes(xml: string | undefined, tag: string): Map<string, string> {
  const m = new Map<string, string>();
  if (!xml) return m;
  const d = parseXml(xml);
  for (const n of kids(d.documentElement, tag)) {
    const type = at(n, 'type'); if (type === 'separator' || type === 'continuationSeparator') continue;
    const txt = kids(n, 'p').map((p) => Array.from(p.getElementsByTagNameNS('*', 't')).map((t) => t.textContent ?? '').join('')).join('\n').trim();
    m.set(at(n, 'id') ?? '', txt);
  }
  return m;
}
function loadComments(xml: string | undefined, ext: string | undefined): Map<string, DocComment> {
  const m = new Map<string, DocComment>();
  if (!xml) return m;
  const d = parseXml(xml);
  const done = new Set<string>();
  if (ext) for (const e of Array.from(parseXml(ext).getElementsByTagNameNS('*', 'commentEx'))) if (at(e, 'done') === '1') done.add(at(e, 'paraId') ?? '');
  for (const n of kids(d.documentElement, 'comment')) {
    const id = at(n, 'id') ?? '';
    const ps = kids(n, 'p');
    const txt = ps.map((p) => Array.from(p.getElementsByTagNameNS('*', 't')).map((t) => t.textContent ?? '').join('')).join('\n').trim();
    const resolved = ps.some((p) => done.has(at(p, 'paraId') ?? '—'));
    m.set(id, { id: 'c' + id, quote: '', text: txt, resolved, author: at(n, 'author') ?? '', time: (at(n, 'date') ?? '').slice(0, 16) });
  }
  return m;
}

/* ---------- điểm vào ---------- */
export async function readDocx(buf: ArrayBuffer | Uint8Array): Promise<DocxFile> {
  const zip = await JSZip.loadAsync(buf);
  const text = async (p: string) => { const f = zip.file(p); return f ? await f.async('string') : undefined; };
  const pkgRels = readRels(await text('_rels/.rels'));
  const docPart = (pkgRels.find((r) => r.type === REL_DOC)?.target ?? 'word/document.xml').replace(/^\//, '');
  const docXml = await text(docPart);
  if (!docXml) throw new Error('Tệp không có phần văn bản (word/document.xml)');
  const partDir = dirOf(docPart);
  const rels = readRels(await text(relsPath(docPart)));
  const findPart = (type: string) => { const r = rels.find((x) => x.type === REL(type)); return r ? joinPath(docPart, r.target) : undefined; };
  const c: Ctx = {
    zip, rels, partDir, styles: new Map(), defRPr: null, defPPr: null, theme: { major: 'Calibri Light', minor: 'Calibri' }, nums: new Map(),
    footnotes: new Map(), endnotes: new Map(), fnOrder: [], comments: new Map(), openCmts: new Set(), cmtQuote: new Map(), authors: new Map(), objs: {}, unsupported: new Map(),
    numFmts: new Map(), images: new Map(), charts: new Map(), normal: { font: 'Calibri', size: 11, before: 0, after: 8, lh: 1.08 }, fnCounter: 0, styleNums: new Map(), secEls: [],
  };
  // theme fonts
  const themeXml = await text(findPart('theme') ?? '');
  if (themeXml) { const td = parseXml(themeXml); const major = td.getElementsByTagNameNS('*', 'majorFont')[0]; const minor = td.getElementsByTagNameNS('*', 'minorFont')[0]; const lat = (e?: Element) => e ? at(kid(e, 'latin'), 'typeface') : undefined; c.theme = { major: lat(major) ?? c.theme.major, minor: lat(minor) ?? c.theme.minor }; }
  loadStyles(await text(findPart('styles') ?? ''), c);
  loadNumbering(await text(findPart('numbering') ?? ''), c);
  c.footnotes = loadNotes(await text(findPart('footnotes') ?? ''), 'footnote');
  c.endnotes = loadNotes(await text(findPart('endnotes') ?? ''), 'endnote');
  const cmExt = rels.find((x) => x.type.endsWith('/commentsExtended'));
  c.comments = loadComments(await text(findPart('comments') ?? ''), cmExt ? await text(joinPath(docPart, cmExt.target)) : undefined);
  const settingsXml = await text(findPart('settings') ?? '');
  const settings = settingsXml ? parseXml(settingsXml).documentElement : null;
  // ảnh → data URL
  for (const r of rels) {
    if (r.type === CHART_REL) { const cf = zip.file(joinPath(docPart, r.target)); if (cf) c.charts.set(r.id, await cf.async('string')); continue; }
    if (r.type !== REL('image') || r.mode === 'External') continue;
    const p = joinPath(docPart, r.target);
    const f = zip.file(p); if (!f) continue;
    const ext = p.slice(p.lastIndexOf('.') + 1).toLowerCase();
    const mime = MIME[ext]; if (!mime || ext === 'emf' || ext === 'wmf' || ext === 'tif' || ext === 'tiff') continue;
    c.images.set(r.id, `data:${mime};base64,${bytesToB64(await f.async('uint8array'))}`);
  }
  // mặc định tài liệu (Normal)
  const base: RunCss = {}; applyRPr(c.defRPr, base, c); for (const s of chain(c, defaultParaStyle(c))) applyRPr(s.rPr, base, c);
  const np: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 }; applyPPr(c.defPPr, np); for (const s of chain(c, defaultParaStyle(c))) applyPPr(s.pPr, np);
  const lh = np.css['line-height'];
  // Word: không ghi giãn dòng = dòng đơn (1 × chiều cao tự nhiên của phông)
  c.normal = { font: base['font-family'] ?? c.theme.minor, size: parseFloat(base['font-size'] ?? '11'), before: parseFloat(np.css['margin-top'] ?? '0'), after: parseFloat(np.css['margin-bottom'] ?? '0'), lh: lhWord(lh) ?? 1 };

  const doc = parseXml(docXml);
  const body = kid(doc.documentElement, 'body');
  const b = new Builder(c);
  convertBlocks(c, Array.from(body?.children ?? []), b);
  const sect = kid(body, 'sectPr');
  // thiết lập trang hiển thị: theo section đầu tiên; sectPr cuối giữ nguyên để ghi lại
  const firstSect = (body ? Array.from(body.getElementsByTagNameNS('*', 'sectPr')) : []).find((e) => e.parentElement?.localName === 'pPr') ?? sect;
  const setup = setupFrom(firstSect, settings);
  // đầu/chân trang theo từng section. Word: section thiếu tham chiếu loại nào thì dùng của section trước;
  // ô có nội dung trùng section trước được coi là "Liên kết với trước".
  const sects: (Element | null)[] = [...c.secEls, sect];
  const titlePgOf = (sp: Element | null) => !!(kid(sp, 'titlePg') && onOff(kid(sp, 'titlePg')));
  setup.diffFirst = titlePgOf(sect);
  type PartRd = { slots: Slots; st: HF['hs'] };
  const EMPTY: PartRd = { slots: ['', '', ''], st: 'plain' };
  const partCache = new Map<string, PartRd>();
  const readRef = async (ref: Element, isHeader: boolean): Promise<PartRd> => {
    const target = rels.find((r) => r.id === at(ref, 'id'))?.target;
    if (!target) return EMPTY;
    const key = target + (isHeader ? '#h' : '#f');
    if (!partCache.has(key)) partCache.set(key, hfRead(c, await text(joinPath(docPart, target)), isHeader));
    return partCache.get(key)!;
  };
  const TYPES = ['default', 'first', 'even'] as const;
  let prevRd: Record<(typeof TYPES)[number], { hdr: PartRd; ftr: PartRd }> = { default: { hdr: EMPTY, ftr: EMPTY }, first: { hdr: EMPTY, ftr: EMPTY }, even: { hdr: EMPTY, ftr: EMPTY } };
  const effs: HFAll[] = [];
  const secData: SecData[] = [];
  const fmtOf = (f?: string): PageSetup['numFmt'] => f === 'lowerRoman' ? 'i' : f === 'upperRoman' ? 'I' : f === 'lowerLetter' ? 'a' : f === 'upperLetter' ? 'A' : '1';
  for (let i = 0; i < sects.length; i++) {
    const sp = sects[i];
    const cur = { ...prevRd };
    for (const T of TYPES) {
      const hr = kids(sp, 'headerReference').find((h) => (at(h, 'type') ?? 'default') === T);
      const fr = kids(sp, 'footerReference').find((h) => (at(h, 'type') ?? 'default') === T);
      cur[T] = { hdr: hr ? await readRef(hr, true) : prevRd[T].hdr, ftr: fr ? await readRef(fr, false) : prevRd[T].ftr };
    }
    prevRd = cur;
    const toHF = (T: (typeof TYPES)[number]): HF => ({ hdr: [...cur[T].hdr.slots] as Slots, ftr: [...cur[T].ftr.slots] as Slots, hs: cur[T].hdr.st, fs: cur[T].ftr.st });
    const first = titlePgOf(sp);
    const def = toHF('default');
    const eff: HFAll = { def, first: first ? toHF('first') : JSON.parse(JSON.stringify(def)), even: setup.diffOddEven ? toHF('even') : JSON.parse(JSON.stringify(def)) };
    effs.push(eff);
    const link = linkNone();
    if (i > 0) {
      const pv = effs[i - 1];
      for (const part of ['hdr', 'ftr'] as const) {
        for (let k = 0; k < 3; k++) link[part][k] = VARIANTS.every((v) => eff[v][part][k] === pv[v][part][k]);
        const stKey = part === 'hdr' ? 'hs' : 'fs';
        if (link[part].every(Boolean) && VARIANTS.some((v) => eff[v][stKey] !== pv[v][stKey])) link[part] = [false, false, false];
      }
    }
    const pnEl = kid(sp, 'pgNumType');
    const st = atn(pnEl, 'start');
    secData.push({ hf: eff, link, pn: { restart: st !== undefined, start: st ?? 1, fmt: fmtOf(at(pnEl, 'fmt')) }, first });
  }
  const nS = secData.length;
  if (nS > 1) { setup.hfLink = secData[nS - 1].link; setup.pnLast = secData[nS - 1].pn; }
  const hf: HFAll = effs[nS - 1];
  // chữ ký lúc mở: không đổi thì khi lưu giữ nguyên sectPr gốc (tham chiếu tới phần đầu/chân trang gốc, kể cả ảnh, bảng)
  const secs = buildSecs(secData.slice(0, nS - 1), hf, setup);
  const types = hfTypes(secs, setup);
  const sigs = secs.map((_d, i) => secSig(secs, i, types));
  let html0 = b.html() || '<p><br></p>';
  html0 = html0.replace(/ data-si="(\d+)"/g, (_m, i) => { const k = +i; const d = secData[k]; return d ? ` data-hf="${escHtml(JSON.stringify(d))}" data-hf0="${escHtml(sigs[k])}"` : ''; });
  const hfRefs = sect ? [...kids(sect, 'headerReference'), ...kids(sect, 'footerReference')].map(ser).join('') : '';
  // viền trang của section cuối (các section trước giữ trong data-sect của dấu ngắt)
  const pageBorder = readPgBorders(kid(sect, 'pgBorders'));
  // nhận xét: trích dẫn
  const comments: DocComment[] = [];
  for (const [id, cm] of c.comments) comments.push({ ...cm, quote: (c.cmtQuote.get(id) ?? '').slice(0, 120) });
  const title = (await text('docProps/core.xml').then((x) => x ? parseXml(x).getElementsByTagNameNS('*', 'title')[0]?.textContent ?? undefined : undefined));
  const track = !!(settings && kid(settings, 'trackRevisions') && onOff(kid(settings, 'trackRevisions')));
  const unsupported = Array.from(c.unsupported.entries()).map(([k, n]) => (n > 1 ? `${k} (${n})` : k));
  const bytes = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  const html = html0;
  return {
    html, setup, hf, comments, footnotes: c.fnOrder, numFmts: Array.from(c.numFmts.values()), track, title, headNum: c.headNum ?? null, styles: userStylesOf(c, html),
    keep: bytes, objs: c.objs, hfOrig: JSON.parse(JSON.stringify(hf)), hfRefs, hfSig0: sigs[nS - 1], lastSect: sect ? ser(sect) : undefined, setupOrig: JSON.parse(JSON.stringify(setup)), fnOrig: [...c.fnOrder], cmtOrig: JSON.parse(JSON.stringify(comments)),
    unsupported, defaults: c.normal, hasCover: false,
    pageBorder, pageBorderOrig: pageBorder ? JSON.parse(JSON.stringify(pageBorder)) : null,
  };
}
const REL_DOC = REL('officeDocument');
