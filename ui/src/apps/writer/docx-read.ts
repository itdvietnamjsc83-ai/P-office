/* =====================================================================
   Bộ đọc DOCX → HTML theo quy ước của Writer.
   Nguyên tắc: thành phần chưa hỗ trợ vẫn hiển thị (giữ chỗ hoặc nội dung chữ),
   không báo lỗi, XML gốc được giữ để ghi lại nguyên vẹn.
   ===================================================================== */
import { officeFontsReady } from '../../shell/compat-fonts';
import { smartParts, smartRid, type SmartPart } from '../ooxml/smart-view';
import { readSmart } from '../slide/pptx-read';
import { grpOfShape } from './shape-clip';
import { fxAttrs, fxCss, fxOfXml } from './pic-ops';
import { readFrame, type StyleFrame } from './frame';
import { RARE, symCode, symFontsReady, symMap } from '../../shell/dingbats';
import { flipPair, LINE_FROM_WORD } from './pgborders';
import { kindWidth } from './para-box';
import type { LineStyle } from './borders';
import { rotMargin } from './rot-box';
import { numMarkOf } from './num-mark';
import { takeCover, coverFromHtml } from './cover';
import { altHtml } from './alt';
import { svgAttr } from './gfx';
import { readProtect } from './protect';
import { parseXrefInstr } from './xref';
import { emfDataUrl } from './emf';
import { bibSig, parseCite, readSources, type BibSource, type BibStyle } from './biblio';
import { eqHtml, eqSig, fromOmml, toLinear } from './math';
import { setUlPic } from './textfmt';
import type { HeadNumSpec } from './textfmt';
import { numKey, numSample, type NumLv, type StyleDef as UserStyle, type StyleFont, type StylePara } from './styles';
import { fontLineFactor, fontVMetrics, lhCss, lhWord, vmetricVars } from './lineh';
import { readPgBorders } from './pgborders';
import { VARIANTS, buildSecs, hfTypes, linkNone, secSig, type SecData } from './sections';
import { styleAliases, stylesOfXml, canonStyleRefs } from './style-ids';
import JSZip from 'jszip';
import { brkLabel, DEFAULT_SETUP_BASE, PAPERS, geoKeyOf, geoOf, pageSize } from './layout';
import type { PageSetup, PnPos } from './layout';
import type { NumFmt } from './textfmt';
import { CHART_REL, readChart } from '../ooxml/chart-xml';
import { chartSvg, encodeSpec } from './chart';
import { accentsOf, colorIn, loadTheme, type DCtx } from '../slide/dml';
import { fxDecl, readFx } from '../slide/text-fx';
import { M3_NS, M3_REL } from './model3d-xml';
import { breathe, eachPar, mediaSrc, readZip, srcData, zipBytes } from '../../shell/blobs';
import { imgsOfPart, readBackground, readWatermark, stripWatermark } from './watermark';
import type { Watermark } from './design';
import { mfFromInstr, mfTok } from './mailmerge';
import { withAlpha } from '../../shell/color-alpha';
import { faded, PIC_NAME, shapeFrom, stOf, styleOfVal, type HfCell, type HfLineStyle, type HfPage, type HfPos, type HfShape } from './hf-design';
import { imgSig, readAnc, readDml, readVml, shapeHtml, wrapAttr, type ReadCtx } from './wshape';
import {
  type DocComment, type DocxFile, type FnOpts, type HF, type HFAll, type HfDeco, inkOn, type Rel, type Slots,
  BORDER_VAL_TO_CSS, HIGHLIGHTS, MIME, NUMFMT_TO_CSS, REL, W_NS, at, atn, dirOf, emuToPx, escHtml, joinPath, kid, kids, onOff, parseXml, readRels, relsPath, ser, twToMm, twToPt,
} from './docx-common';

type StyleDef = { id: string; type: string; basedOn?: string; name?: string; pPr: Element | null; rPr: Element | null; tblPr?: Element | null; next?: string; outline?: number; custom?: boolean; quick?: boolean; link?: string; auto?: boolean; hidden?: boolean; isDefault?: boolean };
type Lvl = { fmt: string; text: string; start: number; left: number; hanging: number; suff?: string; rPr: Element | null; ind?: Element | null;
  /** căn số (w:lvlJc): 'right' = số KẾT THÚC tại vị trí dòng đầu, 'center' = số nằm giữa vị trí đó; không ghi = trái */
  jc?: 'right' | 'center'; /** số hiệu ảnh làm dấu đầu dòng (w:lvlPicBulletId) */ pic?: string };
/** Vị trí số – chữ của một cấp đề mục Word: số theo sau bằng tab có thụt treo → khoảng từ số đến chữ (cm) */
const headPos = (l: Lvl | undefined, ind?: Element | null): { at?: number; gap?: number; tab?: boolean; suff?: 'nothing' } => {
  if (!l || l.suff !== 'tab') return l?.suff === 'nothing' ? { suff: 'nothing' } : {};
  const cm = (tw: number) => Math.round((tw / 566.929) * 100) / 100;
  // kiểu đề mục tự ghi w:ind (cùng chỗ với w:numPr) thì thụt lề của kiểu thắng thụt lề của cấp đánh số
  const left = atn(ind, 'left') ?? atn(ind, 'start') ?? l.left;
  const hang = ind && atn(ind, 'hanging') !== undefined ? atn(ind, 'hanging')! : ind && atn(ind, 'firstLine') !== undefined ? -atn(ind, 'firstLine')! : l.hanging;
  if (hang > 0) return { at: Math.max(0, cm(left - hang)), gap: cm(hang) };
  // không thụt treo: sau số là dấu tab tới điểm dừng kế tiếp (BC KTKT: "IV.2.1." rồi chữ ở 1,5 cm). Chỉ áp khi kiểu tự ghi thụt lề –
  // cấp đánh số không thụt treo giữ cách hiện cũ (một khoảng trắng)
  return ind ? { at: Math.max(0, cm(left - hang)), tab: true } : {};
};
type Ctx = {
  /** chữ của đoạn có dấu đoạn ẩn, chờ nối vào đầu đoạn kế tiếp */
  runIn?: string;
  /** chữ hoa lớn đầu đoạn (đoạn khung w:dropCap) chờ ghép vào đoạn kế tiếp */
  dropCap?: { html: string; t: string; id: string; lines: number };
  bdScratch?: HTMLTableCellElement;
  /** chuỗi kiểu của bảng đang đọc (trong cùng) – w:pPr của kiểu bảng áp cho đoạn trong ô trước kiểu đoạn (docDefaults → kiểu bảng → kiểu đoạn → trực tiếp) */
  tblSt?: StyleDef[];
  zip: JSZip; rels: Rel[]; partDir: string;
  styles: Map<string, StyleDef>; defRPr: Element | null; defPPr: Element | null; theme: { major: string; minor: string };
  nums: Map<string, Lvl[]>; // numId → levels
  headNum?: HeadNumSpec | null; // đánh số đề mục lấy từ danh sách nhiều cấp nối với Heading 1–3
  footnotes: Map<string, string>; endnotes: Map<string, string>; fnOrder: string[];
  comments: Map<string, DocComment>; openCmts: Set<string>; cmtQuote: Map<string, string>;
  authors: Map<string, number>;
  objs: Record<string, string>; unsupported: Map<string, number>;
  hfOwn?: boolean; hfForeign?: boolean; // đầu/chân trang do P.Office dựng, do phần mềm khác dựng
  numFmts: Map<string, NumFmt>;
  images: Map<string, string>; // rId → data URL (ảnh lớn: blob URL)
  objN: number; // số mục đã cấp trong objs
  buPics?: Map<string, string>;
  imgSrc: (path: string, mime: string, f: JSZip.JSZipObject) => Promise<string>; // cùng một tệp ảnh → cùng một địa chỉ
  charts: Map<string, string>; // rId → XML phần biểu đồ
  smart?: Map<string, SmartPart & { imgs: Map<string, string> }>; // rId dữ liệu SmartArt → bản vẽ và ảnh của bản vẽ
  normal: { font: string; size: number; before: number; after: number; lh: number; ti?: number; align?: string; kern?: boolean };
  fnCounter: number;
  styleNums: Map<string, { numId: string; ilvl: number; list?: string }>;
  defTab?: number; // w:defaultTabStop (tw)
  /** kiểu được gắn vào một cấp danh sách nhiều cấp (w:lvl/w:pStyle): kiểu → numId đại diện, cấp, khóa danh sách (abstractNum) */
  lvlStyle?: Map<string, { numId: string; ilvl: number; list: string }>;
  numAbs?: Map<string, string>; // kiểu người dùng có đánh số trong định nghĩa kiểu
  secEls: Element[]; // sectPr của các dấu ngắt section theo thứ tự xuất hiện
  sectList?: Element[]; // mọi sectPr của thân tài liệu theo thứ tự (tra section chứa bảng)
  /** chế độ tương thích Word (settings compatibilityMode; 0 = không ghi – Word cũ). < 15: w:tblInd tính tới chữ ô đầu, không tới viền */
  compat?: number;
  /** w:splitPgBreakAndParaMark (tệp cũ): dấu đoạn sau ngắt trang sang trang mới, thành một dòng trống */
  splitPg?: boolean;
  fe?: boolean; // settings có w:useFELayout
  headNumId?: string; // numId của danh sách đã cho headNum
  /** w:docVar POfficeTocSkip: dòng người dùng đã bỏ khỏi từng mục lục */
  tocSkips?: unknown[]; tofEdits?: unknown[]; tofN?: number;
  /** w:num có startOverride: numId → cấp → số bắt đầu; numSeen: w:num đã gặp ở đoạn trước */
  numOv?: Map<string, Map<number, number>>;
  numSeen?: Set<string>;
  /** đang đọc bên trong liên kết mục lục (w:hyperlink w:anchor="_Toc…") */ tocLink?: number; tocN?: number;
  /** Chặn tác giả (w:permStart w:ed = người được sửa): đoạn trong vùng mang data-blk */
  blk?: { ed?: string; open: Map<string, string>; endAfterPara?: boolean };
  /** DrawingML: chủ đề màu của tệp (hình vẽ Word theo wps:style), EMU → px */
  dc?: DCtx;
  /** thứ tự đoạn/bảng/hàng/ô trong document.xml (data-ox) – khi lưu, phần không sửa lấy lại XML gốc (docx-keep.ts) */
  ox?: Map<Element, number>;
};

const SEC_TYPES: Record<string, string> = { nextPage: 'sec-next', continuous: 'sec-cont', evenPage: 'sec-even', oddPage: 'sec-odd' };
/** mã cho phần giữ nguyên kế tiếp trong objs (đếm bằng số, không đếm lại cả bảng mỗi lần) */
const nextObj = (c: Ctx) => 'k' + ++c.objN;

/* ---------- tiện ích ---------- */
/** dấu bao quanh đối tượng nổi (để biết đoạn neo không có chữ → thêm <br> giữ dòng như Word) – bỏ đi trước khi xuất HTML */
const ANC0 = '\u0001', ANC1 = '\u0002';
const shapeCtx = (c: Ctx): ReadCtx => ({
  dc: c.dc ?? { theme: loadTheme(null), scale: 1 / 9525, img: (rid) => c.images.get(rid) },
  txHtml: (tc) => { const b = new Builder(c); convertBlocks(c, Array.from(tc.children), b); return b.html(); },
});
const unsup = (c: Ctx, k: string) => c.unsupported.set(k, (c.unsupported.get(k) ?? 0) + 1);
/** Kích thước (px) của hình VML/đối tượng nhúng nội dòng: style="width:…;height:…" của v:shape đầu tiên. Ảnh xem trước dạng EMF/WMF
 *  (bản vẽ Visio, bảng Excel nhúng) chưa vẽ được vẫn phải chiếm đúng chỗ như Word – không thì cả tài liệu ngắn đi vài trang */
const vmlBox = (el: Element): [number, number] | null => {
  const sh = el.getElementsByTagNameNS('*', 'shape')[0]; const st = sh ? at(sh, 'style') ?? '' : '';
  if (/position\s*:\s*absolute/i.test(st)) return null;
  const U: Record<string, number> = { pt: 96 / 72, in: 96, cm: 96 / 2.54, mm: 96 / 25.4, px: 1 };
  const get = (k: string) => { const m = new RegExp(`(?:^|;)\\s*${k}\\s*:\\s*([\\d.]+)(pt|in|cm|mm|px)?`, 'i').exec(st); return m ? parseFloat(m[1]) * (U[(m[2] ?? 'px').toLowerCase()] ?? 1) : 0; };
  const w = get('width'), h = get('height');
  return w > 4 && h > 4 ? [Math.round(w * 100) / 100, Math.round(h * 100) / 100] : null;
};
const keepObj = (c: Ctx, el: Element, kind: string, label: string, extra = ''): string => {
  const id = nextObj(c);
  c.objs[id] = ser(el);
  unsup(c, kind);
  return `<span class="kobj" contenteditable="false" data-kobj="${id}" title="${escHtml(kind)} – giữ nguyên khi lưu"${extra}>${label}</span>`;
};
/** Phương trình OMML (m:oMath / m:oMathPara) → khung phương trình sửa được; giữ XML gốc để ghi lại nguyên vẹn khi chưa sửa */
const eqFromOmml = (c: Ctx, el: Element): string => {
  const id = nextObj(c);
  c.objs[id] = ser(el);
  const disp = el.localName === 'oMathPara';
  let lin = '';
  try { lin = toLinear(fromOmml(el)).trim(); } catch { lin = (el.textContent ?? '').trim(); }
  const pr = disp ? Array.from(el.children).find((k) => k.localName === 'oMathParaPr') : undefined;
  const jcEl = pr ? Array.from(pr.children).find((k) => k.localName === 'jc') : undefined;
  const jc0 = jcEl?.getAttribute('m:val') ?? '';
  const jc = jc0 === 'centerGroup' ? '' : jc0;
  // cỡ chữ ghi trong công thức (cùng một cỡ cho mọi phần): đoạn cỡ 12 mà công thức ghi cỡ 14 thì công thức vẫn cỡ 14
  const szs = new Set(Array.from(el.getElementsByTagNameNS(W_NS, 'sz')).map((x) => at(x, 'val') ?? '')), sz = szs.size === 1 ? parseFloat([...szs][0]) / 2 : 0;
  return eqHtml(lin, disp, ` data-kobj="${id}" data-orig="${escHtml(eqSig(lin, disp, jc))}"${jc ? ` data-jc="${escHtml(jc)}"` : ''}${sz > 0 ? ` style="font-size:${sz}pt"` : ''}`);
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
    c.styles.set(id, { id, type: at(s, 'type') ?? 'paragraph', basedOn: at(kid(s, 'basedOn'), 'val'), name: at(kid(s, 'name'), 'val'), pPr, rPr: kid(s, 'rPr'), tblPr: kid(s, 'tblPr'), next: at(kid(s, 'next'), 'val'), outline: atn(kid(pPr, 'outlineLvl'), 'val'), custom: at(s, 'customStyle') === '1', quick: !!kid(s, 'qFormat'), link: at(kid(s, 'link'), 'val'), auto: !!kid(s, 'autoRedefine'), hidden: !!kid(s, 'semiHidden') || !!kid(s, 'hidden'), isDefault: at(s, 'default') === '1' || at(s, 'default') === 'true' });
  }
}
const chain = (c: Ctx, id?: string): StyleDef[] => { const out: StyleDef[] = []; const seen = new Set<string>(); while (id && !seen.has(id)) { seen.add(id); const s = c.styles.get(id); if (!s) break; out.unshift(s); id = s.basedOn; } return out; };
const defaultParaStyle = (c: Ctx) => { for (const s of c.styles.values()) if (s.type === 'paragraph' && s.isDefault) return s.id; return 'Normal'; };

/* ---------- rPr → CSS ---------- */
type RunCss = Record<string, string>;
/** Phông của chữ Latin/tiếng Việt ở một cấp (mặc định → kiểu → run) như Word: chỉ ô ascii/hAnsi quyết định
 *  (cùng cấp: phông chủ đề thắng phông ghi tên). Cấp chỉ ghi eastAsia/cs (chữ Hoa–Nhật–Hàn, chữ phức) không
 *  đổi phông của chữ Việt – giữ phông kế thừa từ cấp trên. */
function fontName(rf: Element | null, c: Ctx): string | undefined {
  if (!rf) return undefined;
  const th = at(rf, 'asciiTheme') ?? (at(rf, 'ascii') ? undefined : at(rf, 'hAnsiTheme'));
  if (th) return /major/i.test(th) ? c.theme.major : c.theme.minor;
  return at(rf, 'ascii') ?? at(rf, 'hAnsi');
}
/** mọi chữ, hình trong đoạn đều nằm trong phần chữ ẩn (span.hid) */
function allHidden(inner: string): boolean {
  const t = document.createElement('template'); t.innerHTML = inner; t.content.querySelectorAll('.hid, .hpm, a.bm').forEach((e) => e.remove());
  return !t.content.textContent!.trim() && !t.content.querySelector('img, svg, table, .kobj, .eq, .chart, .fld, .wsh, br + br');
}
function applyRPr(rPr: Element | null, css: RunCss, c: Ctx) {
  if (!rPr) return;
  const b = kid(rPr, 'b'); if (b) css['font-weight'] = onOff(b) ? 'bold' : 'normal';
  const i = kid(rPr, 'i'); if (i) css['font-style'] = onOff(i) ? 'italic' : 'normal';
  const u = kid(rPr, 'u'); if (u) { const v = at(u, 'val'); css['text-decoration-u'] = v && v !== 'none' ? 'underline' : 'none'; css['-ulv'] = v && v !== 'none' && v !== 'single' ? v : ''; }
  const st = kid(rPr, 'strike') ?? kid(rPr, 'dstrike'); if (st) css['text-decoration-s'] = onOff(st) ? 'line-through' : 'none';
  const va = at(kid(rPr, 'vertAlign'), 'val'); if (va) css['vertical-align'] = va === 'superscript' ? 'super' : va === 'subscript' ? 'sub' : 'baseline';
  const sz = atn(kid(rPr, 'sz'), 'val'); if (sz) css['font-size'] = sz / 2 + 'pt';
  const col = at(kid(rPr, 'color'), 'val'); if (col && col !== 'auto') { css.color = '#' + col; delete css['-ac']; }
  // màu Tự động ghi rõ = bỏ màu của kiểu cha (Heading 1 xanh → kiểu con ghi auto: chữ đen như Word)
  else if (col) { if (css.color) css.color = '#000000'; css['-ac'] = '1'; }
  const f = fontName(kid(rPr, 'rFonts'), c); if (f) css['font-family'] = f;
  const hl = at(kid(rPr, 'highlight'), 'val'); if (hl) css['background-color'] = hl === 'none' ? '' : '#' + (HIGHLIGHTS[hl] ?? 'FFFF00');
  const shd = kid(rPr, 'shd'); if (shd) { const fill = at(shd, 'fill'); if (fill && fill !== 'auto') css['background-color'] = '#' + fill; }
  const caps = kid(rPr, 'caps'); if (caps) css['text-transform'] = onOff(caps) ? 'uppercase' : 'none';
  const sc = kid(rPr, 'smallCaps'); if (sc) css['font-variant'] = onOff(sc) ? 'small-caps' : 'normal';
  // w:spacing val="0" ghi rõ = bỏ độ co/giãn ký tự của kiểu (E-HSMT: kiểu Sub-Clause Text co 0,2 pt, nhiều khúc chữ đặt lại 0)
  const sp = atn(kid(rPr, 'spacing'), 'val'); if (sp !== undefined) css['letter-spacing'] = sp ? twToPt(sp) + 'pt' : '0pt';
  // co cặp chữ: giữ ngưỡng w:kern (nửa pt), bật hay tắt xét ở kernOn khi đã biết cỡ chữ cuối cùng
  const kn = kid(rPr, 'kern'); if (kn) css['-kn'] = String(atn(kn, 'val') ?? 0);
  const van = kid(rPr, 'vanish'); if (van) css['-hid'] = onOff(van) ? '1' : ''; // chữ ẩn: lớp hid (hiện khi bật ¶ như Word)
  // hiệu ứng chữ (w14): viền chữ, chuyển sắc, bóng, phản chiếu
  if (c.dc && ['textOutline', 'textFill', 'shadow', 'reflection'].some((t) => kid(rPr, t)?.namespaceURI?.includes('/word/2010/'))) { const fx = readFx(rPr, css.color || '#000000', (e) => colorIn(e, c.dc!), true); css['-fx'] = fx ? fxDecl(fx) : ''; }
}
/** Word co cặp chữ (kerning) khi w:kern > 0 và cỡ chữ ≥ ngưỡng đó. Mặc định của tài liệu nằm ở biến --kern (styles.css), kiểu và khúc chữ khác
    mặc định ghi font-kerning riêng. Word mới ghi sẵn w:kern = 2 ở w:docDefaults: bỏ qua thì dòng căn đều sát ngưỡng xuống dòng khác Word */
const kernOn = (css: RunCss, size = css['font-size']) => { const k = +(css['-kn'] ?? 0); return k > 0 && (parseFloat(size ?? '') || 10) * 2 >= k; };
/** Kiểu ký tự đè lên kiểu đoạn. Đậm, nghiêng, chữ hoa, gạch ngang là thuộc tính bật/tắt: kiểu đoạn đậm mà kiểu ký tự cũng đậm (Strong trong đề mục) thì
    Word hiện KHÔNG đậm (đo PDF Word tệp Tập 2, *NTT*H6 + Strong) */
const TOGGLE: [string, string, string][] = [['font-weight', 'bold', 'normal'], ['font-style', 'italic', 'normal'], ['text-transform', 'uppercase', 'none'], ['font-variant', 'small-caps', 'normal'], ['text-decoration-s', 'line-through', 'none']];
function runEff(c: Ctx, para: RunCss, rStyle: string | undefined, into: RunCss = para): RunCss {
  const css: RunCss = { ...into }; if (!rStyle) return css;
  const k: RunCss = {}; for (const s of chain(c, rStyle)) applyRPr(s.rPr, k, c);
  if (k['-ac'] && !k.color && css.color) k.color = '#000000';
  for (const [p, on, off] of TOGGLE) if (k[p] === on && para[p] === on) k[p] = off; else if (k[p] === off) delete k[p];
  return Object.assign(css, k);
}
function runCss(c: Ctx, pStyle: string | undefined, rStyle: string | undefined, rPr: Element | null, base: RunCss): RunCss {
  const css: RunCss = {};
  for (const s of chain(c, pStyle)) applyRPr(s.rPr, css, c);
  if (rStyle) Object.assign(css, runEff(c, pStyle ? css : base, rStyle, css));
  applyRPr(rPr, css, c);
  // chỉ giữ khác biệt so với nền (mặc định tài liệu + kiểu đoạn)
  const out: RunCss = {};
  for (const [k, v] of Object.entries(css)) if (base[k] !== v && k !== '-kn' && k !== '-ac') out[k] = v;
  if (css['-ac'] && !css.color && base.color && base.color !== '#000000') out.color = '#000000';
  { const s0 = base['--fs0'] ?? base['font-size'], on = kernOn({ ...base, ...css }, css['font-size'] ?? s0); if (on !== kernOn(base, s0)) out['font-kerning'] = on ? 'normal' : 'none'; }
  // thẻ đoạn mang cỡ nhỏ nhất của đoạn (xem convertParagraph): chữ theo cỡ kiểu phải ghi cỡ riêng
  if (base['--fs0'] && !css['font-size'] && base['font-size'] !== base['--fs0']) out['font-size'] = base['--fs0'];
  // thẻ đoạn mang phông của chữ nhỏ nhất: chữ theo phông tài liệu (không ghi phông) phải ghi phông riêng
  if (base['--ff0'] && !css['font-family'] && base['font-family'] !== base['--ff0']) out['font-family'] = base['--ff0'];
  return out;
}
const runCssToHtml = (css: RunCss): { open: string; close: string } => {
  const dec = [css['text-decoration-u'], css['text-decoration-s']].filter((x) => x && x !== 'none');
  const m: RunCss = { ...css };
  delete m['text-decoration-u']; delete m['text-decoration-s'];
  const ulv = css['text-decoration-u'] === 'underline' ? css['-ulv'] ?? '' : '';
  const cls = [css['-hid'] ? 'hid' : '', ulv === 'words' ? 'ulw' : ''].filter(Boolean);
  delete m['-ulv']; delete m['-hid']; delete m['-ac']; delete m['-fx'];
  if (dec.length) m['text-decoration'] = dec.join(' ');
  // kiểu gạch chân của Word (w:u w:val): đôi, chấm, nét đứt, gợn sóng, đậm
  const UL_STYLE: Record<string, string> = { double: 'double', dotted: 'dotted', dottedHeavy: 'dotted', dash: 'dashed', dashedHeavy: 'dashed', dashLong: 'dashed', dashLongHeavy: 'dashed', dotDash: 'dashed', dotDotDash: 'dashed', wave: 'wavy', wavyHeavy: 'wavy', wavyDouble: 'wavy' };
  const ulStyled = !!ulv && ulv !== 'words';
  if (ulStyled) { if (UL_STYLE[ulv]) m['text-decoration-style'] = UL_STYLE[ulv]; if (/thick|Heavy/.test(ulv)) m['text-decoration-thickness'] = '2px'; }
  else if (css['text-decoration-u'] === 'none' || css['text-decoration-s'] === 'none') m['text-decoration'] = 'none';
  let open = '', close = '';
  if (m['font-weight'] === 'bold') { open += '<b>'; close = '</b>' + close; delete m['font-weight']; }
  if (m['font-style'] === 'italic') { open += '<i>'; close = '</i>' + close; delete m['font-style']; }
  // chỉ số trên/dưới đặt TRONG CÙNG (sau span cỡ chữ): cỡ của chỉ số = 65 % cỡ chữ của khúc chữ, như Word – span cỡ chữ nằm trong
  // <sup> thì chỉ số hiện nguyên cỡ
  const vAlign = m['vertical-align'] === 'super' ? 'sup' : m['vertical-align'] === 'sub' ? 'sub' : ''; if (vAlign) delete m['vertical-align'];
  if (m['text-decoration'] === 'underline' && !ulStyled) { open += '<u>'; close = '</u>' + close; delete m['text-decoration']; }
  if (m['text-decoration'] === 'line-through') { open += '<s>'; close = '</s>' + close; delete m['text-decoration']; }
  if (m['font-size']) m['font-size'] = m['font-size'];
  const s = [styleCss(m), css['-fx']].filter(Boolean).join(';');
  if (s || cls.length) { open += `<span${cls.length ? ` class="${cls.join(' ')}"` : ''}${s ? ` style="${escHtml(s)}"` : ''}>`; close = '</span>' + close; }
  if (vAlign) { open += `<${vAlign}>`; close = `</${vAlign}>` + close; }
  return { open, close };
};

/* ---------- pPr → CSS ---------- */
type ParaInfo = { css: Record<string, string>; tag: string; cls: string[]; attrs: Record<string, string>; numId?: string; ilvl: number; style?: string; sect?: Element | null; frame?: StyleFrame | null };
/** Điểm dừng tab của một w:pPr CỘNG DỒN vào danh sách đã thừa kế (Word: kiểu con thêm điểm dừng, w:val="clear" gỡ điểm dừng của kiểu cha;
    trước đây danh sách của kiểu con thay hẳn danh sách của kiểu cha) */
/** Vị trí tab (twip → cm) đúng tới 1 twip; lệch dưới nửa twip so với số tròn 0,01 cm thì lấy số tròn (4.535 twip = 8 cm) */
const tabCm = (tw: number) => { const v = tw / 566.929, r = Math.round(v * 100) / 100; return Math.abs(r - v) < 0.0009 ? r : Math.round(v * 1e4) / 1e4; };
function applyTabs(pPr: Element | null, p: ParaInfo) {
  const tabs = kid(pPr, 'tabs');
  if (!tabs) return;
  type T = { pos: number; align: string; leader: string };
  let list: T[] = [];
  try { list = JSON.parse(p.attrs['data-tabs'] ?? '[]') as T[]; } catch { /* bỏ qua */ }
  for (const t of kids(tabs, 'tab')) {
    if (atn(t, 'pos') === undefined) continue;
    const v = at(t, 'val'), ld = at(t, 'leader'), pos = tabCm(atn(t, 'pos') ?? 0);
    list = list.filter((x) => Math.abs(x.pos - pos) > 0.005);
    if (v !== 'clear') list.push({ pos, align: v === 'center' ? 'center' : v === 'right' || v === 'end' || v === 'decimal' ? 'right' : 'left', leader: ld === 'dot' || ld === 'middleDot' ? 'dots' : ld === 'hyphen' ? 'dash' : ld === 'underscore' || ld === 'heavy' ? 'line' : 'none' });
  }
  list.sort((x, y) => x.pos - y.pos);
  if (list.length) p.attrs['data-tabs'] = JSON.stringify(list); else delete p.attrs['data-tabs'];
}
function applyPPr(pPr: Element | null, p: ParaInfo) {
  if (!pPr) return;
  const jc = at(kid(pPr, 'jc'), 'val');
  if (jc) p.css['text-align'] = jc === 'both' || jc === 'distribute' ? 'justify' : jc === 'center' ? 'center' : jc === 'right' || jc === 'end' ? 'right' : 'left';
  applyInd(kid(pPr, 'ind'), p);
  const sp = kid(pPr, 'spacing');
  if (sp) {
    const b = atn(sp, 'before'); if (b !== undefined) p.css['margin-top'] = twToPt(b) + 'pt';
    const a = atn(sp, 'after'); if (a !== undefined) p.css['margin-bottom'] = twToPt(a) + 'pt';
    // Khoảng cách "Tự động" (w:beforeAutospacing / w:afterAutospacing, kiểu Normal (Web)): Word đặt 14 pt, bỏ qua số before/after.
    // Số gốc giữ ở data-asp ("b12 a10": pt) để khi đoạn tắt Tự động thì dùng lại, và để ghi DOCX đúng cờ.
    for (const [k, css] of [['before', 'margin-top'], ['after', 'margin-bottom']] as const) {
      const au = sp.getAttribute('w:' + k + 'Autospacing'); const tag = k[0];
      const cur = (p.attrs['data-asp'] ?? '').split(' ').filter(Boolean);
      const old = cur.find((x) => x[0] === tag); const rest = cur.filter((x) => x[0] !== tag);
      const on = au === null ? !!old : !/^(0|false|off)$/.test(au);
      const raw = k === 'before' ? b : a;
      const keep = raw !== undefined ? twToPt(raw) : old ? +old.slice(1) : undefined;
      if (on) { p.css[css] = '14pt'; rest.push(tag + (keep ?? 14)); }
      else if (old && raw === undefined) p.css[css] = keep + 'pt';
      if (rest.length) p.attrs['data-asp'] = rest.join(' '); else delete p.attrs['data-asp'];
    }
    const ln = atn(sp, 'line'); const rule = at(sp, 'lineRule') ?? 'auto';
    // bội số (auto) theo đơn vị Word: dòng đơn = chiều cao tự nhiên của phông (--lhf), không bằng cỡ chữ
    if (ln !== undefined) p.css['line-height'] = rule === 'auto' ? lhCss(ln / 240) : rule === 'atLeast' ? `max(1.2em, ${twToPt(ln)}pt)` : twToPt(ln) + 'pt';
  }
  // w:keepNext w:val="0" tại đoạn bỏ "giữ với đoạn sau" thừa hưởng từ kiểu (vd. Body Text)
  { const fr = kid(pPr, 'framePr'); if (fr) p.frame = readFrame(fr); }
  { const kn = kid(pPr, 'keepNext'); if (kn) { p.attrs['data-keep'] = onOff(kn) ? '1' : '0'; } }
  // "Không thêm khoảng cách giữa các đoạn cùng kiểu" (w:contextualSpacing) – thường có ở List Paragraph / List Bullet
  const csp = kid(pPr, 'contextualSpacing'); if (csp) { if (onOff(csp) !== false) p.attrs['data-csp'] = '1'; else delete p.attrs['data-csp']; }
  applyTabs(pPr, p);
  // Kiểm soát dòng mồ côi/góa (Word mặc định bật; w:widowControl w:val="0" ở kiểu hoặc đoạn tắt) → data-wc="0"
  { const wc = kid(pPr, 'widowControl'); if (wc) { if (onOff(wc) === false) p.attrs['data-wc'] = '0'; else delete p.attrs['data-wc']; } }
  if (kid(pPr, 'pageBreakBefore') && onOff(kid(pPr, 'pageBreakBefore'))) p.attrs['data-pbb'] = '1';
  const shd = kid(pPr, 'shd'); if (shd) { const fill = at(shd, 'fill'); if (fill && fill !== 'auto') p.css['background-color'] = '#' + fill; }
  const bdr = kid(pPr, 'pBdr');
  // viền đoạn như Word: bề dày đúng sz/8 pt (không làm tròn điểm ảnh), khoảng cách chữ–viền trên/dưới = w:space (pt) – Title của Word
  // có viền dưới 1 pt cách chữ 4 pt; thiếu khoảng này mọi dòng sau lệch lên ~5 px
  if (bdr) { // nét ghép (đậm ngoài mảnh trong, nét ba…) giống nhau ở mọi cạnh: data-bxk; đường kẻ giữa các đoạn cùng khung: data-bxb (para-box.ts)
    const ks = new Set((['top', 'left', 'bottom', 'right'] as const).flatMap((k) => { const b = kid(bdr, k), v = at(b, 'val'); return !b || !v || v === 'none' || v === 'nil' ? [] : [`${LINE_FROM_WORD[k === 'top' || k === 'left' ? flipPair(v) : v] ?? 'single'}|${atn(b, 'sz') ?? 4}`]; }));
    const k = ks.size === 1 ? [...ks][0] : ''; if (/^(triple|thickThin|thinThick)/.test(k)) p.attrs['data-bxk'] = k; else if (ks.size) delete p.attrs['data-bxk'];
    const bt = kid(bdr, 'between'); if (bt) { const v = BORDER_VAL_TO_CSS[at(bt, 'val') ?? 'single'] ?? 'solid'; if (v === 'none') delete p.attrs['data-bxb']; else p.attrs['data-bxb'] = `${Math.max(0.25, (atn(bt, 'sz') ?? 4) / 8)}pt ${v} #${(at(bt, 'color') ?? '000000').replace('auto', '000000')},${atn(bt, 'space') ?? 0}`; }
  }
  const bxk = p.attrs['data-bxk']?.split('|');
  if (bdr) for (const side of ['top', 'bottom', 'left', 'right']) {
    const b = kid(bdr, side); if (!b) continue;
    const v = BORDER_VAL_TO_CSS[at(b, 'val') ?? 'single'] ?? 'solid';
    if (v === 'none') { delete p.css['border-' + side]; delete p.css['padding-' + side]; continue; }
    // nét đôi, nét ghép: w:sz là bề dày MỘT nét, viền chiếm chỗ cả nét lẫn khe
    p.css['border-' + side] = `${bxk ? kindWidth(bxk[0] as LineStyle, +bxk[1]) : Math.max(0.25, ((atn(b, 'sz') ?? 4) / 8) * (v === 'double' ? 3 : 1))}pt ${v} #${(at(b, 'color') ?? '000000').replace('auto', '000000')}`;
    const spc = atn(b, 'space') ?? 0;
    if ((side === 'top' || side === 'bottom') && spc > 0) p.css['padding-' + side] = spc + 'pt'; else delete p.css['padding-' + side];
    if (side === 'left' || side === 'right') p.attrs['data-bs' + side[0]] = String(spc); // viền trái/phải nằm NGOÀI chữ: bù ở cuối paraInfo
  }
  const numPr = kid(pPr, 'numPr');
  if (numPr) {
    const id = at(kid(numPr, 'numId'), 'val'), lv = atn(kid(numPr, 'ilvl'), 'val');
    if (id && id !== '0') { p.numId = id; p.ilvl = lv ?? 0; } else if (id === '0') { p.numId = undefined; }
    else if (lv !== undefined) p.ilvl = lv; // kiểu con chỉ đặt cấp (vd. *H2 dựa trên *H1 mang numId) → cấp của danh sách thừa hưởng
  }
  const ol = atn(kid(pPr, 'outlineLvl'), 'val'); if (ol !== undefined && ol < 9) p.attrs['data-ol'] = String(ol + 1);
  const sect = kid(pPr, 'sectPr'); if (sect) p.sect = sect;
}
function applyInd(ind: Element | null, p: ParaInfo) {
  if (!ind) return;
  const l = atn(ind, 'left') ?? atn(ind, 'start'); if (l !== undefined) p.css['margin-left'] = twToPt(l) + 'pt';
  const r = atn(ind, 'right') ?? atn(ind, 'end'); if (r !== undefined) p.css['margin-right'] = twToPt(r) + 'pt';
  const fl = atn(ind, 'firstLine'); if (fl !== undefined) p.css['text-indent'] = twToPt(fl) + 'pt';
  const hg = atn(ind, 'hanging'); if (hg !== undefined) p.css['text-indent'] = -twToPt(hg) + 'pt';
}
/** Thụt lề của đoạn đánh số theo kiểu như Word: thụt lề của cấp danh sách đè thụt lề kiểu gốc thừa hưởng (vd. List Paragraph
    0,5") nhưng thụt lề đặt ngay trong kiểu của đoạn thì đè lại cấp danh sách */
/** Cấp đề mục của một kiểu dựng sẵn (Heading n theo mã hoặc tên) – 0 nếu không phải */
function headLvlOf(c: Ctx, sid: string | undefined): number {
  if (!sid) return 0;
  const m = (c.styles.get(sid)?.name ?? sid).toLowerCase().replace(/\s+/g, '').match(/^heading(\d)$/) ?? sid.match(/^Heading(\d)$/);
  return m ? +m[1] : 0;
}
/** Danh sách nhiều cấp nối ĐÚNG cấp với đề mục (cấp i ↔ Heading i+1, như mẫu đánh số đề mục của Word) → thay bằng Đánh số đề mục
    của Writer được. Danh sách nối lệch cấp (vd. cấp 1 ↔ Heading 2, đề mục 1 không đánh số) phải giữ số theo kiểu/danh sách như Word. */
function headListOk(c: Ctx, numId: string, hlvl: number, ilvl: number): boolean {
  const abs = c.numAbs?.get(numId);
  const links = Array.from(c.lvlStyle ?? []).filter(([, v]) => v.list === 'a' + abs);
  if (!links.length) return hlvl === ilvl + 1;
  return links.every(([sid, v]) => headLvlOf(c, sid) === v.ilvl + 1);
}
function styleListInd(c: Ctx, styleId: string | undefined, numId: string | undefined, ilvl: number, p: ParaInfo) {
  if (!styleId || !numId) return;
  const own = c.styles.get(styleId);
  const lv = c.nums.get(numId)?.[ilvl];
  if (!lv?.ind || kid(own?.pPr ?? null, 'ind')) return;
  applyInd(lv.ind, p);
}
const NORMAL_VARS = new Set(['margin-top', 'margin-bottom', 'line-height', 'text-indent', 'text-align']);
function paraInfo(c: Ctx, pPr: Element | null): ParaInfo {
  const p: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 };
  const styleId = at(kid(pPr, 'pStyle'), 'val');
  p.style = styleId;
  const st = chain(c, styleId);
  // đoạn trong bảng: giãn dòng/khoảng cách của kiểu bảng (vd. Table Grid: dòng đơn, sau 0) đè mặc định tài liệu, nhưng kiểu đoạn
  // (kể cả Normal ngầm định) vẫn đè kiểu bảng – như Word và LibreOffice
  const tp = c.tblSt?.filter((s) => s.pPr) ?? [];
  if (tp.length) for (const s of tp) applyPPr(s.pPr, p);
  // đoạn không ghi kiểu = kiểu mặc định (Normal). Trong bảng có kiểu bảng: áp cả pPr của Normal (đè kiểu bảng). Ngoài ra khoảng cách,
  // thụt lề, căn lề của Normal đã là biến tài liệu (c.normal) nên chỉ lấy thêm thuộc tính không có biến tương ứng: tắt kiểm soát dòng
  // mồ côi/góa (w:widowControl 0 ở Normal – trước đây đoạn không ghi kiểu vẫn bị giữ 2 dòng, khác Word)
  if (!styleId) {
    const dn = chain(c, defaultParaStyle(c));
    if (tp.length) for (const s of dn) applyPPr(s.pPr, p);
    else for (const s of dn) { const wc = kid(s.pPr, 'widowControl'); if (wc) { if (onOff(wc) === false) p.attrs['data-wc'] = '0'; else delete p.attrs['data-wc']; } applyTabs(s.pPr, p); } // điểm dừng tab của Normal cũng áp cho đoạn không ghi kiểu (BC KTKT: tab đầu dòng tới 1 cm, không phải 1,27 cm)
  }
  for (const s of st) applyPPr(s.pPr, p);
  const styleNum = p.numId;
  styleListInd(c, styleId, styleNum, p.ilvl, p);
  // Word: đoạn tự tắt đánh số (numId 0) mà kiểu của nó có đánh số (w:numPr trong chuỗi kiểu) → thụt trái/thụt treo của kiểu – chỗ dành
  // cho số – cũng mất; chỉ còn thụt lề đặt tại đoạn. Đo trên PDF Word E-HSMT: 64 đoạn "13.1. …" gõ số bằng tay, kiểu treo 504 mà mọi
  // dòng thẳng một mép; trước đây dòng đầu lùi ra ngoài ô 33 px và các dòng sau thụt vào
  if (styleId && at(kid(kid(pPr, 'numPr'), 'numId'), 'val') === '0' && st.some((x) => kid(x.pPr, 'numPr'))) { p.css['margin-left'] = '0pt'; p.css['text-indent'] = '0pt'; }
  applyPPr(pPr, p);
  // kiểu người dùng có đánh số trong định nghĩa kiểu (không do đoạn tự đặt) → đánh số theo kiểu của P.Office, không đổi thành danh sách
  // đoạn tự đặt numPr trỏ một w:num khác cùng abstractNum với danh sách của kiểu (Word: Đánh số lại từ đầu) → vẫn đánh số theo kiểu;
  // lần đầu gặp w:num có startOverride ở cấp đó → data-nstart
  const ownNum = at(kid(kid(pPr, 'numPr'), 'numId'), 'val');
  const sameList = !!ownNum && ownNum !== '0' && ownNum !== styleNum && !!styleNum && c.numAbs?.get(ownNum) !== undefined && c.numAbs?.get(ownNum) === c.numAbs?.get(styleNum);
  if (sameList && c.styles.get(styleId ?? '')?.custom) {
    const ov = c.numOv?.get(ownNum!)?.get(p.ilvl);
    if (ov !== undefined && !(c.numSeen ??= new Set()).has(ownNum!)) p.attrs['data-nstart'] = String(ov);
    c.numSeen?.add(ownNum!);
  }
  // đoạn tự đặt numPr trỏ đúng danh sách của kiểu, chỉ khác cấp (Word: Tăng/Giảm thụt lề trên đoạn) → vẫn đánh số theo kiểu, data-nlvl
  const sameNum = !!ownNum && ownNum === styleNum;
  if (styleId && styleNum && (p.numId === styleNum && !kid(kid(pPr, 'numPr'), 'numId') || sameList || sameNum) && (c.styles.get(styleId)?.custom || headLvlOf(c, styleId) > 0 && !headListOk(c, styleNum, headLvlOf(c, styleId), p.ilvl)) && c.nums.has(styleNum)) {
    if (!c.styleNums.has(styleId)) {
      const ls = c.lvlStyle?.get(styleId);
      const own = ls && (c.numAbs?.get(styleNum) === ls.list.slice(1) || c.styles.get(styleId)) ? ls : undefined;
      // cấp của kiểu: theo w:lvl/w:pStyle, không thì theo numPr trong định nghĩa kiểu (không lấy cấp đoạn tự đặt)
      const stIlvl = (() => { let v = 0; for (const x of st) { const l = atn(kid(kid(x.pPr, 'numPr'), 'ilvl'), 'val'); if (l !== undefined) v = l; } return v; })();
      c.styleNums.set(styleId, own ? { numId: c.numAbs?.get(styleNum) === own.list.slice(1) ? styleNum : own.numId, ilvl: own.ilvl, list: own.list } : { numId: styleNum, ilvl: stIlvl, list: 'a' + (c.numAbs?.get(styleNum) ?? styleNum) });
    }
    const base = c.styleNums.get(styleId)!.ilvl;
    if (kid(kid(pPr, 'numPr'), 'ilvl') && p.ilvl !== base) {
      p.attrs['data-nlvl'] = String(p.ilvl);
      // thụt lề của cấp (danh sách đặt tại đoạn đè thụt lề của kiểu), trừ khi đoạn tự đặt thụt lề
      const lv = c.nums.get(ownNum ?? styleNum)?.[p.ilvl];
      if (lv?.ind && !kid(pPr, 'ind')) applyInd(lv.ind, p);
    }
    p.numId = undefined;
    // đoạn tự đặt thụt treo (w:ind tại đoạn): ô số rộng theo thụt treo của CHÍNH đoạn, không theo kiểu – chữ bắt đầu ở thụt trái của
    // đoạn như Word (BCĐXCT "1.2 Định hướng…": kiểu treo 0,63 cm, đoạn treo 0,25 cm)
    const hg = atn(kid(pPr, 'ind'), 'hanging');
    if (hg !== undefined && hg > 0) { p.css['--hang'] = +(hg / 20).toFixed(2) + 'pt'; p.css['--hgap'] = '0px'; }
  }
  // đoạn đặt numId 0: tắt đánh số mà kiểu mang theo (vd. dòng ảnh dùng kiểu đề mục)
  if (styleId && at(kid(kid(pPr, 'numPr'), 'numId'), 'val') === '0' && (styleNum && styleNum !== '0' || headLvlOf(c, styleId) > 0)) { p.numId = undefined; p.attrs['data-nonum'] = '1'; }
  // đoạn tự đặt numPr: thụt lề theo thứ tự của Word – kiểu < cấp danh sách < đoạn (từng thuộc tính)
  if (ownNum && ownNum !== '0' && p.numId === ownNum) { const lv = c.nums.get(ownNum)?.[p.ilvl]; if (lv?.ind) { applyInd(lv.ind, p); applyInd(kid(pPr, 'ind'), p); } }
  // kiểu KHÔNG dựa trên Normal (không có w:basedOn, vd. "table of figures" của Tập 3): Word lấy phần còn thiếu ở mặc định tài liệu –
  // dòng đơn, không khoảng trước/sau, không thụt, căn trái – chứ không phải của Normal (biến tài liệu)
  if (styleId && st.length && !st.some((x) => x.id === defaultParaStyle(c))) {
    const dd: ParaInfo = { css: { 'margin-top': '0pt', 'margin-bottom': '0pt', 'line-height': lhCss(1), 'text-indent': '0pt', 'text-align': 'left' }, tag: 'p', cls: [], attrs: {}, ilvl: 0 };
    applyPPr(c.defPPr, dd);
    for (const k of ['margin-top', 'margin-bottom', 'line-height', 'text-indent', 'text-align']) if (p.css[k] === undefined) p.css[k] = dd.css[k];
  }
  // bỏ giá trị trùng với mặc định của Normal (đã đưa vào biến tài liệu)
  const norm = chain(c, defaultParaStyle(c));
  const nd: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 };
  applyPPr(c.defPPr, nd); for (const s of norm) applyPPr(s.pPr, nd);
  // chỉ bỏ các giá trị có biến tài liệu tương ứng (--pb, --pa, --lh, --ti, --palign); thụt treo của Normal giữ tại đoạn
  for (const k of Object.keys(p.css)) if (nd.css[k] === p.css[k] && !styleId && NORMAL_VARS.has(k) && !(k === 'text-indent' && parseFloat(p.css[k]) < 0)) delete p.css[k];
  const name = (st[st.length - 1]?.name ?? styleId ?? '').toLowerCase().replace(/\s+/g, '');
  const m = name.match(/^heading(\d)$/) ?? (styleId ?? '').toLowerCase().match(/^heading(\d)$/);
  const olSt = [...st].reverse().find((s) => s.outline !== undefined);
  const outline0 = m ? +m[1] : olSt ? olSt.outline! + 1 : undefined;
  // cấp dàn ý lấy theo kiểu gần nhất có outlineLvl (NTTH2 dựa trên NTTH1 → cấp 1, như Word)
  // cấp dàn ý đặt riêng tại đoạn (w:outlineLvl trong pPr của đoạn) đè cấp của kiểu – 9 = Văn bản thường (không vào mục lục)
  const pOl = m ? undefined : atn(kid(pPr, 'outlineLvl'), 'val');
  const outline = pOl !== undefined ? (pOl < 9 ? pOl + 1 : undefined) : outline0;
  if (name === 'title' || styleId === 'Title') { p.tag = 'h1'; p.cls.push('title'); }
  else if (outline !== undefined && outline >= 1 && outline <= 9 && (m || name.startsWith('heading'))) { if (outline <= 3) p.tag = 'h' + outline; else p.attrs['data-outline'] = String(Math.min(9, outline)); }
  else if (name === 'caption') p.cls.push('caption');
  // kiểu tự tạo có cấp dàn ý (đề mục tự đặt) → vào mục lục, dẫn hướng, đánh số đề mục
  else if (outline !== undefined && outline >= 1 && outline <= 9 && (styleId && c.styles.get(styleId)?.custom || pOl !== undefined)) p.attrs['data-outline'] = String(outline);
  else if (styleId === 'Quote') p.tag = 'blockquote';
  if (styleId && !['Normal', 'Title', 'Caption', 'ListParagraph', 'Quote'].includes(styleId) && !m) p.attrs['data-ps'] = styleId;
  if (p.numId !== undefined && p.tag === 'p' && (!styleId || styleId === 'Normal')) p.attrs['data-np'] = '1'; // mục danh sách kiểu Normal: khi lưu không đổi thành List Paragraph
  // cấp dàn ý đặt riêng trên đoạn kiểu thường: KHÔNG phải kiểu Heading n – đánh dấu để CSS/ghi tệp không coi là đề mục dựng sẵn
  // (E-HSMT: đoạn Normal có outlineLvl 7 hiện theo kiểu Heading 8 của tệp – cỡ 28 căn giữa)
  if (p.attrs['data-outline'] && !p.attrs['data-ps'] && pOl !== undefined && p.tag === 'p') p.attrs['data-olp'] = '1';
  // w:contextualSpacing chỉ bỏ khoảng cách giữa hai đoạn CÙNG KIỂU (Word): ghi tên kiểu làm giá trị, CSS so khớp theo giá trị
  if (p.attrs['data-csp']) p.attrs['data-csp'] = styleId && styleId !== defaultParaStyle(c) ? styleId : '1';
  delete p.attrs['data-ol'];
  // Word vẽ viền trái/phải của đoạn RA NGOÀI vùng chữ (cách chữ w:space, chữ vẫn thẳng lề thụt): đệm = space, lùi lề ra bằng
  // space + bề dày viền. data-bxl/bxr (pt) để docx-write cộng trả khi ghi w:ind và ghi lại w:space
  for (const sd of ['left', 'right'] as const) {
    const sp = p.attrs['data-bs' + sd[0]]; delete p.attrs['data-bs' + sd[0]];
    const bw = parseFloat(p.css['border-' + sd] ?? '');
    if (sp === undefined || !(bw > 0)) continue;
    const off = +(+sp + bw).toFixed(3);
    if (+sp > 0) p.css['padding-' + sd] = sp + 'pt';
    const m0 = parseFloat(p.css['margin-' + sd] ?? '0') || 0;
    p.css['margin-' + sd] = +(m0 - off).toFixed(3) + 'pt';
    p.attrs['data-bx' + sd[0]] = String(off);
  }
  return p;
}
/** tbl: chuỗi kiểu bảng chứa đoạn. Word: phông, cỡ, màu… của kiểu bảng đè mặc định tài liệu (w:docDefaults), kiểu đoạn (kể cả Normal) đè lại
 *  (tệp mặc định Calibri, Table Grid ghi Times New Roman: chữ trong bảng là Times New Roman) */
const paraBaseCss = (c: Ctx, pStyle: string | undefined, tbl?: StyleDef[]): RunCss => {
  const css: RunCss = {};
  applyRPr(c.defRPr, css, c);
  for (const s of tbl ?? []) applyRPr(s.rPr, css, c);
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
  if (p.attrs['data-keep']) o.keepNext = p.attrs['data-keep'] === '1';
  if (p.attrs['data-tabs']) { try { o.tabs = JSON.parse(p.attrs['data-tabs']); } catch { /* bỏ qua */ } }
  const bd = parseBorder(css); if (bd) o.border = bd;
  if (css['background-color']) o.shade = css['background-color'];
  if (p.frame) o.frame = p.frame;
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
/** kiểu ký tự Hyperlink của Word, kể cả tên đã dịch và kiểu riêng dựa trên nó */
function isLinkStyle(c: Ctx, id: string | undefined): boolean {
  return !!id && chain(c, id).some((s) => s.type === 'character' && /^(followed\s*)?hyperlink\d*$|^siêu (liên )?kết|^liên kết$/i.test((s.name ?? s.id).trim()));
}
const isTocStyle = (c: Ctx, id: string | undefined) => /^toc\s*\d$/i.test(c.styles.get(id ?? '')?.name ?? id ?? '');
/** Kiểu ký tự người dùng của run: kiểu ký tự tự tạo, hoặc phần ký tự của kiểu liên kết ("…Char" → kiểu đoạn) */
function userCharStyle(c: Ctx, rStyle: string | undefined): string | undefined {
  const s = rStyle ? c.styles.get(rStyle) : undefined;
  if (!s || s.type !== 'character') return undefined;
  if (s.link) { const ps = c.styles.get(s.link); return ps?.custom && ps.type === 'paragraph' ? ps.id : undefined; }
  return s.custom ? s.id : undefined;
}
const parseBorder = (css: Record<string, string>): StylePara['border'] => {
  const side = (k: string) => css['border-' + k]?.match(/^([\d.]+)(px|pt)\s+(\w+)\s+(#[0-9a-fA-F]{6})/);
  const t = side('top'), b = side('bottom'), l = side('left'), r = side('right');
  const any = t ?? b ?? l ?? r;
  if (!any) return undefined;
  const sides = t && b && l && r ? 'box' : t && b ? 'topbottom' : t ? 'top' : b ? 'bottom' : 'left';
  const st = any[3] === 'double' || any[3] === 'dashed' || any[3] === 'dotted' ? any[3] : 'solid';
  const wpt = any[2] === 'pt' ? +any[1] : +any[1] / 1.33;
  const sp: [number, number] = [parseFloat(css['padding-top'] ?? '0') || 0, parseFloat(css['padding-bottom'] ?? '0') || 0];
  return { sides, style: st, width: Math.round(wpt * 4) / 4 || 0.75, color: any[4].toLowerCase(), ...((t && sp[0] !== 1) || (b && sp[1] !== 1) ? { sp } : {}) };
};
/** Các cấp có trong danh sách của tệp (cấp không có để trống – P.Office dùng mặc định như Word) */
const lvsOf = (all: Lvl[], css: (f: string) => string): (NumLv | undefined)[] => Array.from({ length: 9 }, (_, i) => {
  const x = all[i]; if (!x) return undefined;
  const cm = (tw: number) => Math.round(tw / 566.929 * 100) / 100;
  return x.fmt === 'bullet' ? { fmt: 'bullet', start: 1, sym: bulletOf(x.text, x.rPr ? at(kid(x.rPr, 'rFonts'), 'ascii') : undefined) ?? x.text ?? '•', left: cm(x.left), hang: cm(x.hanging) }
    : { fmt: css(x.fmt), start: x.start, text: x.text || `%${i + 1}.`, left: cm(x.left), hang: cm(x.hanging) };
});
const numOf = (c: Ctx, n: { numId: string; ilvl: number } | undefined): StylePara['num'] => { const r = numDef(c, n); return r ? { ...r, nid: n!.numId, sig: numKey(r) } : r; };
const numDef = (c: Ctx, n: { numId: string; ilvl: number } | undefined): StylePara['num'] => {
  const l = n ? c.nums.get(n.numId)?.[n.ilvl] : undefined;
  if (!l) return undefined;
  if (l.fmt === 'bullet') return { kind: 'bullet', ...(l.suff === 'space' || l.suff === 'nothing' ? { suff: l.suff } : {}), sym: bulletOf(l.text, l.rPr ? at(kid(l.rPr, 'rFonts'), 'ascii') : undefined) ?? l.text ?? '•', lvl: n!.ilvl, lv: lvsOf(c.nums.get(n!.numId) ?? [], (f) => f), ...(l.jc ? { jc: l.jc } : {}), ...(/^symbol$/i.test(at(kid(l.rPr, 'rFonts'), 'ascii') ?? '') ? { tall: true } : {}) };
  const [before, after] = (l.text || '%1.').split(/%\d/);
  const css = (f: string) => (NUMFMT_TO_CSS[f] && NUMFMT_TO_CSS[f] !== 'disc' ? NUMFMT_TO_CSS[f] : 'decimal');
  const all = c.nums.get(n!.numId) ?? [];
  // danh sách nhiều cấp nối với các kiểu (Word: *H1 1., *H2 1.1., …): số tính theo cả danh sách (data-sn), không theo từng kiểu
  const parts = l.text.match(/%\d/g) ?? [];
  return { kind: 'number', fmt: css(l.fmt), before: before ?? '', after: parts.length > 1 ? (l.text.slice(l.text.lastIndexOf(parts[parts.length - 1]) + 2)) : after ?? '', start: l.start,
    list: (n as { list?: string }).list ?? n!.numId, lvl: n!.ilvl, text: l.text || '%' + (n!.ilvl + 1) + '.', lv: lvsOf(all, css), ...(l.jc ? { jc: l.jc } : {}), ...(l.suff === 'space' || l.suff === 'nothing' ? { suff: l.suff } : {}) };
};
/** Kiểu dựng sẵn của tệp → định nghĩa ghi đè kiểu dựng sẵn của P.Office (mod = false: chỉ để hiển thị, khi lưu giữ nguyên styles.xml gốc).
    Ghi rõ mọi thuộc tính (màu tự động = đen, không đậm/nghiêng nếu tệp không đặt) để không dính màu chủ đề, phông đề mục hay
    giãn cách mặc định của P.Office – mở tệp Word nào thì hiện đúng định dạng của tệp đó. */
const BUILTIN_DOC_IDS = ['Heading1', 'Heading2', 'Heading3', 'Heading4', 'Heading5', 'Heading6', 'Heading7', 'Heading8', 'Heading9', 'Title', 'Caption', 'Quote'];
function builtinStylesOf(c: Ctx): UserStyle[] {
  const norm = defaultParaStyle(c);
  const out: UserStyle[] = [];
  const full = (id: string) => {
    const r: RunCss = {}; const p: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 };
    applyRPr(c.defRPr, r, c); applyPPr(c.defPPr, p);
    if (id !== norm) for (const x of chain(c, norm)) { applyRPr(x.rPr, r, c); applyPPr(x.pPr, p); }
    for (const x of chain(c, id)) { applyRPr(x.rPr, r, c); applyPPr(x.pPr, p); }
    return { r, p };
  };
  for (const id of BUILTIN_DOC_IDS) {
    const s = c.styles.get(id);
    if (!s) continue;
    const { r, p } = full(id);
    // đề mục đánh số theo danh sách gắn trong kiểu (nối lệch cấp, không thay được bằng Đánh số đề mục) → số theo kiểu (data-sn)
    const sn = c.styleNums.get(id);
    if (sn) styleListInd(c, id, sn.numId, sn.ilvl, p);
    const f = styleFontOf(r);
    const font = { ...f, kern: kernOn(r), bold: f.bold ?? false, italic: f.italic ?? false, underline: f.underline ?? false, color: f.color ?? '#000000', caps: f.caps ?? false, smallCaps: f.smallCaps ?? false, strike: f.strike ?? false };
    const para = styleParaOf(p);
    para.before = para.before ?? 0; para.after = para.after ?? 0;
    if (para.align === undefined) para.align = 'left';
    if (para.left === undefined) para.left = 0;
    if (para.first === undefined) para.first = 0;
    if (para.border === undefined) para.border = null;
    if (para.shade === undefined) para.shade = null;
    const num = numOf(c, sn); if (num) para.num = num;
    // còn lại: đánh số đề mục do Writer tự sinh (headNum) – không gắn vào kiểu dựng sẵn
    out.push({ id, name: id.replace(/^Heading(\d)$/, 'Heading $1'), type: 'para', base: 'Normal', next: s.next, font, para, quick: !!s.quick, ...(s.basedOn && s.basedOn !== id && c.styles.has(s.basedOn) ? { up: s.basedOn === norm ? 'Normal' : s.basedOn, own: ownKeys(c, id) } : {}) });
  }
  // kiểu dựng sẵn tệp chưa có: hiện đúng như định nghĩa mà bộ ghi sẽ thêm vào tệp khi kiểu được dùng (docx-write.ts stylesXml), không theo màu
  // chủ đề của P.Office – không thì lưu, mở lại chữ đổi màu, đổi cỡ
  const add = (id: string, font: StyleFont, para: StylePara) => { if (!c.styles.has(id)) out.push({ id, name: id.replace(/^Heading(\d)$/, 'Heading $1'), type: 'para', base: 'Normal', next: 'Normal', font: { color: '#000000', ...font }, para, quick: /^(Heading[123]|Title)$/.test(id) }); };
  [16, 14, 13, 13, 13, 13, 13, 13, 13].forEach((size, i) => add('Heading' + (i + 1), { size, bold: true, italic: i > 1 && i !== 4 }, { align: 'left', first: 0, before: i ? 6 : 12, after: 3 }));
  add('Title', { size: 20, bold: true }, { align: 'center', first: 0, before: 12, after: 12 });
  add('Caption', { size: (c.normal.size || 13) - 1, italic: true, bold: false }, { align: 'center', after: 10 });
  return out;
}
/** Thuộc tính ghi ngay ở kiểu id (không tính phần thừa hưởng) – khóa của StylePara, StyleFont */
function ownKeys(c: Ctx, id: string): string[] {
  const s = c.styles.get(id), r: RunCss = {}, p: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 };
  applyPPr(s?.pPr ?? null, p); applyRPr(s?.rPr ?? null, r, c);
  const o = Object.entries({ ...styleParaOf(p), ...styleFontOf(r) }).filter(([, v]) => v !== undefined).map(([k]) => k);
  if (r['-kn'] !== undefined) o.push('kern');
  if (kid(s?.pPr ?? null, 'numPr') || c.styleNums.get(id)) o.push('left', 'first'); // thụt lề theo cấp của danh sách
  if (o.includes('ls') || o.includes('exact')) o.push('ls', 'exact');
  if (kid(s?.pPr ?? null, 'pBdr')) o.push('border');
  if (kid(s?.pPr ?? null, 'shd')) o.push('shade');
  return [...new Set(o)];
}
/** Kiểu của tệp: mọi kiểu đoạn và kiểu ký tự định nghĩa trong styles.xml (trừ kiểu ẩn chưa dùng) đều nạp vào ngăn Kiểu như Word;
    kiểu có qFormat hiện ở bộ sưu tập Kiểu */
function userStylesOf(c: Ctx, html: string): UserStyle[] {
  const unesc = (v: string) => v.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
  const used = new Set([...Array.from(html.matchAll(/data-ps="([^"]+)"/g)), ...Array.from(html.matchAll(/data-cs="([^"]+)"/g))].map((m) => unesc(m[1])));
  for (const m of Array.from(html.matchAll(/data-tocps="([^"]+)"/g))) for (const id of unesc(m[1]).split(' ')) used.add(id); // kiểu TOC n của mục lục Word
  const norm = defaultParaStyle(c);
  const linkedChar = (s: StyleDef) => (s.link ? c.styles.get(s.link)?.type === 'character' : false);
  const builtinDoc = new Set([...BUILTIN_STYLE_IDS, ...BUILTIN_DOC_IDS]);
  const list = Array.from(c.styles.values()).filter((s) => !builtinDoc.has(s.id) && s.id !== norm && !s.isDefault && (
    (s.type === 'paragraph' && (used.has(s.id) || !s.hidden || s.quick)) ||
    (s.type === 'character' && !s.link && (used.has(s.id) || s.quick || (s.custom && !s.hidden)))));
  const ids = new Set(list.map((s) => s.id));
  return list.map((s): UserStyle => {
    const r: RunCss = {};
    if (s.type === 'character') {
      for (const x of chain(c, s.id)) applyRPr(x.rPr, r, c);
      return { id: s.id, name: s.name ?? s.id, type: 'char', font: styleFontOf(r), para: {}, quick: !!s.quick };
    }
    const p: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 };
    for (const x of chain(c, s.id)) { if (x.id === norm) continue; applyPPr(x.pPr, p); applyRPr(x.rPr, r, c); }
    const sn = c.styleNums.get(s.id);
    if (sn) styleListInd(c, s.id, sn.numId, sn.ilvl, p);
    const para = styleParaOf(p);
    const all = paraBaseCss(c, s.id), kern = kernOn(all) !== !!c.normal.kern ? { kern: kernOn(all) } : {};
    const num = numOf(c, sn); if (num) para.num = num;
    const ol = chain(c, s.id).reduce<number | undefined>((a, x) => (x.outline !== undefined ? x.outline : a), undefined);
    if (ol !== undefined) para.outline = ol >= 0 && ol <= 8 ? ol + 1 : 0;
    return { id: s.id, name: s.name ?? s.id, type: s.custom && s.custom && linkedChar(s) ? 'linked' : 'para', base: 'Normal', next: s.next && (s.next === s.id || ids.has(s.next) || BUILTIN_STYLE_IDS.has(s.next)) ? s.next : undefined, font: { ...styleFontOf(r), ...kern }, para, quick: !!s.quick, auto: s.auto || undefined, ...(used.has(s.id) && !s.quick ? { inDoc: true } : {}), ...(s.basedOn && s.basedOn !== norm && (ids.has(s.basedOn) || BUILTIN_DOC_IDS.includes(s.basedOn)) ? { up: s.basedOn, own: ownKeys(c, s.id) } : {}) };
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
      lv[atn(l, 'ilvl') ?? 0] = { fmt: at(kid(l, 'numFmt'), 'val') ?? 'decimal', text: at(kid(l, 'lvlText'), 'val') ?? '', start: atn(kid(l, 'start'), 'val') ?? 1, left: atn(ind, 'left') ?? 720, hanging: atn(ind, 'hanging') ?? 360, suff: at(kid(l, 'suff'), 'val') ?? 'tab', rPr: kid(l, 'rPr'), ind, jc: ((v) => (v === 'right' || v === 'end' ? 'right' : v === 'center' ? 'center' : undefined))(at(kid(l, 'lvlJc'), 'val')), pic: at(kid(l, 'lvlPicBulletId'), 'val') };
    }
    abs.set(at(a, 'abstractNumId') ?? '', lv);
  }
  for (const n of kids(root, 'num')) {
    const aid = at(kid(n, 'abstractNumId'), 'val') ?? '';
    const lv = (abs.get(aid) ?? []).map((l) => ({ ...l }));
    for (const o of kids(n, 'lvlOverride')) { const i = atn(o, 'ilvl') ?? 0; const so = atn(kid(o, 'startOverride'), 'val'); if (so !== undefined) { let m = (c.numOv ??= new Map()).get(at(n, 'numId') ?? ''); if (!m) c.numOv.set(at(n, 'numId') ?? '', (m = new Map())); m.set(i, so); } if (so !== undefined && lv[i]) lv[i].start = so; const l = kid(o, 'lvl'); if (l && lv[i]) { const f = at(kid(l, 'numFmt'), 'val'); if (f) lv[i].fmt = f; const t = at(kid(l, 'lvlText'), 'val'); if (t) lv[i].text = t; } }
    c.nums.set(at(n, 'numId') ?? '', lv);
    (c.numAbs ??= new Map()).set(at(n, 'numId') ?? '', aid);
  }
  // Word: kiểu ghi trong w:lvl/w:pStyle thuộc đúng cấp đó của danh sách – kể cả khi kiểu cha trỏ numId khác (vd. *H1 numId 12,
  // *H2 numId 2 cùng abstractNum có pStyle *H1/*H2 → vẫn là 1., 1.1. của một danh sách)
  for (const a of kids(root, 'abstractNum')) {
    const aid = at(a, 'abstractNumId') ?? '';
    const nid = Array.from(c.numAbs?.entries() ?? []).find(([, x]) => x === aid)?.[0];
    if (!nid) continue;
    for (const l of kids(a, 'lvl')) { const ps = at(kid(l, 'pStyle'), 'val'); if (ps) (c.lvlStyle ??= new Map()).set(ps, { numId: nid, ilvl: atn(l, 'ilvl') ?? 0, list: 'a' + aid }); }
  }
}
/** Chữ trong phông ký hiệu (Symbol, Wingdings): Word vẽ hình của phông theo MÃ byte (Symbol 'a' = α). Máy không có phông (Android,
 *  macOS, Linux) hoặc trình duyệt không ánh xạ thì hiện chữ Latin → đổi sang ký tự Unicode tương ứng để mọi máy hiện như Word;
 *  span.sym giữ phông + mã gốc, docx-write ghi lại w:sym. Mã không có trong bảng giữ nguyên (phông của tệp). */
const SYM_SYMBOL: Record<number, string> = Object.fromEntries([
  ...[...'ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ'].map((ch, i) => [0x41 + i, ch]),
  ...[...'αβχδεφγηιϕκλμνοπθρστυϖωξψζ'].map((ch, i) => [0x61 + i, ch]),
  [0x22, '∀'], [0x24, '∃'], [0x27, '∋'], [0x2a, '∗'], [0x2d, '−'], [0x40, '≅'], [0x5c, '∴'], [0x5e, '⊥'], [0x7e, '∼'],
  ...[...'ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…'].map((ch, i) => [0xa1 + i, ch]),
  ...[...'ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈'].map((ch, i) => [0xc0 + i, ch]),
  [0xe5, '∑'], [0xf1, '〉'], [0xf2, '∫'],
]);
const SYM_WING: Record<number, string> = { 0x4a: '☺', 0x4b: '😐', 0x4c: '☹', 0x6c: '●', 0x6e: '■', 0x6f: '□', 0x71: '❑', 0x75: '◆', 0x76: '❖', 0xa7: '▪', 0xa8: '◻', 0xd8: '➢', 0xe0: '→', 0xe8: '➔', 0xf0: '⇒', 0xfb: '✗', 0xfc: '✓', 0xfd: '☒', 0xfe: '☑', 0xa1: '○', 0x6d: '❍', 0x70: '◼' };
const symTable = (font: string) => (/^symbol$/i.test(font) ? SYM_SYMBOL : /^wingdings$/i.test(font) ? SYM_WING : symMap(font) ? {} : null);
const SYM_FF = `'Segoe UI Symbol','PO Symbols','Noto Sans Symbols','DejaVu Sans',serif`, EMOJI = /\p{Emoji_Presentation}/u; // biểu tượng cảm xúc màu: để hệ điều hành vẽ
/** chuỗi trong phông ký hiệu → HTML (span.sym cho ký tự đổi được); null: không phải phông ký hiệu. Ký hiệu trùng biểu tượng cảm xúc màu
 *  thì giữ mã của phông (vùng U+F0xx) và hiện bằng phông cùng tên kèm theo ứng dụng */
function symHtml(font: string | undefined, text: string, asText = false): string | null {
  const name = (font ?? '').replace(/["']/g, '').split(',')[0].trim();
  const tb = symTable(name), mp = symMap(name), greek = tb === SYM_SYMBOL;
  if (!tb) return null;
  let out = '';
  for (const ch of text) {
    const cp = ch.codePointAt(0)!, code = symCode(cp), u0 = tb[code] ?? mp?.get(code), u = u0 && EMOJI.test(u0) ? undefined : u0;
    if (!u0 && (code <= 0x20 || code > 0xff)) { out += code === 0x20 && cp > 0xff ? ' ' : escHtml(ch); continue; }
    out += `<span class="sym" contenteditable="false" data-symf="${escHtml(name)}" data-symc="${(0xf000 + code).toString(16).toUpperCase()}"${asText ? ` data-symt="${cp.toString(16)}"` : ''} style="font-family:${greek ? `'Times New Roman',Symbol` : `'${escHtml(name)}'`},${SYM_FF}">${u ?? String.fromCharCode(0xf000 + code)}</span>`;
  }
  return out;
}
const RARE_G = new RegExp(RARE.source, 'gu');
/** chữ của phông thường có lẫn ký tự hình hiếm phông có (hoa văn 🙞, mũi tên bổ sung, mã vùng riêng U+F0xx của Wingdings…): từng ký tự đó hiện bằng phông kèm theo;
 *  data-symu = ký tự gốc, lưu lại y nguyên với phông của đoạn chữ. other: phông ký hiệu ghi ở w:hAnsi/w:cs/w:eastAsia của cùng đoạn chữ */
function rareHtml(html: string, other?: string): string {
  return RARE.test(html) ? html.replace(RARE_G, (ch) => {
    if (EMOJI.test(ch)) return ch;
    const cp = ch.codePointAt(0)!;
    if (cp >= 0xf000 && cp <= 0xf0ff && other) return symHtml(other, ch, true) ?? ch;
    return `<span class="sym" contenteditable="false" data-symu="${cp.toString(16)}" style="font-family:'PO Symbols'">${ch}</span>`;
  }) : html;
}
/** Ký hiệu dấu đầu dòng của Word → ký tự Unicode (phông Symbol/Wingdings dùng vùng riêng F0xx) */
const PUA_BULLET: Record<number, string> = { 0xf0b7: '•', 0xf0a7: '▪', 0xf0d8: '➢', 0xf0fc: '✓', 0xf076: '❖', 0xf06e: '■', 0xf071: '❑', 0xf0a8: '◆', 0xf0e0: '→', 0xf0f0: '⇒', 0xf0d2: '•', 0xf02d: '-', 0xf02b: '+', 0xf02a: '*', 0xf0be: '–', 0xf0a4: '●', 0xf075: '◆', 0xf0f8: '✗' };
function bulletOf(text: string, font?: string): string | null {
  if (!text) return null;
  const cp = text.codePointAt(0)!, m = symMap(font);
  if (cp >= 0xf000 && cp <= 0xf0ff) return ((!m || /^(wingdings|symbol)$/i.test(font!)) && PUA_BULLET[cp]) || (m ?? symMap('Wingdings')!).get(cp & 0xff) || '•';
  if (m && !/^symbol$/i.test(font!)) return m.get(cp) ?? text;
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
      const toc = !rel && /^_Toc\d/.test(anchor ?? '');
      c.tocLink = (c.tocLink ?? 0) + (toc ? 1 : 0);
      flow.out.push(`<a href="${escHtml(href)}">`); convertRuns(c, Array.from(n.children), pStyle, base, flow, state); flow.out.push('</a>');
      if (toc) c.tocLink--;
      continue;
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
    if (ln === 'bookmarkStart') { const nm = at(n, 'name') ?? ''; if (nm && nm !== '_GoBack') flow.out.push(`<a id="${escHtml(nm)}" class="bm"${bmWhole(n) ? ' data-span="1"' : ''}></a>`); continue; }
    if (ln === 'fldSimple') {
      const instr = (at(n, 'instr') ?? '').trim();
      const inner: string[] = [];
      const f2: Flow = { out: inner, breakPage: flow.breakPage };
      convertRuns(c, Array.from(n.children), pStyle, base, f2, state);
      flow.out.push(fieldHtml(instr, inner.join('')));
      continue;
    }
    if (ln === 'sdt' || ln === 'smartTag' || ln === 'customXml' || ln === 'dir' || ln === 'bdo') {
      if (ln === 'sdt' && !kid(kid(n, 'sdtPr'), 'citation')) unsup(c, 'Điều khiển nội dung (hiển thị nội dung bên trong)');
      const content = ln === 'sdt' ? kid(n, 'sdtContent') : n;
      convertRuns(c, Array.from((content ?? n).children), pStyle, base, flow, state); continue;
    }
    if (ln === 'oMath' || ln === 'oMathPara') { flow.out.push(eqFromOmml(c, n)); continue; }
    if (ln === 'AlternateContent') { flow.out.push(altContentHtml(c, n)); continue; }
    if (ln === 'permStart' || ln === 'permEnd') { permMark(c, n, true); continue; }
    if (ln === 'proofErr' || ln === 'bookmarkEnd' || ln === 'commentReference' || ln === 'rPr' || ln === 'pPr') continue;
    if (ln === 'subDoc' || ln === 'contentPart') { flow.out.push(keepObj(c, n, 'Thành phần khác', '▫')); continue; }
  }
}
/** dấu trang bao trọn chữ của đoạn (bắt đầu trước khúc chữ đầu, kết thúc sau khúc chữ cuối của cùng đoạn) – Word đặt như vậy quanh
 *  đề mục khi chèn tham chiếu chéo và mục lục (_Ref…, _Toc…) */
function bmWhole(st: Element): boolean {
  const p = st.parentElement; const id = at(st, 'id');
  if (!p || p.localName !== 'p' || id === undefined) return false;
  const kids = Array.from(p.children); const i = kids.indexOf(st);
  const j = kids.findIndex((k, q) => q > i && k.localName === 'bookmarkEnd' && at(k, 'id') === id);
  const hasText = (k: Element) => /^(r|hyperlink|ins|fldSimple|smartTag|sdt)$/.test(k.localName) && !!(k.textContent ?? '').trim();
  return j > i && !kids.slice(0, i).some(hasText) && !kids.slice(j + 1).some(hasText) && kids.slice(i + 1, j).some(hasText);
}
function fieldHtml(instr: string, result: string): string {
  const key = instr.split(/\s+/)[0]?.toUpperCase() ?? '';
  if (key === 'HYPERLINK') { const m = instr.match(/HYPERLINK\s+(?:\\l\s+)?"([^"]+)"/i); return `<a href="${escHtml(m ? (instr.includes('\\l') ? '#' : '') + m[1] : '#')}">${result}</a>`; }
  if (key === 'REF' || key === 'PAGEREF' || key === 'NOTEREF') {
    // tham chiếu chéo của Word: liên kết tới dấu trang, giữ mã trường gốc để ghi lại đúng (\\* MERGEFORMAT, \\p …)
    const x = parseXrefInstr(instr);
    if (x) return `<a href="#${escHtml(encodeURIComponent(x.name))}" class="xref" data-xref="${x.what}" data-instr="${escHtml(instr)}">${result}</a>`;
  }
  if (key === 'PAGE' || key === 'NUMPAGES' || key === 'DATE' || key === 'TITLE' || key === 'TIME' || key === 'AUTHOR') return `<span class="fld" data-f="${key === 'NUMPAGES' ? 'PAGES' : key}" data-instr="${escHtml(instr)}" contenteditable="false">${result || '#'}</span>`;
  if (key === 'MERGEFIELD') {
    // trường trộn thư: «Tên» như Word (kết quả lưu trong tệp có thể là giá trị lần xem trước cuối) – giữ nguyên mã trường (\\* MERGEFORMAT, \\# …)
    const m = /^\s*MERGEFIELD\s+(?:"([^"]+)"|([^\s\\]+))/i.exec(instr);
    if (m) { const nm = escHtml(m[1] ?? m[2]); return `<span class="fld mf" data-mf="${nm}" data-instr="${escHtml(instr)}" contenteditable="false">«${nm}»</span>`; }
  }
  if (key === 'CITATION') {
    // trích dẫn (Tham chiếu › Chèn trích dẫn): giữ mã trường, chữ hiển thị là kết quả đã lưu
    const tags = parseCite(instr).tags;
    return `<span class="fld cite" contenteditable="false" data-cite="${escHtml(tags.join(';'))}" data-instr="${escHtml(instr)}">${result.replace(/<[^>]+>/g, '') || '(' + escHtml(tags[0] ?? '?') + ')'}</span>`;
  }
  if (key === 'BIBLIOGRAPHY') return result;
  if (key === 'TOC') { const tof = /\\c\s+"([^"]+)"/.exec(instr); return `<div class="toc${tof ? ' tof' : ''}" contenteditable="false" data-toc="3"${tof ? ` data-tof="${escHtml(tof[1])}"` : ''} data-instr="${escHtml(instr)}"></div>`; }
  return `<span class="fld" data-instr="${escHtml(instr)}">${result}</span>`;
}
function convertRun(c: Ctx, r: Element, pStyle: string | undefined, base: RunCss, flow: Flow, state: { fld: null | { instr: string; depth: number; result: string[] }; ins: Element | null; del: Element | null }) {
  const rPr = kid(r, 'rPr');
  let rStyle = at(kid(rPr, 'rStyle'), 'val');
  // dòng mục lục đọc như đoạn thường (dấu mở trường nằm chung đoạn với tiêu đề, trường đã mất…): Word vẫn không tô xanh, gạch chân
  if (rStyle && (c.tocLink || isTocStyle(c, pStyle)) && isLinkStyle(c, rStyle)) rStyle = undefined;
  const csId = userCharStyle(c, rStyle);
  // kiểu ký tự người dùng: gắn data-cs, chỉ giữ định dạng trực tiếp của run (phần của kiểu do CSS kiểu cung cấp)
  const css = runCss(c, pStyle, csId ? undefined : rStyle, rPr, base);
  // định dạng trực tiếp trùng với nền của đoạn nhưng khác kiểu ký tự (kiểu Arial cỡ 10, chữ ghi Times New Roman cỡ 12): phải ghi ra, không thì
  // CSS của kiểu ký tự thắng và chữ hiện sai phông, sai cỡ (E-HSMT trang 105)
  if (csId) {
    const st = runCss(c, undefined, rStyle, null, {}), full = runCss(c, pStyle, rStyle, rPr, {});
    if (st['background-color'] && !('background-color' in css)) css['background-color'] = st['background-color']; // kiểu ký tự có tô nền
    for (const [k, v] of Object.entries(st)) if (k[0] !== '-' && !(k in css) && full[k] !== undefined && full[k] !== v) css[k] = full[k];
  }
  const h0 = runCssToHtml(css);
  const open = csId ? `<span data-cs="${escHtml(csId)}">${h0.open}` : h0.open;
  const close = csId ? `${h0.close}</span>` : h0.close;
  // đổi định dạng có theo dõi (w:rPrChange): khung .fc trong cùng, mang khung định dạng cũ (fmt-track.ts)
  const rc = kid(rPr, 'rPrChange'); let fcO = '';
  if (rc) {
    const o = kid(rc, 'rPr'), os = at(kid(o, 'rStyle'), 'val'), oc = userCharStyle(c, os), h1 = runCssToHtml(runCss(c, pStyle, oc ? undefined : os, o, base));
    const au = at(rc, 'author') ?? ''; if (au && !c.authors.has(au)) c.authors.set(au, c.authors.size + 1);
    fcO = `<span class="fc au-${c.authors.get(au) ?? 1}" data-author="${escHtml(au)}" data-time="${escHtml((at(rc, 'date') ?? '').slice(0, 16))}" data-fo="${escHtml(oc ? `<span data-cs="${escHtml(oc)}">${h1.open}${h1.close}</span>` : h1.open + h1.close)}">`;
  }
  const push = (html: string) => {
    if (state.fld) { if (state.fld.depth === 2) state.fld.result.push(html); return; }
    let h = html;
    for (const id of c.openCmts) { h = `<mark class="cmt" data-cid="c${escHtml(id)}">${h}</mark>`; }
    flow.out.push(h);
  };
  let buf = '';
  const flush = () => { if (buf) { push(open + (fcO ? fcO + buf + '</span>' : buf) + close); buf = ''; } };
  for (const n of Array.from(r.children)) {
    const ln = n.localName;
    if (ln === 't' || ln === 'delText' || ln === 'instrText' || ln === 'delInstrText') {
      if (ln === 'instrText' || ln === 'delInstrText') { if (state.fld && state.fld.depth === 1) state.fld.instr += n.textContent ?? ''; continue; }
      const t = n.textContent ?? '';
      for (const id of c.openCmts) c.cmtQuote.set(id, (c.cmtQuote.get(id) ?? '') + t);
      const sh = symHtml(css['font-family'], t, true);
      buf += sh ?? rareHtml(nbSlash(escHtml(t).replace(/ {2}/g, ' &nbsp;')), RARE.test(t) ? ['hAnsi', 'cs', 'eastAsia'].map((k) => at(kid(rPr, 'rFonts'), k)).find((x) => symMap(x)) : undefined);
      continue;
    }
    if (ln === 'tab') { buf += '<span class="tabst none" contenteditable="false" style="width:36px">&nbsp;</span>'; continue; }
    if (ln === 'br') { const type = at(n, 'type'); // ngắt cột ở section một cột = ngắt trang (Word; E-HSMT Mẫu số 08)
      if (type === 'page' || (type === 'column' && (atn(kid(sectOf(c, n), 'cols'), 'num') ?? 1) <= 1)) { flush(); flow.breakPage(); } else buf += '<br>'; continue; }
    if (ln === 'cr') { buf += '<br>'; continue; }
    if (ln === 'noBreakHyphen') { buf += '‑'; continue; }
    if (ln === 'softHyphen') { buf += '­'; continue; }
    if (ln === 'sym') { const ch = at(n, 'char'); if (ch) { const f = at(n, 'font') ?? 'Symbol', code = String.fromCharCode(parseInt(ch, 16) & 0xff); buf += symHtml(f, code) ?? `<span style="font-family:'${escHtml(f)}'">${escHtml(code)}</span>`; } continue; }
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
    if (ln === 'drawing') { flush(); push(altHtml(n, drawingHtml(c, n))); continue; }
    if (ln === 'pict') { const rs = readVml(n, shapeCtx(c)); if (rs) { flush(); const id = nextObj(c); c.objs[id] = ser(n); push((rs.anc ? ANC0 : '') + shapeHtml(rs, id) + (rs.anc ? ANC1 : '')); continue; } }
    if (ln === 'pict' || ln === 'object') { flush(); const img = n.getElementsByTagNameNS('*', 'imagedata')[0]; const rid = img ? at(img, 'id') : undefined; const src = rid ? c.images.get(rid) : undefined; const sz = vmlBox(n); const boxCss = sz ? ` style="width:${sz[0]}px;height:${sz[1]}px;max-width:100%;vertical-align:bottom;padding:0"` : ''; push(keepObj(c, n, ln === 'object' ? 'Đối tượng nhúng' : 'Hình vẽ VML', src ? `<img src="${src}" style="${sz ? 'width:100%;height:100%;display:block' : 'max-width:100%'}">` : sz ? '<span style="display:block;padding:2px 6px">Hình nhúng</span>' : '▫', boxCss)); continue; }
    if (ln === 'ruby') { buf += escHtml(n.textContent ?? ''); continue; }
    if (ln === 'AlternateContent') { flush(); push(altContentHtml(c, n)); continue; }
  }
  flush();
}
function drawingHtml(c: Ctx, d: Element, keepXml?: string): string {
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
    // khoảng cách chữ tới ảnh = distT/distB/distL/distR của neo (Word mặc định 0 trên/dưới, 0,32 cm = 9 pt trái/phải) – đo trên PDF Word
    // (tệp mẫu 03): chữ bên ảnh kết thúc đúng cách mép ảnh distL
    const dist = (n: string, d: number) => Math.round(emuToPx(atn(box, n) ?? d) * 100) / 100;
    const dt = dist('distT', 0), db = dist('distB', 0), dl = dist('distL', 114300), dr = dist('distR', 114300);
    // Trên và dưới: không chữ nào hai bên ảnh – ảnh thành khối riêng, vị trí ngang theo căn/độ lệch
    if (wrap === 'wrapTopAndBottom') {
      // lệch xuống so với đoạn đủ chỗ cho một dòng (BC KTKT trang bìa, đo trên PDF Word): dòng của đoạn neo nằm TRÊN ảnh ở chỗ tự nhiên, ảnh ở
      // đỉnh đoạn + y, chữ kế tiếp bắt đầu sát đáy ảnh (không cộng khoảng cách đoạn). Dựng bằng khối nổi chiếm hết bề ngang, vùng tránh chữ
      // tính từ y (shape-outside) như ảnh bao chữ
      const pv0 = kid(box, 'positionV'); const vr0 = at(pv0, 'relativeFrom');
      const y0 = (!vr0 || vr0 === 'paragraph') && !kid(pv0, 'align') ? Math.round(emuToPx(+(kid(pv0, 'posOffset')?.textContent ?? 0)) * 100) / 100 : 0;
      if (y0 >= 16) {
        const wpx = Math.round(emuToPx(atn(kid(box, 'extent'), 'cx') ?? 0));
        const mlr = align === 'center' ? [`calc(50% - ${wpx / 2}px)`, `calc(50% - ${wpx / 2}px)`] : align === 'right' || align === 'outside' ? [`calc(100% - ${wpx}px)`, '0px'] : [`${Math.max(0, Math.round(emuToPx(off)))}px`, `calc(100% - ${wpx + Math.max(0, Math.round(emuToPx(off)))}px)`];
        return `float:left;clear:both;margin:${y0 + dt}px ${mlr[1]} ${db}px ${mlr[0]};shape-outside:inset(${y0}px 0 0 0);`;
      }
      // không căn (chỉ có độ lệch ngang): đặt đúng độ lệch so với mép trái vùng chữ, kể cả khi ảnh nằm nửa phải
      const rt = align === 'right' || align === 'outside';
      const ml = align === 'center' ? 'auto' : rt ? 'auto' : Math.max(0, Math.round(emuToPx(off))) + 'px';
      return `display:block;clear:both;margin:${dt}px ${align === 'center' ? 'auto' : rt ? '0' : 'auto'} ${db}px ${ml};`;
    }
    // độ lệch dọc so với đoạn (posOffset): ảnh nằm thấp hơn đỉnh đoạn y px, các dòng phía trên y vẫn chạy hết bề rộng như Word
    // (shape-outside thu vùng tránh chữ xuống từ y; lề trên = y giữ ảnh đúng chỗ) – tệp BCĐXCT trang 10: dòng "Theo đó…" trên ảnh
    const pv = kid(box, 'positionV'); const vrel = at(pv, 'relativeFrom');
    const y = (!vrel || vrel === 'paragraph') && !kid(pv, 'align') ? Math.max(0, Math.round(emuToPx(+(kid(pv, 'posOffset')?.textContent ?? 0)) * 100) / 100) : 0;
    return `float:${right ? 'right' : 'left'};margin:${y + dt}px ${right ? 0 : dr}px ${db}px ${right ? dl : 0}px;${y > 0 ? `shape-outside:inset(${y}px 0 0 0);` : ''}`;
  })();
  if (uri.endsWith('/picture')) {
    const blip = gd!.getElementsByTagNameNS('*', 'blip')[0];
    const rid = blip ? (at(blip, 'embed') ?? at(blip, 'link')) : undefined;
    const src = rid ? c.images.get(rid) : undefined;
    // bản vector đi kèm (biểu tượng của Word, biểu tượng và sơ đồ của P.Office): giữ để đổi màu, sửa tiếp
    const vb = gd!.getElementsByTagNameNS('*', 'svgBlip')[0], vs = vb ? c.images.get(at(vb, 'embed') ?? '') : undefined, vd = vs ? srcData(vs) : null;
    const svgA = vd ? svgAttr(new TextDecoder().decode(vd.bytes)) : '';
    const id = nextObj(c);
    c.objs[id] = keepXml ?? ser(d);
    // cắt xén (a:srcRect), đường viền (a:ln), đậm nhạt (a:alphaModFix) của ảnh – pic-ops.ts
    const fx = fxOfXml(c.objs[id]), cropCss = fxCss(fx), fxA = fxAttrs(fx);
    // xoay, lật (a:xfrm) – cả ảnh nổi lẫn ảnh cùng dòng
    const xf = box!.getElementsByTagNameNS('*', 'xfrm')[0] ?? null, rot = (atn(xf, 'rot') ?? 0) / 60000;
    const flip = (k: string) => /^(1|true)$/.test(at(xf, k) ?? ''), fh = flip('flipH'), fv = flip('flipV');
    const xfD = `${rot ? ` data-rot="${rot}"` : ''}${fh ? ' data-fh="1"' : ''}${fv ? ' data-fv="1"' : ''}`;
    const xfCss = rot || fh || fv ? `;transform:rotate(${rot}deg) scale(${fh ? -1 : 1}, ${fv ? -1 : 1})` : '';
    if (src && anchored) {
      // ảnh nổi như Word: neo theo trang/lề/cột/đoạn…, sau chữ (con dấu, chữ ký) hoặc trước chữ; bao chữ → float gần đúng
      const anc = readAnc(box!);
      const abs = anc.wrap === 'none';
      const ancS = escHtml(JSON.stringify(anc));
      const css = abs ? `position:absolute;z-index:${anc.behind ? -90 : 20};` : floatCss;
      return `${ANC0}<img src="${src}"${svgA} data-kobj="${id}" data-w="${Math.round(w)}" data-h="${Math.round(h)}" data-anc="${ancS}" data-wrap="${wrapAttr(anc)}"${xfD} data-sig="${imgSig(JSON.stringify(anc), wrapAttr(anc), rot ? String(rot) : '')}"${fxA} style="width:${Math.round(w)}px;height:${Math.round(h)}px;${cropCss}${css}${abs ? 'max-width:none' : 'max-width:100%'}${xfCss}">${ANC1}`;
    }
    const rotM = rotMargin(Math.round(w), Math.round(h), rot); // xoay: chừa chỗ theo khung đã xoay, bề ngang trước khi xoay được rộng hơn vùng chữ
    if (src) return `<img src="${src}"${svgA} data-kobj="${id}" data-w="${Math.round(w)}" data-h="${Math.round(h)}"${xfD}${fxA} style="width:${Math.round(w)}px;height:${Math.round(h)}px;${cropCss}${floatCss}${rotM ? `margin:${rotM};max-width:none` : 'max-width:100%'}${xfCss}">`;
    unsup(c, 'Ảnh không đọc được');
    return `<span class="kobj" contenteditable="false" data-kobj="${id}" style="display:inline-block;width:${Math.round(w)}px;height:${Math.round(h)}px;${floatCss}">Ảnh</span>`;
  }
  const style = ` style="display:inline-block;width:${Math.max(40, Math.round(w))}px;height:${Math.max(20, Math.round(h))}px;${floatCss}"`;
  if (uri.endsWith('/chart')) {
    // biểu đồ Word → biểu đồ P.Office sửa được; giữ XML gốc để ghi lại nguyên vẹn khi không sửa
    const cEl = gd!.getElementsByTagNameNS('*', 'chart')[0]; const rid = cEl ? at(cEl, 'id') : undefined;
    const xml = rid ? c.charts.get(rid) : undefined; const spec = xml ? readChart(xml, c.dc ? accentsOf(c.dc.theme.colors) : undefined) : null;
    if (spec) {
      const id = nextObj(c); c.objs[id] = ser(d);
      const sp = { ...spec, w: Math.max(120, Math.round(w)), h: Math.max(80, Math.round(h)) }; const enc = encodeSpec(sp);
      return `<span class="chart" contenteditable="false" data-chart="${enc}" data-kobj="${id}" data-orig="${enc}" title="Bấm đúp để sửa biểu đồ" style="${floatCss}">${chartSvg(sp)}</span>`;
    }
    return keepObj(c, d, 'Biểu đồ', 'Biểu đồ', style);
  }
  if (uri.includes('/diagram')) {
    // SmartArt: hiện theo bản vẽ có sẵn trong tệp; chưa sửa thì ghi lại nguyên XML gốc
    const box = kid(d, 'inline') ?? kid(d, 'anchor'), ext = kid(box, 'extent'), sp = c.smart?.get(smartRid(d) ?? ''), cx = atn(ext, 'cx') ?? 0, cy = atn(ext, 'cy') ?? 0;
    const sh = sp && c.dc ? readSmart(sp, { theme: c.dc.theme, ext: [cx, cy], w: Math.round(cx / 95.25) / 100, h: Math.round(cy / 95.25) / 100, name: 'SmartArt', imgs: sp.imgs }) : null;
    if (sh) { const id = nextObj(c); c.objs[id] = ser(d); const rs = grpOfShape(sh, box!.localName === 'anchor' ? readAnc(box!) : null); return (rs.anc ? ANC0 : '') + shapeHtml(rs, id) + (rs.anc ? ANC1 : ''); }
    return keepObj(c, d, 'Sơ đồ SmartArt', 'Sơ đồ', style);
  }
  if (uri.includes('wordprocessingShape') || uri.includes('wordprocessingGroup') || uri.includes('wordprocessingCanvas')) {
    const rs = readDml(d, shapeCtx(c));
    if (rs) { const id = nextObj(c); c.objs[id] = keepXml ?? ser(d); return (rs.anc ? ANC0 : '') + shapeHtml(rs, id) + (rs.anc ? ANC1 : ''); }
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
    // mô hình 3D: hiện ảnh dự phòng của tệp, kèm nội dung GLB và góc nhìn để xoay tiếp; chưa xoay thì giữ nguyên XML gốc khi lưu
    if (uri === M3_NS) {
      const fd = kid(ac, 'Fallback')?.getElementsByTagNameNS('*', 'drawing')[0], m = gd!.getElementsByTagNameNS('*', 'model3d')[0], glb = m ? c.images.get(at(m, 'embed') ?? '') : undefined;
      if (fd) {
        const h = altHtml(fd, drawingHtml(c, fd, ser(ac))); if (!glb || !h.includes('<img ')) return h;
        const rot = m.getElementsByTagNameNS('*', 'rot')[0], ang = (k: string) => (rot ? atn(rot, k) ?? 0 : 0) / 60000, ex = kid(kid(d, 'inline') ?? kid(d, 'anchor'), 'extent'), side = Math.min(atn(ex, 'cx') ?? 0, atn(ex, 'cy') ?? 0);
        const vs = atn(m.getElementsByTagNameNS('*', 'objViewport')[0] ?? null, 'viewportSz') ?? side, v = [ang('ax'), ang('ay'), ang('az'), side && vs ? +(vs / side).toFixed(4) : 1].join(',');
        return h.replace('<img ', `<img data-m3="${glb}" data-m3v="${v}" data-m3o="${v}" data-m3r="${Math.round(emuToPx(atn(ex, 'cx') ?? 0))},${Math.round(emuToPx(atn(ex, 'cy') ?? 0))}" `);
      }
    }
    // hình vẽ Word 2010+ (wps/wpg/wpc trong mc:Choice): vẽ từ DrawingML, giữ nguyên cả khối AlternateContent khi lưu
    const rs = readDml(d, shapeCtx(c));
    if (rs) { const id = nextObj(c); c.objs[id] = ser(ac); return (rs.anc ? ANC0 : '') + altHtml(d, shapeHtml(rs, id)) + (rs.anc ? ANC1 : ''); }
    const txt = Array.from(d.getElementsByTagNameNS('*', 'txbxContent')).flatMap((t) => Array.from(t.getElementsByTagNameNS('*', 'p')).map((p) => p.textContent ?? '')).filter(Boolean);
    const box = kid(d, 'inline') ?? kid(d, 'anchor'); const ext = kid(box, 'extent');
    const w = emuToPx(atn(ext, 'cx') ?? 0), h = emuToPx(atn(ext, 'cy') ?? 0);
    const style = ` style="display:inline-block;width:${Math.max(40, Math.round(w))}px;min-height:${Math.max(20, Math.round(h))}px;vertical-align:top"`;
    return keepObj(c, ac, txt.length ? 'Hộp văn bản' : 'Hình vẽ', txt.length ? `<span class="kobj-txt">${txt.map(escHtml).join('<br>')}</span>` : '', style);
  }
  const pict = (kid(ac, 'Fallback') ?? choice)?.getElementsByTagNameNS('*', 'pict')[0];
  if (pict) { const rs = readVml(pict, shapeCtx(c)); if (rs) { const id = nextObj(c); c.objs[id] = ser(ac); return (rs.anc ? ANC0 : '') + shapeHtml(rs, id) + (rs.anc ? ANC1 : ''); } }
  return keepObj(c, ac, 'Thành phần khác', '▫');
}

/* ---------- đoạn ---------- */
type ListFrame = { numId: string; ilvl: number; tag: string; liL?: number };
/** Đoạn kết thúc bằng xuống dòng mềm (w:br cuối đoạn): Word hiện thêm một dòng trống sau đó (dấu đoạn nằm ở dòng mới). HTML bỏ qua <br> cuối
    khối nên thêm một <br> giữ chỗ – khi ghi, <br> cuối đoạn là giữ chỗ và không thành w:br (docx-write skipBr). */
const HOLD_BR = '<br >'; // giữ dòng cho đoạn chỉ có hình nổi: không phải xuống dòng mềm của tệp, không thêm <br> thứ hai
const eolBr = (inner: string): string => {
  if (inner.includes(HOLD_BR)) return inner.replace(HOLD_BR, '<br>');
  if (/<br>(?:<\/(?:span|b|i|u|s|font)>)*$/.test(inner)) return inner + '<br>';
  // đoạn trống chỉ có dấu trang: vẫn cao một dòng
  if (inner.includes('class="bm"') && !/contenteditable|<img/.test(inner) && !inner.replace(/<[^>]+>/g, '')) return inner + '<br>';
  // đoạn chỉ có ảnh "Trên và dưới" lệch xuống (khối nổi): vẫn có một dòng trống ở trên ảnh
  if (inner.includes('shape-outside') && inner.includes('clear:both') && !/<br>/.test(inner) && !inner.replace(/<[^>]+>/g, '').replace(/&nbsp;|Ảnh/g, '').trim()) return inner + '<br>';
  return inner;
};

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
      const bu = lv ? bulletOf(lv.text, lv.rPr ? at(kid(lv.rPr, 'rFonts'), 'ascii') : undefined) : null;
      const col = lv?.rPr ? at(kid(lv.rPr, 'color'), 'val') : undefined;
      const st = [bu ? `--bu:"${bu.replace(/"/g, '\\"')}"` : '', col && col !== 'auto' ? `--buc:#${col}` : ''].filter(Boolean).join(';');
      const pic = lv?.pic !== undefined ? this.c.buPics?.get(lv.pic) : undefined;
      if (pic) { const e = document.createElement('ul'); setUlPic(e, pic); e.dataset.bu = '•'; e.style.setProperty('--bu', '"•"'); ulAttrs = ` data-bu="•" data-bup="${e.dataset.bup}" style="${escHtml(e.getAttribute('style') ?? '')}"`; }
      else if (st) ulAttrs = `${bu && !['•', '◦', '▪'].includes(bu) ? ` data-bu="${escHtml(bu)}"` : ''}${col && col !== 'auto' ? ` data-buc="#${col}"` : ''} style="${escHtml(st)}"`;
      // dấu đầu dòng phông Symbol (mặc định của Word): phông này cao hơn Times nên dòng đầu mỗi mục của Word cao thêm (đo PDF Word: ~1,2 px ở cỡ 13)
      const bf = lv?.rPr ? at(kid(lv.rPr, 'rFonts'), 'ascii') : undefined;
      if (pic) { /* ảnh: không theo phông ký hiệu */ } else if (bf && /^symbol$/i.test(bf)) ulAttrs += ' data-buf="symbol"';
      // dấu "-" phông Calibri trong đoạn Times New Roman: dòng đầu cao thêm 0,35 px (BC KTKT trang 58, 59: 18 mục lệch dồn 6 px)
      else if (bf && /^calibri$/i.test(bf) && Math.abs(fontLineFactor(this.c.normal?.font) - 1.149) < 0.01) ulAttrs += ' data-buf="calibri"';
    }
    // số bắt đầu theo bộ đếm của Word: danh sách bị đoạn khác/đề mục chen giữa vẫn đánh tiếp (cùng abstractNum), không về 1
    const k = this.cnt.get(this.c.numAbs?.get(numId) ?? numId)?.[ilvl];
    const start = f.kind === 'ol' && k !== undefined && k >= 1 ? k : f.start;
    // danh sách nhiều cấp mở thẳng ở cấp dưới (vd. "%1.%2." khi chưa có mục cấp 1 nào trong khối này): phần số cấp trên như Word (6.1.)
    const top = !this.stack.some((s) => s.numId === numId);
    const pre = f.multi && top && ilvl > 0 ? this.label(numId, ilvl).slice(0, this.label(numId, ilvl).length - this.ownPart(numId, ilvl).length) : '';
    const st = [start !== 1 ? `--start:${start - 1}` : '', f.multi && start !== 1 ? `counter-reset:mli ${start - 1}` : '', pre ? `--pre:"${pre.replace(/"/g, '')}"` : ''].filter(Boolean).join(';');
    const attrs = f.kind === 'ol' ? ` data-num="${numId}" data-ilvl="${ilvl}"${f.nf ? ` data-nf="${f.nf}"` : ''}${f.multi ? ' class="ml-dec"' : ''}${st ? ` style="${escHtml(st)}"` : ''}${start !== 1 ? ` start="${start}"` : ''}` : ` data-num="${numId}" data-ilvl="${ilvl}"${ulAttrs}`;
    this.out.push(`<${f.kind}${attrs}>`);
    this.stack.push({ numId, ilvl, tag: f.kind });
  }
  /** bộ đếm đánh số như Word: theo abstractNum (các w:num cùng abstractNum chạy nối nhau), startOverride bắt đầu lại ở lần đầu gặp */
  cnt = new Map<string, number[]>(); seenNum = new Set<string>();
  count(numId: string, ilvl: number) {
    const c = this.c, key = c.numAbs?.get(numId) ?? numId, lv = c.nums.get(numId) ?? [];
    let k = this.cnt.get(key); if (!k) this.cnt.set(key, (k = Array.from({ length: 9 }, (_, i) => (lv[i]?.start ?? 1) - 1)));
    if (!this.seenNum.has(numId)) { this.seenNum.add(numId); const ov = c.numOv?.get(numId); if (ov) for (const [i, v] of ov) k[i] = v - 1; }
    k[ilvl]++; for (let i = ilvl + 1; i < 9; i++) k[i] = (lv[i]?.start ?? 1) - 1;
  }
  label(numId: string, ilvl: number): string {
    const c = this.c, lv = c.nums.get(numId) ?? [], k = this.cnt.get(c.numAbs?.get(numId) ?? numId) ?? [];
    return (lv[ilvl]?.text ?? `%${ilvl + 1}.`).replace(/%(\d)/g, (_, d: string) => {
      const i = +d - 1, l = lv[i]; const v = Math.max(k[i] ?? 0, i < ilvl ? l?.start ?? 1 : 0);
      return numSample({ kind: 'number', fmt: NUMFMT_TO_CSS[l?.fmt ?? 'decimal'] ?? 'decimal', before: '', after: '', start: v }, 1);
    });
  }
  /** Vị trí mục danh sách như Word: dòng đầu bắt đầu ở thụt lề + thụt dòng đầu (chỗ đặt số/dấu), chữ sau số tới điểm dừng tab kế tiếp
      (tab tự đặt, vị trí thụt treo hoặc tab mặc định), các dòng sau ở thụt lề trái. li: margin-left (so với mục cha), text-indent,
      --wt = bề rộng ô số/dấu (data-wi; CSS đặt số/dấu trong dòng) */
  wordInd(p: ParaInfo) {
    const c = this.c, lv = c.nums.get(p.numId!)?.[p.ilvl];
    const pt = (v?: string) => (v && /pt$/.test(v) ? parseFloat(v) : 0);
    const L = pt(p.css['margin-left']), F = pt(p.css['text-indent']);
    // bề rộng số tính theo cỡ chữ của chính số (cỡ riêng của số, cỡ chữ của đoạn), không theo cỡ Normal: "10." cỡ 14 trong tệp Normal cỡ 11
    const fs = pt(p.css['--nmz']) || pt(p.css['font-size']) || c.normal.size || 11, ms = L + F;
    const chW = (s: string) => { let w = 0; for (const x of s) w += /[.,;:\/ ]/.test(x) ? 0.25 : /[()\[\]-]/.test(x) ? 0.333 : /\p{Lu}/u.test(x) ? 0.68 : /[ijltrI]/.test(x) ? 0.3 : 0.5; return w; };
    const mw = !lv || lv.fmt === 'bullet' ? 0.45 * fs : Math.max(0.25, chW(this.label(p.numId!, p.ilvl))) * fs;
    // số căn phải kết thúc tại vị trí dòng đầu (số nằm bên trái vị trí đó), căn giữa: nửa số mỗi bên
    const me = lv?.jc === 'right' ? ms : lv?.jc === 'center' ? ms + mw / 2 : ms + mw;
    if (lv?.jc) p.attrs['data-nj'] = lv.jc[0];
    let T = me;
    if (lv?.suff === 'space') T = me + 0.25 * fs;
    else if (lv?.suff !== 'nothing') {
      const cand: number[] = [];
      try { for (const t of JSON.parse(p.attrs['data-tabs'] ?? '[]') as { pos: number; align: string }[]) { const x = t.pos * 28.3465; if (x > me + 0.01) cand.push(x); } } catch { /* bỏ qua */ }
      if (F < 0 && L > me + 0.01) cand.push(L);
      const dt = (c.defTab ?? 720) / 20;
      T = cand.length ? Math.min(...cand) : (Math.floor(me / dt) + 1) * dt;
    }
    const parent = this.stack.length >= 2 ? this.stack[this.stack.length - 2].liL ?? 0 : 0;
    const top = this.stack[this.stack.length - 1]; if (top) top.liL = L;
    p.css['margin-left'] = +(L - parent).toFixed(2) + 'pt';
    p.css['text-indent'] = +F.toFixed(2) + 'pt';
    p.css['--wt'] = +Math.max(0, T - ms).toFixed(2) + 'pt';
    // sau số là dấu cách: số rộng bao nhiêu cũng cách chữ đúng một dấu cách (không theo bề rộng tối thiểu ước lượng)
    p.attrs['data-wi'] = lv?.suff === 'space' ? 's' : '1'; if (lv?.suff === 'nothing') p.attrs['data-suff'] = 'nothing';
  }
  /** phần số của chính cấp ilvl (từ %n của cấp đó tới hết) trong nhãn */
  ownPart(numId: string, ilvl: number): string {
    const t = this.c.nums.get(numId)?.[ilvl]?.text ?? '';
    const i = t.indexOf('%' + (ilvl + 1));
    if (i < 0) return '';
    const k = this.cnt.get(this.c.numAbs?.get(numId) ?? numId) ?? [], l = this.c.nums.get(numId)?.[ilvl];
    return numSample({ kind: 'number', fmt: NUMFMT_TO_CSS[l?.fmt ?? 'decimal'] ?? 'decimal', before: '', after: '', start: k[ilvl] ?? 1 }, 1) + t.slice(i + 2);
  }
  para(p: ParaInfo, inner: string) {
    const bk = this.c.blk;
    if (bk?.ed) { p.attrs['data-blk'] = bk.ed; if (bk.endAfterPara) { bk.ed = undefined; bk.endAfterPara = false; } }
    // đề mục 1–3 có đánh số (danh sách nhiều cấp nối với Heading) → giữ là đề mục, số do Writer tự sinh (Đánh số đề mục)
    if (p.numId !== undefined && this.c.nums.has(p.numId)) this.count(p.numId, p.ilvl);
    const hl = /^h[1-3]$/.test(p.tag) ? +p.tag[1] : +(p.attrs['data-outline'] ?? 0);
    // đề mục đặt numPr trỏ danh sách không nối đúng cấp đề mục (vd. Heading 3 dùng danh sách "%1.%2." riêng) → số của chính danh sách
    // đó như Word (tính theo thứ tự trong tệp, data-snx), vẫn là đề mục; lưu lại ghi đúng numPr gốc
    if (p.numId !== undefined && hl && !p.cls.includes('title') && this.c.nums.has(p.numId) && !headListOk(this.c, p.numId, hl, p.ilvl)) {
      const lv = this.c.nums.get(p.numId)![p.ilvl];
      if (lv && lv.fmt !== 'none') {
        p.attrs['data-sn'] = lv.fmt === 'bullet' ? bulletOf(lv.text, lv.rPr ? at(kid(lv.rPr, 'rFonts'), 'ascii') : undefined) ?? lv.text ?? '•' : this.label(p.numId, p.ilvl);
        p.attrs['data-snx'] = '1'; p.attrs['data-pnum'] = p.numId; p.attrs['data-pilvl'] = String(p.ilvl);
        if (p.css['text-indent']?.startsWith('-')) { p.css['--hang'] = p.css['text-indent'].slice(1); p.css['--hgap'] = '0px'; }
        if (lv.suff === 'space' || lv.suff === 'nothing') { delete p.css['--hang']; p.css['--hgap'] = lv.suff === 'space' ? '.25em' : '0px'; }
        if (lv.jc) p.attrs['data-nj'] = lv.jc[0];
      }
      p.numId = undefined;
    }
    if (p.numId !== undefined && (/^h[1-3]$/.test(p.tag) || p.attrs['data-outline']) && !p.cls.includes('title') && this.c.nums.has(p.numId)) {
      const lv = this.c.nums.get(p.numId)!;
      if (this.c.headNum === undefined && lv[0] && lv[0].fmt !== 'bullet' && lv[0].fmt !== 'none') {
        this.c.headNumId = p.numId;
        const abs = (id?: string) => (id === undefined ? undefined : this.c.numAbs?.get(id) ?? id), myAbs = abs(p.numId);
        const lvInd = (i: number) => { for (const st of this.c.styles.values()) { const np = kid(st.pPr, 'numPr'); if (!np || st.type !== 'paragraph') continue; if ((atn(kid(np, 'ilvl'), 'val') ?? 0) === i && abs(at(kid(np, 'numId'), 'val')) === myAbs) return kid(st.pPr, 'ind'); } return null; };
        this.c.headNum = { id: 'docx', name: 'Theo tệp', lv: [0, 1, 2, 3, 4, 5, 6, 7, 8].map((i) => ({ fmt: NUMFMT_TO_CSS[lv[i]?.fmt ?? 'decimal'] ?? 'decimal', text: lv[i]?.text || Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join('.') + '.', start: lv[i]?.start ?? 1, ...headPos(lv[i], lvInd(i)), ...(atn(kid(lv[i]?.rPr ?? null, 'sz'), 'val') ? { sz: atn(kid(lv[i]!.rPr, 'sz'), 'val')! / 2 } : {}) })) };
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
      this.wordInd(p);
      const st = styleCss(p.css);
      this.out.push(`<li${p.cls.includes('hid') ? ' class="hid"' : ''}${st ? ` style="${escHtml(st)}"` : ''}${attrStr(p.attrs)}>${eolBr(inner) || '<br>'}`);
      return;
    }
    this.closeLists(0);
    // đoạn kiểu đề mục không có chữ (dòng ảnh) không vào mục lục/Dẫn hướng – như Word
    if (p.attrs['data-outline'] && !inner.replace(/<[^>]*>/g, '').replace(/&nbsp;|\s|\u200b/g, '')) delete p.attrs['data-outline'];
    const st = styleCss(p.css);
    this.out.push(`<${p.tag}${p.cls.length ? ` class="${p.cls.join(' ')}"` : ''}${st ? ` style="${escHtml(st)}"` : ''}${attrStr(p.attrs)}>${eolBr(inner) || '<br>'}</${p.tag}>`);
  }
  secAt = 0; // vị trí trong out của khối đầu tiên thuộc section đang đọc
  raw(html: string) { this.closeLists(0); this.out.push(html.replace(/[\u0001\u0002]/g, '')); }
  html() { this.closeLists(0); return this.out.join('').replace(/[\u0001\u0002]/g, ''); }
}
const oxAttr = (c: Ctx, e: Element) => { const k = c.ox?.get(e); return k === undefined ? '' : ` data-ox="${k}"`; };
const attrStr = (a: Record<string, string>) => Object.entries(a).map(([k, v]) => ` ${k}="${escHtml(v)}"`).join('');

/** Word không ngắt dòng ngay sau "/" khi chữ cái đứng liền sau (909-QĐ/ĐTHVN, CV/BKHTC), trình duyệt thì ngắt trước chữ
 *  có dấu → bọc "/" và chữ sau trong khung không ngắt (.nbs) */
function nbSlash(h: string) { return h.includes('/') ? h.replace(/\/(\p{L}\p{M}*)/gu, '<span class="nbs">/$1</span>') : h; }
/** một đoạn Word có thể thành nhiều khối (chữ | ngắt trang | chữ | ngắt section): mảnh k ghi data-ox="<đoạn>:k/n" */
function convertParagraph(c: Ctx, p: Element, b: Builder) {
  // Chữ hoa lớn đầu đoạn của Word: một chữ cái trong đoạn khung riêng → nằm liền trong đoạn sau, hiện bằng .dropcap; giữ XML gốc để ghi lại
  const fr = kid(kid(p, 'pPr'), 'framePr'), nx = p.nextElementSibling;
  if (at(fr, 'dropCap') === 'drop' && /^["“‘(]?(\p{L}\p{M}*|\d)$/u.test(p.textContent ?? '') && nx?.localName === 'p' && !kid(kid(nx, 'pPr'), 'framePr') && !kid(kid(nx, 'pPr'), 'numPr') && (nx.textContent ?? '').trim() && !p.getElementsByTagNameNS(W_NS, 'drawing').length) {
    const id = nextObj(c); c.objs[id] = ser(p).replace(/ xmlns:w="[^"]*"/, '');
    const rp = kid(Array.from(p.children).find((k) => k.localName === 'r') ?? null, 'rPr'), col = at(kid(rp, 'color'), 'val'), on = (n: string) => { const e = kid(rp, n); return !!e && onOff(e) !== false; };
    const st = [col && /^[0-9a-f]{6}$/i.test(col) ? `color:#${col}` : '', on('b') ? 'font-weight:bold' : '', on('i') ? 'font-style:italic' : ''].filter(Boolean).join(';');
    const t = p.textContent ?? '';
    c.dropCap = { html: st ? `<span style="${st}">${escHtml(t)}</span>` : escHtml(t), t, id, lines: atn(fr, 'lines') ?? 3 };
    return;
  }
  const ox = c.ox?.get(p); const from = b.out.length;
  let k = 0;
  convertParagraphIn(c, p, b, ox === undefined ? undefined : () => `${ox}:${k++}/\u0005`);
  if (ox !== undefined) for (let i = Math.max(0, Math.min(from, b.out.length - 1)); i < b.out.length; i++) if (b.out[i].includes('\u0005')) b.out[i] = b.out[i].replace(/(\d+):(\d+)\/\u0005/g, k === 1 ? '$1' : `$1:$2/${k}`);
}
function convertParagraphIn(c: Ctx, p: Element, b: Builder, piece?: () => string) {
  const pPr = kid(p, 'pPr');
  const info = paraInfo(c, pPr);
  const pc = kid(pPr, 'pPrChange'), css0 = pc ? { ...info.css } : null; // đổi định dạng đoạn có theo dõi
  const base = paraBaseCss(c, info.style, c.tblSt); delete base['background-color']; // màu nền không thừa kế: ghi thẳng ở từng khúc chữ để khúc đã bỏ tô không bị khung ngoài che màu
  // thuộc tính run của kiểu đoạn → đưa lên thẻ đoạn (khác với Normal)
  const normBase = paraBaseCss(c, undefined);
  const pRun: RunCss = {};
  for (const [k, v] of Object.entries(base)) if (normBase[k] !== v) pRun[k] = v;
  // đề mục/tiêu đề: giao diện đã có kiểu riêng → chỉ giữ màu
  if (info.tag !== 'p') for (const k of Object.keys(pRun)) if (k !== 'color') delete pRun[k];
  // Chiều cao dòng như Word: mỗi dòng cao theo chữ lớn nhất TRÊN dòng đó. Dấu đoạn chỉ quyết định chiều cao đoạn RỖNG – đoạn có
  // chữ thì Word không giãn dòng cuối theo cỡ dấu đoạn (đo trên Word: ô bảng chữ 12, dấu đoạn 13 vẫn cao đúng n × dòng 12). Trình duyệt luôn cộng
  // thêm "strut" theo cỡ chữ của thẻ đoạn (= cỡ Normal) → đoạn toàn chữ nhỏ (bảng cỡ 11 trong tài liệu cỡ 13, hàng "(1) (2)…")
  // bị giãn dòng, bảng dài hơn Word. Đặt cỡ thẻ đoạn = cỡ nhỏ nhất của đoạn (chữ vẫn giữ cỡ riêng qua khung bọc);
  let runBase = base;
  // đề mục (h1–h6) cũng cần hệ số dòng đơn theo phông của chính nó: Heading phông chủ đề Calibri trong tài liệu Times New Roman cao
  // 1,22 × cỡ chữ chứ không 1,15 (đo trên PDF Word: thiếu 1,35 px mỗi đề mục cỡ 13, trang nhiều đề mục lệch dần)
  if (info.tag === 'p' || /^h[1-6]$/.test(info.tag)) {
    const ptv = (v?: string) => (v && /pt$/.test(v) ? parseFloat(v) : NaN);
    const bs = ptv(base['font-size']), ns = ptv(normBase['font-size']);
    let mn = Infinity, lf = 0, lfFont: string | undefined, mnFont: string | undefined;
    let mx = 0; // cỡ chữ lớn nhất trong đoạn
    for (const r of Array.from(p.getElementsByTagNameNS(W_NS, 'r'))) {
      let skip = false;
      for (let e = r.parentElement; e && e !== p; e = e.parentElement) if (['txbxContent', 'Fallback', 'del', 'drawing', 'pict', 'moveFrom'].includes(e.localName)) { skip = true; break; }
      if (skip || !Array.from(r.getElementsByTagNameNS(W_NS, 't')).some((t) => (t.textContent ?? '').length)) continue;
      const rPr = kid(r, 'rPr');
      const rc = runCss(c, info.style, at(kid(rPr, 'rStyle'), 'val'), rPr, {});
      const v = ptv(rc['font-size']);
      const ff = rc['font-family'] ?? base['font-family'] ?? c.normal?.font, f1 = fontLineFactor(ff);
      if ((isNaN(v) ? bs : v) < mn) { mn = isNaN(v) ? bs : v; mnFont = ff; }
      if ((isNaN(v) ? bs : v) > mx) mx = isNaN(v) ? bs : v;
      if (f1 > lf) { lf = f1; lfFont = ff; }
    }
    // dòng đơn của Word theo phông của chính chữ trên dòng (đoạn Arial trong tài liệu Calibri cao 1,15 chứ không 1,22 cỡ chữ);
    // đoạn rỗng theo phông của dấu đoạn
    const mk0 = kid(pPr, 'rPr');
    if (!lf) { lfFont = (mk0 ? runCss(c, info.style, undefined, mk0, {})['font-family'] : undefined) ?? base['font-family'] ?? c.normal?.font; lf = fontLineFactor(lfFont); }
    if (lf > 0) {
      const docF = fontLineFactor(c.normal?.font);
      if (Math.abs(lf - docF) > 0.005) {
        info.css['--lhf'] = String(lf);
        if (!info.css['line-height']) info.css['line-height'] = 'calc(var(--lh, 1.25) * var(--lhf))';
      }
      // số đo phông cho vị trí chữ trong dòng (styles.css): khác phông tài liệu thì ghi riêng
      const fm = fontVMetrics(lfFont), dm = fontVMetrics(c.normal?.font);
      if (fm && (!dm || fm.a !== dm.a || fm.w !== dm.w)) Object.assign(info.css, vmetricVars(fm));
    }
    const mk = kid(pPr, 'rPr');
    const ms = mk ? ptv(runCss(c, info.style, undefined, mk, {})['font-size']) : NaN;
    const mark = isNaN(ms) ? bs : ms;
    const strut = Math.min(mn, mark);
    // cả khi cỡ của KIỂU ĐOẠN lớn hơn mọi chữ trong đoạn (kiểu cỡ 14, chữ và dấu đoạn đều ghi cỡ 13 – BC KTKT): khung bọc cỡ 14 làm mỗi
    // dòng cao thêm ~1,8 px so với Word
    if (info.tag === 'p' && isFinite(strut) && !isNaN(ns) && !isNaN(bs) && strut < Math.max(ns, bs) - 0.01) {
      info.css['font-size'] = strut + 'pt';
      delete pRun['font-size']; // khung bọc cỡ lớn cũng tạo strut → cỡ ghi thẳng vào từng run
      runBase = { ...base, 'font-size': strut + 'pt', '--fs0': bs + 'pt' };
    } else if (info.tag === 'p' && pRun['font-size'] && isFinite(mn) && mn > bs + 0.01) {
      // kiểu đoạn cỡ 13, mọi chữ ghi cỡ 14: khung bọc cỡ 13 không chứa chữ nào nhưng trình duyệt làm tròn độ lên/xuống của từng cỡ nên hộp
      // của nó thò ra dưới hộp chữ 14 → mỗi dòng cao thêm 0,2–0,5 px (E-HSMT trang 25). Bỏ khung cỡ kiểu, thẻ đoạn mang cỡ nhỏ nhất của chữ
      info.css['font-size'] = mn + 'pt';
      delete pRun['font-size'];
      runBase = { ...base, 'font-size': mn + 'pt', '--fs0': bs + 'pt' };
    }
    // Giãn dòng "tối thiểu" (max(1.2em, X)): em là cỡ chữ của THẺ ĐOẠN, nhưng dòng của Word cao theo cỡ chữ thật trên dòng. Đoạn kiểu
    // Normal cỡ 12 mà chữ ghi cỡ 14, tối thiểu 11,7 pt: Word mỗi dòng 16,1 pt (dòng đơn cỡ 14), P.Office chỉ 15,1 pt – E-HSMT Chương VIII
    // hụt 1,3 px mỗi dòng. Đổi hệ số em theo cỡ chữ lớn nhất của đoạn (dòng đơn = hệ số dòng của phông × cỡ chữ)
    { const lh0 = info.css['line-height'];
      if (lh0 && /^max\(1\.2em, /.test(lh0) && info.tag === 'p' && isFinite(strut) && !isNaN(bs) && mx > 0) {
        // thẻ đoạn mang cỡ nhỏ nhất của chữ/dấu đoạn (strut cỡ khác chữ làm hộp dòng cao hơn giá trị line-height: hai hộp lệch đường gốc)
        if (strut > bs + 0.01 && !info.css['font-size']) { info.css['font-size'] = strut + 'pt'; delete pRun['font-size']; runBase = { ...base, 'font-size': strut + 'pt', '--fs0': bs + 'pt' }; }
        const own = ptv(info.css['font-size']) || bs;
        if (own > 0) info.css['line-height'] = lh0.replace('1.2em', +((lf || 1.15) * Math.max(mx, own) / own).toFixed(4) + 'em');
      }
      // đoạn trống, đề mục: dòng đơn theo hệ số của phông (Times New Roman 1,15), không phải 1,2 (Tập 8 trang 9: thừa 0,9 px mỗi đoạn)
      else if (lh0) info.css['line-height'] = lh0.replace(/^max\(1\.2em, /, `max(${+(lf || 1.15).toFixed(4)}em, `); }
    // Giãn dòng "chính xác": hộp chữ cỡ 14 trong thẻ đoạn cỡ 12 cùng chiều cao 18 pt nhưng đường gốc lệch nhau → trình duyệt nới dòng thêm
    // 1 px (E-HSMT trang 174: 8 dòng thừa 8 px). Thẻ đoạn mang đúng cỡ nhỏ nhất của chữ
    if (info.tag === 'p' && isFinite(mn) && !isNaN(bs) && /^[\d.]+pt$/.test(info.css['line-height'] ?? '') && Math.abs((ptv(info.css['font-size']) || bs) - mn) > 0.01) {
      info.css['font-size'] = mn + 'pt'; delete pRun['font-size']; runBase = { ...base, 'font-size': mn + 'pt', '--fs0': bs + 'pt' };
    }
    // Đề mục mà mọi chữ đều ghi cỡ riêng nhỏ hơn cỡ của kiểu (Heading 1 cỡ 18, chữ cỡ 14): dòng cao theo cỡ chữ thật, không theo cỡ kiểu
    if (/^h[1-6]$/.test(info.tag) && isFinite(mn) && !isNaN(bs) && mx < bs - 0.01) info.css['font-size'] = mx + 'pt';
    // strut của thẻ đoạn mang PHÔNG tài liệu (.page): đoạn chữ phông khác cùng cỡ (bảng phông, ô bảng Georgia/Tahoma… trong tài liệu
    // Times) bị cộng thêm phần lên/xuống của phông tài liệu → cao hơn Word ~1 px mỗi dòng (đo tệp mẫu 01: Tahoma 9 cao 18,4 thay vì 17,4).
    // Đặt phông thẻ đoạn = phông của chữ cỡ nhỏ nhất (strut nằm gọn trong hộp chữ ấy); run phông khác vẫn ghi phông riêng.
    const normF = (f?: string) => (f ?? '').split(',')[0].replace(/["']/g, '').trim().toLowerCase();
    if (info.tag === 'p' && mnFont && normF(mnFont) !== normF(c.normal?.font)) {
      info.css['font-family'] = mnFont;
      runBase = { ...runBase, 'font-family': mnFont, '--ff0': (c.tblSt?.some((x) => x.rPr) ? paraBaseCss(c, undefined, c.tblSt)['font-family'] : undefined) ?? c.normal?.font ?? 'Times New Roman' };
      delete pRun['font-family']; // khung bọc phông kiểu đoạn cũng tạo hộp dòng riêng → run phông khác ghi thẳng phông
    }
  }
  // kiểu đoạn có gạch ngang (gạch chân) mà có chữ tự bỏ gạch: đường gạch của thẻ đoạn vẽ đè lên mọi chữ, chữ không tự tắt được →
  // tắt ở thẻ đoạn, chữ còn gạch ghi đường gạch riêng (W166)
  if ((['text-decoration-s', 'text-decoration-u'] as const).some((k) => base[k] && base[k] !== 'none' && kids(p, 'r').some((r) => { const e = kid(kid(r, 'rPr'), k.endsWith('s') ? 'strike' : 'u'); return !!e && (k.endsWith('s') ? !onOff(e) : at(e, 'val') === 'none'); }))) {
    info.css['text-decoration-line'] = 'none'; runBase = { ...runBase }; delete runBase['text-decoration-s']; delete runBase['text-decoration-u'];
  }
  if (pc && css0) {
    // định dạng cũ: dựng từ w:pPr cũ như đoạn thường, thêm phần bộ đọc đặt theo chữ của đoạn (cỡ, số đo phông)
    const seen = c.numSeen; c.numSeen = new Set(seen); const o = paraInfo(c, kid(pc, 'pPr')); c.numSeen = seen;
    const css: Record<string, string> = {}; for (const [k, v] of Object.entries(info.css)) if (css0[k] !== v) css[k] = v; Object.assign(css, o.css);
    const li = o.tag === 'p' && !o.attrs['data-outline'] && o.numId !== undefined && c.nums.has(o.numId), s = styleCss(css), opx = kid(pc, 'pPr');
    const l = li ? Array.from({ length: o.ilvl + 1 }, (_, i) => { const tg = c.nums.get(o.numId!)?.[i]?.fmt === 'bullet' ? 'ul' : 'ol'; return `<${tg}${i ? '' : ` data-num="${o.numId}"`}></${tg}>`; }) : undefined;
    info.attrs['data-pf'] = JSON.stringify({ t: li ? 'li' : o.tag, c: o.cls.join(' ') || undefined, s: s || undefined, a: Object.keys(o.attrs).length ? o.attrs : undefined, l, x: opx ? ser(opx).replace(/ xmlns:\w+="[^"]*"/g, '') : '<w:pPr/>' });
    const au = at(pc, 'author') ?? ''; if (au && !c.authors.has(au)) c.authors.set(au, c.authors.size + 1);
    info.attrs['data-pfa'] = au; info.attrs['data-pft'] = (at(pc, 'date') ?? '').slice(0, 16);
  }
  const pr = runCssToHtml(pRun);
  // dấu đoạn có rPr riêng (vd. cả đoạn đậm) không ảnh hưởng chữ → bỏ qua
  const parts: string[][] = [[]];
  // Word bỏ qua dấu ngắt trang nằm trong ô bảng: không sang trang, không thành dòng (E-HSMT trang 37: ô tiêu đề "Chương II" mở đầu
  // bằng w:br type="page" mà hàng vẫn nằm ngay dưới đoạn trước, không có dòng trống)
  let inTc = false; for (let a = p.parentElement; a && !inTc; a = a.parentElement) { if (a.localName === 'tc') inTc = true; else if (a.localName === 'body' || a.localName === 'txbxContent') break; }
  const flow: Flow = { out: parts[0], breakPage: () => { if (inTc) return; parts.push([]); flow.out = parts[parts.length - 1]; } };
  const state = { fld: null as null | { instr: string; depth: number; result: string[] }, ins: null as Element | null, del: null as Element | null };
  convertRuns(c, Array.from(p.children), info.style, runBase, flow, state);
  if (state.fld) flow.out.push(state.fld.result.join(''));
  parts.forEach((part, i) => {
    if (i > 0) b.raw(`<div class="brk" data-brk="page"${piece ? ` data-ox="${piece()}"` : ''} contenteditable="false"><span>Ngắt trang</span></div>`);
    let inner = part.join('');
    // dấu cách mở đầu đoạn: Word vẫn hiện (dòng đầu lùi vào một dấu cách), trình duyệt thì nuốt → đổi thành dấu cách không ngắt
    // (E-HSMT trang 89: thiếu dấu cách này dòng đầu chứa thêm một từ, đoạn ngắn đi một dòng)
    // <wbr>: ô bảng tự co giãn cột không coi dấu cách + chữ đầu là một từ dài (BC KTKT trang 65: cột " Trung bình" rộng hơn Word 2 px)
    inner = inner.replace(/^((?:<(?!img|br|span class="(?:tabst|kobj|eq|chart|fld|shape))[^>]+>)*) (?=[^ ]|$)/, `$1&nbsp;${inTc && info.css['text-align'] === 'center' ? '<wbr>' : ''}`);
    inner = keepSpaces(inner);
    // dấu đoạn sau ngắt trang cuối đoạn nằm cùng dòng với dấu ngắt (trang cũ), không thành dòng trống ở đầu trang sau – mọi chế độ
    // tương thích, trừ tệp cũ bật w:splitPgBreakAndParaMark (đo PDF Word tệp compat 14)
    if (i > 0 && i === parts.length - 1 && !inner.trim() && !c.splitPg) return;
    let hold = false; // đoạn chỉ neo hình nổi, không chữ
    if (inner.includes(ANC0)) {
      // đoạn chỉ chứa hình nổi: Word vẫn hiện một dòng trống → giữ dòng bằng <br>
      const rest = inner.replace(/\u0001[\s\S]*?\u0002/g, '');
      // hình/ảnh nổi bao chữ (vuông, khít, trên-dưới) neo theo ĐOẠN: Word đặt theo đỉnh đoạn, không theo vị trí ký tự neo trong đoạn →
      // đưa lên đầu đoạn để khối float bắt đầu từ dòng đầu (neo ở cuối đoạn thì float rơi xuống dưới đoạn)
      const lead: string[] = [];
      inner = inner.replace(/\u0001([\s\S]*?)\u0002/g, (m, h: string, off: number) => {
        const wrap = /data-wrap="([^"]*)"/.exec(h)?.[1] ?? '';
        const vr = /&quot;vr&quot;:&quot;([a-zA-Z]+)&quot;/.exec(h)?.[1] ?? /"vr":"([a-zA-Z]+)"/.exec(h)?.[1];
        if (/^(square|tight|through|topBottom)$/.test(wrap) && (!vr || vr === 'paragraph')) {
          // ghi số ký tự đứng trước ký tự neo gốc (ao): Word giữ hình cùng trang với ký tự neo – đoạn vắt trang mà ký tự neo rơi
          // sang trang sau thì cả đoạn (cùng hình) sang trang sau (layout.ts ancAfterSplit)
          const ao = inner.slice(0, off).replace(/\u0001[\s\S]*?\u0002/g, '').replace(/<[^>]+>/g, '').replace(/&[a-z#0-9]+;/gi, 'x').length;
          lead.push(ao > 0 ? h.replace(/data-anc="([^"]*)"/, (_mm, j: string) => `data-anc="${j.replace(/\}$/, `,${j.includes('&quot;') ? '&quot;ao&quot;' : '"ao"'}:${ao}}`)}"`) : h);
          return '';
        }
        return m;
      });
      if (lead.length) inner = lead.join('') + inner;
      inner = inner.replace(/[\u0001\u0002]/g, '');
      if (!rest.replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').trim() && !/<(img|br|span class="(kobj|eq|chart|tabst|fld))/.test(rest)) { inner += HOLD_BR; hold = true; }
    }
    // đoạn chỉ có ảnh nội dòng, không chữ: Word lấy chiều cao dòng đúng bằng ảnh (không cộng phần lửng dưới đường cơ sở của phông) →
    // đặt ảnh sát đáy hộp dòng; để nguyên khi có chữ (Word: đáy ảnh ở đường cơ sở, phần lửng của chữ nằm dưới)
    if (inner.includes('<img ') && !inner.replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').trim()) inner = inner.replace(/<img [^>]*>/g, (t) => (t.includes('data-anc=') ? t : t.replace(/max-width:(?:100%|none)/, '$&;vertical-align:bottom')));
    if (info.sect && !inner.trim() && parts.length === 1) return; // đoạn rỗng chỉ mang ngắt section
    // đoạn chỉ có dấu trang (bookmark), không chữ: vẫn là đoạn trống, cao theo dấu đoạn
    const blank = !inner || /^(?:<a id="[^"]*" class="bm"[^>]*><\/a>)+$/.test(inner);
    // trường ADVANCE \D n: Word hạ chữ xuống n pt (bỏ phần lẻ), cả dòng cao thêm chừng ấy (E-HSMT trang 180)
    if (inner.includes('ADVANCE')) { let dn = 0; for (const m of inner.matchAll(/data-instr="ADVANCE [^"]*?\\D ([\d.]+)/gi)) dn += Math.trunc(+m[1]); if (dn) info.css['padding-top'] = dn + 'pt'; }
    // dấu đoạn (w:pPr/w:rPr): Word lấy cỡ/phông của dấu đoạn làm chiều cao dòng trống → áp cho đoạn trống; giữ XML để ghi lại
    const mark = kid(pPr, 'rPr');
    if (mark) {
      const keep = Array.from(mark.children).filter((k) => !['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange'].includes(k.localName));
      // dấu đoạn thêm/xóa có theo dõi (Enter, gộp đoạn): writer/track.ts
      const rv = kid(mark, 'ins') ?? kid(mark, 'moveTo') ?? kid(mark, 'del') ?? kid(mark, 'moveFrom');
      if (rv && parts.length === 1) {
        const au = at(rv, 'author') ?? ''; if (au && !c.authors.has(au)) c.authors.set(au, c.authors.size + 1);
        info.attrs['data-pm'] = rv.localName === 'ins' || rv.localName === 'moveTo' ? 'ins' : 'del'; info.attrs['data-pma'] = au; info.attrs['data-pmt'] = (at(rv, 'date') ?? '').slice(0, 16);
      }
      if (keep.length) info.attrs['data-mrpr'] = keep.map(ser).join('').replace(/ xmlns:w="[^"]*"/g, '');
      // đoạn trống có dấu đoạn ẩn (w:vanish): Word không hiện, không chiếm dòng – vẫn đếm số danh sách (thường dùng để nhảy số đề mục)
      if (blank && kid(mark, 'vanish') && onOff(kid(mark, 'vanish')) !== false) info.cls.push('hid');
      // đoạn chỉ neo hình nổi, không chữ: dòng cũng cao theo dấu đoạn
      if (blank || hold) { const mc = runCss(c, info.style, undefined, mark, base); if (mc['font-size']) info.css['font-size'] = mc['font-size']; if (mc['font-family']) info.css['font-family'] = mc['font-family']; }
    }
    // Đoạn có chữ mà dấu đoạn ẩn (w:vanish): Word nối liền với đoạn sau trên cùng dòng, theo định dạng của đoạn sau. Chữ được giữ lại,
    // gắn vào đầu đoạn kế tiếp kèm dấu span.hpm (mang w:pPr gốc) để khi lưu tách lại thành hai đoạn như tệp gốc.
    if (parts.length === 1 && mark && inner && !info.sect && info.tag === 'p' && !info.numId && kid(mark, 'vanish') && onOff(kid(mark, 'vanish')) !== false
      && p.nextElementSibling?.localName === 'p' && /[^\s]/.test(inner.replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' '))) {
      c.runIn = (c.runIn ?? '') + (pr.open ? pr.open + inner + pr.close : inner).replace(/<br ?>$/, '')
        + `<span class="hpm" contenteditable="false" data-ppr="${escHtml(ser(pPr!).replace(/ xmlns:w="[^"]*"/g, ''))}"></span>`;
      return;
    }
    const dc = i === 0 ? c.dropCap : undefined;
    if (dc && inner) { c.dropCap = undefined; inner = dc.html + inner; info.cls.push('dropcap'); info.attrs['data-dc'] = dc.id; info.attrs['data-dct'] = dc.t; if (dc.lines !== 3) info.css['--dcl'] = String(dc.lines); }
    if (c.runIn && parts.length === 1) { inner = c.runIn + inner; c.runIn = undefined; piece = undefined; }
    // cả chữ lẫn dấu đoạn đều ẩn: Word không hiện, không chiếm dòng (để lại khối cao 0 thì cuối tệp thừa một trang trắng)
    if (mark && inner.includes('hid') && !info.cls.includes('hid') && kid(mark, 'vanish') && onOff(kid(mark, 'vanish')) !== false && allHidden(inner)) info.cls.push('hid');
    // định dạng riêng của số/dấu đầu đoạn: cấp danh sách, rồi dấu đoạn (num-mark.ts)
    {
      const sn = info.numId === undefined && info.attrs['data-nonum'] === undefined && info.style ? c.styleNums.get(info.style) : undefined;
      const nid = info.numId ?? sn?.numId, lr = nid !== undefined ? c.nums.get(nid)?.[info.numId !== undefined ? info.ilvl : +(info.attrs['data-nlvl'] ?? sn!.ilvl)]?.rPr ?? null : null;
      if (nid !== undefined && c.nums.has(nid)) {
        const hl = /^h[1-3]$/.test(info.tag) ? +info.tag[1] : +(info.attrs['data-outline'] ?? 0);
        const own = info.numId !== undefined && !(hl && headListOk(c, info.numId, hl, info.ilvl)); // số theo kiểu/theo đề mục: phần của cấp đã nằm trong kiểu đánh số
        const v = (n: string) => { const l = kid(lr, n); return l ? (own ? l : null) : kid(mark, n); };
        const b = v('b'), it = v('i'), z = atn(v('sz'), 'val'), col = at(v('color'), 'val'), u = at(v('u'), 'val');
        const nm = numMarkOf({ ...(b ? { b: onOff(b) !== false ? '700' : '400' } : {}), ...(it ? { i: onOff(it) !== false ? 'italic' : 'normal' } : {}), ...(z ? { z: z / 2 + 'pt' } : {}), ...(col && /^[0-9a-f]{6}$/i.test(col) ? { c: '#' + col } : {}), ...(u ? { u: u === 'none' ? 'none' : 'underline' } : {}) });
        if (nm) { info.attrs['data-nmk'] = nm.attr; Object.assign(info.css, nm.css); }
      }
    }
    // ảnh/đối tượng khối đứng một mình trong đoạn: giữ nguyên đoạn
    if (piece) info.attrs['data-ox'] = piece();
    b.para({ ...info, css: { ...info.css }, attrs: { ...info.attrs } }, pr.open && inner ? pr.open + inner + pr.close : inner);
  });
  if (info.sect) {
    // w:type là cách BẮT ĐẦU của chính section mang nó → dấu ngắt lấy w:type của section ngay SAU. "Liên tục" mà khác khổ giấy: Word vẫn sang trang mới
    const nxt = sectAfter(c, info.sect), t0 = at(kid(nxt, 'type'), 'val') ?? 'nextPage';
    const type = t0 === 'continuous' && nxt && !sameSheet(info.sect, nxt) ? 'nextPage' : t0;
    const cn = wrapCols(b, info.sect);
    // ngắt trang ngay trước ngắt section sang trang mới (không có gì giữa hai dấu): Word không tạo trang trắng (đo PDF Word)
    let absorbed: string | undefined; // dấu ngắt trang bỏ khi hiển thị nhưng còn trong tệp gốc
    if (type !== 'continuous' && /^<div class="brk" data-brk="page"/.test(b.out[b.out.length - 1] ?? '')) absorbed = /data-ox="([^"]+)"/.exec(b.out.pop()!)?.[1];
    b.raw(`<div class="brk" data-brk="${SEC_TYPES[type] ?? 'sec-next'}"${piece ? ` data-ox="${piece()}"${absorbed ? ` data-oxa="${absorbed}"` : ''}` : ''} contenteditable="false" data-sect="${escHtml(ser(info.sect))}"${cn} data-si="${c.secEls.length}"><span>${brkLabel(SEC_TYPES[type] ?? 'sec-next')}</span></div>`);
    c.secEls.push(info.sect); b.secAt = b.out.length;
  }
}

/* ---------- bảng ---------- */
/** bề dày viền thật (px) theo w:sz – 0 khi không viền */
function borderTrue(b: Element | null): number {
  if (!b) return 0;
  const v = at(b, 'val') ?? 'single'; if (v === 'nil' || v === 'none' || BORDER_VAL_TO_CSS[v] === 'none') return 0;
  return ((atn(b, 'sz') ?? 4) / 8) * (96 / 72) * (v === 'double' ? 3 : 1);
}
/** thin: viền bảng mảnh hơn 0,75 pt ghi đúng số pt (trình duyệt vẫn vẽ 1 px) – sửa bảng rồi lưu không thành viền dày hơn, hàng cao hơn */
function borderCss(b: Element | null, thin = false): string | undefined {
  if (!b) return undefined;
  const v = BORDER_VAL_TO_CSS[at(b, 'val') ?? 'single'] ?? 'solid';
  if (v === 'none') return 'none';
  const sz = atn(b, 'sz') ?? 4; // 1/8 pt
  const px = Math.max(1, Math.round((sz / 8) * (96 / 72) * 2) / 2) * (v === 'double' ? 3 : 1); // nét đôi: hai nét và khe, mỗi phần bằng w:sz
  const col = (at(b, 'color') ?? '000000').replace('auto', '000000');
  return `${thin && sz < 6 && v !== 'double' ? sz / 8 + 'pt' : px + 'px'} ${v} #${col}`;
}
function convertTable(c: Ctx, t: Element, b: Builder) {
  const tblPr = kid(t, 'tblPr');
  const styleId = at(kid(tblPr, 'tblStyle'), 'val');
  const st = chain(c, styleId);
  const outerSt = c.tblSt; c.tblSt = st;
  try { convertTableIn(c, t, b, tblPr, st, styleId); } finally { c.tblSt = outerSt; }
}
/** mọi w:sectPr của thân tài liệu theo thứ tự */
const sectsOf = (c: Ctx, el: Element) => (c.sectList ??= Array.from(el.ownerDocument.getElementsByTagNameNS(W_NS, 'sectPr')).filter((e) => e.parentElement?.localName === 'pPr' || e.parentElement?.localName === 'body'));
const sectAfter = (c: Ctx, sect: Element): Element | undefined => { const all = sectsOf(c, sect), i = all.indexOf(sect); return i < 0 ? undefined : all[i + 1]; };
const sameSheet = (a: Element, b: Element) => { const z = (e: Element) => { const p = kid(e, 'pgSz'); return [atn(p, 'w') ?? 11906, atn(p, 'h') ?? 16838]; }; const [w, h] = z(a), [w2, h2] = z(b); return Math.abs(w - w2) < 30 && Math.abs(h - h2) < 30; };
const COLS_MAX = 200000; // số chữ tối đa của vùng nhiều cột (dài hơn nữa thì hiện một cột cho khỏi chậm, vẫn giữ w:cols khi lưu)
/** Section nhiều cột (w:cols w:num ≥ 2, cột bằng nhau): bọc nội dung section trong khung .cols. Trả về thuộc tính đánh dấu dấu ngắt khi không bọc được. */
function wrapCols(b: Builder, sect: Element): string {
  const cols = kid(sect, 'cols'), n = atn(cols, 'num') ?? 1;
  if (n < 2) return '';
  b.closeLists(0);
  // ngắt trang trong vùng cột: mỗi trang một khung
  const parts: string[] = ['']; for (const h of b.out.slice(b.secAt)) { if (/^<div class="brk" data-brk="page"/.test(h)) parts.push(h, ''); else parts[parts.length - 1] += h; }
  const len = parts.map((h, i) => (i % 2 ? 0 : h.replace(/<[^>]+>/g, '').trim().length));
  if (!len.some(Boolean) || Math.max(...len) > COLS_MAX || parts.some((h, i) => !(i % 2) && /data-brk="page"|data-pbb|class="toc/.test(h))) return ' data-rawcols="1"';
  const sep = at(cols, 'sep'), gap = atn(cols, 'space') ?? 720;
  const open = `<div class="cols" style="column-count:${n};column-gap:${+(gap / 20).toFixed(2)}pt${sep && !/^(0|false|off)$/.test(sep) ? ';column-rule:0.5pt solid #000' : ''}">`;
  b.out.splice(b.secAt, b.out.length, ...parts.map((h, i) => (i % 2 || !h ? h : `${open}${h}</div>`)).filter(Boolean));
  return '';
}
/** Bề rộng vùng chữ (tw) của section chứa phần tử el: sectPr kế tiếp theo thứ tự tài liệu (hoặc sectPr cuối thân) */
/** w:sectPr của section chứa phần tử el */
function sectOf(c: Ctx, el: Element): Element | null {
  const all = sectsOf(c, el);
  let lo = 0, hi = all.length;
  while (lo < hi) { const mid = (lo + hi) >> 1; if (all[mid].compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING) lo = mid + 1; else hi = mid; }
  return all[lo] ?? all[all.length - 1] ?? null;
}
function sectTextWidth(c: Ctx, el: Element): number {
  const sect = sectOf(c, el);
  const w = atn(kid(sect, 'pgSz'), 'w') ?? 11906, l = atn(kid(sect, 'pgMar'), 'left') ?? 1440, r = atn(kid(sect, 'pgMar'), 'right') ?? 1440;
  return Math.max(1440, w - l - r);
}
/** Bề rộng tối thiểu từng cột (tw) = chữ dài nhất không ngắt được + lề trái/phải ô, đo bằng trình duyệt (width: min-content) */
function measureMinCols(c: Ctx, recs: { col: number; html: string; mar: number }[], n: number): number[] {
  const mins = new Array<number>(n).fill(0);
  if (typeof document === 'undefined') return mins;
  const host = document.createElement('div');
  host.style.cssText = `position:absolute;left:-100000px;top:0;visibility:hidden;width:max-content;font-family:${JSON.stringify(c.normal?.font ?? 'Times New Roman')},serif;font-size:${c.normal?.size ?? 13}pt;line-height:1.2;font-kerning:${c.normal?.kern ? 'normal' : 'none'}`; // như vùng soạn thảo: thiếu thì ô hẹp hơn chữ một chút, chữ dài bị tách
  const boxes = recs.map((r) => { const d = document.createElement('div'); d.style.cssText = 'display:inline-block;width:min-content;vertical-align:top;white-space:normal'; d.innerHTML = r.html; host.appendChild(d); return d; });
  document.body.appendChild(host);
  try { recs.forEach((r, i) => { const px = boxes[i].getBoundingClientRect().width; mins[r.col] = Math.max(mins[r.col], Math.ceil(px * 15 + 0.5) + r.mar) /* 0,5: lề ô 6,7 + 6,73 px và viền 1 px dư 0,03 px so với 216 tw */; }); } finally { host.remove(); }
  return mins;
}
/** Thuật toán tự vừa cột của Word: ưa thích pref, tối thiểu mins, bề rộng dành cho bảng avail (tw); autoW: tblW auto – không nong bảng cho đủ avail */
function autofitCols(pref: number[], mins: number[], avail: number, autoW: boolean): number[] {
  const p = pref.map((v, i) => Math.max(v, mins[i] ?? 0));
  const sumP = p.reduce((a, b) => a + b, 0), sumM = mins.reduce((a, b) => a + b, 0);
  if (sumP <= avail) return autoW ? p : p.map((v) => Math.round(v * avail / sumP));
  if (sumM >= avail) return mins.map((v) => Math.max(1, v));
  const k = (avail - sumM) / (sumP - sumM);
  return p.map((v, i) => Math.round(mins[i] + (v - mins[i]) * k));
}
/** hàng/ô của bảng, kể cả hàng/ô nằm trong điều khiển nội dung (w:sdt) hoặc customXml */
const kidsIn = (el: Element, name: string): Element[] => Array.from(el.children).flatMap((k) => k.localName === name ? [k] : k.localName === 'sdt' ? kidsIn(kid(k, 'sdtContent') ?? k, name) : k.localName === 'customXml' ? kidsIn(k, name) : []);
function convertTableIn(c: Ctx, t: Element, b: Builder, tblPr: Element | null, st: StyleDef[], styleId: string | undefined) {
  const css: Record<string, string> = { 'border-collapse': 'collapse' };
  const tw = kid(tblPr, 'tblW');
  if (tw) { const type = at(tw, 'type'); const w = atn(tw, 'w') ?? 0; if (type === 'pct') css.width = w / 50 + '%'; else if (type === 'dxa' && w > 0) css.width = twToPt(w) + 'pt'; }
  const jc = at(kid(tblPr, 'jc'), 'val'); if (jc === 'center') { css['margin-left'] = 'auto'; css['margin-right'] = 'auto'; } else if (jc === 'right' || jc === 'end') css['margin-left'] = 'auto';
  // thụt bảng. Word trước 2013 (compatibilityMode < 15) đo w:tblInd tới chữ trong ô đầu: viền bảng lùi ra trái bằng lề trái của ô
  // (bảng mặc định lấn vào lề 5,4 pt) – ghi lại data-indb để khi lưu cộng trả (tdf#106742). Bảng lồng trong ô không lùi.
  const nested = (() => { for (let p = t.parentElement; p; p = p.parentElement) if (p.localName === 'tc') return true; return false; })();
  const marL = (() => {
    const own = kid(kid(tblPr, 'tblCellMar'), 'left') ?? kid(kid(tblPr, 'tblCellMar'), 'start');
    if (own) return atn(own, 'w') ?? 0;
    for (const s of [...st].reverse()) { const m = kid(kid(s.tblPr ?? null, 'tblCellMar'), 'left') ?? kid(kid(s.tblPr ?? null, 'tblCellMar'), 'start'); if (m) return atn(m, 'w') ?? 0; }
    return 108;
  })();
  /** lề trong ô của bảng (w:tblCellMar của bảng, rồi của kiểu bảng; mặc định Word: trên/dưới 0, trái/phải 108 tw = 5,4 pt) */
  const marOf = (side: 'top' | 'left' | 'bottom' | 'right'): number => {
    const alt = side === 'left' ? 'start' : side === 'right' ? 'end' : side;
    const get = (pr: Element | null) => kid(kid(pr, 'tblCellMar'), side) ?? kid(kid(pr, 'tblCellMar'), alt);
    const own = get(tblPr); if (own) return atn(own, 'w') ?? 0;
    for (const s of [...st].reverse()) { const m = get(s.tblPr ?? null); if (m) return atn(m, 'w') ?? 0; }
    return side === 'left' || side === 'right' ? 108 : 0;
  };
  const cm = { top: marOf('top'), left: marOf('left'), bottom: marOf('bottom'), right: marOf('right') };
  // độ rộng cột của Word (gridCol, tcW) đã gồm lề trong ô → ô tính độ rộng theo viền ngoài (CSS --cm + box-sizing ở styles.css)
  // trình duyệt (border-collapse) trừ nửa viền vào chỗ chữ, Word thì không → bù nửa viền 1px ở lề trái/phải
  // + 0,03 px: dòng vừa khít đúng mép ô thì Word xuống dòng, trình duyệt vẫn giữ (đo trên PDF Word: 30/34 chỗ xuống dòng lệch là vậy)
  // chỉ cộng ở lề phải: cộng cả hai bên thì dòng còn dư 0,1 px ở Word lại bị xuống dòng (E-HSMT trang 156)
  const lr = (tw: number) => (tw ? `max(0px, ${twToPt(tw)}pt - .5px + .03px)` : '.03px');
  css['--cm'] = `${twToPt(cm.top)}pt ${lr(cm.right)} ${twToPt(cm.bottom)}pt ${lr(cm.left).replace(' + .03px', '')}`;
  // trình duyệt làm tròn cụt bề rộng từng cột, dồn phần dư (tới 0,06 px) cho cột cuối: dòng vừa khít ở cột cuối chứa thêm một từ (E-HSMT trang 79)
  if (cm.right) css['--cme'] = css['--cm'].replace('+ .03px', '+ .09px');
  // lề ô bằng 0: không còn lề để bù nửa viền → nới đoạn trong ô sang phải (styles.css --zr), không thì mỗi ô hụt 1 px và dòng vừa khít bị xuống
  // dòng (E-HSMT trang 101)
  if (!cm.left && !cm.right) css['--zr'] = '1px';
  const indb = (c.compat ?? 0) < 15 && !nested && jc !== 'center' && jc !== 'right' && jc !== 'end' ? marL : 0;
  const ind = (atn(kid(tblPr, 'tblInd'), 'w') ?? 0) - indb;
  if (ind && jc !== 'center' && jc !== 'right' && jc !== 'end') css['margin-left'] = twToPt(ind) + 'pt';
  // viền bảng: từ kiểu rồi tới bảng
  const tb: Record<string, string | undefined> = {};
  const tbW: Record<string, number> = {}; // bề dày viền thật của Word (px, chưa làm tròn như CSS)
  const sides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
  for (const s of st) { const bd = kid(s.tblPr ?? null, 'tblBorders'); if (bd) for (const k of sides) { const v = borderCss(kid(bd, k), true); if (v !== undefined) { tb[k] = v; tbW[k] = borderTrue(kid(bd, k)); } } }
  // bảng nổi (chữ bao quanh), khoảng cách giữa các ô
  const tpp = kid(tblPr, 'tblpPr');
  let tblFy = 0, tblPx: number | null = null;
  const fx = tpp ? (at(tpp, 'tblpXSpec') === 'right' ? 'right' : at(tpp, 'tblpXSpec') === 'center' ? 'center' : 'left') : '';
  if (tpp) {
    const g = (k: string) => atn(tpp, k) ?? 0;
    // Bảng nổi rộng gần hết vùng chữ: Word không xếp chữ bên cạnh (cần chừa ít nhất ~1 inch), các đoạn sau nằm dưới bảng.
    // Để float thì đoạn trống và dấu ngắt trang ngay sau bảng chui lên đỉnh bảng (E-HSMT: ngắt trang trước Chương II mất tác dụng,
    // chữ các trang sau lệch khỏi trang giấy 80 px)
    const tW = kid(tblPr, 'tblW'), tT = at(tW, 'type'), tV = atn(tW, 'w') ?? 0;
    const secW = sectTextWidth(c, t);
    const selfW = tT === 'pct' && tV > 0 ? secW * tV / 5000 : tT === 'dxa' && tV > 0 ? tV : kids(kid(t, 'tblGrid'), 'gridCol').reduce((n, g) => n + (atn(g, 'w') ?? 0), 0);
    const beside = secW - selfW >= 1440;
    // bảng nổi căn giữa theo lề (tblpXSpec="center"): Word đặt giữa vùng chữ kể cả khi bảng RỘNG HƠN vùng chữ – tràn đều hai bên
    // (E-HSMT Mẫu 12.2: bảng 16.013 tw trên vùng chữ 14.570 tw, lùi ra lề trái 48 px). margin auto của CSS không lùi được ra ngoài
    if (fx === 'center' && selfW > 0 && at(tpp, 'horzAnchor') !== 'page') { css['margin-left'] = twToPt((secW - selfW) / 2) + 'pt'; css['margin-right'] = 'auto'; } // theo bề rộng vùng chữ của section (trang ngang: khối chứa vẫn rộng theo trang dọc nên không dùng % được)
    if (fx !== 'center' && beside) { css.float = fx; delete css['margin-left']; delete css['margin-right']; css[fx === 'right' ? 'margin-left' : 'margin-right'] = twToPt(g(fx === 'right' ? 'leftFromText' : 'rightFromText')) + 'pt'; }
    // w:tblpX: bảng đặt cách lề một khoảng (kéo bằng tay trong Word) – bên nào rộng hơn thì chữ chạy bên đó
    const tpx = !at(tpp, 'tblpXSpec') && atn(tpp, 'tblpX') !== null ? g('tblpX') - (at(tpp, 'horzAnchor') === 'page' ? atn(kid(sectOf(c, t), 'pgMar'), 'left') ?? 1440 : 0) : null;
    if (tpx !== null) {
      tblPx = tpx; const restR = secW - tpx - selfW;
      if (beside && tpx > restR) { css.float = 'right'; css['margin-left'] = twToPt(g('leftFromText')) + 'pt'; css['margin-right'] = twToPt(restR) + 'pt'; } else if (Math.abs(tpx) > 1) css['margin-left'] = twToPt(tpx) + 'pt';
    }
    // w:tblpY với vertAnchor="text": bảng lùi xuống so với chỗ neo trong dòng chữ, phần sau bảng lùi theo (E-HSMT Mẫu 11.1: tblpY 360 –
    // bảng thấp hơn 18 pt so với P.Office trước đây). Word ghi 1 khi không lùi
    const fy = at(tpp, 'vertAnchor') === 'text' && !at(tpp, 'tblpYSpec') ? Math.max(0, g('tblpY')) : 0;
    if (fy > 1) tblFy = fy;
    // lề trên của bảng gộp (lấy max) với khoảng cách sau của đoạn liền trước, còn Word thì CỘNG khoảng lùi vào → cộng sẵn khoảng cách sau đó
    let prevAfter = 0;
    if (fy > 1 && !css.float) { const pv = t.previousElementSibling; if (pv && pv.localName === 'p') prevAfter = parseFloat(paraInfo(c, kid(pv, 'pPr')).css['margin-bottom'] ?? String(c.normal?.after ?? 0)) || 0; }
    if (g('topFromText') || fy > 1) css['margin-top'] = twToPt(g('topFromText') + (fy > 1 ? fy : 0)) + prevAfter + 'pt';
    // chữ của đoạn neo phía trên bảng vẫn chạy hết bề ngang
    if (fy > 1 && css.float) css['shape-outside'] = `inset(${css['margin-top']} 0px 0px 0px) margin-box`;
    if (g('bottomFromText')) css['margin-bottom'] = twToPt(g('bottomFromText')) + 'pt';
  }
  const tcs = atn(kid(tblPr, 'tblCellSpacing'), 'w'); if (tcs) { css['border-collapse'] = 'separate'; css['border-spacing'] = twToPt(tcs * 2) + 'pt'; }
  const bd = kid(tblPr, 'tblBorders'); if (bd) for (const k of sides) { const v = borderCss(kid(bd, k), true); if (v !== undefined) { tb[k] = v; tbW[k] = borderTrue(kid(bd, k)); } }
  // Bảng rộng 100 %: Word tính bề rộng gồm trọn viền thật hai bên (viền 0,5 pt = 0,67 px), trình duyệt vẽ viền 1 px nên các ô hẹp đi
  // 0,33 px so với Word – dòng vừa khít trong ô bị xuống dòng (E-HSMT trang 156: "(Màu trắng)"). Bù phần chênh bằng --wfix (styles.css).
  if (css.width === '100%' && tbW.left > 0 && tbW.right > 0) { const fx = 1 - (tbW.left + tbW.right) / 2; if (fx > 0.01) css['--wfix'] = Math.round(fx * 100) / 100 + 'px'; }
  const shd = at(kid(tblPr, 'shd'), 'fill'); if (shd && shd !== 'auto') css['background-color'] = '#' + shd;
  const grid = kids(kid(t, 'tblGrid'), 'gridCol').map((g) => atn(g, 'w') ?? 0);
  const rows = kidsIn(t, 'tr');
  const colPref: number[] = []; // tcW dxa ưa thích của từng cột (ô không gộp ngang), tw
  const cellRecs: { ri: number; k: number; col: number; html: string; mar: number }[] = []; // ô không gộp ngang: nội dung + lề trái/phải (tw) để đo bề rộng tối thiểu
  const rowspans: Record<number, { el: number; n: number }> = {}; // gridCol → ô đang mở rộng
  const cellsHtml: string[][] = [];
  const spanRefs: { r: number; k: number; rows: number; oxm?: number[] }[] = []; // oxm: ô gốc bị gộp dọc (w:vMerge tiếp nối) của các hàng dưới
  const rowExact: boolean[] = []; // w:trHeight hRule exact – chiều cao hàng Chính xác
  const rowMin: boolean[] = []; // w:trHeight atLeast – chiều cao tối thiểu
  const rhMin: number[] = []; // pt
  // Word: chiều cao tối thiểu tính phần trong viền – hàng cao thêm bề dày viền dưới (viền 0,5 pt: +0,67 px mỗi hàng; đo trên PDF Word
  // Tập 7: thiếu khoản này bảng dài lệch ~8 px mỗi trang). Ghi lên tr (calc) để khi lưu DOCX vẫn đọc chiều cao gốc ở td
  const rowBw: number[] = [];
  let rowTw0 = 0;
  let prevB: { css: number; tru: number }[] = [], curB: { css: number; tru: number }[] = []; // viền dưới (màn hình / Word) từng cột của hàng trên – viền gộp chung giữa hai hàng
  // viền trên từng cột của mỗi hàng + phần bù của từng ô: viền dưới của hàng có thể do viền TRÊN của hàng dưới kẻ (ô chỉ ghi viền trên) –
  // chỉ biết khi đọc xong hàng dưới, nên --bfix ghi tạm rồi tính lại sau cùng
  const rowTopB: { css: number; tru: number }[][] = [];
  const bfixRecs: { ri: number; k: number; col: number; span: number; top: number; bC: number; bT: number; id: number }[] = [];
  const rowHidden: boolean[] = [];
  const rowRv: string[] = [];
  const rowMar: string[] = []; // lề trên/dưới chung của hàng khi các ô (kể cả ô tiếp nối của ô gộp dọc) có lề khác nhau
  const rowNoSplit: boolean[] = []; // w:cantSplit – "không cho hàng ngắt qua trang"
  rows.forEach((tr, ri) => {
    const trPr = kid(tr, 'trPr');
    const hv = kid(trPr, 'tblHeader'), hdr = !!hv && !/^(0|false|off)$/.test(at(hv, 'val') ?? '');
    // hàng thêm/xóa có theo dõi (fmt-track.ts)
    { const rv = kid(trPr, 'ins') ?? kid(trPr, 'del'); if (rv) { const au = at(rv, 'author') ?? ''; if (au && !c.authors.has(au)) c.authors.set(au, c.authors.size + 1); rowRv[ri] = ` data-rv="${rv.localName}" data-rva="${escHtml(au)}" data-rvt="${escHtml((at(rv, 'date') ?? '').slice(0, 16))}"`; } }
    // w:hidden ở trPr: Word không hiện hàng, không chiếm chỗ (E-HSMT có 10 hàng trống ẩn chen giữa các hàng tiêu chí) – lớp hidr
    rowHidden[ri] = !!kid(trPr, 'hidden') && at(kid(trPr, 'hidden'), 'val') !== '0' && at(kid(trPr, 'hidden'), 'val') !== 'false';
    rowNoSplit[ri] = !!kid(trPr, 'cantSplit') && at(kid(trPr, 'cantSplit'), 'val') !== '0' && at(kid(trPr, 'cantSplit'), 'val') !== 'false';
    const rh = kid(trPr, 'trHeight'); const rhv = atn(rh, 'val'); rowExact[ri] = !!rhv && at(rh, 'hRule') === 'exact'; rowMin[ri] = !!rhv && !rowExact[ri]; if (rowMin[ri]) rhMin[ri] = twToPt(rhv!);
    // Word: lề trên (dưới) của hàng = lề lớn nhất trong MỌI ô của hàng, kể cả ô tiếp nối của ô gộp dọc – HTML không có ô tiếp nối nên phải
    // ghi lên hàng (tệp BCKTKT IDP: ô tiếp nối theo lề bảng 113 twip, ô thường đặt lề 0 → mỗi hàng trong nhóm gộp cao thêm 11,3 pt, đo trên Word)
    { const own = [1e9, 1e9], all = [0, 0];
      for (const tc of kidsIn(tr, 'tc')) {
        const pr = kid(tc, 'tcPr'), vm = kid(pr, 'vMerge'), m = kid(pr, 'tcMar'), cont = !!vm && (at(vm, 'val') ?? 'continue') === 'continue';
        (['top', 'bottom'] as const).forEach((k, i) => { const e = kid(m, k), v = e ? atn(e, 'w') ?? 0 : cm[k]; all[i] = Math.max(all[i], v); if (!cont) own[i] = Math.min(own[i], v); });
      }
      if (own[0] < 1e9 && (all[0] > own[0] || all[1] > own[1])) rowMar[ri] = `--rmt:${twToPt(all[0])}pt;--rmb:${twToPt(all[1])}pt`; }
    const cells: string[] = [];
    let col = 0;
    for (const tc of kidsIn(tr, 'tc')) {
      const tcPr = kid(tc, 'tcPr');
      const span = atn(kid(tcPr, 'gridSpan'), 'val') ?? 1;
      const vm = kid(tcPr, 'vMerge');
      if (vm && (at(vm, 'val') ?? 'continue') === 'continue') { const open = rowspans[col]; if (open) { const sr = spanRefs[open.el]; sr.rows++; const o = c.ox?.get(tc); if (o !== undefined) (sr.oxm ??= [])[sr.rows - 2] = o; } col += span; continue; }
      const ccss: Record<string, string> = {};
      const w = kid(tcPr, 'tcW'); if (w) { const type = at(w, 'type'); const v = atn(w, 'w') ?? 0; if (type === 'dxa' && v) ccss.width = twToPt(v) + 'pt'; else if (type === 'pct' && v) ccss.width = v / 50 + '%'; }
      if (span === 1 && w && at(w, 'type') === 'dxa' && (atn(w, 'w') ?? 0) > 0) colPref[col] = Math.max(colPref[col] ?? 0, atn(w, 'w')!);
      else if (grid.length) { let s = 0; for (let i = 0; i < span; i++) s += grid[col + i] ?? 0; if (s) ccss.width = twToPt(s) + 'pt'; }
      const sh = at(kid(tcPr, 'shd'), 'fill'); if (sh && sh !== 'auto') ccss['background-color'] = '#' + sh;
      // w:noWrap chỉ có tác dụng khi bề rộng ô là auto/pct (ECMA-376 17.4.30): ô bề rộng cố định (dxa) vẫn xuống dòng như Word –
      // giữ dấu data-nw để lưu lại đúng w:noWrap gốc
      const nw = !!kid(tcPr, 'noWrap') && at(kid(tcPr, 'noWrap'), 'val') !== '0';
      const fixedW = !!w && at(w, 'type') === 'dxa' && (atn(w, 'w') ?? 0) > 0;
      if (nw && !fixedW) ccss['white-space'] = 'nowrap';
      const va = at(kid(tcPr, 'vAlign'), 'val'); if (va) ccss['vertical-align'] = va === 'center' ? 'middle' : va;
      // viền ô: mặc định từ bảng (ngoài/trong), rồi tcBorders
      const isLast = (ri === rows.length - 1);
      const edge = { top: ri === 0 ? tb.top : tb.insideH, bottom: isLast ? tb.bottom : tb.insideH, left: col === 0 ? tb.left : tb.insideV, right: col + span >= (grid.length || 1e9) ? tb.right : tb.insideV };
      for (const [k, v] of Object.entries(edge)) if (v) ccss['border-' + k] = v;
      const cb = kid(tcPr, 'tcBorders'); if (cb) for (const k of ['top', 'left', 'bottom', 'right']) { const v = borderCss(kid(cb, k), true); if (v !== undefined) ccss['border-' + k] = v; }
      // hàng của Word cao thêm đúng bề dày viền (viền 0,5 pt = 0,67 px), trình duyệt vẽ tối thiểu 1 px → mỗi hàng cao hơn ~0,33 px,
      // bảng dài vài chục hàng lệch vài px và chia trang khác Word → bù bằng khối rỗng lề âm cuối ô (td[style*="--bfix"]::after)
      { const wT = ri === 0 ? tbW.top : tbW.insideH, wB = isLast ? tbW.bottom : tbW.insideH;
        const tw = (k: 'top' | 'bottom', d?: number) => { const e = kid(cb, k); return e ? borderTrue(e) : d ?? 0; };
        const cssW = (k: string) => { const v = ccss['border-' + k]; const m = v && !/none|hidden/.test(v) ? /^([\d.]+)(px|pt)/.exec(v) : null; return m ? (m[2] === 'pt' ? 1 : +m[1]) : 0; };
        // viền chung giữa hai hàng = viền dày hơn của (đáy hàng trên, đỉnh hàng này): ô không kẻ đỉnh vẫn có viền đáy hàng trên
        const pb = ri > 0 ? prevB[col] : undefined;
        const tC = Math.max(cssW('top'), pb?.css ?? 0), tT = Math.max(cssW('top') ? tw('top', wT) : 0, pb?.tru ?? 0);
        const bC = cssW('bottom'), bT = bC ? tw('bottom', wB) : 0;
        for (let i = 0; i < span; i++) curB[col + i] = { css: bC, tru: bT };
        for (let i = 0; i < span; i++) (rowTopB[ri] ??= [])[col + i] = { css: cssW('top'), tru: cssW('top') ? tw('top', wT) : 0 };
        bfixRecs.push({ ri, k: cells.length, col, span, top: tC - tT, bC, bT, id: bfixRecs.length });
        ccss['--bfix'] = `@BF${bfixRecs.length - 1}@`;
        rowBw[ri] = Math.max(rowBw[ri] ?? 0, cssW('bottom') ? tw('bottom', wB) : 0);
        if (ri === 0) rowTw0 = Math.max(rowTw0, cssW('top') ? tw('top', wT) : 0); } // hàng đầu bảng: chiều cao tối thiểu cộng cả viền trên
      const dg = (k: string) => { const e = kid(cb, k); const v = e ? at(e, 'val') : null; return !!v && v !== 'nil' && v !== 'none'; };
      const diag = cb ? (dg('tl2br') ? (dg('tr2bl') ? 'both' : 'down') : dg('tr2bl') ? 'up' : '') : '';
      if (diag) { const e = kid(cb, dg('tl2br') ? 'tl2br' : 'tr2bl'), z = atn(e, 'sz') ?? 4, k = at(e, 'color') ?? ''; if (z !== 4) ccss['--dgw'] = z / 8 + 'pt'; if (/^[\da-f]{6}$/i.test(k) && !/^0{6}$/.test(k)) ccss['--dgc'] = '#' + k.toUpperCase(); }
      const mar = kid(tcPr, 'tcMar'); if (mar) { const p = (['top', 'right', 'bottom', 'left'] as const).map((k) => { const m = kid(mar, k) ?? kid(mar, k === 'left' ? 'start' : k === 'right' ? 'end' : k); return twToPt(m ? atn(m, 'w') ?? 0 : cm[k]) + 'pt'; }); ccss.padding = p.join(' '); }
      if (rhv) ccss.height = twToPt(rhv) + 'pt';
      const inner = new Builder(c);
      convertBlocks(c, Array.from(tc.children), inner);
      const idx = spanRefs.length;
      spanRefs.push({ r: ri, k: cells.length, rows: 1 });
      if (vm) rowspans[col] = { el: idx, n: 1 }; else delete rowspans[col];
      // viền ô như lúc đọc (chuẩn hóa qua CSSStyleDeclaration) + tcBorders gốc: chưa sửa viền thì khi lưu ghi lại đúng như tệp gốc
      // (1px trên màn hình không đổi ngược được về w:sz 4 = 0,5pt; ghi viền trực tiếp cho từng ô làm bảng cao hơn ở Word/LibreOffice)
      const bsc = (c.bdScratch ??= document.createElement('td'));
      bsc.removeAttribute('style'); for (const k of ['top', 'right', 'bottom', 'left']) if (ccss['border-' + k]) bsc.style.setProperty('border-' + k, ccss['border-' + k]);
      const bsig = ['top', 'right', 'bottom', 'left'].map((k) => bsc.style.getPropertyValue('border-' + k)).join('|');
      const attrs = oxAttr(c, tc) + (span > 1 ? ` colspan="${span}"` : '') + (hdr ? ' data-hdr="1"' : '') + (diag ? ` data-diag="${diag}"` : '') + ` data-rs="${idx}"` + ` data-bd0="${escHtml(bsig)}"` + (nw && fixedW ? ' data-nw="1"' : '') + (kid(tcPr, 'hideMark') && at(kid(tcPr, 'hideMark'), 'val') !== '0' ? ' data-hm="1"' : '') + (cb ? ` data-tcb="${escHtml(ser(cb).replace(/ xmlns:\w+="[^"]*"/g, ''))}"` : '');
      cells.push(`<td${attrs} style="${escHtml(styleCss(ccss))}">${inner.html() || '<p><br></p>'}</td>`);
      if (span === 1) { const mL = kid(mar, 'left') ?? kid(mar, 'start'), mR = kid(mar, 'right') ?? kid(mar, 'end'); cellRecs.push({ ri, k: cells.length - 1, col, html: inner.html(), mar: (mL ? atn(mL, 'w') ?? 0 : cm.left) + (mR ? atn(mR, 'w') ?? 0 : cm.right) }); }
      col += span;
    }
    prevB = curB; curB = [];
    cellsHtml.push(cells);
  });
  for (const r of bfixRecs) {
    let bC = r.bC, bT = r.bT;
    const nx = rowTopB[r.ri + 1];
    if (nx) for (let i = 0; i < r.span; i++) { const t = nx[r.col + i]; if (t) { bC = Math.max(bC, t.css); bT = Math.max(bT, t.tru); } }
    const fix = (r.top + (bC - bT)) / 2;
    const h = cellsHtml[r.ri]?.[r.k]; if (h === undefined) continue;
    const tok = `--bfix:@BF${r.id}@`;
    cellsHtml[r.ri][r.k] = fix > 0.05 && fix < 1 ? h.replace(tok, `--bfix:${-fix.toFixed(2)}px`) : h.replace(';' + tok, '').replace(tok + ';', '').replace(tok, '');
  }
  // ghi rowspan
  const html = cellsHtml.map((cells, ri) => '<tr' + oxAttr(c, rows[ri]) + (rowRv[ri] ?? '') + (rowHidden[ri] ? ' class="hidr"' : '') + (rowNoSplit[ri] ? ' data-nosplit="1"' : '') + (rowExact[ri] ? ' data-hrule="exact"' : '') + (rowMin[ri] && rhMin[ri] ? (() => { const bw = (rowBw[ri] ?? 0) + (ri === 0 ? rowTw0 : 0); return ` data-hmin="${(rhMin[ri] * 4 / 3 + bw).toFixed(2)}" data-hbw="${bw.toFixed(2)}" style="height:calc(${rhMin[ri]}pt + ${bw.toFixed(3)}px)${rowMar[ri] ? ';' + rowMar[ri] : ''}"`; })() : rowMar[ri] ? ` style="${rowMar[ri]}"` : '') + (rowMar[ri] ? ' data-rm="1"' : '') + '>' + cells.map((h) => h.replace(/ data-rs="(\d+)"/, (_m, i) => { const { rows: rs, oxm } = spanRefs[+i]; return rs > 1 ? ` rowspan="${rs}"${oxm ? ` data-oxm="${oxm.join(' ')}"` : ''}` : ''; })).join('') + '</tr>').join('');
  // Tự vừa cột như Word (bảng không đặt tblLayout fixed): Word xếp cột theo bề rộng ưa thích tcW, không theo lưới gridCol; tệp do công
  // cụ khác sinh (python-docx, một số bộ xuất) ghi lưới đều nhưng tcW theo ý người soạn → Word và P.Office khác hẳn độ rộng cột (tệp mẫu
  // 02: bảng dài hơn 2 trang). Tổng tcW vượt bề rộng vùng chữ thì Word co từng cột theo (ưa thích − tối thiểu), cột không thấp hơn
  // tối thiểu (chữ dài nhất + lề ô) – đo trên PDF Word 22/12/2026 khớp 6/6 cột. Chỉ tính lại khi lưới lệch tổng tcW quá 2 %.
  let gridUse = grid;
  const fixed0 = at(kid(tblPr, 'tblLayout'), 'type') === 'fixed';
  // Cột cố định: Word cũng xếp theo tcW khi lưới ghi khác (tệp mẫu 02: bảng thò đều hai bên lề, tcW 1361 còn lưới 1134)
  if (fixed0 && grid.length > 1 && (at(tw, 'type') ?? 'auto') === 'auto' && colPref.length === grid.length && grid.every((_, i) => (colPref[i] ?? 0) > 0)
    && Math.abs(colPref.reduce((a, b) => a + b, 0) - grid.reduce((a, b) => a + b, 0)) > grid.reduce((a, b) => a + b, 0) * 0.02) gridUse = colPref;
  if (!fixed0 && !nested && grid.length > 1 && colPref.length === grid.length && grid.every((_, i) => (colPref[i] ?? 0) > 0)) {
    const sumP = colPref.reduce((a, b) => a + b, 0), sumG = grid.reduce((a, b) => a + b, 0);
    if (Math.abs(sumP - sumG) > sumG * 0.02) {
      const textW = sectTextWidth(c, t);
      const twE = kid(tblPr, 'tblW'); const twT = at(twE, 'type'); const twV = atn(twE, 'w') ?? 0;
      const avail = twT === 'dxa' && twV > 0 ? twV : twT === 'pct' && twV > 0 ? textW * twV / 5000 : textW + ((c.compat ?? 0) < 15 ? cm.left + cm.right : 0);
      const mins = measureMinCols(c, cellRecs, grid.length);
      gridUse = autofitCols(colPref, mins, avail, twT === 'auto' || !twE);
      for (const r of cellRecs) { const nw = twToPt(gridUse[r.col]) + 'pt'; cellsHtml[r.ri][r.k] = cellsHtml[r.ri][r.k].replace(/(<td[^>]*style="[^"]*?)width:[\d.]+pt/, `$1width:${nw}`); }
    }
  }
  const colgroup = gridUse.length ? `<colgroup>${gridUse.map((g) => `<col style="width:${twToPt(g)}pt">`).join('')}</colgroup>` : '';
  // data-nb: bảng của tệp không có viền nào (kiểu mặc định Normal Table) → khi lưu không tự thêm viền
  const noB = !Object.values(tb).some((v) => v && !/none|hidden/.test(v));
  // w:tblLayout fixed (Word: "Độ rộng cột cố định"): cột giữ đúng độ rộng, chữ dài hơn ô thì ngắt giữa từ – không nong cột
  const fixed = at(kid(tblPr, 'tblLayout'), 'type') === 'fixed';
  b.raw(`<table class="tb"${oxAttr(c, t)}${tbW.top || tbW.bottom ? ` data-bt="${+(tbW.top || 0).toFixed(3)},${+(tbW.bottom || 0).toFixed(3)}"` : ''}${at(kid(tblPr, 'tblW'), 'type') === 'dxa' && (tbW.left || tbW.right) ? ' data-wdx="1"' : ''} data-cm="${cm.top},${cm.left},${cm.bottom},${cm.right}"${fixed ? ' data-fixed="1"' : at(kid(tblPr, 'tblLayout'), 'type') === 'autofit' ? ' data-autofit="1"' : ''}${gridUse !== grid ? ' data-af="1"' : ''}${tpp ? ` data-float="1" data-fx="${fx}" data-fd="${['leftFromText', 'rightFromText', 'topFromText', 'bottomFromText'].map((k) => atn(tpp, k) ?? 0).join(',')}"${tblFy ? ` data-fy="${tblFy}"` : ''}${tblPx !== null ? ` data-tpx="${tblPx}"` : ''}` : ''}${at(kid(tblPr, 'tblCaption'), 'val') ? ` data-alt-title="${escHtml(at(kid(tblPr, 'tblCaption'), 'val')!)}"` : ''}${at(kid(tblPr, 'tblDescription'), 'val') ? ` data-alt-desc="${escHtml(at(kid(tblPr, 'tblDescription'), 'val')!)}"` : ''}${indb ? ` data-indb="${indb}"` : ''}${styleId ? ` data-tblstyle="${escHtml(styleId)}"` : ''}${noB && !styleId ? ' data-nb="1"' : ''} style="${escHtml(styleCss(css))}">${colgroup}<tbody>${html}</tbody></table>`);
}

/** khối Tài liệu tham khảo của Word: w:sdt có docPartGallery = Bibliographies (tiêu đề + trường BIBLIOGRAPHY) */
const bibGallery = (sdt: Element) => at(kid(kid(kid(sdt, 'sdtPr'), 'docPartObj'), 'docPartGallery'), 'val') === 'Bibliographies';
function biblioFromSdt(c: Ctx, sdt: Element): string {
  const id = nextObj(c);
  c.objs[id] = ser(sdt);
  const paras = Array.from(sdt.getElementsByTagNameNS(W_NS, 'p'));
  const txt = (p: Element) => Array.from(p.getElementsByTagNameNS(W_NS, 't')).map((t) => t.textContent ?? '').join('').trim();
  const hasBibField = (p: Element) => Array.from(p.getElementsByTagNameNS(W_NS, 'instrText')).some((t) => /BIBLIOGRAPHY/i.test(t.textContent ?? '')) || Array.from(p.getElementsByTagNameNS(W_NS, 'fldSimple')).some((f) => /BIBLIOGRAPHY/i.test(at(f, 'instr') ?? ''));
  const fi = paras.findIndex(hasBibField);
  const head = fi > 0 ? txt(paras[0]) : '';
  const entries = (fi >= 0 ? paras.slice(fi) : paras.slice(head ? 1 : 0)).map(txt).filter(Boolean);
  const inner = `${head ? `<p class="biblio-h">${escHtml(head)}</p>` : ''}${entries.map((e) => `<p class="biblio-e">${escHtml(e)}</p>`).join('')}`;
  return `<div class="biblio" contenteditable="false" data-biblio="${escHtml(head)}" data-kobj="${id}" data-sig="${escHtml(bibSig(inner))}">${inner}</div>`;
}
/** w:permStart/w:permEnd có w:ed (vùng chỉ một người được sửa = Chặn tác giả khác); w:edGrp (ngoại lệ Hạn chế chỉnh sửa) bỏ qua */
function permMark(c: Ctx, n: Element, inline: boolean) {
  if (!c.blk) c.blk = { open: new Map<string, string>() };
  const bk = c.blk;
  const id = at(n, 'id') ?? '';
  if (n.localName === 'permStart') { const ed = at(n, 'ed'); if (ed && !at(n, 'edGrp')) { bk.open.set(id, ed); bk.ed = ed; bk.endAfterPara = false; } return; }
  if (!bk.open.has(id)) return;
  bk.open.delete(id);
  if (inline) bk.endAfterPara = true; else bk.ed = undefined;
}
/** khối Mục lục của Word (Tham chiếu › Mục lục): w:sdt docPartGallery = Table of Contents */
const tocGallery = (sdt: Element) => at(kid(kid(kid(sdt, 'sdtPr'), 'docPartObj'), 'docPartGallery'), 'val') === 'Table of Contents';
/** Dấu mở trường mục lục nằm ở cuối đoạn tiêu đề ("MỤC LỤC" + begin, TOC…, separate; mục đầu tiên ở đoạn sau): dời các run đó sang đầu đoạn mục
 *  đầu tiên. Với Word hai cách ghi như nhau; đọc như vậy mục lục mới là mục lục sống (đúng định dạng, cập nhật được) chứ không thành đoạn thường. */
function tocHeadSplit(doc: Document) {
  for (const it of Array.from(doc.getElementsByTagNameNS(W_NS, 'instrText'))) {
    if (!/^\s*TOC\b/.test(it.textContent ?? '')) continue;
    const run = it.parentElement, p = run?.parentElement, next = p?.nextElementSibling;
    if (!p || p.localName !== 'p' || next?.localName !== 'p') continue;
    const kidsOf = Array.from(p.children), type = (r: Element) => at(kid(r, 'fldChar'), 'fldCharType');
    let a = kidsOf.indexOf(run!), b = a;
    while (a >= 0 && type(kidsOf[a]) !== 'begin') a--;
    while (b < kidsOf.length && type(kidsOf[b]) !== 'separate') b++;
    const vis = (l: Element[]) => l.some((e) => (e.localName === 't' ? [e] : Array.from(e.getElementsByTagNameNS(W_NS, 't'))).some((t) => t.textContent));
    if (a < 0 || b >= kidsOf.length || !vis(kidsOf.slice(0, a)) || vis(kidsOf.slice(b + 1)) || kidsOf.slice(b + 1).some((e) => e.getElementsByTagNameNS(W_NS, 'fldChar').length)) continue;
    const ref = kid(next, 'pPr')?.nextSibling ?? (kid(next, 'pPr') ? null : next.firstChild);
    for (const r of kidsOf.slice(a, b + 1)) next.insertBefore(r, ref);
  }
}
/** Trường TOC trải nhiều đoạn như Word lưu (fldChar begin ở đoạn mục đầu, end ở đoạn cuối; mỗi mục một đoạn kiểu TOC 1…9 có tab
 *  dấu chấm + PAGEREF): thay cả khối bằng mục lục sống của P.Office (tự cập nhật số trang), định dạng theo kiểu TOC n của tệp
 *  (cfg.ps) để trông như Word. Trả về đoạn cuối của khối, hoặc null nếu nodes[i] không mở một trường TOC nhiều đoạn. */
/** Một mục của mục lục Word → dòng .toc-row đúng như tệp lưu: chữ (kể cả tab sau số), dấu dẫn, số trang, định dạng từng dòng.
 *  Word mở tệp không tự tính lại mục lục, nên P.Office cũng hiện đúng dòng/số trang ghi trong tệp cho tới khi đề mục đổi hoặc bấm
 *  Cập nhật mục lục. Bỏ mã trường (fldChar, instrText) và kiểu ký tự Hyperlink: Word không tô xanh/gạch chân dòng mục lục. */
function tocRowHtml(c: Ctx, p: Element, level: number): string | null {
  const q = p.cloneNode(true) as Element;
  let bm = '';
  for (const h of Array.from(q.getElementsByTagNameNS(W_NS, 'hyperlink'))) bm ||= at(h, 'anchor') ?? '';
  for (const t of Array.from(q.getElementsByTagNameNS(W_NS, 'instrText'))) bm ||= /PAGEREF\s+(\S+)/.exec(t.textContent ?? '')?.[1] ?? '';
  for (const r of Array.from(q.getElementsByTagNameNS(W_NS, 'r'))) {
    if (kid(r, 'fldChar') || kid(r, 'instrText')) { for (const k of Array.from(r.children)) if (['fldChar', 'instrText'].includes(k.localName)) k.remove(); if (!Array.from(r.children).some((k) => k.localName !== 'rPr')) { r.remove(); continue; } }
    const rs = kid(kid(r, 'rPr'), 'rStyle'); if (rs && isLinkStyle(c, at(rs, 'val'))) rs.remove();
    for (const br of kids(r, 'br')) if (at(br, 'type') === 'page') br.remove();
  }
  for (const h of Array.from(q.getElementsByTagNameNS(W_NS, 'hyperlink'))) { while (h.firstChild) h.parentNode!.insertBefore(h.firstChild, h); h.remove(); }
  const ppr = kid(q, 'pPr'); kid(ppr, 'sectPr')?.remove(); kid(ppr, 'numPr')?.remove();
  const b = new Builder(c);
  convertParagraphIn(c, q, b);
  const box = document.createElement('div'); box.innerHTML = b.html();
  const el = box.firstElementChild as HTMLElement | null;
  if (!el || box.children.length !== 1 || !/^(P|H[1-6])$/.test(el.tagName)) return null;
  const tabs = Array.from(el.querySelectorAll<HTMLElement>('.tabst')); const tab = tabs[tabs.length - 1];
  const part = (cls: string, set: (r: Range) => void) => { const r = document.createRange(); r.selectNodeContents(el); set(r); const s = document.createElement('span'); s.className = cls; s.append(r.cloneContents()); return s.outerHTML; };
  // dấu dẫn mang định dạng của chính dấu tab (đậm, nghiêng, cỡ chữ) như Word
  let lead = '<span class="tabst toc-d dots" contenteditable="false" style="width:36px">&nbsp;</span>';
  for (let a = tab?.parentElement; a && a !== el; a = a.parentElement) { const tg = a.tagName.toLowerCase(); lead = (a.cloneNode(false) as HTMLElement).outerHTML.replace(new RegExp(`</${tg}>$`), '') + lead + `</${tg}>`; }
  const inner = tab ? `${part('toc-t', (r) => r.setEndBefore(tab))}${lead}${part('toc-p', (r) => r.setStartAfter(tab))}` : `<span class="toc-t">${el.innerHTML}</span>`;
  const keep = ['style', 'data-tabs', 'data-mrpr', 'data-csp', 'data-wc', 'data-keep'].map((k) => (el.hasAttribute(k) ? ` ${k}="${escHtml(el.getAttribute(k)!)}"` : '')).join('');
  const ps = at(kid(kid(p, 'pPr'), 'pStyle'), 'val');
  return `<div class="toc-row ps"${oxAttr(c, p)}${bm ? ` data-bm="${escHtml(bm)}"` : ''} data-l="${level}"${ps ? ` data-ps="${escHtml(ps)}"` : ''}${keep}>${inner}</div>`;
}
/** đoạn chỉ còn dấu KẾT THÚC trường mục lục (chữ, nếu có, nằm sau dấu đó): là đoạn thường đứng sau mục lục như Word hiện, không phải một dòng mục lục */
function isTocEnd(p: Element): boolean {
  for (const x of Array.from(p.getElementsByTagNameNS(W_NS, '*'))) {
    if (x.localName === 'fldChar') return at(x, 'fldCharType') === 'end';
    if ((x.localName === 't' && (x.textContent ?? '')) || x.localName === 'instrText' || x.localName === 'tab' && x.parentElement?.localName === 'r') return false;
  }
  return false;
}
/** mục lục chưa cập nhật (một đoạn chữ giữ chỗ, không có số trang) → dựng mới từ đề mục */
const pre0 = (entries: Element[]) => !entries.some((p) => /PAGEREF/.test(p.textContent ?? '') || Array.from(p.getElementsByTagNameNS(W_NS, 'tab')).some((t) => t.parentElement?.localName === 'r'));
function tocBlock(c: Ctx, nodes: Element[], i: number): { html: string; last: number; end?: boolean } | null {
  if (!nodes[i].getElementsByTagNameNS(W_NS, 'fldChar').length) return null;
  const fieldEls = (e: Element) => Array.from(e.getElementsByTagNameNS(W_NS, 'fldChar'));
  let depth = 0, instr = '', capture = false, pre = false;
  for (const x of Array.from(nodes[i].getElementsByTagNameNS(W_NS, '*'))) {
    if (x.localName === 't' && depth === 0) pre = true;
    if (x.localName === 'fldChar') {
      const t = at(x, 'fldCharType');
      if (t === 'begin') { depth++; if (depth === 1) capture = true; }
      else if (t === 'separate') { if (depth === 1) capture = false; }
      else if (t === 'end') depth = Math.max(0, depth - 1);
    } else if (x.localName === 'instrText' && capture && depth === 1) instr += x.textContent ?? '';
    if (depth === 0 && instr) break;
  }
  instr = instr.trim();
  // trường mục lục gói gọn trong một đoạn (tệp chưa cập nhật mục lục: chỉ có chữ giữ chỗ) cũng là mục lục, kết thúc ngay đoạn này
  if (!/^TOC\b/i.test(instr) || pre || (depth === 0 && /\\c\b/.test(instr))) return null; // danh mục \c gói một đoạn: đường đọc trường riêng (data-tof)
  let last = i;
  for (let j = i + 1; j < nodes.length && depth > 0; j++) {
    for (const x of fieldEls(nodes[j])) { const t = at(x, 'fldCharType'); if (t === 'begin') depth++; else if (t === 'end') depth--; }
    last = j;
  }
  const end = last > i && nodes[last].localName === 'p' && isTocEnd(nodes[last]);
  if (end) last--;
  const entries = nodes.slice(i, last + 1).filter((n) => n.localName === 'p');
  const o = /\\o\s+"(\d)-(\d)"/.exec(instr);
  const levels = o ? Math.max(1, Math.min(9, +o[2])) : 3;
  // kiểu TOC n của tệp theo cấp: lấy từ chính các mục (pStyle), thiếu thì kiểu TOCn có trong styles.xml
  const ps: string[] = [];
  const lvOfStyle = (id?: string) => { const nm = (c.styles.get(id ?? '')?.name ?? id ?? '').toLowerCase().replace(/\s+/g, ''); const m = /^toc(\d)$/.exec(nm); return m ? +m[1] : 0; };
  for (const p of entries) { const id = at(kid(kid(p, 'pPr'), 'pStyle'), 'val'); const l = lvOfStyle(id); if (l && id && !ps[l - 1]) ps[l - 1] = id; }
  for (let l = 1; l <= levels; l++) if (!ps[l - 1]) { const id = Array.from(c.styles.keys()).find((k) => lvOfStyle(k) === l); ps[l - 1] = id ?? ''; }
  const firstTabs = entries.map((p) => kid(kid(p, 'pPr'), 'tabs')).find(Boolean);
  const ld = firstTabs ? at(kids(firstTabs, 'tab').filter((t) => at(t, 'val') !== 'clear').pop() ?? null, 'leader') : 'dot';
  const leader = ld === 'dot' || ld === 'middleDot' ? 'dots' : ld === 'hyphen' ? 'dash' : ld === 'underscore' || ld === 'heavy' ? 'line' : ld ? 'none' : 'dots';
  // định dạng từng cấp cho hộp Tùy chỉnh mục lục (hiển thị vẫn theo kiểu của tệp)
  const lv = Array.from({ length: Math.max(3, levels) }, (_, k) => {
    const id = ps[k] || undefined;
    const r = paraBaseCss(c, id);
    const p: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 };
    for (const s of chain(c, id)) applyPPr(s.pPr, p);
    const pt = (v?: string) => (v && /pt$/.test(v) ? parseFloat(v) : 0);
    return { size: pt(r['font-size']) || 13, bold: /bold|[6-9]00/.test(r['font-weight'] ?? ''), italic: r['font-style'] === 'italic', upper: r['text-transform'] === 'uppercase', indent: Math.round(pt(p.css['margin-left']) / 28.3465 * 100) / 100, before: pt(p.css['margin-top']) };
  });
  // \t "Kiểu,cấp,…": mục lục/danh mục lấy theo kiểu (vd. danh mục hình \t "*NTT*HInh1,1"); không có \o thì chỉ lấy các kiểu đó
  const tm = /\\t\s+"([^"]+)"/.exec(instr);
  const tsty: { id: string; l: number }[] = [];
  if (tm) { const parts = tm[1].split(/[,;]/); for (let k = 0; k < parts.length; k += 2) { const nm = parts[k].trim(); const l = Math.max(1, Math.min(9, +(parts[k + 1] ?? 1) || 1)); const st = Array.from(c.styles.values()).find((x) => x.id === nm || (x.name ?? '') === nm); if (st) tsty.push({ id: st.id, l }); } }
  const man = /\\c\b/.test(instr) ? c.tofEdits?.[(c.tofN = (c.tofN ?? 0) + 1) - 1] : c.tocSkips?.[(c.tocN = (c.tocN ?? 0) + 1) - 1];
  const { skip, ov, add } = tocMan(man);
  const cfg = { title: '', titleAlign: 'center', levels: tsty.length && !o ? Math.max(...tsty.map((x) => x.l)) : levels, nums: true, pages: !/\\n\b/.test(instr), rightPages: true, leader, font: '', lv, ps: ps.slice(0, levels), ...(tsty.length ? { tsty, outline: !!o } : {}), ...(skip?.length ? { skip } : {}), ...(ov ? { ov } : {}), ...(add ? { add } : {}) };
  const tof = /\\c\s+"?([^"\\]+?)"?\s*(?:\\|$)/.exec(instr)?.[1]; // danh mục hình/bảng theo chú thích (\c "Hình")
  // danh mục hình/bảng: mọi dòng theo kiểu đoạn của các mục trong tệp (Table of Figures)
  if (tof || (tsty.length && !o)) { const id = entries.map((p) => at(kid(kid(p, 'pPr'), 'pStyle'), 'val')).find(Boolean); if (id && !lvOfStyle(id)) cfg.ps = [id]; if (tof) cfg.levels = 1; }
  const rows = pre0(entries) ? [] : entries.map((p) => tocRowHtml(c, p, lvOfStyle(at(kid(kid(p, 'pPr'), 'pStyle'), 'val')) || 1));
  const cached = rows.length > 0 && rows.every(Boolean) && rows.some((r) => r!.includes('class="toc-p"'));
  return { html: `<div class="toc${tof ? ' tof' : ''}" contenteditable="false" data-toc="${levels}"${tof ? ` data-tof="${escHtml(tof)}"` : ''}${cached ? ' data-tc="1"' : ''} data-instr="${escHtml(instr)}" data-tocps="${escHtml([...new Set([...ps, ...(cfg.ps ?? [])])].filter(Boolean).join(' '))}" data-cfg="${escHtml(JSON.stringify(cfg))}">${cached ? `<div class="toc-in">${rows.join('')}</div>` : ''}</div>`, last, end };
}
/** Phần sửa tay của mục lục ghi trong biến tài liệu; giá trị lạ thì bỏ (tệp có thể do phần mềm khác ghi) */
function tocMan(v: unknown): { skip?: string[]; ov?: Record<string, { t?: string; n?: 1; l?: number; p?: string }>; add?: { id: string; after: string[]; l: number; t: string; p: string }[] } {
  const strs = (x: unknown) => (Array.isArray(x) ? x.filter((y): y is string => typeof y === 'string') : []), lvl = (x: unknown) => (typeof x === 'number' && x >= 1 && x <= 9 ? Math.round(x) : undefined);
  if (Array.isArray(v)) { const k = strs(v); return k.length ? { skip: k } : {}; }
  if (!v || typeof v !== 'object') return {};
  const g = v as { s?: unknown; o?: unknown; a?: unknown }, skip = strs(g.s), ov: Record<string, { t?: string; n?: 1; l?: number; p?: string }> = {};
  if (g.o && typeof g.o === 'object') for (const [k, x] of Object.entries(g.o as Record<string, { t?: unknown; n?: unknown; l?: unknown; p?: unknown } | null>)) { if (!x) continue; const l = lvl(x.l); const e = { ...(typeof x.t === 'string' ? { t: x.t } : {}), ...(x.n ? { n: 1 as const } : {}), ...(l ? { l } : {}), ...(typeof x.p === 'string' ? { p: x.p } : {}) }; if (Object.keys(e).length) ov[k] = e; }
  const add = (Array.isArray(g.a) ? g.a as Record<string, unknown>[] : []).filter((x) => x && typeof x.id === 'string').map((x) => ({ id: x.id as string, after: strs(x.after), l: lvl(x.l) ?? 1, t: typeof x.t === 'string' ? x.t : '', p: typeof x.p === 'string' ? x.p : '' }));
  return { ...(skip.length ? { skip } : {}), ...(Object.keys(ov).length ? { ov } : {}), ...(add.length ? { add } : {}) };
}
/** from, until: đọc tiếp từ khối from và dừng khi quá mốc giờ until (tài liệu dài nhường nhịp cho giao diện); trả về khối kế tiếp phải đọc */
function convertBlocks(c: Ctx, nodes: Element[], b: Builder, from = 0, until = Infinity): number {
  let i = from;
  for (; i < nodes.length && (until === Infinity || i === from || performance.now() < until); i++) {
    const n = nodes[i];
    const ln = n.localName;
    if (ln === 'p') { const t = tocBlock(c, nodes, i);
      if (!t) { convertParagraph(c, n, b); continue; }
      b.raw(t.html); i = t.last;
      if (t.end) { const k = b.out.length; convertParagraph(c, nodes[++i], b); if (b.out[k]) b.out[k] = b.out[k].replace(/^<(p|h\d|div)\b/, '<$1 data-tocend="1"'); } }
    else if (ln === 'tbl') convertTable(c, n, b);
    else if (ln === 'sdt' && bibGallery(n)) b.raw(biblioFromSdt(c, n));
    else if (ln === 'sdt') {
      if (!tocGallery(n)) unsup(c, 'Điều khiển nội dung (hiển thị nội dung bên trong)');
      // vỏ w:sdt (thuộc tính điều khiển nội dung) giữ trong objs; các khối bên trong mang data-sdt để khi lưu bọc lại
      const id = nextObj(c);
      c.objs[id] = Array.from(n.children).filter((k) => k.localName === 'sdtPr' || k.localName === 'sdtEndPr').map(ser).join('');
      b.closeLists(0); const k0 = b.out.length;
      convertBlocks(c, Array.from(kid(n, 'sdtContent')?.children ?? []), b);
      b.closeLists(0);
      for (let k = k0; k < b.out.length; k++) b.out[k] = b.out[k].replace(/^<(p|h\d|div|table|ol|ul|a)\b/, `<$1 data-sdt="${id}"`);
    }
    else if (ln === 'customXml' || ln === 'smartTag') convertBlocks(c, Array.from(n.children), b);
    else if (ln === 'oMathPara' || ln === 'oMath') b.raw(`<p>${eqFromOmml(c, n)}</p>`);
    else if (ln === 'AlternateContent') b.raw(`<p>${altContentHtml(c, n)}</p>`);
    else if (ln === 'bookmarkStart') { const nm = at(n, 'name'); if (nm && nm !== '_GoBack') b.raw(`<a id="${escHtml(nm)}" class="bm"></a>`); }
    else if (ln === 'permStart' || ln === 'permEnd') permMark(c, n, false);
    else if (ln === 'sectPr' || ln === 'bookmarkEnd' || ln === 'tcPr' || ln === 'tblPr' || ln === 'tblGrid' || ln === 'trPr' || ln === 'proofErr' || ln === 'commentRangeStart' || ln === 'commentRangeEnd') { if (ln === 'commentRangeStart') { const id = at(n, 'id') ?? ''; c.openCmts.add(id); c.cmtQuote.set(id, ''); } if (ln === 'commentRangeEnd') c.openCmts.delete(at(n, 'id') ?? ''); }
    else if (ln === 'ins' || ln === 'del' || ln === 'moveTo' || ln === 'moveFrom') convertBlocks(c, Array.from(n.children), b);
    else b.raw(`<p>${keepObj(c, n, 'Thành phần khác', '▫')}</p>`);
  }
  return i;
}

/* ---------- đầu/chân trang ---------- */
/** Số trang vị trí tùy chỉnh đọc được trong đầu trang (khung framePr hoặc hộp văn bản xoay), đơn vị mm */
export type PnFrame = { side: boolean; x: number; y: number; w: number; h: number; jc: string; vert?: string; tpl: string; size?: number };
const PAGE_FLD = /^\s*PAGE\b/i;
const hasPageField = (el: Element) => Array.from(el.getElementsByTagNameNS('*', 'fldSimple')).some((f) => PAGE_FLD.test(at(f, 'instr') ?? '')) || Array.from(el.getElementsByTagNameNS('*', 'instrText')).some((t) => PAGE_FLD.test(t.textContent ?? ''));
/** Chữ của một đoạn đầu/chân trang, tách theo tab; trường → {PAGE} {PAGES} {DATE} {TITLE} */
/** Định dạng trực tiếp của run trong đầu/chân trang → CSS (đậm, nghiêng, gạch, màu, cỡ, phông) */
function hfRunCss(rPr: Element | null): string {
  if (!rPr) return '';
  const css: string[] = [];
  if (onOff(kid(rPr, 'b'))) css.push('font-weight:bold');
  if (onOff(kid(rPr, 'i'))) css.push('font-style:italic');
  const u = kid(rPr, 'u'); const st = onOff(kid(rPr, 'strike'));
  if ((u && at(u, 'val') !== 'none') || st) css.push(`text-decoration:${[u && at(u, 'val') !== 'none' ? 'underline' : '', st ? 'line-through' : ''].filter(Boolean).join(' ')}`);
  const col = at(kid(rPr, 'color'), 'val'); if (col && /^[0-9A-Fa-f]{6}$/.test(col)) { const tf = kid(kid(kid(rPr, 'textFill'), 'solidFill'), 'srgbClr'), al = atn(kid(tf, 'alpha'), 'val'), h = at(tf, 'val'); css.push(tf && al && h && /^[0-9a-f]{6}$/i.test(h) ? `color:${withAlpha('#' + h, 1 - al / 100000)}` : `color:#${col}`); } // Tự động: theo màu mặc định của dải (đen, trắng trên nền đậm)
  const sz = atn(kid(rPr, 'sz'), 'val'); if (sz) css.push(`font-size:${sz / 2}pt`);
  const rf = kid(rPr, 'rFonts'); const f = at(rf, 'ascii') ?? at(rf, 'hAnsi'); if (f) css.push(`font-family:${f.replace(/["<>]/g, '')}`);
  return css.join(';');
}
/** Đoạn đầu/chân trang → các khúc HTML (tách theo tab); chữ đã thoát ký tự, trường → {PAGE} {PAGES} {DATE} {TITLE}, ảnh → img */
function hfChunks(c: Ctx, p: Element, imgs?: Map<string, string>, m?: { psz: number; pcs?: number; seen: number[]; emit: boolean; /** các khúc giữa hai dấu tab, chưa bỏ dấu cách hai đầu */ raw?: string[] }): string[] {
  const chunks: string[] = [''];
  // cỡ chữ thật của run (nửa điểm): ghi ở run → kiểu ký tự → kiểu đoạn/mặc định; m.emit: ghi cỡ vào từng run (dòng dựng theo số đo riêng)
  const szOf = (rPr: Element | null): number => {
    const d = atn(kid(rPr, 'sz'), 'val'); if (d) return d;
    for (const st of chain(c, at(kid(rPr, 'rStyle'), 'val')).reverse()) { const v = atn(kid(st.rPr, 'sz'), 'val'); if (v) return v; }
    return m?.psz ?? 0;
  };
  const csOf = (rPr: Element | null): number => {
    const d = atn(kid(rPr, 'spacing'), 'val'); if (d !== undefined) return d;
    for (const st of chain(c, at(kid(rPr, 'rStyle'), 'val')).reverse()) { const v = atn(kid(st.rPr, 'spacing'), 'val'); if (v !== undefined) return v; }
    return m?.pcs ?? 0;
  };
  // màu, đậm, nghiêng, gạch chân, phông… ghi ở kiểu đoạn (Header, Footer, Normal…) và kiểu ký tự của tệp: phần đoạn chữ không ghi trực tiếp thì lấy theo kiểu
  const pst: RunCss = {}; for (const s of chain(c, at(kid(kid(p, 'pPr'), 'pStyle'), 'val') ?? defaultParaStyle(c))) applyRPr(s.rPr, pst, c);
  const styled = (rPr: Element | null): string => {
    const own: RunCss = {}, eff = runEff(c, pst, at(kid(rPr, 'rStyle'), 'val')), o: string[] = []; applyRPr(rPr, own, c);
    const add = (k: string, v: string) => { if (own[k] === undefined) o.push(`${k}:${v}`); };
    if (eff['font-weight'] === 'bold') add('font-weight', 'bold');
    if (eff['font-style'] === 'italic') add('font-style', 'italic');
    if (eff.color && eff.color !== '#000000' && !own['-ac']) add('color', eff.color);
    const dec = [eff['text-decoration-u'] === 'underline' && !own['text-decoration-u'] ? 'underline' : '', eff['text-decoration-s'] === 'line-through' && !own['text-decoration-s'] ? 'line-through' : ''].filter(Boolean).join(' ');
    if (dec && !own['text-decoration-u'] && !own['text-decoration-s']) o.push('text-decoration:' + dec);
    const tt = own['text-transform'] ?? eff['text-transform'], fv = own['font-variant'] ?? eff['font-variant'];
    if (tt === 'uppercase') o.push('text-transform:uppercase'); if (fv === 'small-caps') o.push('font-variant:small-caps');
    const ff = own['font-family'] ?? eff['font-family'], rf = kid(rPr, 'rFonts');
    if (ff && !at(rf, 'ascii') && !at(rf, 'hAnsi') && ff !== c.normal?.font) o.push('font-family:' + ff.replace(/["<>]/g, ''));
    return o.length ? (hfRunCss(rPr) ? ';' : '') + o.join(';') : '';
  };
  const cssOf = (rPr: Element | null): string => {
    const base = hfRunCss(rPr) + styled(rPr);
    if (!m) return base;
    const sz = szOf(rPr); if (sz) m.seen.push(sz);
    let css = m.emit && sz && !/(^|;)font-size:/.test(base) ? (base ? base + ';' : '') + `font-size:${sz / 2}pt` : base;
    // khoảng cách ký tự (w:spacing của run → kiểu ký tự → kiểu đoạn; kiểu Footer hay ghi co 0,1 pt): thiếu thì dòng rộng hơn Word vài
    // điểm ảnh, đủ để số trang cuối dòng rơi xuống dòng dưới
    if (m.emit) { const cs = csOf(rPr); if (cs) css += (css ? ';' : '') + `letter-spacing:${cs / 20}pt`; }
    return css;
  };
  const TOK: Record<string, string> = { PAGE: '{PAGE}', NUMPAGES: '{PAGES}', DATE: '{DATE}', TITLE: '{TITLE}' };
  const tokOf = (instr: string) => { const mf = mfFromInstr(instr); return mf ? mfTok(mf) : TOK[(instr.trim().split(/\s+/)[0] ?? '').toUpperCase()]; };
  let fld: null | { instr: string; result: boolean; done: boolean } = null; // trường phức (fldChar begin/separate/end)
  let css = '';
  const put = (h: string) => { if (h) chunks[chunks.length - 1] += css ? `<span style="${css}">${h}</span>` : h; };
  const emit = () => { if (fld && !fld.done) { const t = tokOf(fld.instr); if (t) put(t); fld.done = true; } };
  const walk = (el: Element) => {
    for (const n of Array.from(el.children)) {
      const ln = n.localName;
      if (ln === 'r') { const keep = css; css = cssOf(kid(n, 'rPr')); walk(n); css = keep; }
      else if (ln === 't') { if (!(fld?.result && tokOf(fld.instr))) put(nbSlash(escHtml(n.textContent ?? ''))); }
      else if (ln === 'tab' || ln === 'ptab') chunks.push('');
      else if (ln === 'br') put('<br>');
      else if (ln === 'fldSimple') { const t = tokOf(at(n, 'instr') ?? ''); if (t) { const r = n.getElementsByTagNameNS('*', 'rPr')[0]; const keep = css; css = (r ? cssOf(r) : '') || css; put(t); css = keep; } else walk(n); }
      else if (ln === 'fldChar') {
        const ty = at(n, 'fldCharType');
        if (ty === 'begin') fld = { instr: '', result: false, done: false };
        else if (ty === 'separate' && fld) { emit(); fld.result = true; }
        else if (ty === 'end') { emit(); fld = null; }
      }
      else if (ln === 'instrText') { if (fld) fld.instr += n.textContent ?? ''; }
      else if (ln === 'rPr' || ln === 'pPr') { /* bỏ */ }
      else if (ln === 'drawing') {
        const blip = n.getElementsByTagNameNS('*', 'blip')[0];
        const src = blip ? imgs?.get(at(blip, 'embed') ?? '') : undefined;
        const ext = n.getElementsByTagNameNS('*', 'extent')[0];
        if (n.hasAttribute('data-hfs')) { /* hình, ảnh đặt tự do đã đọc riêng */ }
        else if (src && ext) { const am = atn(kid(blip, 'alphaModFix'), 'amt'); put(`<img src="${src}" style="height:${Math.round(emuToPx(atn(ext, 'cy') ?? 0))}px${am !== undefined && am < 100000 ? `;opacity:${+(am / 100000).toFixed(2)}` : ''}">`); }
        else if (!n.hasAttribute('data-hfs')) unsup(c, 'Ảnh/hình vẽ trong đầu/chân trang (giữ nguyên nếu không sửa đầu/chân trang)');
      }
      else if (ln === 'Fallback' && n.parentElement?.querySelector('[data-hfs]')) { /* bản dự phòng của hình đã đọc */ }
      else if (ln === 'pict') unsup(c, 'Ảnh/hình vẽ trong đầu/chân trang (giữ nguyên nếu không sửa đầu/chân trang)');
      else walk(n);
    }
  };
  walk(p);
  if (m) m.raw = chunks;
  return chunks.map((x) => x.replace(/^(\s|&nbsp;)+|(\s|&nbsp;)+$/g, ''));
}
async function hfImages(c: Ctx, partPath: string): Promise<Map<string, string>> {
  const m = new Map<string, string>();
  const f = c.zip.file(relsPath(partPath));
  if (!f) return m;
  for (const r of readRels(await f.async('string'))) {
    if ((r.type !== REL('image') && r.type !== M3_REL) || r.mode === 'External') continue;
    const p = joinPath(partPath, r.target);
    const ext = p.slice(p.lastIndexOf('.') + 1).toLowerCase();
    const mime = MIME[ext]; const z = c.zip.file(p);
    if (mime && z && ext === 'emf') { const url = emfDataUrl(await z.async('uint8array')); if (url) m.set(r.id, url); continue; } // hình vẽ EMF → SVG
    if (!mime || !z || ext === 'emf' || ext === 'wmf' || ext === 'tif' || ext === 'tiff') continue;
    m.set(r.id, await c.imgSrc(p, mime, z));
  }
  return m;
}
const isDesign = (t: Element, v = 'P.Office') => at(kid(kid(t, 'tblPr'), 'tblCaption'), 'val') === v;
/** Bảng khung do P.Office ghi (hf-design.tsx designXml): viền, nền, bảng lồng đọc từ thuộc tính thật của bảng, nên sửa bằng Word vẫn giữ */
function hfDesignRead(c: Ctx, t: Element, isHeader: boolean, imgs?: Map<string, string>): { slots: Slots; x: HfDeco } {
  const pr = kid(t, 'tblPr'), slots: Slots = ['', '', ''], x: HfDeco = { v: 1 };
  let meta: { cols?: number; pad?: number; ink?: string; wide?: number; p?: HfPos; s?: HfLineStyle; op?: HfDeco['op']; of?: string; ol?: string; ob?: [string, ...string[][]] } = {}; try { meta = JSON.parse(at(kid(pr, 'tblDescription'), 'val') ?? '{}'); } catch { /* phần mô tả bị sửa: theo thuộc tính của bảng */ }
  const ink = /^#[0-9a-f]{6}$/i.test(meta.ink ?? '') ? meta.ink!.toUpperCase() : undefined;
  // màu chữ chung của thiết kế không ghi lặp trong từng đoạn chữ
  const noInk = (h: string) => (ink ? h.replace(new RegExp(`(<span style="(?:[^"]*;)?)color:${ink};?`, 'gi'), '$1').replace(/;"/g, '"').replace(/<span style="">((?:(?!<\/?span\b)[\s\S])*)<\/span>/g, '$1') : h);
  const html = (ps: Element[]) => noInk(ps.map((p) => hfChunks(c, p, imgs).filter(Boolean).join(' ')).join('<br>').replace(/(<br>)+$/, ''));
  const col = (v?: string) => (v && /^[0-9a-f]{6}$/i.test(v) ? '#' + v.toUpperCase() : undefined);
  const bds = kid(pr, 'tblBorders'), bd = (n: string) => { const b = kid(bds, n), v = at(b, 'val'); return b && v && v !== 'nil' && v !== 'none' ? { s: styleOfVal(v), w: (atn(b, 'sz') ?? 4) / 8, c: col(at(b, 'color')) ?? '#000000' } : null; };
  const T = bd('top'), B = bd('bottom'), L = bd('left'), R = bd('right'), first = T ?? L ?? B ?? R;
  const n = [T, B, L, R].filter(Boolean).length;
  const pos: HfPos = n >= 3 ? 'box' : T && B ? 'tb' : L && R ? 'lr' : L ? 'left' : R ? 'right' : isHeader === !!B ? 'near' : 'edge';
  if (first) x.ln = { ...first, p: meta.wide && meta.p && n ? meta.p : pos };
  const rows = kids(t, 'tr'), nestOf = (tc?: Element) => (tc ? kids(tc, 'tbl')[0] : undefined), all = rows.map((r) => kids(r, 'tc'));
  const nest = all.flat().map(nestOf).find(Boolean), textRow = all.find((tcs) => tcs.length && !tcs.some(nestOf));
  const fill = col(at(kid(kid(all[0]?.[0] ?? null, 'tcPr'), 'shd'), 'fill')); if (fill) x.fill = fill;
  if (ink) x.ink = ink;
  if (typeof meta.pad === 'number') x.pad = Math.max(0, Math.min(30, meta.pad));
  if (meta.wide && x.fill) x.wide = 1;
  const cols = textRow ? (textRow.length === 1 ? (meta.cols === 1 ? 1 : meta.cols === 2 ? 2 : 3) : textRow.length === 2 ? 2 : 3) : 0;
  if (cols !== 3) x.cols = cols;
  if (textRow) {
    const ps = (tc: Element) => kids(tc, 'p');
    if (textRow.length === 1 && cols !== 1) hfChunks(c, ps(textRow[0])[0] ?? textRow[0], imgs).forEach((h, i) => { const k = Math.min(i, 2); slots[k] += noInk(h); });
    else if (textRow.length === 1) slots[1] = html(ps(textRow[0]));
    else textRow.forEach((tc, i) => { const k = i === 0 ? 0 : i === textRow.length - 1 ? 2 : 1; slots[k] += html(ps(tc)); });
  }
  if (nest) {
    const nb = kid(kid(nest, 'tblPr'), 'tblBorders'), b0 = kid(nb, 'top') ?? kid(nb, 'insideH'), v = at(b0, 'val') ?? 'single', none = v === 'nil' || v === 'none';
    const grid = kids(kid(nest, 'tblGrid'), 'gridCol').map((g) => atn(g, 'w') ?? 0), trs = kids(nest, 'tr').map((r) => kids(r, 'tc')), nc = Math.max(1, ...trs.map((r) => r.length));
    const on = (e: Element | null) => !!e && !['nil', 'none'].includes(at(e, 'val') ?? '');
    let dg: Element | null = null;
    const cells = trs.map((r) => Array.from({ length: nc }, (_v, i): HfCell => {
      const tc = r[i]; if (!tc) return { t: '' };
      const tp = kid(tc, 'tcPr'), tb = kid(tp, 'tcBorders'), d1 = kid(tb, 'tl2br'), d2 = kid(tb, 'tr2bl'), d = (on(d1) ? 1 : 0) + (on(d2) ? 2 : 0), f = col(at(kid(tp, 'shd'), 'fill')), jc = at(kid(kid(kids(tc, 'p')[0] ?? null, 'pPr'), 'jc'), 'val');
      if (d) dg ??= on(d1) ? d1 : d2;
      return { t: html(kids(tc, 'p')), ...(f ? { f } : {}), ...(d ? { d } : {}), ...(jc === 'center' ? { a: 'c' as const } : jc === 'right' || jc === 'end' ? { a: 'r' as const } : {}) };
    }));
    const from = none ? dg : b0;
    if (cells.length) x.tb = { t: cells, ws: Array.from({ length: nc }, (_v, i) => grid[i] || 1), ln: { s: none ? 'none' : styleOfVal(v), w: from ? (atn(from, 'sz') ?? 6) / 8 : 0.75, c: (from && col(at(from, 'color'))) || '#000000' } };
  }
  // độ đậm nhạt: màu trong tệp đúng bằng màu đã pha thì trả lại màu gốc và mức đậm nhạt
  if (meta.op) {
    const x1: HfDeco = { ...x, op: meta.op, ...(meta.of && x.fill ? { fill: meta.of } : {}), ...(meta.ol && x.ln ? { ln: { ...x.ln, c: meta.ol } } : {}) };
    if (meta.ob && x.tb) x1.tb = { ...x.tb, ln: { ...x.tb.ln, c: meta.ob[0] }, t: x.tb.t.map((r, i) => r.map((q, j) => { const f = (meta.ob![i + 1] as string[] | undefined)?.[j]; return q.f && f ? { ...q, f } : q; })) };
    const a = faded(x1), same = (p?: string, q?: string) => (p ?? '').toUpperCase() === (q ?? '').toUpperCase();
    if (same(a.fill, x.fill) && same(a.ln?.c, x.ln?.c) && same(a.tb?.ln.c, x.tb?.ln.c)) return { slots, x: x1 };
  }
  return { slots, x };
}
function hfRead(c: Ctx, xml: string | undefined, isHeader: boolean, imgs?: Map<string, string>, page?: HfPage): { slots: Slots; st: HF['hs']; pn?: PnFrame; x?: HfDeco } {
  const slots: Slots = ['', '', ''];
  if (!xml) return { slots, st: 'plain' };
  const d = parseXml(xml);
  let st: HF['hs'] = 'plain';
  let pn: PnFrame | undefined;
  // dải nền, đường kẻ giữ đúng màu, kiểu, bề dày của tệp (không thay bằng dải màu, nét đen của P.Office)
  let deco: HfDeco | undefined;
  const setFill = (v: string) => { if (deco?.fill) return; const fill = '#' + v.toUpperCase(); deco = { ...deco, fill, ink: inkOn(fill) }; };
  const setLine = (b: Element) => { const val = at(b, 'val') ?? 'single', col = at(b, 'color'); deco = { ...deco, bd: [val, atn(b, 'sz') ?? 4, atn(b, 'space') ?? 0, col && /^[0-9a-f]{6}$/i.test(col) ? '#' + col.toUpperCase() : '#000000'] }; };
  const emu = (v?: number) => (v ?? 0) / 36000;
  const add = (i: number, h: string) => { if (!h) return; slots[i] = slots[i] ? slots[i] + '<br>' + h : h; };
  // Word chèn số trang (Chèn › Số trang) trong điều khiển nội dung <w:sdt> (Page Numbers – Bottom/Top of Page) → đọc cả nội dung bên trong
  // căn lề của đoạn: đặt trực tiếp hoặc theo kiểu đoạn (Header/Footer…)
  const jcOf = (pp: Element | undefined): string | undefined => {
    const ppr = kid(pp ?? null, 'pPr'); const direct = at(kid(ppr, 'jc'), 'val'); if (direct) return direct;
    for (const st of chain(c, at(kid(ppr, 'pStyle'), 'val')).reverse()) { const v = at(kid(st.pPr, 'jc'), 'val'); if (v) return v; }
    return undefined;
  };
  const flat = (els: Element[]): Element[] => els.flatMap((e) => (e.localName === 'sdt' ? flat(Array.from(kid(e, 'sdtContent')?.children ?? [])) : e.localName === 'customXml' ? flat(Array.from(e.children)) : [e]));
  /* Số đo từng đoạn như Word: chiều cao dòng theo cỡ chữ lớn nhất của dòng (kể cả dấu đoạn), giãn dòng và khoảng cách trước/sau của
     đoạn (kiểu Header/Footer thường 0/0/đơn, nhưng đoạn kiểu Normal trong đầu/chân trang mang 6 pt/1,15…). Trước đây mọi dòng dựng
     theo cỡ Normal, giãn dòng đơn: chân trang 2 dòng cỡ 10 trong tài liệu cỡ 13 cao 43 px (Word 35 px), đoạn trống bị bỏ → lề thật của
     trang lệch Word, mỗi trang thiếu/thừa một dòng. Đoạn "thường" (cỡ Normal, 0/0, giãn đơn) giữ cách ghi cũ: chữ trơn nối bằng <br>. */
  const baseHp = Math.round((c.normal?.size || 0) * 2);
  const pMetric = (pp: Element) => {
    const ppr = kid(pp, 'pPr');
    const sts = chain(c, at(kid(ppr, 'pStyle'), 'val') ?? defaultParaStyle(c));
    let before = 0, after = 0, line = 240, rule = 'auto', psz = atn(kid(c.defRPr ?? null, 'sz'), 'val') ?? 20;
    for (const l of [c.defPPr ?? null, ...sts.map((x) => x.pPr), ppr]) {
      const sp = kid(l, 'spacing'); if (!sp) continue;
      before = atn(sp, 'before') ?? before; after = atn(sp, 'after') ?? after; line = atn(sp, 'line') ?? line; rule = at(sp, 'lineRule') ?? rule;
    }
    let pcs = atn(kid(c.defRPr ?? null, 'spacing'), 'val') ?? 0;
    for (const x of sts) { psz = atn(kid(x.rPr, 'sz'), 'val') ?? psz; pcs = atn(kid(x.rPr, 'spacing'), 'val') ?? pcs; }
    const mark = atn(kid(kid(ppr, 'rPr'), 'sz'), 'val') ?? psz;
    // thụt lề: từng thuộc tính theo chuỗi kiểu (đoạn căn giữa thừa hưởng thụt dòng đầu của Normal thì số trang lệch sang phải nửa mức thụt)
    let l = 0, r = 0, fl = 0;
    for (const x of [c.defPPr ?? null, ...sts.map((q) => q.pPr), ppr]) {
      const ind = kid(x, 'ind'); if (!ind) continue;
      l = atn(ind, 'left') ?? atn(ind, 'start') ?? l; r = atn(ind, 'right') ?? atn(ind, 'end') ?? r;
      const h = atn(ind, 'hanging'), f = atn(ind, 'firstLine'); if (h !== undefined) fl = -h; else if (f !== undefined) fl = f;
    }
    return { before, after, line, rule, psz, pcs, mark, l, r, fl };
  };
  /** điểm dừng tab có hiệu lực của đoạn (tw), theo chuỗi kiểu rồi tới đoạn */
  const stopsOf = (pp: Element) => {
    const ppr = kid(pp, 'pPr'); const m = new Map<number, string>();
    for (const x of [c.defPPr ?? null, ...chain(c, at(kid(ppr, 'pStyle'), 'val') ?? defaultParaStyle(c)).map((q) => q.pPr), ppr]) for (const t of kids(kid(x, 'tabs'), 'tab')) {
      const pos = atn(t, 'pos'), v = at(t, 'val') ?? 'left'; if (pos === undefined) continue;
      if (v === 'clear') m.delete(pos); else if (v !== 'bar' && v !== 'num') m.set(pos, v);
    }
    return Array.from(m).sort((a, b) => a[0] - b[0]);
  };
  type PM = ReturnType<typeof pMetric>;
  const lineCss = (m: PM, maxHp: number, justify = false): string => {
    const css: string[] = [];
    if (justify) css.push('text-align:justify');
    if (maxHp && maxHp !== baseHp) css.push(`font-size:${maxHp / 2}pt`);
    // giãn đơn cũng ghi rõ theo hệ số dòng của phông (--lhf): line-height normal của trình duyệt làm tròn theo điểm ảnh (cỡ 14 → 22 px,
    // Word 21,47) – đầu trang 2 dòng cao hơn Word 1,2 px, thân bài mỗi trang thấp đi chừng ấy
    if (m.rule === 'auto') css.push(`line-height:${lhCss(m.line / 240)}`);
    else css.push(`line-height:${m.rule === 'atLeast' ? `max(${+(fontLineFactor(c.normal?.font) || 1.15).toFixed(4)}em, ${twToPt(m.line)}pt)` : twToPt(m.line) + 'pt'}`);
    if (m.before > 0) css.push(`padding-top:${twToPt(m.before)}pt`);
    if (m.after > 0) css.push(`padding-bottom:${twToPt(m.after)}pt`);
    return css.join(';');
  };
  const hl = (css: string, h: string) => `<div class="hl"${css ? ` style="${css}"` : ''}>${h || '<br>'}</div>`;
  const all = flat(Array.from(d.documentElement.children));
  // hình vẽ đơn (đường kẻ, khung, nét bút…) neo theo trang: hiện và sửa được như hình vẽ của P.Office. Hộp chữ, nhóm hình, ảnh: như cũ
  const sh: HfShape[] = [], zOf = new Map<HfShape, number>(), putSh = (s: HfShape, dr: Element) => { sh.push(s); zOf.set(s, atn(kid(dr, 'anchor'), 'relativeHeight') ?? 0); };
  if (page) {
    for (const dr of Array.from(d.getElementsByTagNameNS('*', 'drawing'))) {
      const an = kid(dr, 'anchor'), nm = at(kid(an, 'docPr'), 'name') ?? ''; if (!an || !nm.startsWith(PIC_NAME)) continue;
      const blip = dr.getElementsByTagNameNS('*', 'blip')[0], src = blip && imgs?.get(at(blip, 'embed') ?? ''), off = (t: string) => { const q = kid(an, t); return at(q, 'relativeFrom') === 'page' ? Number(kid(q, 'posOffset')?.textContent ?? NaN) : NaN; }, x = off('positionH'), y = off('positionV'), ex = kid(an, 'extent');
      if (!src || isNaN(x) || isNaN(y) || !ex) continue;
      const am = atn(kid(blip, 'alphaModFix'), 'amt'), rot = atn(dr.getElementsByTagNameNS('*', 'xfrm')[0] ?? null, 'rot'), px = (v: number) => Math.round((v / 9525) * 100) / 100;
      putSh({ k: 'pic', x: px(x), y: px(y), w: px(atn(ex, 'cx') ?? 0), h: px(atn(ex, 'cy') ?? 0), s: 'single', lw: 0, c: '#000000', src, ...(at(an, 'behindDoc') === '1' ? { b: 1 as const } : {}), ...(rot ? { rot: rot / 60000 } : {}), ...(am !== undefined && am < 100000 ? { o: +(am / 100000).toFixed(2) } : {}) }, dr);
      dr.setAttribute('data-hfs', '1');
    }
    const p1 = all.find((e) => e.localName === 'p');
    for (const dr of Array.from(d.getElementsByTagNameNS('*', 'drawing'))) {
      if (!dr.getElementsByTagNameNS('*', 'wsp').length || dr.parentElement?.closest('Fallback') || dr.getElementsByTagNameNS('*', 'txbxContent').length) continue;
      const r = readDml(dr, shapeCtx(c)), s = r && shapeFrom(r, dr, page, isHeader, !!p1?.contains(dr)); if (!s) continue;
      putSh(s, dr); dr.setAttribute('data-hfs', '1');
    }
    if (sh.some((s) => s.k === 'pic')) sh.sort((a, b) => zOf.get(a)! - zOf.get(b)!); // ảnh và hình đọc hai lượt: trả lại thứ tự lớp
  }
  const isPnPara = (p: Element) => (!!kid(kid(p, 'pPr'), 'framePr') && hasPageField(p)) || (!!p.getElementsByTagNameNS('*', 'txbxContent')[0] && !!p.getElementsByTagNameNS('*', 'anchor')[0]);
  const dt = all.find((e) => e.localName === 'tbl' && isDesign(e)), design = dt ? hfDesignRead(c, dt, isHeader, imgs) : null;
  if (design) all.splice(0, all.length, ...all.filter((e) => e.localName === 'p' && isPnPara(e))); // bảng khung đã đọc trọn, chỉ còn khung số trang ở vị trí tùy chỉnh
  const scan = (pp: Element) => { const m = pMetric(pp); const seen: number[] = []; const ch = hfChunks(c, pp, undefined, { psz: m.psz, seen, emit: false }); const has = ch.some(Boolean) || !!pp.getElementsByTagNameNS('*', 'drawing')[0] || !!pp.getElementsByTagNameNS('*', 'pict')[0]; return { has, plain: m.before <= 0 && m.after <= 0 && m.rule === 'auto' && m.line === 240 && seen.every((x) => x === baseHp) && m.mark <= baseHp && !m.fl && !m.l && !m.r }; };
  const topPs = all.filter((e) => e.localName === 'p' && !isPnPara(e)).map(scan);
  const cellPs = all.filter((e) => e.localName === 'tbl').flatMap((t) => Array.from(t.getElementsByTagNameNS('*', 'p'))).map(scan).filter((x) => x.has);
  const anyText = topPs.some((x) => x.has) || cellPs.length > 0;
  const own = Array.from(d.getElementsByTagNameNS('*', 'p')).some((e) => at(e, 'rsidR') === '00B0FF1C'); // do P.Office dựng (docx-write HF_OWN_RSID)
  if (own || dt) c.hfOwn = true; else if (anyText) c.hfForeign = true;
  const block = !own && !!baseHp && (anyText ? topPs.some((x) => !x.has || !x.plain) || cellPs.some((x) => !x.plain) : topPs.length >= 2);
  // chế độ dòng riêng: gom theo thứ tự, cuối cùng mới ghép vào ô (đoạn chỉ có chữ ở một ô vẫn giữ hàng ở các ô đang dùng khác)
  const seq: ({ row: (string | null)[]; css: string; ind: string; tb: string } | { slot: number; html: string; css: string })[] = [];
  const blockPara = (pp: Element): { clean: string[]; css: string; ind: string; tb: string } => {
    const m = pMetric(pp); const seen: number[] = [];
    const o: NonNullable<Parameters<typeof hfChunks>[3]> = { psz: m.psz, pcs: m.pcs, seen, emit: true };
    const clean = hfChunks(c, pp, imgs, o);
    // Đoạn căn đều chỉ một khúc (không tab), ngắn đủ để nằm một dòng: ghi text-align:justify làm dấu. Word 2013+ co khoảng trắng của dòng
    // căn đều để giữ thêm từ cuối (dòng "Điện thoại… [50 dấu cách] số trang" vừa khít lề, số trang sát lề phải); trình duyệt không co
    // nên số trang rơi xuống dòng dưới, chân trang cao thêm một dòng. Writer.tsx fitHfLines đo từng dòng mang dấu này và co theo cùng
    // luật với thân bài (layout.ts JB_K).
    const jc = jcOf(pp); const txt = pp.textContent ?? '';
    const jf = clean.length === 1 && (jc === 'both' || jc === 'distribute') && txt.replace(/ {2,}/g, ' ').length <= 200;
    const ind = [m.l ? `margin-left:${twToPt(m.l)}pt` : '', m.r ? `margin-right:${twToPt(m.r)}pt` : '', m.fl ? `text-indent:${twToPt(m.fl)}pt` : ''].filter(Boolean).join(';');
    // "chữ [tab…] số trang": chữ cuối đứng ở điểm dừng tab thật, không sát lề phải → ghi các dấu tab để Writer.tsx fitHfTabs tính chỗ đứng
    let tb = '';
    const raw = (o.raw ?? []).map((x) => x.replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ')), n = clean.length - 1;
    if (n >= 1 && raw[0].trim() && raw[n].trim() && raw.slice(1, n).every((x) => !x.trim()) && !clean.slice(1, n).some((x) => /<(img|svg)|class="fld/.test(x)) && !m.l && !m.fl) {
      const lead = raw.slice(1).map((x) => x.length - x.replace(/^ +/, '').length), trail = raw[0].length - raw[0].replace(/ +$/, '').length;
      tb = `--tb:'${trail}|${lead.join(',')}|${stopsOf(pp).map(([a, v]) => a + (v === 'right' || v === 'end' ? 'r' : v === 'center' ? 'c' : 'l')).join(',')}|${c.defTab ?? 720}'`;
    }
    return { clean, css: lineCss(m, Math.max(m.mark, ...seen), jf), ind, tb };
  };
  let inFrame: { i: number; h: string } | undefined; // số trang trong khung neo theo chữ, chờ đoạn kế sau
  const flushFrame = () => { if (!inFrame) return; const { i, h } = inFrame; inFrame = undefined; if (block) seq.push({ slot: i, html: h, css: '' }); else add(i, h); };
  for (const p of all) {
    if (p.localName === 'tbl') {
      flushFrame();
      // bảng trong đầu/chân trang (thường: logo | tên cơ quan | ngày): ô đầu → trái, ô cuối → phải, giữa → giữa
      const tr = kid(p, 'tr'); const tcs = kids(tr, 'tc');
      const map = tcs.length === 1 ? [1] : tcs.length === 2 ? [0, 2] : tcs.map((_x, i) => (i === 0 ? 0 : i === tcs.length - 1 ? 2 : 1));
      tcs.forEach((tc, i) => {
        const tps = flat(Array.from(tc.children)).filter((x) => x.localName === 'p');
        if (tcs.length === 1) { const jc = jcOf(tps[0]); map[0] = jc === 'center' ? 1 : jc === 'right' || jc === 'end' ? 2 : 0; }
        if (block) {
          const ls = tps.map((pp) => { const b = blockPara(pp); return { html: b.clean.filter(Boolean).join(' '), css: b.css }; });
          if (ls.some((x) => x.html)) for (const x of ls) seq.push({ slot: map[i], html: x.html, css: x.css });
        } else {
          const lines = tps.map((pp) => hfChunks(c, pp, imgs).filter(Boolean).join(' ')).filter(Boolean);
          if (lines.length) add(map[i], lines.join('<br>'));
        }
        const fill = at(kid(kid(tc, 'tcPr'), 'shd'), 'fill'); if (fill && /^[0-9a-f]{6}$/i.test(fill) && fill.toUpperCase() !== 'FFFFFF') { st = 'band'; setFill(fill); }
      });
      const tb = kid(kid(p, 'tblPr'), 'tblBorders'); const side = kid(tb, isHeader ? 'bottom' : 'top');
      if (side && at(side, 'val') && at(side, 'val') !== 'nil' && at(side, 'val') !== 'none') { if (st === 'plain') st = 'line'; setLine(side); }
      continue;
    }
    if (p.localName !== 'p') continue;
    const ppr = kid(p, 'pPr');
    // số trang ở vị trí tùy chỉnh: khung theo trang hoặc hộp văn bản chữ xoay
    const fr = kid(ppr, 'framePr');
    const txt = (el: Element) => hfChunks(c, el).join(' ').replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').trim();
    // khung neo theo CHỮ (Word 97–2003, Chèn › Số trang: vAnchor="text", xAlign trái/giữa/phải, y=1): số trang nằm cùng dòng với đoạn kế
    // sau trong đầu/chân trang, không phải khung đặt theo trang → vào ô trái/giữa/phải của chính dòng đó
    if (fr && at(fr, 'vAnchor') === 'text' && (at(fr, 'xAlign') || !atn(fr, 'x'))) {
      const h = hfChunks(c, p, imgs).filter(Boolean).join(' '), xa = at(fr, 'xAlign'), jf = jcOf(p);
      const i = xa === 'center' ? 1 : xa === 'right' || xa === 'outside' ? 2 : !xa && jf === 'center' ? 1 : !xa && (jf === 'right' || jf === 'end') ? 2 : 0;
      if (h) { if (inFrame) flushFrame(); inFrame = { i, h }; }
      continue;
    }
    if (fr && hasPageField(p) && !pn) {
      const sz = Array.from(p.getElementsByTagNameNS('*', 'sz'))[0];
      pn = { side: false, x: twToMm(atn(fr, 'x') ?? 0), y: twToMm(atn(fr, 'y') ?? 0), w: twToMm(atn(fr, 'w') ?? 0), h: twToMm(atn(fr, 'h') ?? 0), jc: at(kid(ppr, 'jc'), 'val') ?? 'left', tpl: txt(p), size: sz ? (atn(sz, 'val') ?? 22) / 2 : undefined };
      continue;
    }
    const tb = p.getElementsByTagNameNS('*', 'txbxContent')[0];
    const anchor = p.getElementsByTagNameNS('*', 'anchor')[0];
    if (tb && anchor && hasPageField(tb) && !pn) {
      const posH = anchor.getElementsByTagNameNS('*', 'positionH')[0], posV = anchor.getElementsByTagNameNS('*', 'positionV')[0];
      const ext = kid(anchor, 'extent');
      const bp = p.getElementsByTagNameNS('*', 'bodyPr')[0];
      const tp = Array.from(tb.children).find((k) => k.localName === 'p');
      const sz = Array.from(tb.getElementsByTagNameNS('*', 'sz'))[0];
      pn = { side: true, x: emu(+(posH?.textContent ?? 0)), y: emu(+(posV?.textContent ?? 0)), w: emu(atn(ext, 'cx')), h: emu(atn(ext, 'cy')), jc: 'center', vert: at(bp, 'vert') ?? '', tpl: tp ? txt(tp) : '{PAGE}', size: sz ? (atn(sz, 'val') ?? 22) / 2 : undefined };
      continue;
    }
    // kiểu trình bày P.Office ghi ra: đường kẻ (pBdr dưới/trên) hoặc dải màu (shd)
    const fill = at(kid(ppr, 'shd'), 'fill');
    if (fill && /^[0-9a-f]{6}$/i.test(fill) && fill.toUpperCase() !== 'FFFFFF') { st = 'band'; setFill(fill); }
    // đường kẻ đặt tại đoạn, hoặc theo kiểu đoạn (Header, Footer có viền)
    const ln = [ppr, ...chain(c, at(kid(ppr, 'pStyle'), 'val')).reverse().map((s) => s.pPr)].map((x) => kid(kid(x, 'pBdr'), isHeader ? 'bottom' : 'top')).find(Boolean);
    if (ln && !['nil', 'none'].includes(at(ln, 'val') ?? '')) { if (st === 'plain') st = 'line'; setLine(ln); }
    const jc = jcOf(p);
    if (block) {
      const b = blockPara(p); const cl = b.clean; const row: (string | null)[] = [null, null, null];
      const set = (i: number, h: string) => { if (h) row[i] = row[i] ? row[i] + ' ' + h : h; };
      if (cl.length >= 3) { set(0, cl[0]); set(1, cl[1]); set(2, cl.slice(2).filter(Boolean).join(' ')); }
      else if (cl.length === 2) { if (jc === 'center') { set(1, cl[0]); set(2, cl[1]); } else { set(0, cl[0]); set(2, cl[1]); } }
      else set(jc === 'center' ? 1 : jc === 'right' || jc === 'end' ? 2 : 0, cl[0]);
      if (inFrame) { set(inFrame.i, inFrame.h); inFrame = undefined; }
      seq.push({ row, css: b.css, ind: b.ind, tb: b.tb });
      continue;
    }
    flushFrame();
    const clean = hfChunks(c, p, imgs);
    if (!clean.some(Boolean)) continue;
    if (clean.length >= 3) { add(0, clean[0]); add(1, clean[1]); add(2, clean.slice(2).filter(Boolean).join(' ')); }
    else if (clean.length === 2) { if (jc === 'center') { add(1, clean[0]); add(2, clean[1]); } else { add(0, clean[0]); add(2, clean[1]); } }
    else add(jc === 'center' ? 1 : jc === 'right' || jc === 'end' ? 2 : 0, clean[0]);
  }
  flushFrame();
  if (block) {
    // ô chỉ có dấu cách (giữa hai dấu tab của Word) coi như trống: không thì ô giữa chiếm chỗ, ô trái chỉ còn nửa bề ngang, dòng địa chỉ
    // xuống thành hai dòng và chân trang cao gấp đôi – thân trang mất 27 px (BC KTKT trang 44: đoạn cuối trang bị đẩy sang trang sau)
    const blankH = (h: string | null | undefined) => !h || (!/<(img|svg)|class="fld"/.test(h) && !h.replace(/<[^>]+>/g, '').replace(/&nbsp;|\u200b|\s/g, ''));
    const used = [0, 1, 2].map((i) => seq.some((x) => ('row' in x ? !blankH(x.row[i]) : x.slot === i && !blankH(x.html))));
    if (!used.some(Boolean)) used[0] = true; // chỉ có đoạn trống: các dòng trống vẫn chiếm chỗ như Word
    for (const x of seq) {
      if ('row' in x) { for (let i = 0; i < 3; i++) if (used[i]) slots[i] += hl([x.css, x.row[i] && x.row.filter(Boolean).length === 1 ? x.ind : '', i === 2 && x.row[0] ? x.tb : ''].filter(Boolean).join(';'), x.row[i] ?? ''); }
      else slots[x.slot] += hl(x.css, x.html);
    }
  }
  if (design) { if (sh.length) design.x.sh = sh; return { slots: design.slots, st: stOf(design.x), pn, x: design.x }; }
  const x0: HfDeco = { ...(slots.some(Boolean) ? deco : undefined), ...(sh.length ? { sh } : {}) };
  return { slots, st: slots.some(Boolean) ? st : 'plain', pn, ...(Object.keys(x0).length ? { x: x0 } : {}) };
}
/** Khung số trang (trang lẻ, trang chẵn) → vị trí tùy chỉnh của P.Office */
function pnPosFrom(odd: PnFrame, even: PnFrame | undefined, pw: number, ph: number): PnPos {
  const sideOf = (f: PnFrame): 'left' | 'right' | 'center' => (f.side ? (f.x + f.w / 2 < pw / 2 ? 'left' : 'right') : f.jc === 'center' ? 'center' : f.jc === 'right' || f.jc === 'end' ? 'right' : 'left');
  const s1 = sideOf(odd), s2 = even ? sideOf(even) : s1;
  const align: PnPos['align'] = s1 === 'left' && s2 === 'right' ? 'inside' : s1 === 'right' && s2 === 'left' ? 'outside' : s1;
  const r1 = (v: number) => Math.round(v * 10) / 10;
  const side = odd.side ? (s1 === 'left' ? odd.x : pw - odd.x - odd.w) : s1 === 'left' ? odd.x : s1 === 'right' ? pw - odd.x - odd.w : 0;
  const zone: PnPos['zone'] = odd.side ? 'side' : odd.y + odd.h / 2 < ph / 2 ? 'hdr' : 'ftr';
  const edge = zone === 'hdr' ? odd.y : zone === 'ftr' ? ph - odd.y - odd.h : 0;
  return { zone, align, side: r1(Math.max(0, side)), edge: r1(Math.max(0, edge)), tpl: odd.tpl || '{PAGE}', ...(odd.size ? { size: odd.size } : {}) };
}

/** Các dấu cách liền nhau nằm ở nhiều run ("những " + " " + " hacker"): trình duyệt gộp làm một, Word hiện đủ → dấu cách đứng ngay sau một
    dấu cách khác thành U+00A0 (khi lưu, U+00A0 cạnh dấu cách hoặc ở mép run ghi lại thành dấu cách thường) */
export function keepSpaces(html: string): string {
  if (!/ (?:<[^>]+>)* /.test(html)) return html;
  let sp = false, off = false; // sp: ký tự ngay trước là dấu cách thường; off: đang ở trong phần khóa (hình, trường, dấu tab)
  return html.split(/(<[^>]+>)/).map((x) => {
    if (x[0] === '<') {
      if (!/^<\/?(?:b|i|u|s|em|strong|sup|sub|a|span)\b/.test(x) || x.includes('contenteditable="false"')) { sp = false; off = !/^<(?:br|wbr|img)\b/.test(x); }
      return x;
    }
    if (!x || off) { if (x) { off = false; sp = false; } return x; }
    let out = '';
    for (const ch of x) { if (ch === ' ' && sp) { out += '&nbsp;'; sp = false; } else { out += ch; sp = ch === ' '; } }
    return out;
  }).join('');
}

/* ---------- thiết lập trang ---------- */
/** mm đến 0,01 (1.080 twip = 19,05 mm: làm tròn 0,1 mm thì vùng chữ hẹp đi 0,4 px, đủ đổi chỗ xuống dòng); lệch dưới 0,015 mm so với số tròn 0,1 thì lấy số tròn (1.418 twip = 25 mm) */
const mm2 = (x: number) => { const r = Math.round(x * 10) / 10; return Math.abs(r - x) < 0.015 ? r : Math.round(x * 100) / 100; };
const mmOf = (tw: number) => mm2(twToMm(tw));
function setupFrom(sect: Element | null, settings: Element | null): PageSetup {
  const s: PageSetup = { ...DEFAULT_SETUP_BASE, m: { ...DEFAULT_SETUP_BASE.m } };
  if (!sect) return s;
  const sz = kid(sect, 'pgSz');
  if (sz) {
    const w = twToMm(atn(sz, 'w') ?? 11906), h = twToMm(atn(sz, 'h') ?? 16838);
    const land = at(sz, 'orient') === 'landscape' || w > h;
    const [pw, ph] = land ? [h, w] : [w, h];
    const name = Object.entries(PAPERS).find(([, [a, b]]) => Math.abs(a - pw) < 1.5 && Math.abs(b - ph) < 1.5)?.[0];
    s.paper = name ?? 'Tùy chỉnh'; s.custom = [mm2(pw), mm2(ph)]; s.landscape = land;
  }
  const mar = kid(sect, 'pgMar');
  if (mar) {
    const mm = (k: string, d: number) => { const v = atn(mar, k); return v === undefined ? d : mmOf(v); };
    s.m = { t: mm('top', 20), b: mm('bottom', 20), l: mm('left', 30), r: mm('right', 15), gutter: mm('gutter', 0) };
    s.hdrDist = mm('header', 12.5); s.ftrDist = mm('footer', 12.5);
  }
  if (kid(sect, 'titlePg') && onOff(kid(sect, 'titlePg'))) s.diffFirst = true;
  const pn = kid(sect, 'pgNumType');
  if (pn) { const st = atn(pn, 'start'); if (st !== undefined) s.start = st; const f = at(pn, 'fmt'); s.numFmt = f === 'lowerRoman' ? 'i' : f === 'upperRoman' ? 'I' : f === 'lowerLetter' ? 'a' : f === 'upperLetter' ? 'A' : '1'; const ch = chapFrom(pn); if (ch) s.pnChap = ch; }
  const ln = kid(sect, 'lnNumType');
  if (ln) { const r = at(ln, 'restart'); s.lineNums = r === 'newPage' ? 'page' : r === 'newSection' ? 'section' : 'continuous'; }
  const va = at(kid(sect, 'vAlign'), 'val'); if (va) s.vAlignBody = va === 'both' ? 'justify' : (va as PageSetup['vAlignBody']);
  if (settings) { if (kid(settings, 'evenAndOddHeaders') && onOff(kid(settings, 'evenAndOddHeaders'))) s.diffOddEven = true; if (kid(settings, 'mirrorMargins') && onOff(kid(settings, 'mirrorMargins'))) s.multi = 'mirror'; if (kid(settings, 'gutterAtTop') && onOff(kid(settings, 'gutterAtTop'))) s.gutterPos = 'top'; if (kid(settings, 'autoHyphenation') && onOff(kid(settings, 'autoHyphenation'))) s.hyphen = true; }
  return s;
}

/* ---------- chú thích, nhận xét ---------- */
/** Tùy chọn chú thích cuối trang: w:footnotePr ở settings.xml (mặc định) và ở từng w:sectPr; cỡ chữ của kiểu Footnote Text */
function fnOptsOf(c: Ctx, settings: Element | null | undefined, body: Element | null | undefined): FnOpts {
  const rs = (v?: string | null) => (v === 'eachPage' ? 'page' as const : v === 'eachSect' ? 'sect' as const : v === 'continuous' ? 'cont' as const : undefined);
  const pr = (host: Element | null | undefined) => {
    const f = host ? Array.from(host.children).find((e) => e.localName === 'footnotePr') : undefined;
    return { fmt: at(kid(f ?? null, 'numFmt'), 'val') ?? undefined, restart: rs(at(kid(f ?? null, 'numRestart'), 'val')) };
  };
  const d = pr(settings);
  let half = 0;
  for (const st of chain(c, 'FootnoteText')) { const v = atn(kid(st.rPr, 'sz'), 'val'); if (v) half = v; }
  const secs = (body ? Array.from(body.getElementsByTagNameNS('*', 'sectPr')) : []).map((sp) => pr(sp));
  return { size: half ? half / 2 : 10, fmt: d.fmt ?? 'decimal', restart: d.restart ?? 'cont', secs };
}
function loadNotes(xml: string | undefined, tag: string): Map<string, string> {
  const m = new Map<string, string>();
  if (!xml) return m;
  const d = parseXml(xml);
  for (const n of kids(d.documentElement, tag)) {
    const type = at(n, 'type'); if (type === 'separator' || type === 'continuationSeparator') continue;
    const txt = kids(n, 'p').map((p) => Array.from(p.getElementsByTagNameNS('*', 't')).map((t) => t.textContent ?? '').join('')).join('\n').replace(/^\s+/, '').replace(/[ \t]+$/, ''); // đoạn trống cuối chú thích vẫn chiếm một dòng ở chân trang (Word) → giữ dấu xuống dòng cuối
    m.set(at(n, 'id') ?? '', tag === 'footnote' ? txt : txt.trim());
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
/** own: nhận danh sách blob URL của ảnh lớn (nơi gọi gỡ khi đóng tài liệu); không có thì mọi ảnh là data URL */
/** số trang kèm số chương (w:pgNumType chapStyle, chapSep) */
const chapFrom = (pn: Element | null | undefined) => { const l = pn ? atn(pn, 'chapStyle') : undefined; return l ? { l, s: ({ period: '.', colon: ':', enDash: '\u2013', emDash: '\u2014' } as Record<string, string>)[at(pn!, 'chapSep') ?? ''] ?? '-' } : undefined; };
export async function readDocx(buf: ArrayBuffer | Uint8Array, own?: string[]): Promise<DocxFile> {
  await Promise.all([symFontsReady(), officeFontsReady()]);
  const zip = await readZip(buf);
  const srcs = new Map<string, Promise<string>>();
  const imgSrc: Ctx['imgSrc'] = (p, mime, f) => { let u = srcs.get(p); if (!u) srcs.set(p, (u = zipBytes(f).then((x) => mediaSrc(mime, x, own)))); return u; };
  const text = async (p: string) => { const f = zip.file(p); return f ? await f.async('string') : undefined; };
  const pkgRels = readRels(await text('_rels/.rels'));
  const docPart = (pkgRels.find((r) => r.type === REL_DOC)?.target ?? 'word/document.xml').replace(/^\//, '');
  if (!zip.file(docPart)) throw new Error('Tệp không có phần văn bản (word/document.xml)');
  const partDir = dirOf(docPart);
  const rels = readRels(await text(relsPath(docPart)));
  const findPart = (type: string) => { const r = rels.find((x) => x.type === REL(type)); return r ? joinPath(docPart, r.target) : undefined; };
  // Word bản địa hóa đặt mã kiểu dựng sẵn khác (tiếng Việt: Normal = "Binhthng", heading 1 = "u1") – Word nhận theo tên gốc:
  // đổi mã của tệp sang mã chuẩn trong mọi phần XML trước khi đọc
  { const sp = findPart('styles'); const sx = sp ? await text(sp) : undefined; const alias = sx ? styleAliases(stylesOfXml(sx)) : new Map<string, string>();
    if (alias.size) for (const p of Object.keys(zip.files)) { const f = zip.file(p); if (f && /\.xml$/i.test(p) && !p.includes('_rels/')) zip.file(p, canonStyleRefs(await f.async('string'), alias)); } }
  const docXml = (await text(docPart))!;
  const c: Ctx = {
    zip, rels, partDir, styles: new Map(), defRPr: null, defPPr: null, theme: { major: 'Calibri Light', minor: 'Calibri' }, nums: new Map(),
    footnotes: new Map(), endnotes: new Map(), fnOrder: [], comments: new Map(), openCmts: new Set(), cmtQuote: new Map(), authors: new Map(), objs: {}, objN: 0, unsupported: new Map(),
    numFmts: new Map(), images: new Map(), imgSrc, charts: new Map(), normal: { font: 'Calibri', size: 11, before: 0, after: 8, lh: 1.08 }, fnCounter: 0, styleNums: new Map(), secEls: [],
  };
  // theme fonts
  const themeXml = await text(findPart('theme') ?? '');
  c.dc = { theme: loadTheme(themeXml ? parseXml(themeXml) : null), scale: 1 / 9525, img: (rid) => c.images.get(rid) };
  if (themeXml) {
    // phông chủ đề như Word: settings w:themeFontLang (vd. vi-VN) chọn phông theo chữ viết của ngôn ngữ đó trong chủ đề
    // (<a:font script="Viet" typeface="Times New Roman"/>) thay cho phông Latin (Cambria/Calibri) – Word hiện "Times New Roman (Thân bài)"
    const st0 = await text(findPart('settings') ?? '');
    const tfl = st0 ? at(parseXml(st0).getElementsByTagNameNS('*', 'themeFontLang')[0], 'val') : undefined;
    const SCRIPT: Record<string, string> = { vi: 'Viet', th: 'Thai', ar: 'Arab', he: 'Hebr', hi: 'Deva', km: 'Khmr', lo: 'Laoo', ka: 'Geor', bn: 'Beng', ta: 'Taml', te: 'Telu', gu: 'Gujr', kn: 'Knda', ml: 'Mlym', pa: 'Guru', or: 'Orya', si: 'Sinh', mn: 'Mong', ug: 'Uigh', bo: 'Tibt', dv: 'Thaa', syr: 'Syrc', am: 'Ethi', chr: 'Cher', iu: 'Cans', ii: 'Yiii' };
    const scr = tfl ? SCRIPT[tfl.toLowerCase().split('-')[0]] : undefined;
    const td = parseXml(themeXml); const major = td.getElementsByTagNameNS('*', 'majorFont')[0]; const minor = td.getElementsByTagNameNS('*', 'minorFont')[0];
    const lat = (e?: Element) => { if (!e) return undefined; const sf = scr ? kids(e, 'font').find((f) => at(f, 'script') === scr) : undefined; const tf = at(sf, 'typeface'); return tf || at(kid(e, 'latin'), 'typeface') || undefined; };
    c.theme = { major: lat(major) ?? c.theme.major, minor: lat(minor) ?? c.theme.minor };
  }
  loadStyles(await text(findPart('styles') ?? ''), c);
  loadNumbering(await text(findPart('numbering') ?? ''), c);
  { // ảnh làm dấu đầu dòng
    const np = findPart('numbering'), nx = np ? await text(np) : undefined, i = np ? np.lastIndexOf('/') + 1 : 0;
    if (np && nx && /<w:numPicBullet\b/.test(nx)) {
      const rx = await text(np.slice(0, i) + '_rels/' + np.slice(i) + '.rels'), to = new Map(rx ? Array.from(parseXml(rx).getElementsByTagNameNS('*', 'Relationship')).map((r) => [r.getAttribute('Id') ?? '', r.getAttribute('Target') ?? '']) : []);
      for (const b of kids(parseXml(nx).documentElement, 'numPicBullet')) {
        const im = b.getElementsByTagNameNS('*', 'imagedata')[0] ?? b.getElementsByTagNameNS('*', 'blip')[0], t = to.get((im && (at(im, 'id') ?? at(im, 'embed'))) ?? ''), p = t && joinPath(np, t), f = p ? zip.file(p) : null, mime = p ? MIME[p.slice(p.lastIndexOf('.') + 1).toLowerCase()] : undefined;
        if (p && f && mime && /png|jpe?g|gif|svg|bmp|webp/.test(mime)) (c.buPics ??= new Map()).set(at(b, 'numPicBulletId') ?? '', await c.imgSrc(p, mime, f));
      }
    }
  }
  c.footnotes = loadNotes(await text(findPart('footnotes') ?? ''), 'footnote');
  c.endnotes = loadNotes(await text(findPart('endnotes') ?? ''), 'endnote');
  const cmExt = rels.find((x) => x.type.endsWith('/commentsExtended'));
  c.comments = loadComments(await text(findPart('comments') ?? ''), cmExt ? await text(joinPath(docPart, cmExt.target)) : undefined);
  const settingsXml = await text(findPart('settings') ?? '');
  const settings = settingsXml ? parseXml(settingsXml).documentElement : null;
  { const cm = settings ? Array.from(settings.getElementsByTagNameNS('*', 'compatSetting')).find((e) => at(e, 'name') === 'compatibilityMode') : undefined; c.compat = cm ? parseInt(at(cm, 'val') ?? '0', 10) || 0 : 0; c.fe = !!settings?.getElementsByTagNameNS('*', 'useFELayout').length;
    const sp = settings?.getElementsByTagNameNS('*', 'splitPgBreakAndParaMark')[0]; c.splitPg = c.compat < 15 && !!sp && onOff(sp) !== false; }
  { const dt = settings ? Array.from(settings.getElementsByTagNameNS('*', 'defaultTabStop'))[0] : undefined; const v = dt ? atn(dt, 'val') : undefined; if (v) c.defTab = v; }
  for (const [name, put] of [['POfficeTocSkip', (v: unknown[]) => { c.tocSkips = v; }], ['POfficeTofEdit', (v: unknown[]) => { c.tofEdits = v; }]] as const) { const dv = settings ? Array.from(settings.getElementsByTagNameNS('*', 'docVar')).find((e) => at(e, 'name') === name) : undefined; try { const v = dv ? JSON.parse(at(dv, 'val') ?? '') : null; if (Array.isArray(v)) put(v); } catch { /* hỏng thì bỏ qua */ } }
  // ảnh → data URL
  await eachPar(rels, async (r) => {
    if (r.type === CHART_REL) { const cf = zip.file(joinPath(docPart, r.target)); if (cf) c.charts.set(r.id, await cf.async('string')); return; }
    if ((r.type !== REL('image') && r.type !== M3_REL) || r.mode === 'External') return;
    const p = joinPath(docPart, r.target);
    const f = zip.file(p); if (!f) return;
    const ext = p.slice(p.lastIndexOf('.') + 1).toLowerCase();
    const mime = MIME[ext];
    if (mime && ext === 'emf') { const url = emfDataUrl(await f.async('uint8array')); if (url) c.images.set(r.id, url); return; } // hình vẽ EMF (Visio…) → SVG
    if (!mime || ext === 'emf' || ext === 'wmf' || ext === 'tif' || ext === 'tiff') return;
    c.images.set(r.id, await c.imgSrc(p, mime, f));
  });
  for (const [id, v] of await smartParts(docPart, rels, text)) {
    const imgs = new Map<string, string>(); for (const r of readRels(await text(relsPath(v.part)))) { const p = joinPath(v.part, r.target), mime = MIME[p.slice(p.lastIndexOf('.') + 1).toLowerCase()], f = r.type === REL('image') && r.mode !== 'External' ? zip.file(p) : null; if (f && mime && !/emf|wmf|tif/.test(p.slice(-4))) imgs.set(r.id, await c.imgSrc(p, mime, f)); }
    (c.smart ??= new Map()).set(id, { ...v, imgs });
  }
  // mặc định tài liệu (Normal)
  const base: RunCss = {}; applyRPr(c.defRPr, base, c); for (const s of chain(c, defaultParaStyle(c))) applyRPr(s.rPr, base, c);
  const np: ParaInfo = { css: {}, tag: 'p', cls: [], attrs: {}, ilvl: 0 }; applyPPr(c.defPPr, np); for (const s of chain(c, defaultParaStyle(c))) applyPPr(s.pPr, np);
  const lh = np.css['line-height'];
  // Word: không ghi giãn dòng = dòng đơn (1 × chiều cao tự nhiên của phông)
  // thụt dòng đầu, căn lề của Normal cũng là mặc định tài liệu (đoạn Normal không ghi riêng vẫn thụt/căn như Word)
  c.normal = { font: base['font-family'] ?? 'Times New Roman', size: parseFloat(base['font-size'] ?? '10'), before: parseFloat(np.css['margin-top'] ?? '0'), after: parseFloat(np.css['margin-bottom'] ?? '0'), lh: lhWord(lh) ?? 1,
    ti: Math.max(0, parseFloat(np.css['text-indent'] ?? '0') || 0), align: np.css['text-align'] ?? 'left', kern: kernOn(base) };

  await breathe();
  const doc = parseXml(docXml);
  const pageColor = readBackground(doc.documentElement, settings);
  await breathe();
  const body = kid(doc.documentElement, 'body');
  tocHeadSplit(doc);
  if (/<w:document[\s>]/.test(docXml)) { const ox = (c.ox = new Map<Element, number>()); for (const t of ['p', 'tbl', 'tr', 'tc']) Array.from(doc.getElementsByTagNameNS(W_NS, t)).forEach((e, i) => ox.set(e, i)); }
  const cov = takeCover(body, (id) => rels.some((r) => r.id === id && /(^|\/)(header|footer)_cover\.xml$/.test(r.target)));
  let cover: string | undefined;
  if (cov) { const cb = new Builder(c); convertBlocks(c, cov.blocks, cb); cover = coverFromHtml(cb.html() || '<p><br></p>', c.normal.align || 'left'); }
  const b = new Builder(c);
  { const all = Array.from(body?.children ?? []); let i = 0; while ((i = convertBlocks(c, all, b, i, performance.now() + 400)) < all.length) await breathe(); }
  const sect = kid(body, 'sectPr');
  const lastCols = sect ? wrapCols(b, sect) : '';
  // thiết lập trang hiển thị: theo section đầu tiên; sectPr cuối giữ nguyên để ghi lại
  const firstSect = (body ? Array.from(body.getElementsByTagNameNS('*', 'sectPr')) : []).find((e) => e.parentElement?.localName === 'pPr') ?? sect;
  const setup = setupFrom(firstSect, settings);
  // khổ giấy, hướng, lề: thiết lập chung = section cuối (sectPr của thân tài liệu, như Word ghi); các section trước giữ
  // khổ riêng trên dấu ngắt (data-pg) – trang ngang xen trang dọc
  if (sect && firstSect !== sect) Object.assign(setup, geoOf(setupFrom(sect, settings)));
  if (cov) setup.coverVAlign = setupFrom(cov.sect, settings).vAlignBody ?? 'top';
  // đầu/chân trang theo từng section. Word: section thiếu tham chiếu loại nào thì dùng của section trước;
  // ô có nội dung trùng section trước được coi là "Liên kết với trước".
  const sects: (Element | null)[] = [...c.secEls, sect];
  const titlePgOf = (sp: Element | null) => !!(kid(sp, 'titlePg') && onOff(kid(sp, 'titlePg')));
  setup.diffFirst = titlePgOf(sect);
  type PartRd = { slots: Slots; st: HF['hs']; pn?: PnFrame; x?: HfDeco };
  const EMPTY: PartRd = { slots: ['', '', ''], st: 'plain' };
  const partCache = new Map<string, PartRd>();
  const hfPage: HfPage = (() => { const [w, h] = pageSize(setup), K = 96 / 25.4, m = setup.m; return { w: w * K, h: h * K, ml: m.l * K, mr: m.r * K, mt: m.t * K, mb: m.b * K, hd: setup.hdrDist * K }; })();
  let watermark: Watermark | null = null; // hình mờ nằm trong đầu trang, tách khỏi nội dung đầu trang
  const relTo = new Map(rels.map((r) => [r.id, r.target] as const).reverse()); // tài liệu trộn thư có hàng nghìn section: tra theo bảng
  const readRef = async (ref: Element, isHeader: boolean): Promise<PartRd> => {
    const target = relTo.get(at(ref, 'id') ?? '');
    if (!target) return EMPTY;
    const key = target + (isHeader ? '#h' : '#f');
    const partPath = joinPath(docPart, target);
    if (!partCache.has(key)) {
      let x = await text(partPath);
      if (isHeader && x) { const im = await imgsOfPart(zip, partPath); const w = readWatermark(x, (id) => im.get(id)); if (w) { watermark ??= w; x = stripWatermark(x); } }
      partCache.set(key, hfRead(c, x, isHeader, await hfImages(c, partPath), hfPage));
    }
    return partCache.get(key)!;
  };
  const TYPES = ['default', 'first', 'even'] as const;
  let prevRd: Record<(typeof TYPES)[number], { hdr: PartRd; ftr: PartRd }> = { default: { hdr: EMPTY, ftr: EMPTY }, first: { hdr: EMPTY, ftr: EMPTY }, even: { hdr: EMPTY, ftr: EMPTY } };
  const effs: HFAll[] = [];
  const secData: SecData[] = [];
  const firstRd: Record<(typeof TYPES)[number], { hdr: PartRd; ftr: PartRd }>[] = [];
  const fmtOf = (f?: string): PageSetup['numFmt'] => f === 'lowerRoman' ? 'i' : f === 'upperRoman' ? 'I' : f === 'lowerLetter' ? 'a' : f === 'upperLetter' ? 'A' : '1';
  await breathe();
  let turn = performance.now();
  for (let i = 0; i < sects.length; i++) {
    if (performance.now() - turn > 60) { await breathe(); turn = performance.now(); }
    const sp = sects[i];
    const cur = { ...prevRd };
    for (const T of TYPES) {
      const hr = kids(sp, 'headerReference').find((h) => (at(h, 'type') ?? 'default') === T);
      const fr = kids(sp, 'footerReference').find((h) => (at(h, 'type') ?? 'default') === T);
      cur[T] = { hdr: hr ? await readRef(hr, true) : prevRd[T].hdr, ftr: fr ? await readRef(fr, false) : prevRd[T].ftr };
    }
    prevRd = cur;
    firstRd.push(cur);
    const toHF = (T: (typeof TYPES)[number]): HF => ({ hdr: [...cur[T].hdr.slots] as Slots, ftr: [...cur[T].ftr.slots] as Slots, hs: cur[T].hdr.st, fs: cur[T].ftr.st, ...(cur[T].hdr.x ? { hx: cur[T].hdr.x } : {}), ...(cur[T].ftr.x ? { fx: cur[T].ftr.x } : {}) });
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
        const xKey = part === 'hdr' ? 'hx' : 'fx'; // cùng chữ nhưng khác đường kẻ, dải màu, hình vẽ thì là phần riêng
        if (link[part].every(Boolean) && VARIANTS.some((v) => eff[v][stKey] !== pv[v][stKey] || JSON.stringify(eff[v][xKey]) !== JSON.stringify(pv[v][xKey]))) link[part] = [false, false, false];
      }
    }
    const pnEl = kid(sp, 'pgNumType');
    const st = atn(pnEl, 'start');
    secData.push({ hf: eff, link, pn: { restart: st !== undefined, start: st ?? 1, fmt: fmtOf(at(pnEl, 'fmt')), ...(chapFrom(pnEl) ? { chap: chapFrom(pnEl) } : {}) }, first });
  }
  const nS = secData.length;
  // số trang vị trí tùy chỉnh (khung trong đầu trang của section đầu có khung)
  {
    const [pw, ph] = pageSize(setup);
    const frames = firstRd.find((r) => r.default.hdr.pn);
    if (frames?.default.hdr.pn) setup.pnPos = pnPosFrom(frames.default.hdr.pn, setup.diffOddEven ? frames.even.hdr.pn : undefined, pw, ph);
  }
  if (lastCols) setup.rawCols = true;
  if (nS > 1) { setup.hfLink = secData[nS - 1].link; setup.pnLast = secData[nS - 1].pn; }
  const hf: HFAll = effs[nS - 1];
  // chữ ký lúc mở: không đổi thì khi lưu giữ nguyên sectPr gốc (tham chiếu tới phần đầu/chân trang gốc, kể cả ảnh, bảng)
  const secs = buildSecs(secData.slice(0, nS - 1), hf, setup);
  const types = hfTypes(secs, setup);
  const sigs = secs.map((_d, i) => secSig(secs, i, types, !!cov, setup.pnPos));
  let html0 = b.html() || '<p><br></p>';
  // tệp kết thúc bằng dấu ngắt trang: Word có một dòng trống ở trang sau để đặt con trỏ và gõ tiếp
  const tail = html0.slice(-4000).replace(/(?:<p class="hid"[^>]*>(?:(?!<\/p>).)*<\/p>)+$/, '');
  if (/<div class="brk" data-brk="page"[^>]*>(?:(?!<\/div>).)*<\/div>$/.test(tail)) html0 += '<p><br></p>';
  const lastGeo = geoKeyOf(setup);
  html0 = html0.replace(/ data-si="(\d+)"/g, (_m, i) => {
    const k = +i; const d = secData[k];
    const g = c.secEls[k] ? geoOf(setupFrom(c.secEls[k], settings)) : null;
    const pg = g && geoKeyOf(g) !== lastGeo ? ` data-pg="${escHtml(JSON.stringify(g))}" data-pg0="${escHtml(geoKeyOf(g))}"` : '';
    return (d ? ` data-hf="${escHtml(JSON.stringify(d))}" data-hf0="${escHtml(sigs[k])}"` : '') + pg;
  });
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
  // nguồn trích dẫn (customXml/itemN.xml chứa b:Sources như Word)
  let bib: { style: BibStyle; sources: BibSource[] } | null = null; let bibPart: string | undefined;
  for (const pth of Object.keys(zip.files).filter((x) => /^customXml\/item\d+\.xml$/i.test(x)).sort()) {
    const x = await text(pth); if (!x || !x.includes('bibliography')) continue;
    const r = readSources(x); if (r) { bib = r; bibPart = pth; break; }
  }
  return {
    ...(bib ? { sources: bib.sources, bibStyle: bib.style, bibPart } : {}),
    fnOpts: c.fnOrder.length ? fnOptsOf(c, settings, body) : undefined,
    ...((p) => ({ protect: p.mode, protectOrig: p.xml }))(readProtect(settingsXml)), html, setup, hf, comments, footnotes: c.fnOrder, numFmts: Array.from(c.numFmts.values()), track, title, headNum: c.headNum ?? null, compat: c.compat ?? 0, wcOff: chain(c, defaultParaStyle(c)).reduce((v, s) => { const wc = kid(s.pPr, 'widowControl'); return wc ? onOff(wc) === false : v; }, false), fe: !!c.fe, defTab: c.defTab ?? 720, styles: [...builtinStylesOf(c), ...userStylesOf(c, html)],
    fileStyles: Object.fromEntries(Array.from(c.styles.values(), (s) => [s.id, s.name ?? s.id])),
    keep: bytes, src: c.ox ? { bytes, html, headNum: c.headNum ?? null, headNumId: c.headNumId } : undefined, objs: c.objs, hfOrig: JSON.parse(JSON.stringify(hf)), hfRefs, hfSig0: sigs[nS - 1], lastSect: sect ? ser(sect) : undefined, setupOrig: JSON.parse(JSON.stringify(setup)), fnOrig: [...c.fnOrder], cmtOrig: JSON.parse(JSON.stringify(comments)),
    unsupported, defaults: { ...c.normal, ...(c.hfOwn && !c.hfForeign ? { hfSize: chain(c, 'Header').map((s) => atn(kid(s.rPr, 'sz'), 'val')).filter(Boolean).map((v) => v! / 2).pop() } : {}) }, hasCover: !!cov, ...(cov ? { cover, coverBorder: readPgBorders(kid(cov.sect, 'pgBorders')) } : {}),
    watermark: watermark as Watermark | null, wmOrig: watermark as Watermark | null, pageColor,
    ...(themeXml ? { accents: accentsOf(c.dc!.theme.colors), accentsOrig: accentsOf(c.dc!.theme.colors) } : {}),
    pageBorder, pageBorderOrig: pageBorder ? JSON.parse(JSON.stringify(pageBorder)) : null,
  };
}
const REL_DOC = REL('officeDocument');
