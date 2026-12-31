/* =====================================================================
   Bộ đọc PPTX → mô hình P.Office Slide (960×540). Thành phần chưa hỗ trợ
   (bảng, biểu đồ, SmartArt, nhóm hình, đối tượng nhúng…) hiển thị ô giữ chỗ
   và giữ nguyên XML khi lưu lại.
   ===================================================================== */
import { officeFontsReady } from '../../shell/compat-fonts';
import { smartGroup, smartParts, smartRid, type SmartPart } from '../ooxml/smart-view';
import JSZip from 'jszip';
import { mediaSrc, readZip, zipBytes } from '../../shell/blobs';
import { MIME, REL, at, atn, joinPath, kid, kids, parseXml, readRels, relsPath, ser } from '../writer/docx-common';
import type { Rel } from '../writer/docx-common';
import { newTransition, uid, type Anim, type AnimClass, type CellFmt, type Comment, type HF, type Layout, type LayoutKind, type Master, type Ph, type Rich, type Shape, type SlideSize, type SlideT, type Transition } from './model';
import { resolveGlue } from './connect';
import { loadTheme as loadDmlTheme, accentsOf, colorIn, fillElIn, fillOfEl, fillOfRef, fillColor, fillCss, lineOfEl, lineOfRef, shadowOf, shadowOfRef, adjOf, custPath, isKnownPrst, type DCtx, type Theme as DTheme } from './dml';
import { paraPrint, runPrint, readRich, plainOf, richPrint, type RichOpts } from './rich';
import { BAR_NAME, LOGO_NAME } from './pptx-master';
import { tablePrint } from './table-xml';
import { templateRich } from './template';
import { readChart } from '../ooxml/chart-xml';
import { MEDIA_MIME, REL_AUDIO, REL_MEDIA, REL_VIDEO, P14_MEDIA_URI, mediaPartPrint, mediaTimingSig, newMedia, readMediaTiming, readP14 } from './media';

export const CANVAS_W = 960, CANVAS_H = 540;
export interface PptxFile {
  slides: SlideT[]; master: Master; layouts: Layout[]; hf: HF;
  size: { cx: number; cy: number }; // EMU gốc
  scale: number; offX: number; offY: number; // EMU → px canvas
  keep: Uint8Array; objs: Record<string, string>; unsupported: string[]; title?: string; canvas: SlideSize;
  layoutParts: Record<string, string>; // id bố cục → đường dẫn phần
  masterPart: string; shows?: { name: string; ids: string[] }[];
}

type Theme = DTheme;
type TxStyles = { title: Element | null; body: Element | null; other: Element | null; def: Element | null };
type PhEl = { type: string; idx: string; sp: Element };
type Box = { x: number; y: number; w: number; h: number };
type PhDef = { type: string; idx: string; x: number; y: number; w: number; h: number; size?: number; align?: 'left' | 'center' | 'right'; color?: string };
type Ctx = {
  zip: JSZip; theme: Theme; scale: number; offX: number; offY: number;
  objs: Record<string, string>; unsupported: Map<string, number>; images: Map<string, Map<string, string>>; // part → (rId → dataURL)
  /** video/âm thanh: part → (rId → tệp) */
  mediaFiles: Map<string, Map<string, { src: string; mime: string; file: string }>>;
  shapeIds: Map<string, string>; // slide part → map spid → shape id
  charts: Map<string, Map<string, string>>; // part → (rId → XML biểu đồ)
  smart?: Map<string, Map<string, SmartPart>>; // part → (rId dữ liệu SmartArt → bản vẽ)
  /** DrawingML: chủ đề đủ (kiểu tô/đường), bản đồ màu; kiểu chữ master; chỗ giữ chỗ của master; 1 pt = ptPx px */
  d: DCtx; ts: TxStyles; masterPhs: PhEl[]; ptPx: number;
  /** quan hệ của phần đang đọc – để chữ có liên kết biết đích */
  links?: { part: string; rels: Rel[] };
};

const unsup = (c: Ctx, k: string) => c.unsupported.set(k, (c.unsupported.get(k) ?? 0) + 1);
const px = (c: Ctx, emu: number) => emu * c.scale;

/* ---------- chủ đề ---------- */
const loadTheme = (xml: string | undefined): Theme => loadDmlTheme(xml ? parseXml(xml) : null);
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

/** khung đường nối: không làm tròn theo px, đường nằm ngang hoặc thẳng đứng có một cạnh bằng 0 */
const lineBox = (c: Ctx, g: Box) => { const f = (v: number) => Math.round(v * 100) / 100; return { x: f(px(c, g.x) + c.offX), y: f(px(c, g.y) + c.offY), w: f(px(c, g.w)), h: f(px(c, g.h)) }; };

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

/* ---------- chữ nhiều định dạng và hình đọc đủ (DrawingML) ---------- */
const phEls = (tree: Element | null): PhEl[] => kids(tree, 'sp').flatMap((sp) => { const ph = sp.getElementsByTagNameNS('*', 'ph')[0]; return ph ? [{ type: at(ph, 'type') ?? 'body', idx: at(ph, 'idx') ?? '', sp }] : []; });
/** chỗ giữ chỗ tương ứng ở bố cục: theo idx trước, rồi theo loại (như PowerPoint) */
function matchPh(list: PhEl[], type: string, idx: string): PhEl | undefined {
  if (idx) { const m = list.find((p) => p.idx === idx); if (m) return m; }
  const t = type === 'obj' ? 'body' : type;
  return list.find((p) => p.type === t) ?? (t === 'ctrTitle' ? list.find((p) => p.type === 'title') : t === 'title' ? list.find((p) => p.type === 'ctrTitle') : t === 'subTitle' ? list.find((p) => p.type === 'body') : undefined);
}
/** đích của a:hlinkClick: URL, next/prev/first/last hoặc part:<phần slide> */
function hrefOf(hl: Element, part: string, rels: Rel[]): string | undefined {
  const action = at(hl, 'action') ?? ''; const rid = at(hl, 'id');
  const jump = /jump=(\w+)/.exec(action)?.[1];
  if (jump) return ({ nextslide: 'next', previousslide: 'prev', firstslide: 'first', lastslide: 'last' } as Record<string, string>)[jump];
  const r = rid ? rels.find((x) => x.id === rid) : undefined; if (!r) return undefined;
  if (action.includes('hlinksldjump')) return 'part:' + joinPath(part, r.target);
  return r.type === REL('hyperlink') ? r.target : undefined;
}
const dctx = (c: Ctx, part: string): DCtx => ({ ...c.d, img: (rid) => c.images.get(part)?.get(rid), ...(c.links?.part === part ? { link: (h: Element) => hrefOf(h, part, c.links!.rels) } : {}) });
const lstOf = (sp?: Element | null) => kid(kid(sp ?? null, 'txBody'), 'lstStyle');
const bpOf = (sp?: Element | null) => kid(kid(sp ?? null, 'txBody'), 'bodyPr');
/** chuỗi kế thừa của chỗ giữ chỗ: kiểu chữ master (tiêu đề/nội dung/khác) → chỗ giữ chỗ master → bố cục */
function phOpts(c: Ctx, part: string, type: string, lay?: PhEl): RichOpts {
  const isT = type === 'title' || type === 'ctrTitle', isO = type === 'dt' || type === 'ftr' || type === 'sldNum';
  const m = c.masterPhs.find((p) => (isT ? p.type === 'title' : isO ? p.type === type : p.type === 'body'));
  const l = lay && lay.sp !== m?.sp ? lay : undefined;
  return { ctx: dctx(c, part), chain: [isT ? c.ts.title : isO ? c.ts.other : c.ts.body, lstOf(m?.sp), lstOf(l?.sp)], bodies: [bpOf(m?.sp), bpOf(l?.sp)], ptPx: c.ptPx };
}
/** hình thường: kiểu chữ mặc định của bản trình bày, màu/phông theo fontRef của kiểu hình */
function spOpts(c: Ctx, part: string, sp: Element): RichOpts {
  const d = dctx(c, part);
  const fr = kid(kid(sp, 'style'), 'fontRef');
  const base = fr ? { color: colorIn(fr, d), font: at(fr, 'idx') === 'major' ? c.d.theme.major : at(fr, 'idx') === 'minor' ? c.d.theme.minor : undefined } : undefined;
  return { ctx: d, chain: [c.ts.def], baseAt: 0, base, bodies: [], ptPx: c.ptPx };
}
const withLst = (o: RichOpts, txBody: Element | null): RichOpts => ({ ...o, chain: [...o.chain, kid(txBody, 'lstStyle')] });
/** chữ mẫu theo bố cục: đoạn trống cấp 1…5 mang định dạng kế thừa – dùng khi trang chưa có chữ ở chỗ giữ chỗ đó */
/** nền trang chiếu/bố cục/master → CSS */
function bgCssOf(c: Ctx, part: string, cSld: Element | null): string | undefined {
  const bg = kid(cSld, 'bg'); if (!bg) return undefined;
  const d = dctx(c, part);
  const bgPr = kid(bg, 'bgPr'); if (bgPr) return fillCss(fillOfEl(fillElIn(bgPr), d));
  const ref = kid(bg, 'bgRef'); return ref ? fillCss(fillOfRef(ref, d)) : undefined;
}
/** dấu vân tay để biết hình gốc có bị sửa không (không sửa → ghi lại nguyên XML) */
export const shapePrint = (sh: Shape) => JSON.stringify([sh.x, sh.y, sh.w, sh.h, sh.rot ?? 0, sh.fill, sh.stroke, sh.text ?? '', sh.rich ? richPrint(sh.rich) : '', !!sh.flipH, !!sh.flipV, sh.src ? sh.src.length : 0, ...stylePrint(sh)]);
/** phần kiểu của hình: tô, viền, bóng, dạng hình */
export const stylePrint = (sh: Shape): string[] => [sh.fillX?.kind === 'img' ? 'img' + sh.fillX.src.length : JSON.stringify(sh.fillX ?? null), JSON.stringify(sh.lineX ?? null), sh.shadow ?? '', (sh.path ? 'custom' : sh.prst ?? '') + '|' + (sh.adj ?? []).map((v) => Math.round(v)).join(','), sh.rich?.anchor ?? ''];
/** hình (sp), đường nối (cxnSp), ảnh (pic), nhóm (grpSp) → Shape; toBox: khung EMU → px (tuyệt đối hoặc trong nhóm) */
/** p:pic có a:videoFile / a:audioFile: tệp từ p14:media r:embed (nằm trong gói) hoặc r:link; cắt, mờ dần trong p14:media */
function mediaOfPic(c: Ctx, part: string, n: Element): Pick<Shape, 'media' | 'lost'> | undefined {
  const nvPr = kid(kid(n, 'nvPicPr'), 'nvPr'); if (!nvPr) return undefined;
  const vf = kid(nvPr, 'videoFile'), af = kid(nvPr, 'audioFile'); const fe = vf ?? af; if (!fe) return undefined;
  const ext = Array.from(nvPr.getElementsByTagNameNS('*', 'ext')).find((e) => e.getAttribute('uri') === P14_MEDIA_URI);
  const p14 = ext ? Array.from(ext.children).find((e) => e.localName === 'media') : undefined;
  const files = c.mediaFiles.get(part);
  const rid = (e: Element | undefined, a: string) => (e ? e.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', a) ?? e.getAttribute('r:' + a) ?? '' : '');
  const f = files?.get(rid(p14, 'embed')) ?? files?.get(rid(fe, 'link'));
  if (!f) {
    const target = c.links?.part === part ? c.links.rels.find((r) => r.id === rid(fe, 'link'))?.target : undefined;
    let file = (target ?? '').replace(/^.*[\\/]/, ''); try { file = decodeURIComponent(file); } catch { /* giữ nguyên tên */ }
    unsup(c, `${vf ? 'Video' : 'Âm thanh'} không có trong tệp${file ? ` (${file})` : ''}`);
    return { lost: { type: vf ? 'video' as const : 'audio' as const, file } };
  }
  return { media: { ...newMedia(vf ? 'video' : 'audio', f.src, f.mime, f.file), ...readP14(p14), start: 'click' } };
}
/** khóa XML gốc: khác nhau giữa các lần đọc để lần lưu sau không lấy nhầm */
let keySeed = 0;
const newKey = (c: Ctx) => { void c; return 'k' + ++keySeed; };
function readGeom(c: Ctx, part: string, n: Element, toBox: (g: Box) => Box, deco = false): Shape | null {
  const sh = readGeomInner(c, part, n, toBox, deco); if (!sh || deco) return sh;
  // số hiệu hình và hai đầu bám của đường nối (đổi thành mã hình sau khi đọc hết trang)
  const sp = at(n.getElementsByTagNameNS('*', 'cNvPr')[0], 'id'); if (sp) sh.sp = sp;
  if (sh.kind === 'line') {
    const cp = kid(kid(n, 'nvCxnSpPr'), 'cNvCxnSpPr'); const g = (k: string) => { const e = kid(cp, k); return e ? { id: '#' + (at(e, 'id') ?? ''), idx: atn(e, 'idx') ?? 0 } : undefined; };
    const st = g('stCxn'), end = g('endCxn'); if (st || end) sh.cx = { ...(st ? { st } : {}), ...(end ? { end } : {}) };
  }
  return sh;
}
function readGeomInner(c: Ctx, part: string, n: Element, toBox: (g: Box) => Box, deco: boolean): Shape | null {
  const ln = n.localName;
  const d = dctx(c, part);
  const cNvPr = n.getElementsByTagNameNS('*', 'cNvPr')[0]; const name = at(cNvPr, 'name') ?? '';
  const flips = (xf: Element | null) => ({ ...(at(xf, 'flipH') === '1' ? { flipH: true } : {}), ...(at(xf, 'flipV') === '1' ? { flipV: true } : {}) });
  if (ln === 'grpSp') {
    const gp = kid(n, 'grpSpPr'); const xf = kid(gp, 'xfrm'); const g = xfrmOf(gp); if (!g || !xf) return null;
    const box = toBox(g);
    const chOff = kid(xf, 'chOff'), chExt = kid(xf, 'chExt');
    const cx0 = atn(chOff, 'x') ?? g.x, cy0 = atn(chOff, 'y') ?? g.y, cw = atn(chExt, 'cx') || g.w || 1, chh = atn(chExt, 'cy') || g.h || 1;
    const kx = box.w / cw, ky = box.h / chh;
    const kidBox = (k: Box): Box => ({ x: (k.x - cx0) * kx, y: (k.y - cy0) * ky, w: Math.max(0.5, k.w * kx), h: Math.max(0.5, k.h * ky) });
    const kidsArr = Array.from(n.children).flatMap((k) => { const sh = ['sp', 'cxnSp', 'pic', 'grpSp'].includes(k.localName) ? readGeom(c, part, k, kidBox, deco) : null;
      // giữ XML gốc của từng hình con: bỏ nhóm rồi lưu vẫn đủ định dạng (vị trí luôn ghi lại vì hệ tọa độ đổi)
      if (sh && !deco) { const key = newKey(c); c.objs[key] = ser(k); sh.kobj = key; sh.kpart = part; const o = JSON.parse(shapePrint(sh)); o[0] = o[1] = o[2] = o[3] = null; sh.orig = JSON.stringify(o); }
      return sh ? [sh] : []; });
    return { id: uid(), kind: 'keep', ...box, rot: g.rot, fill: 'transparent', stroke: 'transparent', label: '', name, ...(at(cNvPr, 'descr') ? { alt: at(cNvPr, 'descr') } : {}), kids: kidsArr, ...flips(xf), ...(deco ? { deco } : {}) };
  }
  const spPr = kid(n, 'spPr'); const g = xfrmOf(spPr); if (!g) return null;
  const box = toBox(g);
  const xf = kid(spPr, 'xfrm');
  const style = kid(n, 'style');
  const lnRefL = lineOfRef(kid(style, 'lnRef'), d);
  const lineX = kid(spPr, 'ln') ? lineOfEl(kid(spPr, 'ln'), d, undefined, lnRefL ?? undefined) : lnRefL;
  const eff = kid(spPr, 'effectLst');
  const shadow = eff ? shadowOf(eff, d) : shadowOfRef(kid(style, 'effectRef'), d);
  const pg = kid(spPr, 'prstGeom'), cg = kid(spPr, 'custGeom');
  const prst = at(pg, 'prst') ?? (cg ? 'custom' : 'rect');
  if (ln === 'pic') {
    const blip = n.getElementsByTagNameNS('*', 'blip')[0];
    const rid = blip ? at(blip, 'embed') : undefined;
    const src = rid ? c.images.get(part)?.get(rid) : undefined;
    if (!src) return null;
    const sr = kid(kid(n, 'blipFill'), 'srcRect');
    const crop = sr ? (['l', 't', 'r', 'b'].map((k) => (atn(sr, k) ?? 0) / 100000) as [number, number, number, number]) : undefined;
    const media = mediaOfPic(c, part, n);
    return { id: uid(), kind: 'image', ...box, rot: g.rot, fill: 'transparent', stroke: lineX ? lineX.c : 'transparent', src, name, prst, lineX: lineX ?? null, ...(media ?? {}), ...(crop && crop.some((v) => v) ? { crop } : {}), ...(shadow ? { shadow } : {}), ...flips(xf), ...(deco ? { deco } : {}) };
  }
  const fe = fillElIn(spPr);
  const fillX = ln === 'cxnSp' ? { kind: 'none' as const } : fe ? fillOfEl(fe, d) : fillOfRef(kid(style, 'fillRef'), d);
  const txBody = kid(n, 'txBody');
  const rich = txBody ? readRich(txBody, withLst(spOpts(c, part, n), txBody)) : undefined;
  const isTxBox = at(kid(kid(n, 'nvSpPr'), 'cNvSpPr'), 'txBox') === '1';
  const kind: Shape['kind'] = ln === 'cxnSp' ? 'line' : isTxBox && (!fillX || fillX.kind === 'none') ? 'text' : PRST_TO_KIND[prst] ?? 'rect';
  const plain = rich ? plainOf(rich) : '';
  const r0 = rich?.paras.flatMap((p) => p.runs)[0];
  const al = rich?.paras[0]?.algn;
  const adj = adjOf(pg);
  return {
    id: uid(), kind, ...box, rot: g.rot, fill: fillColor(fillX) ?? 'transparent', stroke: lineX ? lineX.c : 'transparent', name, prst,
    ...(plain ? { text: plain } : {}), ...(rich ? { rich } : {}), fillX: fillX ?? { kind: 'none' }, lineX: lineX ?? null,
    ...(shadow ? { shadow } : {}), ...(adj.length ? { adj } : {}), ...(cg ? { path: custPath(cg, 1000, 1000) } : {}), ...flips(xf), ...(deco ? { deco } : {}),
    ...(r0 ? { textColor: r0.color, textSize: r0.sz, font: r0.font, ...(r0.b ? { bold: true } : {}), ...(r0.i ? { italic: true } : {}) } : {}),
    ...(al ? { textAlign: al === 'ctr' ? 'center' as const : al === 'r' ? 'right' as const : 'left' as const } : {}),
  };
}
/** SmartArt của tệp Office → nhóm hình theo bản vẽ có sẵn trong tệp */
function smartShape(c: Ctx, sp: SmartPart, frame: Element, box: Box, name: string): Shape | null {
  const ext = kid(kid(frame, 'xfrm'), 'ext'), g = smartGroup(sp.xml, atn(ext, 'cx') ?? 0, atn(ext, 'cy') ?? 0, name); if (!g) return null;
  try { const sh = readGeom(c, sp.part, g, () => box), alt = at(frame.getElementsByTagNameNS('*', 'cNvPr')[0], 'descr'); if (sh && alt) sh.alt = alt; if (sh) { sh.sp = at(frame.getElementsByTagNameNS('*', 'cNvPr')[0], 'id'); sh.kids?.forEach((k) => { delete k.sp; }); } return sh?.kids?.length ? sh : null; } catch { return null; }
}
/** SmartArt đặt trên trang tính, trong văn bản: ext là cỡ khung theo EMU, w × h px là khung trên trang */
export function readSmart(sp: SmartPart, o: { theme: Theme; ext: [number, number]; w: number; h: number; name: string; imgs?: Map<string, string> }): Shape | null {
  const g = smartGroup(sp.xml, o.ext[0], o.ext[1], o.name); if (!g) return null;
  try { const sh = readSheetShape(g, { theme: o.theme, w: o.w, h: o.h, imgs: o.imgs ?? new Map() }); return sh?.kids?.length ? sh : null; } catch { return null; }
}
/** hình vẽ của bảng tính (xdr:sp, cxnSp, grpSp): dùng chung bộ đọc hình của trang chiếu; khung w × h px lấy theo neo ô */
export function readSheetShape(n: Element, o: { theme: Theme; w: number; h: number; imgs: Map<string, string> }): Shape | null {
  const def = parseXml('<a:lstStyle xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:lvl1pPr><a:defRPr sz="1100"/></a:lvl1pPr></a:lstStyle>').documentElement;
  const c: Ctx = { zip: null as unknown as JSZip, theme: o.theme, scale: 1 / 9525, offX: 0, offY: 0, objs: {}, unsupported: new Map(), images: new Map([['d', o.imgs]]), mediaFiles: new Map(), shapeIds: new Map(), charts: new Map(),
    d: { theme: o.theme, scale: 1 / 9525 }, ts: { title: null, body: null, other: null, def }, masterPhs: [], ptPx: 4 / 3 };
  const sh = readGeom(c, 'd', n, () => ({ x: 0, y: 0, w: o.w, h: o.h })); if (!sh) return null;
  const clean = (x: Shape, top = true) => { if (!top) { delete x.kobj; delete x.kpart; delete x.orig; } delete x.cx; delete x.sp; x.kids?.forEach((k) => clean(k, false)); };
  clean(sh); sh.orig = shapePrint(sh);
  return sh;
}
/** hình trang trí của master/bố cục (không phải chỗ giữ chỗ) */
function readDeco(c: Ctx, part: string, tree: Element | null, own?: (name: string, sp: Element) => boolean): Shape[] {
  const out: Shape[] = [];
  for (const n of Array.from(tree?.children ?? [])) {
    if (!['sp', 'pic', 'cxnSp', 'grpSp'].includes(n.localName)) continue;
    if (n.localName !== 'grpSp' && n.getElementsByTagNameNS('*', 'ph')[0]) continue;
    if (own?.(at(n.getElementsByTagNameNS('*', 'cNvPr')[0], 'name') ?? '', n)) continue;
    const sh = readGeom(c, part, n, (g) => toCanvas(c, g), true); if (sh) out.push(sh);
  }
  return out;
}

/* ---------- đọc slide ---------- */
function readShapes(c: Ctx, part: string, spTree: Element, layoutPh: PhDef[], rels: Rel[], s: SlideT, clrMap?: Record<string, string>, layoutEls: PhEl[] = [], layPh: Ph[] = []) {
  let bodyN = 0;
  c.links = { part, rels };
  const idMap = new Map<string, string>();
  /** giữ XML gốc của đối tượng (ghi lại nguyên vẹn nếu không sửa, chỉ vá phần đã sửa) */
  const keepRaw = (sh: Shape, n: Element) => { const k = newKey(c); c.objs[k] = ser(n); sh.kobj = k; sh.kpart = part; sh.orig = shapePrint(sh); };
  for (const n of Array.from(spTree.children)) {
    const ln = n.localName;
    if (ln === 'nvGrpSpPr' || ln === 'grpSpPr' || ln === 'extLst') continue;
    const cNvPr = n.getElementsByTagNameNS('*', 'cNvPr')[0];
    const spid = at(cNvPr, 'id') ?? '';
    const name = at(cNvPr, 'name') ?? '';
    const ph = ln === 'sp' ? n.getElementsByTagNameNS('*', 'ph')[0] : undefined;
    if (ph) {
      const spPr = kid(n, 'spPr');
      const type = at(ph, 'type') ?? 'body'; const idx = at(ph, 'idx') ?? '';
      const kind = phKind(type);
      if (type === 'dt' || type === 'ftr' || type === 'sldNum') continue;
      const lay = matchPh(layoutEls, type, idx);
      const txB = kid(n, 'txBody');
      const opts = withLst(phOpts(c, part, type, lay), txB);
      const mph = c.masterPhs.find((p) => p.type === (kind === 'title' ? 'title' : 'body'));
      const geo = xfrmOf(spPr) ?? xfrmOf(kid(lay?.sp ?? null, 'spPr')) ?? xfrmOf(kid(mph?.sp ?? null, 'spPr'));
      const key = kind === 'title' && !s.phRich?.title ? 'title' : kind === 'body' && bodyN < 2 ? (bodyN === 0 ? 'body' : 'body2') : null;
      if (kind === 'body') bodyN++;
      if (key) {
        const rich = readRich(txB, opts);
        if (!rich.paras.length) rich.paras = templateRich(opts).paras.slice(0, 1);
        s[key] = plainOf(rich);
        (s.phRich ??= {})[key] = rich; (s.phOrig ??= {})[key] = richPrint(rich); (s.phRaw ??= {})[key] = ser(n);
        const prevSh = s.shapes[s.shapes.length - 1]; if (prevSh) (s.phAfter ??= {})[key] = prevSh.id;
        // vị trí riêng của trang, hoặc bố cục hiển thị không có đúng khung đó → ghi rõ; còn lại theo bố cục (đổi bố cục là đổi theo)
        const own = xfrmOf(spPr); const lb = geo ? toCanvas(c, geo) : undefined; const lp = layPh.find((x) => x.type === key);
        if (lb && (own || !lp || lp.x !== lb.x || lp.y !== lb.y || lp.w !== lb.w || lp.h !== lb.h)) (s.phBox ??= {})[key] = lb;
        idMap.set(spid, key); continue;
      }
      if (kind === 'title' || kind === 'body') {
        // chỗ giữ chỗ chữ thứ ba trở đi → khung chữ giữ định dạng gốc
        const g = geo ?? layoutPh.find((p) => p.idx === idx); if (!g) continue;
        const rich = readRich(txB, opts);
        const id = uid();
        const sh: Shape = { id, kind: 'text', ...toCanvas(c, g), fill: 'transparent', stroke: 'transparent', text: plainOf(rich) || undefined, rich, name, fillX: { kind: 'none' }, lineX: null };
        keepRaw(sh, n); s.shapes.push(sh); idMap.set(spid, id); continue;
      }
      if (kind === 'pic') { const def = layoutPh.find((p) => p.idx === idx); const g = xfrmOf(spPr) ?? def; const blip = n.getElementsByTagNameNS('*', 'blip')[0]; const src = blip ? c.images.get(part)?.get(at(blip, 'embed') ?? '') : undefined; if (g && src) { const id = uid(); s.shapes.push({ id, kind: 'image', ...toCanvas(c, g), fill: 'transparent', stroke: 'transparent', src, name }); idMap.set(spid, id); } continue; }
      continue;
    }
    if (ln === 'sp' || ln === 'cxnSp' || ln === 'grpSp' || ln === 'pic') {
      const sh = readGeom(c, part, n, (g) => (ln === 'cxnSp' ? lineBox(c, g) : toCanvas(c, g)));
      if (sh) {
        if (ln === 'sp' && sh.prst && sh.prst !== 'custom' && !isKnownPrst(sh.prst)) unsup(c, 'Hình dạng “' + sh.prst + '” (hiển thị gần đúng)');
        keepRaw(sh, n); s.shapes.push(sh); idMap.set(spid, sh.id); continue;
      }
      if (ln === 'pic') {
        const g = xfrmOf(kid(n, 'spPr')); if (!g) continue;
        const k = newKey(c); c.objs[k] = ser(n); unsup(c, 'Ảnh/video không hiển thị được');
        const id = uid(); s.shapes.push({ id, kind: 'keep', ...toCanvas(c, g), fill: 'transparent', stroke: 'transparent', label: 'Ảnh/video', kobj: k, name }); idMap.set(spid, id);
        continue;
      }
      if (ln === 'sp') continue;
    }
    // graphicFrame (bảng, biểu đồ, SmartArt, OLE), nhóm hình, đường nối, AlternateContent…
    const g = xfrmOf(ln === 'grpSp' ? kid(n, 'grpSpPr') : n) ?? xfrmOf(kid(n, 'spPr'));
    const k = newKey(c);
    c.objs[k] = ser(n);
    if (ln === 'graphicFrame' && g) {
      const uri0 = n.getElementsByTagNameNS('*', 'graphicData')[0]?.getAttribute('uri') ?? '';
      if (uri0.endsWith('/table')) {
        const t = readTable(n, c, clrMap, spOpts(c, part, n));
        if (t) { const id = uid(); const sh: Shape = { id, kind: 'table', ...toCanvas(c, g), fill: t.fill ?? '#' + c.theme.colors.accent1, stroke: t.stroke ?? '#000000', rows: t.rows, colW: t.colW, hdr: t.hdr, textSize: t.size, ...(t.cellFmt ? { cellFmt: t.cellFmt, ...(t.over ? { over: true } : {}) } : {}), ...(t.rowH ? { rowH: t.rowH } : {}), ...(t.span ? { span: t.span } : {}), band: t.band, name, kobj: k, kpart: part, ...(t.cellFmt ? { cellFmt0: t.cellFmt } : {}) }; sh.orig = tablePrint(sh); s.shapes.push(sh); idMap.set(spid, id); continue; }
      }
      if (uri0.endsWith('/chart')) {
        const ch = n.getElementsByTagNameNS('*', 'chart')[0];
        const rid = ch ? at(ch, 'id') : undefined;
        const xml = rid ? c.charts.get(part)?.get(rid) : undefined;
        const spec = xml ? readChart(xml, accentsOf(c.theme.colors)) : null;
        if (spec) { const id = uid(); s.shapes.push({ id, kind: 'chart', ...toCanvas(c, g), fill: 'transparent', stroke: 'transparent', chart: spec, name, kobj: k, kpart: part, orig: JSON.stringify(spec) }); idMap.set(spid, id); continue; }
      }
    }
    let label = 'Đối tượng';
    if (ln === 'graphicFrame' && g) {
      const sp = c.smart?.get(part)?.get(smartRid(n) ?? ''), sh = sp ? smartShape(c, sp, n, toCanvas(c, g), name) : null;
      if (sh) { sh.kobj = k; sh.kpart = part; sh.orig = shapePrint(sh); s.shapes.push(sh); idMap.set(spid, sh.id); continue; }
    }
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
    s.shapes.push({ id, kind: ln === 'cxnSp' ? 'line' : 'keep', ...(g ? toCanvas(c, g) : { x: 40, y: 40, w: 200, h: 60 }), fill: 'transparent', stroke: ln === 'cxnSp' ? (lineOf(kid(n, 'spPr'), c.theme, clrMap) ?? '#475569') : 'transparent', label, kobj: k, kpart: part, name });
    idMap.set(spid, id);
  }
  // ẩn, liên kết/hành động trên cNvPr của mọi đối tượng
  for (const n of Array.from(spTree.children)) {
    const cNvPr = n.getElementsByTagNameNS('*', 'cNvPr')[0]; if (!cNvPr) continue;
    const sid = idMap.get(at(cNvPr, 'id') ?? ''); const sh = sid ? s.shapes.find((x) => x.id === sid) : undefined; if (!sh) continue;
    if (at(cNvPr, 'hidden') === '1') sh.hidden = true;
    const hl = kid(cNvPr, 'hlinkClick'); if (!hl) continue;
    sh.href = hrefOf(hl, part, rels);
    if (sh.href) sh.hrefO = sh.href;
  }
  if (spTree.getElementsByTagNameNS('*', 'stCxn')[0] || spTree.getElementsByTagNameNS('*', 'endCxn')[0]) {
    const bySp = new Map(idMap); const kidsIn = (l: Shape[]) => l.forEach((x) => { if (x.sp && !bySp.has(x.sp)) bySp.set(x.sp, x.id); if (x.kids) kidsIn(x.kids); }); kidsIn(s.shapes);
    const box = (k: 'title' | 'body' | 'body2') => s.phBox?.[k] ?? layPh.find((x) => x.type === k);
    s.shapes = resolveGlue(s.shapes, bySp, { title: box('title'), body: box('body'), body2: box('body2') });
  }
  c.shapeIds.set(part, idMap as unknown as string);
  return idMap;
}

/* ---------- chuyển tiếp, hiệu ứng ---------- */
const TR_MAP: Record<string, string> = { fade: 'Mờ dần', push: 'Đẩy', wipe: 'Quét', split: 'Tách', cover: 'Che', pull: 'Che', reveal: 'Hiện ra', zoom: 'Thu phóng', warp: 'Thu phóng', cut: 'Không', dissolve: 'Mờ dần', blinds: 'Quét', checker: 'Tách', comb: 'Quét', wedge: 'Hiện ra', wheel: 'Hiện ra', newsflash: 'Thu phóng', plus: 'Tách', diamond: 'Tách', circle: 'Tách', random: 'Mờ dần', strips: 'Quét', randomBar: 'Quét' };
const DIR_MAP: Record<string, Transition['dir']> = { l: 'right', r: 'left', u: 'bottom', d: 'top', lu: 'right', ru: 'left', ld: 'right', rd: 'left' };
/* ---------- bảng, biểu đồ ---------- */
function readTable(gf: Element, c: Ctx, clrMap?: Record<string, string>, ro?: RichOpts): { rows: string[][]; colW: number[]; hdr: boolean; size?: number; fill?: string; stroke?: string; cellFmt?: (CellFmt | null)[][]; rowH?: number[]; span?: ([number, number] | 0 | null)[][]; band?: boolean; over?: boolean } | null {
  const tbl = gf.getElementsByTagNameNS('*', 'tbl')[0]; if (!tbl) return null;
  const hdr = at(kid(tbl, 'tblPr'), 'firstRow') === '1', ownStyle = kid(kid(tbl, 'tblPr'), 'tableStyleId')?.textContent?.trim().toUpperCase() === '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
  const grid = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => atn(g, 'w') ?? 1);
  const tot = grid.reduce((a, b) => a + b, 0) || 1;
  let size: number | undefined, fill: string | undefined, stroke: string | undefined;
  // định dạng trực tiếp của từng ô (tô, viền, chữ) – bảng tự trình bày không dùng kiểu bảng
  const px = (emu: number) => (emu / 12700) * c.ptPx;
  let anyFmt = false;
  const lnCss = (ln: Element | null): string | undefined => {
    if (!ln) return undefined;
    if (kid(ln, 'noFill')) return 'none';
    const sf = kid(ln, 'solidFill'); if (!sf) return undefined;
    const col = colorOf(sf, c.theme, clrMap); if (!col) return undefined;
    return `${Math.max(1, Math.round(px(atn(ln, 'w') ?? 12700) * 2) / 2)}px solid ${col}`;
  };
  const cellFmt: (CellFmt | null)[][] = [];
  // ô gộp (gridSpan/rowSpan, ô bị gộp hMerge/vMerge) – có cả ở bảng chỉ dùng kiểu bảng (không định dạng trực tiếp)
  const span: ([number, number] | 0 | null)[][] = []; let anySpan = false;
  const rows = kids(tbl, 'tr').map((tr, ri) => kids(tr, 'tc').map((tc, ci) => {
    const t = textOf(kid(tc, 'txBody')); if (!size && t.size) size = t.size;
    { const g = atn(tc, 'gridSpan') ?? 1, r = atn(tc, 'rowSpan') ?? 1; const cov = at(tc, 'hMerge') === '1' || at(tc, 'vMerge') === '1';
      (span[ri] ??= [])[ci] = cov ? 0 : g > 1 || r > 1 ? [g, r] : null; if (cov || g > 1 || r > 1) anySpan = true; }
    const tcPr = kid(tc, 'tcPr');
    if (ro) {
      const f = fillOf(tcPr, c.theme, clrMap);
      const bd: CellFmt['bd'] = [lnCss(kid(tcPr, 'lnT')), lnCss(kid(tcPr, 'lnR')), lnCss(kid(tcPr, 'lnB')), lnCss(kid(tcPr, 'lnL'))];
      const an = at(tcPr, 'anchor');
      const mar: [number, number, number, number] = [px(atn(tcPr, 'marL') ?? 91440), px(atn(tcPr, 'marT') ?? 45720), px(atn(tcPr, 'marR') ?? 91440), px(atn(tcPr, 'marB') ?? 45720)];
      const tb = kid(tc, 'txBody');
      const rich = tb ? readRich(tb, withLst(ro, tb)) : undefined;
      if (rich) rich.ins = [0, 0, 0, 0];
      const gs = atn(tc, 'gridSpan') ?? 1, rs = atn(tc, 'rowSpan') ?? 1;
      const merged = at(tc, 'hMerge') === '1' || at(tc, 'vMerge') === '1';
      const fm: CellFmt = { ...(f ? { fill: f } : {}), ...(bd.some(Boolean) ? { bd } : {}), ...(rich ? { rich } : {}), ...(an === 'ctr' || an === 'b' ? { anchor: an } : {}), mar, ...(gs > 1 || rs > 1 ? { span: [gs, rs] as [number, number] } : {}), ...(merged ? { merged } : {}) };
      if (f || bd.some(Boolean)) anyFmt = true;
      (cellFmt[ri] ??= [])[ci] = fm;
    }
    if (ri === 0 && !fill) { const f = fillOf(tcPr, c.theme, clrMap); if (f && f !== 'transparent') fill = f; }
    if (!stroke) { const ln = kid(tcPr, 'lnB') ?? kid(tcPr, 'lnL'); const sf = kid(ln, 'solidFill'); if (sf) stroke = colorOf(sf, c.theme, clrMap); }
    return t.text;
  }));
  if (!rows.length || !rows[0].length) return null;
  // bảng theo kiểu bảng (kiểu mặc định Medium Style 2, hoặc không ô nào tự tô, tự kẻ): hàng tiêu đề, dải màu vẽ theo kiểu; chữ tiêu đề trắng, đậm khi ô không tự đặt; neo trên như PowerPoint
  const over = !!ro && (ownStyle || !anyFmt);
  if (over) cellFmt.forEach((x, ri) => x.forEach((f) => {
    if (!f) return; if (!f.anchor) f.anchor = 't'; if (!f.rich || !hdr || ri) return;
    for (const q of f.rich.paras) { const w = (q as { eRaw?: string }).eRaw ?? ''; if (!/<a:(solid|grad|no)Fill/.test(w)) q.color = '#FFFFFF'; if (!/^<a:\w+[^>]*\sb="/.test(w)) q.b = true; for (const y of q.runs) { const v = y.raw ?? ''; if (!/<a:(solid|grad|no)Fill/.test(v) && !y.href) y.color = '#FFFFFF'; if (!/^<a:\w+[^>]*\sb="/.test(v)) y.b = true; y.o = runPrint(y); } q.o = paraPrint(q); }
  }));
  const n = Math.max(...rows.map((r) => r.length));
  const colW = (grid.length === n ? grid : Array(n).fill(1)).map((w) => w / (grid.length === n ? tot : n));
  // chiều cao tối thiểu từng hàng (a:tr h) – bảng tự trình bày giữ đúng nhịp hàng như tệp gốc
  const rowH = kids(tbl, 'tr').map((tr) => px(atn(tr, 'h') ?? 0));
  // kiểu bảng có dải màu xen kẽ (bandRow) – PowerPoint tô hàng lẻ/chẵn theo màu nhấn của kiểu
  const band = at(kid(tbl, 'tblPr'), 'bandRow') === '1';
  return { rows: rows.map((r) => [...r, ...Array(n - r.length).fill('')]), colW, hdr, size, fill, stroke, band, ...(rowH.some((h) => h > 0) ? { rowH } : {}), ...(anyFmt || over ? { cellFmt, ...(over ? { over: true } : {}) } : {}), ...(!anyFmt && anySpan ? { span } : {}) };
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
  return { tr: { type, dir, dur: Math.round(dur * 100) / 100, onClick: at(trEl, 'advClick') !== '0', after: advTm !== undefined ? Math.round(advTm / 10) / 100 : null }, raw };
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
    const pc = at(cTn, 'presetClass'); if (!pc || pc === 'mediacall') continue;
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
/** own: nhận danh sách blob URL của ảnh, phương tiện lớn (nơi gọi gỡ khi đóng bài) */
export async function readPptx(buf: ArrayBuffer | Uint8Array, own?: string[]): Promise<PptxFile> {
  await officeFontsReady();
  const zip = await readZip(buf);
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
  const canvas: SlideSize = { w: CANVAS_W, h: Math.round((CANVAS_W * cy) / cx), cx, cy };
  void CANVAS_H;
  const masterRel = presRels.find((r) => r.type === REL('slideMaster'));
  const masterPart = masterRel ? joinPath(presPart, masterRel.target) : 'ppt/slideMasters/slideMaster1.xml';
  const masterRels = readRels(await text(relsPath(masterPart)));
  const themeRel = masterRels.find((r) => r.type === REL('theme'));
  const theme = loadTheme(themeRel ? await text(joinPath(masterPart, themeRel.target)) : undefined);
  THEME_REF.current = theme;
  const c: Ctx = { zip, theme, scale, offX, offY, objs: {}, unsupported: new Map(), images: new Map(), mediaFiles: new Map(), shapeIds: new Map(), charts: new Map(), d: { theme, scale }, ts: { title: null, body: null, other: null, def: kid(pres, 'defaultTextStyle') }, masterPhs: [], ptPx: scale * 12700 };
  const loadCharts = async (part: string, rels: Rel[]) => {
    const m = new Map<string, string>();
    for (const r of rels) { if (r.type !== REL('chart')) continue; const x = await text(joinPath(part, r.target)); if (x) m.set(r.id, x); }
    c.charts.set(part, m);
    const sm = await smartParts(part, rels, text); if (sm.size) { (c.smart ??= new Map()).set(part, sm); for (const v of sm.values()) await loadImages(v.part, readRels(await text(relsPath(v.part)))); }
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
  const srcs = new Map<string, string>(); // cùng một tệp trong gói → cùng một địa chỉ
  const srcOf = async (p: string, mime: string, f: JSZip.JSZipObject) => { let u = srcs.get(p); if (!u) { u = mediaSrc(mime, await zipBytes(f), own); srcs.set(p, u); } return u; };
  const loadImages = async (part: string, rels: Rel[]) => {
    const m = new Map<string, string>();
    for (const r of rels) {
      if (r.type !== REL('image') || r.mode === 'External') continue;
      const p = joinPath(part, r.target); const f = zip.file(p); if (!f) continue;
      const ext = p.slice(p.lastIndexOf('.') + 1).toLowerCase(); const mime = MIME[ext];
      if (!mime || ['emf', 'wmf', 'tif', 'tiff'].includes(ext)) continue;
      m.set(r.id, await srcOf(p, mime, f));
    }
    c.images.set(part, m);
    // tệp video/âm thanh (cùng một tệp có thể có hai quan hệ: video|audio r:link và media r:embed)
    const mf = new Map<string, { src: string; mime: string; file: string }>(); const byPath = new Map<string, { src: string; mime: string; file: string }>();
    for (const r of rels) {
      if (![REL_VIDEO, REL_AUDIO, REL_MEDIA].includes(r.type) || r.mode === 'External') continue;
      const p = joinPath(part, r.target); const f = zip.file(p); if (!f) continue;
      let v = byPath.get(p);
      if (!v) { const ext = p.slice(p.lastIndexOf('.') + 1).toLowerCase(); const mime = MEDIA_MIME[ext] ?? (r.type === REL_AUDIO ? 'audio/mpeg' : 'video/mp4'); v = { src: await srcOf(p, mime, f), mime, file: p.replace(/^.*\//, '') }; byPath.set(p, v); }
      mf.set(r.id, v);
    }
    c.mediaFiles.set(part, mf);
  };
  // master
  const masterXml = await text(masterPart);
  const masterEl = masterXml ? parseXml(masterXml).documentElement : null;
  const clrMap: Record<string, string> = {};
  const cm = masterEl ? kid(masterEl, 'clrMap') : null;
  if (cm) for (const a of Array.from(cm.attributes)) clrMap[a.name] = a.value;
  c.d.clrMap = clrMap;
  const masterTree = masterEl ? kid(kid(masterEl, 'cSld'), 'spTree') : null;
  const masterPh = phDefs(c, masterTree, []);
  const titleStyle = masterEl?.getElementsByTagNameNS('*', 'titleStyle')[0];
  const bodyStyle = masterEl?.getElementsByTagNameNS('*', 'bodyStyle')[0];
  c.ts.title = titleStyle ?? null; c.ts.body = bodyStyle ?? null; c.ts.other = masterEl?.getElementsByTagNameNS('*', 'otherStyle')[0] ?? null;
  c.masterPhs = phEls(masterTree);
  await loadImages(masterPart, masterRels);
  const masterDeco = readDeco(c, masterPart, masterTree);
  const masterBgCss = bgCssOf(c, masterPart, kid(masterEl, 'cSld'));
  const lvl1 = (st?: Element) => st?.getElementsByTagNameNS('*', 'lvl1pPr')[0];
  const defRPr = (st?: Element) => lvl1(st)?.getElementsByTagNameNS('*', 'defRPr')[0];
  const titleColor = colorOf(kid(defRPr(titleStyle) ?? null, 'solidFill'), theme, clrMap) ?? '#' + theme.colors[clrMap.tx1 ?? 'dk1'];
  const textColor = colorOf(kid(defRPr(bodyStyle) ?? null, 'solidFill'), theme, clrMap) ?? '#' + theme.colors[clrMap.tx1 ?? 'dk1'];
  const bgEl = masterEl ? kid(kid(masterEl, 'cSld'), 'bg') : null;
  const bg = fillOf(kid(bgEl, 'bgPr'), theme, clrMap) ?? (kid(bgEl, 'bgRef') ? colorOf(kid(bgEl, 'bgRef'), theme, clrMap) : undefined) ?? '#' + theme.colors[clrMap.bg1 ?? 'lt1'];
  const titleFontRaw = at(defRPr(titleStyle)?.getElementsByTagNameNS('*', 'latin')[0], 'typeface');
  const bodyFontRaw = at(defRPr(bodyStyle)?.getElementsByTagNameNS('*', 'latin')[0], 'typeface');
  const resolveFont = (f: string | undefined, def: string) => (!f ? def : f.startsWith('+mj') ? theme.major : f.startsWith('+mn') ? theme.minor : f);
  const master: Master = { bg: bg === 'transparent' ? '#ffffff' : bg, titleColor, textColor, accent: '#' + theme.colors.accent1, titleFont: resolveFont(titleFontRaw, theme.major), bodyFont: resolveFont(bodyFontRaw, theme.minor), showBar: false, logo: '', showLogo: false, ...(masterBgCss && !/^#[0-9a-f]{6}$/i.test(masterBgCss) ? { bgCss: masterBgCss } : {}) };
  const masterHf = kid(masterEl, 'hf');
  // tệp do P.Office tạo: dải màu nhấn và logo của Slide Master nằm trong từng bố cục → trả về công tắc của Slide Master
  const isOwn = theme.name === 'P.Office';
  const takeDecor = (name: string, sp: Element) => {
    if (name === BAR_NAME) { master.showBar = true; return true; }
    if (name === LOGO_NAME && kid(sp, 'txBody')) { master.showLogo = true; master.logo = textOf(kid(sp, 'txBody')).text || master.logo; return true; }
    return false;
  };
  // layouts
  const layouts: Layout[] = [];
  const layoutParts: Record<string, string> = {};
  const layoutPhMap = new Map<string, PhDef[]>();
  const layoutElMap = new Map<string, PhEl[]>();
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
    await loadImages(part, readRels(await text(relsPath(part))));
    const lEls = phEls(tree); layoutElMap.set(id, lEls);
    const deco = [...(at(el, 'showMasterSp') === '0' ? [] : masterDeco), ...readDeco(c, part, tree, isOwn ? takeDecor : undefined)];
    const lbg = bgCssOf(c, part, kid(el, 'cSld'));
    const phRich: NonNullable<Layout['phRich']> = {};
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
      if (type !== 'pic') phRich[type] = templateRich(phOpts(c, part, d.type, matchPh(lEls, d.type, d.idx)));
    }
    const kind = LK[at(el, 'type') ?? ''] ?? 'custom';
    const hf = kid(el, 'hf');
    const showFooter = defs.some((d) => d.type === 'ftr' || d.type === 'sldNum' || d.type === 'dt') && at(hf, 'ftr') !== '0';
    layouts.push({ id, name: at(kid(kid(el, 'cSld'), 'spTree') ? kid(el, 'cSld') : null, 'name') || LAYOUT_NAMES[kind] || id, kind, ph, showFooter, hideBg: at(el, 'showMasterSp') === '0' ? true : undefined, ...(deco.length ? { deco } : {}), ...(lbg ? { bgCss: lbg } : {}), phRich });
  }
  // slides theo thứ tự sldIdLst
  const slides: SlideT[] = [];
  const sldIds = kids(kid(pres, 'sldIdLst'), 'sldId');
  const idToSlide = new Map<string, SlideT>(), ridToSlide = new Map<string, SlideT>();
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
    const idMap = tree ? readShapes(c, part, tree, layoutPhMap.get(layoutId) ?? [], rels, s, clrMap, layoutElMap.get(layoutId) ?? [], layouts.find((l) => l.id === layoutId)?.ph) : new Map<string, string>();
    if (s.phBox) s.phBoxO = JSON.stringify(s.phBox);
    const sbg = bgCssOf(c, part, kid(el, 'cSld')); if (sbg) s.bgCss = sbg;
    // chân trang riêng của slide
    if (tree) for (const sp of kids(tree, 'sp')) { const ph = sp.getElementsByTagNameNS('*', 'ph')[0]; if (ph && at(ph, 'type') === 'ftr') { anyFtr = true; const t = textOf(kid(sp, 'txBody')).text; if (t && !footerText) footerText = t; } if (ph && at(ph, 'type') === 'dt') { anyDt = true; const fld = sp.getElementsByTagNameNS('*', 'fld')[0]; if (!fld) dateAuto = false; } if (ph && at(ph, 'type') === 'sldNum') anyNum = true; }
    const { tr, raw } = transitionOf(el); s.transition = tr; s.trRaw = raw; s.trOrig = JSON.stringify(tr);
    const { anims, raw: tRaw } = animsOf(el, idMap); s.anims = anims; s.timingRaw = tRaw; s.animsOrig = JSON.stringify(anims.map((a) => ({ ...a, id: '' })));
    if (s.shapes.some((x) => x.media)) {
      // tùy chọn phát của video/âm thanh (p:timing) như PowerPoint; không có nút phương tiện thì là Khi bấm vào
      const mt = readMediaTiming(kid(el, 'timing') ?? undefined);
      for (const [spid, o] of mt) { const sh = s.shapes.find((x) => x.id === idMap.get(spid)); if (sh?.media) Object.assign(sh.media, o); }
      for (const sh of s.shapes) if (sh.media) { if (!Array.from(mt.keys()).some((k) => idMap.get(k) === sh.id)) sh.media.start = 'click'; sh.media.orig = mediaPartPrint(sh.media, sh.src); }
      s.mediaOrig = mediaTimingSig(s.shapes);
    }
    const bgS = kid(kid(el, 'cSld'), 'bg'); if (bgS) s.bgRaw = ser(bgS);
    s.notes = await noteOf(part, rels);
    const cms = await commentsOf(part, rels); if (cms.length) { s.comments = cms; s.cmtOrig = JSON.stringify(cms); }
    slides.push(s); idToSlide.set(at(sid, 'id') ?? '', s); ridToSlide.set(rid, s);
  }
  // liên kết tới trang chiếu: đổi phần → số thứ tự
  for (const sl of slides) for (const sh of sl.shapes) if (sh.href?.startsWith('part:')) { const i = slides.findIndex((x) => x.part === sh.href!.slice(5)); sh.href = i >= 0 ? `slide:${i + 1}` : undefined; }
  // phần (section)
  const secLst = pres.getElementsByTagNameNS('*', 'sectionLst')[0];
  if (secLst) for (const sec of kids(secLst, 'section')) { const first = kids(kid(sec, 'sldIdLst'), 'sldId')[0]; const s = first ? idToSlide.get(at(first, 'id') ?? '') : undefined; if (s) s.section = at(sec, 'name') ?? 'Phần'; }
  const shows = kids(kid(pres, 'custShowLst'), 'custShow').map((c) => ({ name: at(c, 'name') ?? '', ids: kids(kid(c, 'sldLst'), 'sld').flatMap((q) => { const s = ridToSlide.get(Array.from(q.attributes).find((a) => a.localName === 'id')?.value ?? ''); return s ? [s.id] : []; }) })).filter((c) => c.ids.length);
  // đầu/chân trang
  // chân trang chỉ hiện khi slide thật sự có khung đó (như PowerPoint)
  const hf: HF = { date: anyDt && at(masterHf, 'dt') !== '0', dateAuto, dateFixed: new Date().toLocaleDateString('vi-VN'), num: anyNum && at(masterHf, 'sldNum') !== '0', footer: anyFtr && !!footerText, footerText, notOnTitle: true };
  if (!slides.length) slides.push({ id: uid(), layout: layouts[0]?.id ?? 'content', title: '', body: '', body2: '', notes: '', shapes: [], anims: [], transition: newTransition() });
  const title = await text('docProps/core.xml').then((x) => (x ? parseXml(x).getElementsByTagNameNS('*', 'title')[0]?.textContent ?? undefined : undefined));
  const bytes = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  return { slides, master, layouts, hf, size: { cx, cy }, canvas, scale, offX, offY, keep: bytes, objs: c.objs, unsupported: Array.from(c.unsupported.entries()).map(([k, n]) => (n > 1 ? `${k} (${n})` : k)), title, layoutParts, masterPart, shows };
}
const LAYOUT_NAMES: Record<string, string> = { title: 'Trang tiêu đề', content: 'Tiêu đề và nội dung', section: 'Đầu mục phần', two: 'Hai nội dung', compare: 'So sánh', titleOnly: 'Chỉ tiêu đề', blank: 'Trống', picture: 'Ảnh có chú thích', custom: 'Bố cục' };
