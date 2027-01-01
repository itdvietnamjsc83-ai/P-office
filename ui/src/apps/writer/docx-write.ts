/* =====================================================================
   Bộ ghi DOCX từ HTML của Writer.
   Tệp đã mở: giữ nguyên mọi phần gốc (kiểu, chủ đề, phông, media, đối tượng
   chưa hỗ trợ), chỉ sinh lại document.xml và những phần đã thay đổi.
   Tệp mới: sinh gói tối thiểu (styles, settings, numbering, header/footer…).
   ===================================================================== */
import { progStep, progZip } from '../../shell/save-progress';
import { M3_MIME, M3_REL, modelAlt, modelGraphic } from './model3d-xml';
import { parseView } from '../../shell/model3d';
import { flipPair, LINE_TO_WORD } from './pgborders';
import { boxKind } from './para-box';
import { coverInline, coverXml } from './cover';
import { bibSig, newGuid, sourcesXml } from './biblio';
import { eqSig, ommlOf } from './math';
import { fontLineFactor, lhWord } from './lineh';
import { brkBorder, pgBordersXml, sameBorder, withPgBorders } from './pgborders';
import { HF_TOK, mfInstr, mfOfTok } from './mailmerge';
import { designXml, hfTabs, shapesXml, type HfGeo } from './hf-design';
import { parseColor } from '../../shell/color-alpha';
import { fxOf as textFxOf, fxW14, type TextFx } from '../slide/text-fx';
import { anchorXml, foldShape, groupXml, patchPicDrawing, shapeXml, smartToGroup, type Anc as ShapeAnc } from './wshape';
import { styleAliases, stylesOfXml, canonStyleRefs, localizeStyleRefs } from './style-ids';
import { fxOf, patchFx } from './pic-ops';
import { baseOf, docRoot, extra, fixBookmarks, mark, RawDoc, resolveKeep, stripMarks, tocRowXml } from './docx-keep';
import JSZip from 'jszip';
import { removeStyles, upsertStyles } from './docx-styles';
import { carryObjs } from './objs-carry';
import { allStyles, effective, kindOf, numKey, numLevels, stampStyleNums, type FullLv, type StyleDef, type StyleNum, type StylePara } from './styles';
import { pageSize, pnPosSide, readSecGeo, type PnPos } from './layout';
import { buildSecs, effHF, hfTypes, readSecData, secKeys, secPn, secSig, partKey, parseSig, type SecPn } from './sections';
import type { PageSetup } from './layout';
import type { NumFmt } from './textfmt';
import { extendSpec, ulPicSrc } from './textfmt';
import { CHART_CT, CHART_REL, CHART_URI, chartXml } from '../ooxml/chart-xml';
import { decodeSpec } from './chart';
import { putAlt } from './alt';
import { svgOf } from './gfx';
import { protectXml, stripProtect } from './protect';
import { srcData } from '../../shell/blobs';
import { imgsOfPart, putBackground, putBgFlag, putWatermark, sameWm } from './watermark';
import { patchTheme } from './design-apply';
import { themeXml } from '../sheet/theme';
import { captionsOf, xrefDest, xrefInstr, type XrefWhat } from './xref';
import { noDirs } from '../../shell/zip-clean';
import {
  type DocxModel, type HF, type HfDeco, inkOn, type Rel, type Slots,
  CSS_TO_BORDER_VAL, CSS_TO_NUMFMT, NS_DECL, REL, b64ToBytes, cssColorHex, cssLenPt, rowLenPt, dropNs, esc, escT, imageSize, mmToTw, nearestHighlight, parseXml, ptToTw, pxToEmu, pxToPt, readRels, relsPath, writeRels, xmlSpace,
} from './docx-common';

export type RunFmt = { /** dấu đổi định dạng: phần đầu w:rPrChange và định dạng cũ */ chg?: string;  /** bỏ tô nền đặt ở kiểu */ nobg?: boolean; b?: boolean; i?: boolean; u?: boolean; uv?: string; s?: boolean; sub?: boolean; sup?: boolean; font?: string; size?: number; color?: string; /** độ đậm của chữ (rgba) */ al?: number; bg?: string; hl?: string; caps?: boolean; sc?: boolean; href?: string; rStyle?: string; hidden?: boolean; /** giãn/co ký tự (pt) */ ls?: number; /** co cặp chữ */ kern?: boolean; /** hiệu ứng chữ nghệ thuật */ fx?: TextFx };
type Ctx = {
  /** Normal không căn trái / có thụt dòng đầu (chữ đặt thẳng trong ô bảng không theo) */
  /** dấu hiệu từng cấp của các định nghĩa đánh số vừa tạo */
  lvSig?: Map<number, string[]>;
  normalJc?: boolean; normalTi?: boolean;
  /** đề mục chưa có dấu trang _Toc → tên dấu trang mục lục tạo khi lưu (liên kết + PAGEREF của dòng mục lục như Word) */
  tocBm?: Map<Element, string>;
  /** dòng bỏ khỏi từng mục lục (theo thứ tự mục lục trong thân) – ghi w:docVar để mở lại vẫn giữ */
  tocSkips?: TocMan[]; tofEdits?: TocMan[];
  /** nhóm Đánh số lại của đoạn đánh số theo kiểu: kiểu, cấp, số bắt đầu */
  nrg?: Map<string, { style: string; lvl: number; start: number }>;
  /** <br> giữ chỗ cuối đoạn (trình duyệt cần để dòng trống có chiều cao) – không ghi thành w:br */
  skipBr?: Set<Node>;
  m: DocxModel;
  lhf: number; // hệ số dòng đơn của phông tài liệu (đổi giãn dòng CSS cũ sang bội số Word)
  rels: Rel[]; nextRel: number;
  media: { path: string; data: Uint8Array }[];
  parts: Record<string, string>; // phần mới/ghi lại: đường dẫn → XML
  buPics?: { base: number; l: { src: string; path: string; k: number }[] };
  nums: string[]; absNums: string[]; nextNum: number; nextAbs: number; headNumId?: number; inCover?: boolean;
  existingNums: Set<string>;
  fnUsed: number; cmts: { id: number; key: string }[]; /** số dấu còn lại của từng nhận xét (dấu cuối mới đóng vùng) */ cmtLeft?: Map<string, number>; revId: number;
  textWidthTw: number;
  /** chế độ tương thích của tệp đích (< 15: w:tblInd tính tới chữ ô đầu) */
  compat?: number;
  mediaN: number; modelN: number; ctDefaults: Set<string>;
  bookmarkId: number;
  /** thẻ kết thúc của các dấu trang bao trọn đoạn đang mở (ghi ở cuối đoạn) */ bmEnds?: string[];
  rsidSeed: string;
  secXml?: string[]; secSame?: boolean[]; secI?: number; // sectPr đã dựng sẵn cho từng dấu ngắt section (theo thứ tự)
  /** hình vẽ/ảnh: id docPr cho hình mới, các đối tượng gốc đã ghi (phát hiện bản sao dán) */
  shapeId?: number; usedK?: Set<string>; m3?: Map<string, string>;
  /** đang dựng bảng mốc (HTML lúc vừa mở) – docx-keep.ts */
  basing?: boolean;
  /** định dạng chữ của thẻ đoạn đang ghi (nền của định dạng cũ trong w:rPrChange) */
  paraF?: RunFmt;
  /** document.xml gốc lúc mở tệp */
  raw?: RawDoc;
};

const P_ = (x: string) => x; // đánh dấu đoạn đã hoàn chỉnh
const isBlockTag = (t: string) => /^(p|h[1-6]|div|table|ul|ol|li|blockquote|section|article|pre|figure|hr)$/i.test(t);

/* ---------- run ---------- */
let chgSeq = 0;
function rPrXml(f: RunFmt): string {
  let x = '';
  if (f.rStyle) x += `<w:rStyle w:val="${esc(f.rStyle)}"/>`;
  if (f.font) x += `<w:rFonts w:ascii="${esc(f.font)}" w:hAnsi="${esc(f.font)}" w:cs="${esc(f.font)}" w:eastAsia="${esc(f.font)}"/>`;
  // false = chữ tự bỏ định dạng của kiểu (đoạn kiểu đậm có chữ thường): phải ghi rõ val="0", không thì mở lại chữ đậm trở lại
  const on = (v: boolean | undefined, tag: string) => { if (v !== undefined) x += v ? `<w:${tag}/>` : `<w:${tag} w:val="0"/>`; };
  on(f.b, 'b'); on(f.b, 'bCs'); on(f.i, 'i'); on(f.i, 'iCs'); on(f.caps, 'caps'); on(f.sc, 'smallCaps'); on(f.s, 'strike');
  if (f.hidden) x += '<w:vanish/>';
  if (f.ls !== undefined) x += `<w:spacing w:val="${Math.round(f.ls * 20)}"/>`; // 0 = đặt lại độ co/giãn của kiểu
  if (f.color) x += `<w:color w:val="${f.color}"/>`;
  if (f.kern !== undefined) x += `<w:kern w:val="${f.kern ? 2 : 0}"/>`;
  if (f.size) x += `<w:sz w:val="${Math.round(f.size * 2)}"/><w:szCs w:val="${Math.round(f.size * 2)}"/>`;
  if (f.hl) x += `<w:highlight w:val="${f.hl}"/>`;
  else if (f.bg) x += `<w:shd w:val="clear" w:color="auto" w:fill="${f.bg}"/>`;
  else if (f.nobg) x += '<w:highlight w:val="none"/>'; // bỏ tô mà kiểu của chữ có tô: phải ghi rõ
  if (f.u) x += `<w:u w:val="${f.uv ?? 'single'}"/>`; else if (f.u === false) x += '<w:u w:val="none"/>';
  if (f.nobg && !f.hl && !f.bg) x += '<w:shd w:val="clear" w:color="auto" w:fill="auto"/>';
  if (f.sub) x += '<w:vertAlign w:val="subscript"/>';
  if (f.sup) x += '<w:vertAlign w:val="superscript"/>';
  // chữ nhạt: Word ghi w14:textFill kèm độ trong suốt, w:color vẫn là màu gốc (LibreOffice lấy màu đó rồi áp độ trong suốt)
  if (f.color && f.al && !f.fx) x += `<w14:textFill><w14:solidFill><w14:srgbClr w14:val="${f.color.replace('#', '')}"><w14:alpha w14:val="${Math.round((1 - f.al) * 100000)}"/></w14:srgbClr></w14:solidFill></w14:textFill>`;
  if (f.fx) x += fxW14(f.fx, f.color ? '#' + f.color.replace('#', '') : f.fx.c);
  if (f.chg) x += f.chg.replace('@@CHG@@', () => String(500000 + ++chgSeq));
  return x ? `<w:rPr>${x}</w:rPr>` : '';
}
/** data-cs → styleId của kiểu ký tự (kiểu liên kết dùng "<id>Char"); đặt lại mỗi lần ghi */
let charStyleIds = new Map<string, string>();
const BG_OWN = /^(P|H[1-6]|LI|DIV|BLOCKQUOTE|TD|TH|TR|TBODY|TABLE|UL|OL)$/;
export function fmtFromEl(el: Element, f: RunFmt): RunFmt {
  const o: RunFmt = { ...f };
  const t = el.tagName.toLowerCase();
  if (t === 'b' || t === 'strong') o.b = true;
  if (t === 'i' || t === 'em') o.i = true;
  if (t === 'u') o.u = true;
  if (t === 's' || t === 'strike') o.s = true;
  if (t === 'sub') o.sub = true;
  if (t === 'sup') o.sup = true;
  if (t === 'mark' && !el.classList.contains('cmt')) o.hl = 'yellow';
  if (t === 'a' && el.getAttribute('href')) { o.href = el.getAttribute('href')!; o.rStyle = 'Hyperlink'; }
  const cs = el.getAttribute('data-cs'); if (cs) o.rStyle = charStyleIds.get(cs) ?? cs;
  if (t === 'font') { const face = el.getAttribute('face'); if (face) o.font = face.split(',')[0].replace(/["']/g, '').trim(); const col = cssColorHex(el.getAttribute('color')); if (col) o.color = col; const sz = el.getAttribute('size'); if (sz) o.size = [0, 8, 10, 12, 14, 18, 24, 36][+sz] ?? undefined; }
  const st = (el as HTMLElement).style;
  if (st && st.length !== undefined) {
    const fw = st.fontWeight; if (fw) o.b = fw === 'bold' || fw === 'bolder' || +fw >= 600;
    const fs = st.fontStyle; if (fs) o.i = fs === 'italic' || fs === 'oblique';
    const td = st.textDecorationLine || st.textDecoration; if (td) { if (td.includes('underline')) { o.u = true; o.uv = undefined; } if (td.includes('line-through')) o.s = true; if (td === 'none') { o.u = false; o.s = false; o.uv = undefined; } }
    // kiểu gạch chân Word: đôi, chấm, nét đứt, gợn sóng, đậm (độ dày), chỉ gạch dưới từ (lớp ulw)
    if (o.u) { const ds = st.textDecorationStyle; const v = ({ double: 'double', dotted: 'dotted', dashed: 'dash', wavy: 'wave' } as Record<string, string>)[ds]; if (v) o.uv = v; else if (parseFloat(st.textDecorationThickness) >= 2) o.uv = 'thick'; }
    const ff = st.fontFamily; if (ff) o.font = ff.split(',')[0].replace(/["']/g, '').trim();
    const sz = cssLenPt(st.fontSize, o.size ?? 13); if (sz) o.size = Math.round(sz * 2) / 2;
    const col = cssColorHex(st.color); if (col) { o.color = col; const a = /^rgba/.test(st.color) ? parseColor(st.color).a : 1; o.al = a > 0.001 && a < 0.999 ? a : undefined; }
    // nền của đoạn và của ô bảng ghi ở w:pPr / w:tcPr, không ghi thêm vào từng khúc chữ
    const bg = BG_OWN.test(el.tagName) ? null : cssColorHex(st.backgroundColor); if (bg) { o.bg = bg; o.hl = undefined; delete o.nobg; } else if (st.backgroundColor === 'transparent') { o.bg = o.hl = undefined; if (el.closest('[data-cs], [data-ps]')) o.nobg = true; }
    const va = st.verticalAlign; if (va === 'super') o.sup = true; if (va === 'sub') o.sub = true;
    const tt = st.textTransform; if (tt === 'uppercase') o.caps = true; if (tt === 'none') o.caps = false;
    const fv = st.fontVariant || st.fontVariantCaps; if (fv && fv.includes('small-caps')) o.sc = true; else if (fv === 'normal') o.sc = false;
    if (st.display === 'none') o.hidden = true;
    const fx = textFxOf(st.getPropertyValue('--tfx')); if (fx) o.fx = fx;
    const kn = st.fontKerning; if (kn === 'normal' || kn === 'none') o.kern = kn === 'normal';
    const lsp = st.letterSpacing; if (lsp) { if (lsp === 'normal') o.ls = undefined; else { const v = cssLenPt(lsp); if (v !== undefined) o.ls = v; } }
  }
  if (el.classList?.contains('hid')) o.hidden = true;
  if (el.classList?.contains('ulw')) { o.u = true; o.uv = 'words'; }
  return o;
}
// ký tự rỗng U+200B (giữ con trỏ ra ngoài thẻ chú thích/trường khi soạn) không ghi vào tệp
const runXml = (text: string, f: RunFmt, del = false) => (text = text.replace(/\u200B/g, '')) ? `<w:r>${rPrXml(f)}<w:${del ? 'delText' : 't'}${xmlSpace(text)}>${escT(text)}</w:${del ? 'delText' : 't'}></w:r>` : '';

/* ---------- liên kết, ảnh ---------- */
function addRel(c: Ctx, type: string, target: string, external = false): string {
  const ex = c.rels.find((r) => r.type === type && r.target === target && (!!r.mode) === external);
  if (ex) return ex.id;
  let id = 'rId' + c.nextRel++;
  while (c.rels.some((r) => r.id === id)) id = 'rId' + c.nextRel++;
  c.rels.push({ id, type, target, mode: external ? 'External' : undefined });
  return id;
}
/** xoay, lật của ảnh → thuộc tính a:xfrm */
const xfAttrs = (img: Element) => { const r = +(img.getAttribute('data-rot') ?? 0); return `${r ? ` rot="${Math.round(r * 60000)}"` : ''}${img.getAttribute('data-fh') === '1' ? ' flipH="1"' : ''}${img.getAttribute('data-fv') === '1' ? ' flipV="1"' : ''}`; };
function imageXml(c: Ctx, img: Element, f: RunFmt): string {
  const src = img.getAttribute('src') ?? '';
  const kobj = img.getAttribute('data-kobj');
  const st = (img as HTMLElement).style;
  let w = cssLenPt(st?.width) ?? (img.getAttribute('width') ? pxToPt(+img.getAttribute('width')!) : undefined);
  let h = cssLenPt(st?.height) ?? (img.getAttribute('height') ? pxToPt(+img.getAttribute('height')!) : undefined);
  if (kobj && c.m.objs?.[kobj]) {
    // ảnh gốc: giữ XML, chỉ cập nhật kích thước nếu người dùng đổi
    let xml = c.m.objs[kobj];
    // mô hình 3D của tệp: các bước vá dưới đây làm trên ảnh dự phòng, phần 3D dựng lại theo ảnh đó khi có thay đổi
    const orig3 = xml, fall3 = img.getAttribute('data-m3') ? /<(?:\w+:)?Fallback\b[^>]*>\s*([\s\S]*)<\/(?:\w+:)?Fallback>/.exec(xml)?.[1] ?? '' : '', m3 = !!fall3; if (m3) xml = fall3;
    const ow = +(img.getAttribute('data-w') ?? 0), oh = +(img.getAttribute('data-h') ?? 0);
    const nw = w !== undefined ? Math.round(w * 96 / 72) : ow, nh = h !== undefined ? Math.round(h * 96 / 72) : oh;
    if (ow && oh && (Math.abs(nw - ow) > 1 || Math.abs(nh - oh) > 1)) {
      const cx = pxToEmu(nw), cy = pxToEmu(nh);
      xml = xml.replace(/<wp:extent cx="\d+" cy="\d+"\/>/, `<wp:extent cx="${cx}" cy="${cy}"/>`).replace(/(<a:xfrm[^>]*>(?:<a:off[^>]*\/>)?)<a:ext cx="\d+" cy="\d+"\/>/, `$1<a:ext cx="${cx}" cy="${cy}"/>`);
    }
    // ảnh nổi mở từ tệp: đổi vị trí/ngắt chữ/sau-trước chữ → vá vỏ wp:anchor; bản sao (dán) → id mới
    const dup = (c.usedK ??= new Set()).has(kobj); c.usedK.add(kobj);
    // xoay/lật khác lúc mở tệp
    const xo = /<a:xfrm\b([^>]*)>/.exec(xml), xn = xfAttrs(img);
    if (xo) { const g = (n: string) => new RegExp(`\\b${n}="([^"]*)"`).exec(xo[1])?.[1] ?? ''; const on = (v: string) => v === '1' || v === 'true'; const cur = `${+g('rot') ? ` rot="${+g('rot')}"` : ''}${on(g('flipH')) ? ' flipH="1"' : ''}${on(g('flipV')) ? ' flipV="1"' : ''}`; if (img.hasAttribute('data-rot') || img.hasAttribute('data-fh') || img.hasAttribute('data-fv') ? cur !== xn : false) xml = xml.replace(/<a:xfrm\b[^>]*>/, `<a:xfrm${xn}>`); }
    if (img.getAttribute('data-anc') || dup || /<wp:anchor\b/.test(xml)) xml = patchPicDrawing(xml, img as HTMLElement, pxToEmu(nw || ow), pxToEmu(nh || oh), dup ? (c.shapeId = (c.shapeId ?? 9000) + 1) : undefined);
    xml = patchFx(xml, fxOf(img as HTMLElement));
    return `<w:r>${rPrXml({ ...f, href: undefined })}${m3 ? modelOf(c, img, orig3, fall3, putAlt(xml, img)) : putAlt(xml, img)}</w:r>`;
  }
  const dt = srcData(src);
  if (!dt || !/^image\//.test(dt.mime)) return '';
  const bytes = dt.bytes, mt = dt.mime;
  const ext = mt === 'image/jpeg' ? 'jpeg' : mt === 'image/gif' ? 'gif' : mt === 'image/svg+xml' ? 'svg' : mt === 'image/bmp' ? 'bmp' : mt === 'image/webp' ? 'webp' : 'png';
  const nat = imageSize(bytes);
  const maxW = pxToPt(c.textWidthTw / 15); // tw → px /15
  if (w === undefined && h === undefined) { const [nw, nh] = nat ?? [400, 300]; w = pxToPt(nw); h = pxToPt(nh); if (w > maxW) { h = h * (maxW / w); w = maxW; } }
  else if (w === undefined) { const [nw, nh] = nat ?? [4, 3]; w = h! * (nw / nh); }
  else if (h === undefined) { const [nw, nh] = nat ?? [4, 3]; h = w * (nh / nw); }
  const path = `media/image${++c.mediaN}.${ext}`;
  while (c.m.keep && c.parts['word/' + path] !== undefined) c.mediaN++;
  c.media.push({ path: 'word/' + path, data: bytes });
  c.ctDefaults.add(ext);
  const rid = addRel(c, REL('image'), path);
  // biểu tượng, sơ đồ: kèm bản vector (asvg:svgBlip) như Word
  const svg = ext === 'png' ? svgOf(img) : '';
  let blipExt = '';
  if (svg) {
    let sp = path.replace(/\.png$/, '.svg'); if (c.parts['word/' + sp] !== undefined || c.m.keep) sp = `media/image${c.mediaN}v.svg`;
    c.media.push({ path: 'word/' + sp, data: new TextEncoder().encode(svg) }); c.ctDefaults.add('svg');
    blipExt = `<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="${addRel(c, REL('image'), sp)}"/></a:ext></a:extLst>`;
  }
  const id = c.mediaN + 100;
  const cx = pxToEmu(w! * 96 / 72), cy = pxToEmu(h! * 96 / 72);
  const alt = img.getAttribute('alt') ?? '';
  const float = st?.float;
  const anchor = float === 'left' || float === 'right';
  // ảnh P.Office đặt Sau chữ / Trước chữ (neo theo đoạn, vị trí do placeShapes tính) → wp:anchor như Word
  const wrapA = img.getAttribute('data-wrap') ?? '';
  let fanc: ShapeAnc | null = null;
  if (img.getAttribute('data-anc') && wrapA && wrapA !== 'inline') { foldShape(img as HTMLElement); try { fanc = JSON.parse(img.getAttribute('data-anc')!); } catch { fanc = null; } }
  const inner = patchFx(`<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="Hình ${id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>${blipExt ? `<a:blip r:embed="${rid}">${blipExt}</a:blip>` : `<a:blip r:embed="${rid}"/>`}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm${xfAttrs(img)}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`, fxOf(img as HTMLElement));
  const drawing = fanc
    ? anchorXml(fanc, cx, cy, { eff: '<wp:effectExtent l="0" t="0" r="0" b="0"/>', docPr: `<wp:docPr id="${id}" name="Hình ${id}"${alt ? ` descr="${esc(alt)}"` : ''}/>`, cnv: '<wp:cNvGraphicFramePr/>', graphic: inner })
    : anchor
    ? `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>${float}</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="${id}" name="Hình ${id}"${alt ? ` descr="${esc(alt)}"` : ''}/><wp:cNvGraphicFramePr/>${inner}</wp:anchor>`
    : `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="Hình ${id}"${alt ? ` descr="${esc(alt)}"` : ''}/><wp:cNvGraphicFramePr/>${inner}</wp:inline>`;
  const dx = `<w:drawing>${putAlt(drawing, img)}</w:drawing>`, gx = img.getAttribute('data-m3') ? modelXml(c, img, rid, cx, cy) : '';
  return `<w:r>${rPrXml({ ...f, href: undefined })}${gx ? modelAlt(dx, gx) : dx}</w:r>`;
}
/** phần 3D: nội dung GLB ghi một lần cho mỗi mô hình */
function modelXml(c: Ctx, img: Element, ridImg: string, cx: number, cy: number, ridOld?: string): string {
  const g = (img.getAttribute('data-m3g') ?? '').split(',').map(Number); if (g.length !== 5 || !g.every(Number.isFinite) || !g[3]) return '';
  let rid = ridOld;
  if (!rid) {
    const key = img.getAttribute('data-m3')!, d = srcData(key); if (!d) return '';
    let path = (c.m3 ??= new Map()).get(key);
    if (!path) { path = `media/model3d${++c.modelN}.glb`; c.m3.set(key, path); c.media.push({ path: 'word/' + path, data: d.bytes }); c.ctDefaults.add('glb'); }
    rid = addRel(c, M3_REL, path);
  }
  return modelGraphic(rid, ridImg, parseView(img.getAttribute('data-m3v')), g, cx, cy);
}
/** mô hình mở từ tệp: chưa đổi gì → XML gốc; xoay → dựng lại phần 3D và ảnh; chỉ đổi cỡ, vị trí → giữ phần 3D gốc, đổi vỏ và cỡ */
function modelOf(c: Ctx, img: Element, orig: string, fall: string, d: string): string {
  if (img.getAttribute('data-m3v') === img.getAttribute('data-m3o') && d === fall) return orig;
  const ex = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(d); if (!ex) return orig;
  const old = /\bmodel3d\b[^>]*?\bembed="([^"]+)"/.exec(orig)?.[1], rid = img.getAttribute('data-m3g') ? imgRel(c, img.getAttribute('src') ?? '') : '', g = rid ? modelXml(c, img, rid, +ex[1], +ex[2], old) : '';
  if (g) return modelAlt(d.replace(/(\bblip\b[^>]*?\bembed=")[^"]+"/, `$1${rid}"`), g);
  const g0 = /<a:graphic\b[\s\S]*?<\/a:graphic>/.exec(orig)?.[0]; return g0 ? modelAlt(d, g0.replace(/(<a:xfrm[^>]*>(?:<a:off[^>]*\/>)?)<a:ext cx="\d+" cy="\d+"\/>/, `$1<a:ext cx="${ex[1]}" cy="${ex[2]}"/>`)) : orig;
}

/* ---------- biểu đồ P.Office → phần chart (c:chartSpace) + w:drawing nội dòng; chưa sửa → giữ XML gốc ---------- */
function chartRunXml(c: Ctx, el: Element, f: RunFmt): string {
  const enc = el.getAttribute('data-chart') ?? ''; const kobj = el.getAttribute('data-kobj');
  if (kobj && c.m.objs?.[kobj] && el.getAttribute('data-orig') === enc) return `<w:r>${rPrXml({ ...f, href: undefined })}${c.m.objs[kobj]}</w:r>`;
  const spec = decodeSpec(enc); if (!spec) return '';
  const path = `charts/chart_po${Math.random().toString(36).slice(2, 8)}.xml`;
  c.parts['word/' + path] = chartXml(spec, '#3C81B5');
  const rid = addRel(c, CHART_REL, path);
  const id = 900 + Object.keys(c.parts).length;
  const cx = pxToEmu(spec.w || 480), cy = pxToEmu(spec.h || 300);
  return `<w:r>${rPrXml({ ...f, href: undefined })}<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${esc(spec.title || 'Biểu đồ')}"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="${CHART_URI}"><c:chart xmlns:c="${CHART_URI}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rid}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

/* ---------- nội dung dòng (inline) của một đoạn ---------- */
const cmtCounts = (html: string) => { const m = new Map<string, number>(); for (const x of html.matchAll(/<mark\b[^>]*\bdata-cid="([^"]*)"/g)) m.set(x[1], (m.get(x[1]) ?? 0) + 1); return m; };
type Inline = { xml: string[]; hasText: boolean };
function inlineXml(c: Ctx, nodes: Node[], f: RunFmt, out: Inline, rev: { del?: boolean }) {
  for (const n of nodes) {
    if (n.nodeType === 3) {
      // dấu cách không ngắt THẬT (Ctrl+Shift+Space, tệp Word) giữ nguyên; dấu   trình duyệt/bộ đọc chèn để giữ nhiều dấu cách
      // liền nhau (cạnh một dấu cách thường, hoặc ở đầu/cuối nút chữ) → dấu cách thường như Word
      const raw = n.textContent ?? '';
      let t = raw.replace(/ /g, (_m, i: number) => (i === 0 || i === raw.length - 1 || raw[i - 1] === ' ' || raw[i + 1] === ' ' ? ' ' : ' '));
      if (!t) continue;
      // bỏ xuống dòng/thụt lề của HTML (không phải khoảng trắng người dùng gõ)
      t = t.replace(/[\r\n\t]+/g, ' ');
      const text = f.href ? `<w:hyperlink ${f.href.startsWith('#') ? `w:anchor="${esc(f.href.slice(1))}"` : `r:id="${addRel(c, REL('hyperlink'), f.href, true)}"`}>${runXml(t, f, rev.del)}</w:hyperlink>` : runXml(t, f, rev.del);
      out.xml.push(text); out.hasText = true; continue;
    }
    if (n.nodeType !== 1) continue;
    const el = n as HTMLElement;
    const tag = el.tagName.toLowerCase();
    if (tag === 'br') { if (c.skipBr?.has(el)) continue; out.xml.push(`<w:r>${rPrXml(f)}<w:br/></w:r>`); continue; }
    if (tag === 'img') { out.xml.push(imageXml(c, el, f)); out.hasText = true; continue; }
    if (tag === 'script' || tag === 'style') continue;
    const cls = el.classList;
    if (cls.contains('tabst')) { out.xml.push(`<w:r>${rPrXml(f)}<w:tab/></w:r>`); continue; }
    // ký hiệu phông Symbol/Wingdings (docx-read symHtml): ghi lại đúng mã ký tự của phông như Word (w:sym)
    // ký tự phông Symbol/Wingdings: đọc từ chữ thường (w:t + rFonts) → ghi lại đúng chữ gốc với phông đó; từ w:sym → ghi w:sym
    if (cls.contains('sym') && el.dataset.symu) { out.xml.push(runXml(String.fromCodePoint(parseInt(el.dataset.symu, 16)), f, rev.del)); out.hasText = true; continue; }
    if (cls.contains('sym') && el.dataset.symt) { out.xml.push(runXml(String.fromCodePoint(parseInt(el.dataset.symt, 16)), { ...f, font: el.dataset.symf ?? 'Symbol' }, rev.del)); out.hasText = true; continue; }
    if (cls.contains('sym') && el.dataset.symc) { out.xml.push(`<w:r>${rPrXml(f)}<w:sym w:font="${escT(el.dataset.symf ?? "Symbol")}" w:char="${escT(el.dataset.symc)}"/></w:r>`); out.hasText = true; continue; }
    if (cls.contains('eq')) {
      // phương trình: chưa sửa → XML gốc; đã sửa/mới → OMML dựng từ dạng tuyến tính
      const lin = el.getAttribute('data-lin') ?? ''; const disp = cls.contains('disp'); const jc = el.getAttribute('data-jc') ?? '';
      if (!lin.trim()) continue;
      const k = el.getAttribute('data-kobj'); const orig = k ? c.m.objs?.[k] : undefined;
      out.xml.push(orig && el.getAttribute('data-orig') === eqSig(lin, disp, jc) ? orig : ommlOf(lin, disp, jc));
      out.hasText = true; continue;
    }
    if (cls.contains('kobj')) { const k = el.getAttribute('data-kobj'); const xml = k ? c.m.objs?.[k] : undefined; if (xml) out.xml.push(xml.startsWith('<m:') || xml.startsWith('<w:sdt') || xml.startsWith('<w:subDoc') ? xml : `<w:r>${rPrXml(f)}${xml}</w:r>`); else out.xml.push(runXml(el.textContent ?? '', f)); out.hasText = true; continue; }
    if (cls.contains('fnref')) { const id = ++c.fnUsed; out.xml.push(`<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`); continue; }
    if (cls.contains('mf') && el.getAttribute('data-mf')) {
      // trường trộn thư: luôn ghi «Tên» (giá trị xem trước không ghi vào tệp), giữ mã trường gốc nếu có
      const nm = el.getAttribute('data-mf')!;
      const instr = el.getAttribute('data-instr') || ` MERGEFIELD ${/\s/.test(nm) ? `"${nm}"` : nm} \\* MERGEFORMAT `;
      out.xml.push(`<w:fldSimple w:instr="${esc(instr)}">${runXml(`«${nm}»`, f)}</w:fldSimple>`);
      out.hasText = true; continue;
    }
    if (cls.contains('cite') && el.getAttribute('data-instr')) {
      // trích dẫn như Word: điều khiển nội dung w:citation bọc trường CITATION
      const instr = el.getAttribute('data-instr')!;
      out.xml.push(`<w:sdt><w:sdtPr><w:id w:val="${100000 + ++c.bookmarkId}"/><w:citation/></w:sdtPr><w:sdtContent><w:fldSimple w:instr=" ${esc(instr)} ">${runXml(el.textContent ?? '', f) || '<w:r><w:t/></w:r>'}</w:fldSimple></w:sdtContent></w:sdt>`);
      out.hasText = true; continue;
    }
    if (cls.contains('fld')) {
      const instr = el.getAttribute('data-instr') ?? ({ PAGE: 'PAGE', PAGES: 'NUMPAGES', DATE: 'DATE \\@ "dd/MM/yyyy"', TITLE: 'TITLE' } as Record<string, string>)[el.getAttribute('data-f') ?? ''] ?? '';
      const txt = el.textContent ?? '';
      const sub: Inline = { xml: [], hasText: false }; if (el.firstElementChild) inlineXml(c, Array.from(el.childNodes), f, sub, rev); // chữ trong trường mang định dạng riêng (đậm, màu, tô)
      const body = sub.xml.join('') || runXml(txt, f);
      if (instr) out.xml.push(`<w:fldSimple w:instr="${esc(instr)}">${body || '<w:r><w:t/></w:r>'}</w:fldSimple>`); else out.xml.push(body);
      out.hasText = true; continue;
    }
    if (cls.contains('cmt') && el.getAttribute('data-cid')) {
      const key = el.getAttribute('data-cid')!;
      // nhận xét trải trên nhiều đoạn, nhiều khúc chữ: một vùng từ dấu đầu tới dấu cuối
      const L = (c.cmtLeft ??= cmtCounts((c.m.cover ?? '') + c.m.html)), left = (L.get(key) ?? 1) - 1; L.set(key, left);
      let cm = c.cmts.find((x) => x.key === key); const first = !cm;
      if (!cm) { cm = { id: c.cmts.length, key }; c.cmts.push(cm); }
      if (first) out.xml.push(`<w:commentRangeStart w:id="${cm.id}"/>`);
      inlineXml(c, Array.from(el.childNodes), f, out, rev);
      if (left > 0) continue;
      out.xml.push(`<w:commentRangeEnd w:id="${cm.id}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${cm.id}"/></w:r>`);
      continue;
    }
    if (cls.contains('fc') && el.dataset.fo !== undefined) { // đổi định dạng có theo dõi (fmt-track.ts) → w:rPrChange với định dạng cũ
      const t = document.createElement('template'); t.innerHTML = el.dataset.fo; let o: RunFmt = c.paraF ?? {}; for (let e = t.content.firstElementChild; e; e = e.firstElementChild) o = fmtFromEl(e, o);
      inlineXml(c, Array.from(el.childNodes), { ...f, chg: `<w:rPrChange w:id="@@CHG@@" w:author="${esc(el.dataset.author || 'P.Office')}" w:date="${esc((el.dataset.time || new Date().toISOString().slice(0, 16)) + ':00Z')}">${rPrXml({ ...o, chg: undefined }) || '<w:rPr/>'}</w:rPrChange>` }, out, rev);
      continue;
    }
    if (tag === 'ins' || tag === 'del') {
      const au = el.getAttribute('data-author') ?? 'P.Office';
      const date = (el.getAttribute('data-time') ?? new Date().toISOString().slice(0, 16)) + ':00Z';
      const sub: Inline = { xml: [], hasText: false };
      inlineXml(c, Array.from(el.childNodes), f, sub, { del: tag === 'del' });
      const wrap = (xs: string[]) => { if (xs.length) out.xml.push(`<w:${tag} w:id="${++c.revId}" w:author="${esc(au)}" w:date="${esc(date)}">${xs.join('')}</w:${tag}>`); };
      // người khác gõ vào giữa chữ đã thêm có theo dõi: Word tách thành ba đoạn w:ins liền nhau, không lồng w:ins trong w:ins
      let run: string[] = [];
      if (tag === 'ins') for (const x of sub.xml) { if (x.startsWith('<w:ins ')) { wrap(run); run = []; out.xml.push(x); } else run.push(x); }
      else run = sub.xml;
      if (run.length || !sub.xml.length) wrap(run.length ? run : ['']);
      out.hasText ||= sub.hasText; continue;
    }
    if (tag === 'a' && el.id && !el.getAttribute('href')) {
      const id = c.bookmarkId++;
      // dấu trang bao trọn đoạn (đích của tham chiếu chéo): kết thúc ở cuối đoạn để Word lấy chữ cả đoạn khi cập nhật trường REF
      if (el.getAttribute('data-span') === '1' && c.bmEnds) { out.xml.push(`<w:bookmarkStart w:id="${id}" w:name="${esc(el.id)}"/>`); c.bmEnds.push(`<w:bookmarkEnd w:id="${id}"/>`); }
      else out.xml.push(`<w:bookmarkStart w:id="${id}" w:name="${esc(el.id)}"/><w:bookmarkEnd w:id="${id}"/>`);
      continue;
    }
    if (tag === 'a' && cls.contains('xref') && (el.getAttribute('href') ?? '').startsWith('#')) {
      // tham chiếu chéo → trường REF / PAGEREF có \h (Ctrl+bấm trong Word nhảy tới đích, F9 cập nhật); đích không tính lại được bằng
      // trường (dấu trang không bao trọn đoạn, đoạn không có số tự động) → liên kết thường tới dấu trang, chữ giữ nguyên
      let name = ''; try { name = decodeURIComponent(el.getAttribute('href')!.slice(1)); } catch { name = el.getAttribute('href')!.slice(1); }
      const what = (el.getAttribute('data-xref') ?? 'keep') as XrefWhat;
      const dest = xrefDest(el.closest('.ed') ?? (el.getRootNode() as ParentNode), name);
      const okFld = !!el.getAttribute('data-instr') || what === 'page' || (!!dest?.block && (what === 'num' ? !!(dest.block.dataset.sn ?? dest.block.dataset.hn) : what === 'text' && dest.whole));
      if (okFld && /^[\w.\-]+$/.test(name)) {
        const instr = el.getAttribute('data-instr') ? ` ${el.getAttribute('data-instr')!.trim()} ` : xrefInstr(name, what);
        const sub: Inline = { xml: [], hasText: false };
        inlineXml(c, Array.from(el.childNodes), { ...f, href: undefined, rStyle: undefined }, sub, rev);
        const rp = rPrXml({ ...f, href: undefined, rStyle: undefined });
        out.xml.push(`<w:r>${rp}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rp}<w:instrText xml:space="preserve">${esc(instr)}</w:instrText></w:r><w:r>${rp}<w:fldChar w:fldCharType="separate"/></w:r>${sub.xml.join('')}<w:r>${rp}<w:fldChar w:fldCharType="end"/></w:r>`);
        out.hasText ||= sub.hasText; continue;
      }
    }
    if (cls.contains('chart')) { out.xml.push(putAlt(chartRunXml(c, el, f), el)); continue; }
    if (cls.contains('wsh')) {
      // hình vẽ Word (đường thẳng, hình khối, hộp văn bản, nhóm): chưa sửa → XML gốc; sửa → vá; mới → wps
      const k = el.getAttribute('data-kobj') ?? '';
      const dup = !!k && (c.usedK ??= new Set()).has(k); if (k) c.usedK!.add(k);
      const sg = smartToGroup(el, k ? c.m.objs?.[k] : undefined, { nextId: () => (c.shapeId = (c.shapeId ?? 9000) + 1), txXml: () => '' }, (q) => { const o: Inline = { xml: [], hasText: false }; inlineXml(c, [q], { ...f, href: undefined }, o, rev); return stripMarks(o.xml.join('')); });
      if (sg) { out.xml.push(`<w:r>${rPrXml({ ...f, href: undefined })}${putAlt(sg, el)}</w:r>`); out.hasText = true; continue; }
      const x = shapeXml(el, { addImg: (src) => imgRel(c, src), orig: k ? c.m.objs?.[k] : undefined, dup, nextId: () => (c.shapeId = (c.shapeId ?? 9000) + 1), txXml: (h) => { const o: string[] = []; bodyXml(c, h, o); return stripMarks(o.join('')); } /* chữ trong hình: XML của hình tự giữ bản gốc, không mang dấu giữ nguyên văn (ký tự điều khiển làm hỏng XML khi vá vào hình gốc) */ });
      if (x) { out.xml.push(`<w:r>${rPrXml({ ...f, href: undefined })}${putAlt(x, el)}</w:r>`); out.hasText = true; }
      continue;
    }
    if (cls.contains('obj-group')) {
      // Nhóm ảnh/hình: một nhóm Word (wpg). Có con không nhóm được trong tệp (biểu đồ…) → ghi rời từng con đúng chỗ đang thấy
      const med = c.media.length, x = groupXml(el, { nextId: () => (c.shapeId = (c.shapeId ?? 9000) + 1), txXml: () => '' }, (k) => { const o: Inline = { xml: [], hasText: false }; inlineXml(c, [k], { ...f, href: undefined }, o, rev); return stripMarks(o.xml.join('')); });
      if (x) { out.xml.push(`<w:r>${rPrXml({ ...f, href: undefined })}${putAlt(x, el)}</w:r>`); out.hasText = true; continue; }
      c.media.length = med;
      let ga: ShapeAnc | null = null; try { ga = JSON.parse(el.dataset.anc ?? ''); } catch { ga = null; }
      for (const k0 of Array.from(el.children)) {
        const k = k0.cloneNode(true) as HTMLElement;
        if (ga) { k.dataset.wrap = 'front'; k.dataset.anc = JSON.stringify({ ...ga, ha: undefined, va: undefined, px: undefined, py: undefined, x: ga.x + (parseFloat(k.style.left) || 0), y: ga.y + (parseFloat(k.style.top) || 0) }); }
        inlineXml(c, [k], f, out, rev);
      }
      continue;
    }
    if (cls.contains('shape') || tag === 'svg') { out.xml.push(''); continue; }
    if (isBlockTag(tag)) { // khối lồng trong dòng (hiếm) → nội dung nối tiếp
      inlineXml(c, Array.from(el.childNodes), f, out, rev); continue;
    }
    inlineXml(c, Array.from(el.childNodes), fmtFromEl(el, f), out, rev);
  }
}

/* ---------- đoạn ---------- */
/** Điểm dừng tab của đoạn (data-tabs, cm) → w:tabs */
function tabsXml(json: string | null): string {
  if (!json) return '';
  let list: { pos: number; align: string; leader: string }[] = [];
  try { list = JSON.parse(json); } catch { return ''; }
  if (!Array.isArray(list) || !list.length) return '';
  return `<w:tabs>${list.map((t) => `<w:tab w:val="${t.align === 'center' ? 'center' : t.align === 'right' ? 'right' : 'left'}"${t.leader && t.leader !== 'none' ? ` w:leader="${t.leader === 'dots' ? 'dot' : t.leader === 'dash' ? 'hyphen' : 'underscore'}"` : ''} w:pos="${Math.round((+t.pos || 0) * 566.929)}"/>`).join('')}</w:tabs>`;
}
type ParaOpts = { style?: string; numId?: number; ilvl?: number; extraPPr?: string; sectPr?: string };
/** Dấu đoạn thêm/xóa có theo dõi (data-pm – writer/track.ts) → w:pPr/w:rPr/w:ins|w:del như Word */
function markRevXml(c: Ctx, el: HTMLElement | null): string {
  const k = el?.dataset.pm; if (!el || (k !== 'ins' && k !== 'del')) return '';
  const date = (el.dataset.pmt || new Date().toISOString().slice(0, 16)) + ':00Z';
  return `<w:rPr><w:${k} w:id="${++c.revId}" w:author="${esc(el.dataset.pma || 'P.Office')}" w:date="${esc(date)}"/></w:rPr>`;
}
const FLD_END = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
/** khóa XML gốc của phần tử (data-ox do docx-read đánh số) */
const oxOf = (el: Element | null, kind: string): string | undefined => { const k = el?.getAttribute('data-ox'); return k ? kind + k : undefined; };
const keepAs = (key: string | undefined, xml: string) => (key ? mark(key, xml) : xml);
/** Đổi định dạng đoạn có theo dõi (data-pf – fmt-track.ts) → w:pPrChange với w:pPr cũ */
function pPrChgXml(c: Ctx, el: HTMLElement | null): string {
  if (!el?.dataset.pf) return '';
  let o: { t: string; c?: string; s?: string; a?: Record<string, string>; l?: string[]; x?: string }; try { o = JSON.parse(el.dataset.pf); } catch { return ''; }
  let old = o.x;
  if (old) { const n = /<w:numId w:val="(\d+)"/.exec(old)?.[1]; if (n && n !== '0' && !c.existingNums.has(n)) old = old.replace(/<w:numPr>[\s\S]*?<\/w:numPr>/, ''); }
  else {
    const e = document.createElement(o.t); if (o.c) e.className = o.c; if (o.s) e.setAttribute('style', o.s); for (const [k, v] of Object.entries(o.a ?? {})) e.setAttribute(k, v);
    const op: ParaOpts = { style: styleOfBlock(e), ...headOpts(c, e) };
    if (o.t === 'li') { const t = document.createElement('template'); t.innerHTML = o.l?.[0] ?? '<ul></ul>'; op.style = liStyle(e); op.numId = numIdFor(c, t.content.firstElementChild as HTMLElement); op.ilvl = Math.max(0, (o.l?.length ?? 1) - 1); }
    old = pPrXml(c, e, op).replace(/<w:rPr>[\s\S]*?<\/w:rPr>/, '') || '<w:pPr/>';
  }
  return `<w:pPrChange w:id="${++c.revId}" w:author="${esc(el.dataset.pfa || 'P.Office')}" w:date="${esc((el.dataset.pft || new Date().toISOString().slice(0, 16)) + ':00Z')}">${old}</w:pPrChange>`;
}
function pPrXml(c: Ctx, el: HTMLElement | null, o: ParaOpts): string {
  let x = '';
  if (o.style) x += `<w:pStyle w:val="${esc(o.style)}"/>`;
  // thứ tự phần tử theo lược đồ CT_PPr: pStyle, keepNext, keepLines, pageBreakBefore, …, numPr, …, pBdr, shd, tabs, …, spacing, ind, contextualSpacing, …, jc
  // đoạn tắt đánh số của kiểu (numId 0) giữ nguyên khi lưu
  // đoạn đánh số theo kiểu sau chỗ Đánh số lại: numId tạm @@NRG<nhóm>@@, thay bằng w:num mới (startOverride) khi đã biết numId của kiểu
  const nrg = el && o.numId === undefined && o.style && el.dataset.nrg ? el.dataset.nrg : undefined;
  if (nrg && el!.dataset.nstart !== undefined) (c.nrg ??= new Map()).set(nrg, { style: o.style!, lvl: +(el!.dataset.nlv ?? 0), start: parseInt(el!.dataset.nstart, 10) || 1 });
  // đoạn đánh số theo kiểu ở cấp khác cấp của kiểu (Tăng thụt lề): numPr cùng danh sách của kiểu, ilvl riêng – numId tạm @@NST<kiểu>@@
  const nst = !nrg && el && o.numId === undefined && o.style && el.dataset.nlvl !== undefined && !el.hasAttribute('data-nonum') ? el.dataset.nlvl : undefined;
  const num = o.numId !== undefined ? `<w:numPr><w:ilvl w:val="${o.ilvl ?? 0}"/><w:numId w:val="${o.numId}"/></w:numPr>` : nst !== undefined ? `<w:numPr><w:ilvl w:val="${nst}"/><w:numId w:val="@@NST${esc(o.style!)}@@"/></w:numPr>` : nrg ? `<w:numPr><w:ilvl w:val="${el!.dataset.nlv ?? 0}"/><w:numId w:val="@@NRG${nrg}@@"/></w:numPr>` : el?.hasAttribute('data-nonum') ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>' : '';
  const st = el?.style;
  if (!el) x += num;
  if (el) {
    if (el.getAttribute('data-keep') === '1' || /^H[1-6]$/.test(el.tagName)) x += '<w:keepNext/>';
    else if (el.getAttribute('data-keep') === '0') x += '<w:keepNext w:val="0"/>'; // tắt "giữ với đoạn sau" của kiểu
    if (el.getAttribute('data-pbb') === '1' || st?.pageBreakBefore === 'always' || st?.breakBefore === 'page') x += '<w:pageBreakBefore/>';
    if (el.getAttribute('data-wc') === '0') x += '<w:widowControl w:val="0"/>';
    x += num;
    const bd: string[] = [], cell = /^(TD|TH)$/.test(el.tagName); // chữ trần trong ô: viền, nền là của ô, không phải của đoạn
    if (!cell) for (const side of ['top', 'left', 'bottom', 'right'] as const) {
      const bs = st?.getPropertyValue(`border-${side}-style`); const bw = cssLenPt(st?.getPropertyValue(`border-${side}-width`)); const bc = cssColorHex(st?.getPropertyValue(`border-${side}-color`));
      const bk = boxKind(el), kv = bk && (LINE_TO_WORD[bk.line] ?? 'single');
      if (bs && bs !== 'none' && bs !== 'hidden') bd.push(`<w:${side} w:val="${kv ? (side === 'top' || side === 'left' ? flipPair(kv) : kv) : CSS_TO_BORDER_VAL[bs] ?? 'single'}" w:sz="${bk ? bk.sz : Math.max(2, Math.round(((bw ?? 0.75) * 8) / (bs === 'double' ? 3 : 1)))}" w:space="${Math.max(0, Math.min(31, Math.round(cssLenPt(st?.getPropertyValue(`padding-${side}`)) ?? (side === 'top' || side === 'bottom' ? 1 : 4))))}" w:color="${bc ?? '000000'}"/>`);
    }
    { const m = cell ? null : /^([\d.]+)pt (\w+) #?(\w+)(?:,([\d.]+))?$/.exec(el.dataset.bxb ?? ''); if (m) bd.push(`<w:between w:val="${CSS_TO_BORDER_VAL[m[2]] ?? 'single'}" w:sz="${Math.max(2, Math.round((+m[1] * 8) / (m[2] === 'double' ? 3 : 1)))}" w:space="${Math.round(+(m[4] ?? 1))}" w:color="${m[3].toUpperCase()}"/>`); }
    if (bd.length) x += `<w:pBdr>${bd.join('')}</w:pBdr>`;
    const bg = cell ? null : cssColorHex(st?.backgroundColor); if (bg) x += `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`;
    x += tabsXml(el.getAttribute('data-tabs'));
    const before = cssLenPt(st?.marginTop), after = cssLenPt(st?.marginBottom);
    const lh = st?.lineHeight;
    let sp = '';
    // khoảng cách "Tự động" đọc từ Word (data-asp): còn 14 pt thì ghi lại số gốc kèm cờ, đã đổi thì tắt cờ để Word dùng số mới
    const asp = (el.getAttribute('data-asp') ?? '').split(' ').filter(Boolean);
    const auto = (tag: string, v: number | undefined, name: string) => {
      const o = asp.find((x) => x[0] === tag);
      if (!o) return v !== undefined ? ` w:${name}="${ptToTw(v)}"` : '';
      return v === undefined || Math.abs(v - 14) < 0.05 ? ` w:${name}="${ptToTw(+o.slice(1))}" w:${name}Autospacing="1"` : ` w:${name}="${ptToTw(v)}" w:${name}Autospacing="0"`;
    };
    sp += auto('b', before, 'before') + auto('a', after, 'after');
    if (lh && lh !== 'normal') {
      const n = lhWord(lh, c.lhf);
      // trình duyệt ghi lại max(1.2em, 24pt) thành max(1.2em, 32px)
      const least = lh.match(/^max\(\s*[\d.]+em\s*,\s*([\d.]+)(pt|px)\s*\)$/);
      if (n !== null) sp += ` w:line="${Math.round(n * 240)}" w:lineRule="auto"`;
      else if (least) sp += ` w:line="${ptToTw(+least[1] * (least[2] === 'px' ? 0.75 : 1))}" w:lineRule="atLeast"`;
      else { const pt = cssLenPt(lh); if (pt) sp += ` w:line="${ptToTw(pt)}" w:lineRule="exact"`; }
    }
    if (sp) x += `<w:spacing${sp}/>`;
    // viền trái/phải của Word nằm ngoài vùng chữ: docx-read lùi lề ra (data-bxl/bxr) → cộng trả để w:ind đúng thụt lề gốc
    const bxl = el?.dataset.bxl && st?.borderLeftStyle && st.borderLeftStyle !== 'none' ? +el.dataset.bxl : 0, bxr = el?.dataset.bxr && st?.borderRightStyle && st.borderRightStyle !== 'none' ? +el.dataset.bxr : 0;
    const ml0 = cssLenPt(st?.marginLeft), mr0 = cssLenPt(st?.marginRight), ti = cssLenPt(st?.textIndent);
    const ml = ml0 !== undefined ? +(ml0 + bxl).toFixed(2) : ml0, mr = mr0 !== undefined ? +(mr0 + bxr).toFixed(2) : mr0;
    let ind = '';
    if (ml !== undefined && o.numId === undefined) ind += ` w:left="${ptToTw(ml)}"`;
    if (mr !== undefined) ind += ` w:right="${ptToTw(mr)}"`;
    if (ti !== undefined && o.numId === undefined) ind += ti < 0 ? ` w:hanging="${ptToTw(-ti)}"` : ` w:firstLine="${ptToTw(ti)}"`;
    if (o.numId !== undefined && !el.dataset.lt && ml !== undefined && el.parentElement?.hasAttribute('data-num') && el.parentElement.closest('[data-bu-edit]')) ind += ` w:left="${ptToTw(ml)}" ${(ti ?? 0) > 0 ? `w:firstLine="${ptToTw(ti!)}"` : `w:hanging="${ptToTw(-(ti ?? 0))}"`}`; // đổi kiểu số của danh sách trong tệp: vị trí giữ như cũ
    if (o.numId !== undefined && el.dataset.lt) ind += ` w:left="${el.dataset.lt}" ${+(el.dataset.lh ?? 0) < 0 ? `w:firstLine="${-+el.dataset.lh!}"` : `w:hanging="${el.dataset.lh ?? 0}"`}`; // mục danh sách đã chỉnh vị trí số/chữ
    if (!ind && c.normalTi && /^T[DH]$/.test(el.tagName)) ind = ' w:firstLine="0"';
    if (ind) x += `<w:ind${ind}/>`;
    if (el.getAttribute('data-csp')) x += '<w:contextualSpacing/>';
    else if (el.tagName === 'LI' && o.style === 'ListParagraph') x += el.closest('ul, ol')?.hasAttribute('data-num') ? '<w:contextualSpacing w:val="0"/>' : '<w:contextualSpacing/>'; // kiểu List Paragraph bỏ khoảng cách giữa các mục; mục đang hiện có khoảng cách thì ghi rõ
    // chữ đặt thẳng trong ô bảng hiện căn trái, không theo Normal (tài liệu mới: Normal căn đều)
    const ta = st?.textAlign || el.getAttribute('align') || (/^T[DH]$/.test(el.tagName) && c.normalJc ? 'left' : '');
    if (ta) x += `<w:jc w:val="${ta === 'center' ? 'center' : ta === 'right' || ta === 'end' ? 'right' : ta === 'justify' ? 'both' : 'left'}"/>`;
    const ol = el.getAttribute('data-outline'); if (ol && !o.style?.startsWith('Heading')) x += `<w:outlineLvl w:val="${Math.max(0, Math.min(8, +ol - 1))}"/>`;
  }
  if (o.extraPPr) x += o.extraPPr;
  // định dạng dấu đoạn gốc (cỡ, phông, đậm… của dòng trống) + dấu sửa đổi của dấu đoạn
  const rev = markRevXml(c, el); let mrpr = el?.getAttribute('data-mrpr') ?? '';
  // đoạn trống chưa có định dạng dấu đoạn mà đang hiện cỡ/phông riêng (ô của hàng vừa chèn, đoạn mới Enter): ghi vào dấu đoạn, không thì
  // mở lại dòng trống trở về cỡ Normal
  if (!mrpr && el && !(el.textContent ?? '').replace(/[\s\u200b]/g, '') && !el.querySelector('img, .eq, .kobj, .chart, .shape')) {
    const ff = el.style?.fontFamily?.split(',')[0].replace(/["']/g, '').trim(), sz = cssLenPt(el.style?.fontSize ?? '');
    if (ff) mrpr += `<w:rFonts w:ascii="${esc(ff)}" w:hAnsi="${esc(ff)}" w:cs="${esc(ff)}"/>`;
    if (sz) { const h = Math.round(sz * 2); mrpr += `<w:sz w:val="${h}"/><w:szCs w:val="${h}"/>`; }
  }
  if (rev || mrpr) x += `<w:rPr>${rev.replace(/^<w:rPr>|<\/w:rPr>$/g, '')}${mrpr.replace(/ xmlns:w="[^"]*"/g, '')}</w:rPr>`;
  if (o.sectPr) x += o.sectPr;
  x += pPrChgXml(c, el);
  return x ? `<w:pPr>${x}</w:pPr>` : '';
}
/** <br> cuối cùng của đoạn mà sau nó không còn chữ/đối tượng: trình duyệt dùng làm chỗ giữ dòng (đoạn trống "<p><br></p>",
 *  hoặc dòng cuối kết thúc bằng xuống dòng mềm) và KHÔNG tạo thêm dòng. Ghi thành w:br thì Word hiện thêm một dòng trống
 *  (đoạn trống thành hai dòng – góp ý 17/12: bảng ký tên dài gấp đôi sau khi lưu). */
export function trailingBr(nodes: Node[]): Node | null {
  for (let i = nodes.length - 1; i >= 0; i--) {
    const n = nodes[i];
    if (n.nodeType === 3) { if ((n.textContent ?? '').replace(/[\u200b\ufeff]/g, '').length) return null; continue; }
    if (n.nodeType !== 1) continue;
    const e = n as HTMLElement; const t = e.tagName.toLowerCase();
    if (t === 'br') return n;
    if (e.classList.contains('pg-gap') || e.classList.contains('bm') || (t === 'a' && !e.childNodes.length)) continue;
    // khung định dạng (span, b, i, u, font, a…) bọc ở cuối đoạn: xét tiếp bên trong
    if (/^(span|b|strong|i|em|u|s|strike|font|a|sub|sup|mark|small|big|ins|del)$/.test(t) && !e.matches('.tabst, .fld, .eq, .chart, .shape, .kobj, .fnref, .mf, .cite')) {
      const r = trailingBr(Array.from(e.childNodes)); if (r) return r;
      if ((e.textContent ?? '').replace(/[\u200b\ufeff]/g, '').length || e.querySelector('img, .tabst, .fld, .eq, .chart, .shape, .kobj, .fnref, .mf, .cite')) return null;
      continue;
    }
    return null;
  }
  return null;
}
function paraXml(c: Ctx, el: HTMLElement | null, nodes: Node[], o: ParaOpts, f: RunFmt = {}): string {
  // đoạn nối liền do dấu đoạn ẩn của Word (span.hpm): tách lại thành đoạn riêng với w:pPr gốc
  const hp = nodes.findIndex((n) => n.nodeType === 1 && (n as Element).classList.contains('hpm') && (n as Element).hasAttribute('data-ppr'));
  if (hp >= 0) {
    const head: Inline = { xml: [], hasText: false };
    inlineXml(c, nodes.slice(0, hp), el ? fmtFromEl(el, f) : f, head, {});
    return `<w:p>${(nodes[hp] as Element).getAttribute('data-ppr')}${head.xml.join('')}</w:p>` + paraXml(c, el, nodes.slice(hp + 1), o, f);
  }
  const inl: Inline = { xml: [], hasText: false };
  const tb = trailingBr(nodes); if (tb) (c.skipBr ??= new Set()).add(tb);
  const ends0 = c.bmEnds; c.bmEnds = [];
  c.paraF = el ? fmtFromEl(el, f) : f;
  inlineXml(c, nodes, c.paraF, inl, {});
  const bmEnds = c.bmEnds.join(''); c.bmEnds = ends0;
  // Đoạn/đề mục/chú thích có id → bookmark cùng tên để tham chiếu chéo, liên kết trong tài liệu nhảy tới được
  const bmName = el?.id && el.tagName !== 'A' ? el.id : el ? c.tocBm?.get(el) : undefined;
  const bm = bmName ? c.bookmarkId++ : -1;
  // Chặn tác giả: đoạn chỉ người chặn được sửa (w:permStart w:ed như vùng ngoại lệ của Word)
  const blk = el?.getAttribute('data-blk'); const pm = blk ? c.revId++ : -1;
  const isP = !!el && !/^(TD|TH)$/.test(el.tagName);
  const ppr = pPrXml(c, el, o);
  const tEnd = isP && el!.hasAttribute('data-tocend') && !!el!.previousElementSibling?.matches('.toc'); // đoạn ngay sau mục lục: giữ dấu kết thúc trường TOC
  if (tEnd && el!.dataset.ox) c.raw?.tocEnd.add(parseInt(el!.dataset.ox, 10));
  return keepAs(isP ? oxOf(el, 'p') : undefined, `<w:p>${isP && el!.dataset.ox ? mark('x' + el!.dataset.ox.replace(/:.*/, ''), ppr) : ppr}${tEnd ? extra(FLD_END) : ''}${bm >= 0 ? extra(`<w:bookmarkStart w:id="${bm}" w:name="${esc(bmName!)}"/>`) : ''}${pm >= 0 ? `<w:permStart w:id="${pm}" w:ed="${esc(blk!)}"/>` : ''}${inl.xml.join('')}${bmEnds}${bm >= 0 ? extra(`<w:bookmarkEnd w:id="${bm}"/>`) : ''}${pm >= 0 ? `<w:permEnd w:id="${pm}"/>` : ''}</w:p>`);
}
/** Chữ hoa lớn đầu đoạn: Word để chữ cái đầu ở một đoạn riêng có khung (w:framePr w:dropCap) đứng ngay trước đoạn. Tách chữ cái khỏi el, trả về đoạn khung ('' = không tách được) */
function dropCapXml(c: Ctx, el: HTMLElement, inh: RunFmt): string {
  const w = el.ownerDocument.createTreeWalker(el, 5, { acceptNode: (n) => (n.nodeType === 1 ? ((n as Element).getAttribute('contenteditable') === 'false' || (n as Element).classList.contains('fnref') ? 2 : 3) : 1) });
  let t = w.nextNode() as Text | null; while (t && !t.data.replace(/[\u200b\ufeff]/g, '')) t = w.nextNode() as Text | null;
  const m = t && /^[\u200b\ufeff]*(["“‘(]?\p{L}\p{M}*|\d)/u.exec(t.data); if (!t || !m) return '';
  let f = inh; const up: HTMLElement[] = []; for (let e = t.parentElement; e; e = e.parentElement) { up.unshift(e); if (e === el) break; }
  for (const e of up) f = fmtFromEl(e, f);
  t.data = t.data.slice(m[0].length);
  // chưa đổi so với tệp mở ra: nguyên văn đoạn khung của Word (đúng phông, cỡ, vị trí)
  const k = el.dataset.dc, o = k ? c.m.objs?.[k] : undefined;
  if (o && el.dataset.dct === m[1]) return o;
  const d = (c.m as unknown as { defaults?: { size: number; lh: number } }).defaults, lines = Math.max(2, Math.min(10, parseInt(el.style.getPropertyValue('--dcl'), 10) || 3));
  const size = f.size ?? d?.size ?? 13, lhs = el.style.lineHeight, L = /pt$/.test(lhs) ? parseFloat(lhs) : size * (/^[\d.]+$/.test(lhs) ? +lhs : d?.lh ?? 1.15);
  const big = Math.round((((lines - 1) * L) / 0.66 + size) * 2) / 2;
  return `<w:p><w:pPr><w:keepNext/><w:framePr w:dropCap="drop" w:lines="${lines}" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/><w:spacing w:before="0" w:after="0" w:line="${Math.round(lines * L * 20)}" w:lineRule="exact"/><w:ind w:left="0" w:firstLine="0"/><w:jc w:val="left"/><w:textAlignment w:val="baseline"/></w:pPr><w:r>${rPrXml({ ...f, size: big, href: undefined }).replace(/<w:sz /, `<w:position w:val="-${Math.round(big * 0.19)}"/><w:sz `)}<w:t>${esc(m[1])}</w:t></w:r></w:p>`;
}
const styleOfBlock = (el: HTMLElement): string | undefined => {
  const t = el.tagName.toLowerCase();
  if (t === 'h1' && el.classList.contains('title')) return 'Title';
  if (/^h[1-6]$/.test(t)) return 'Heading' + t[1];
  if (el.classList.contains('caption')) return 'Caption';
  const ps = el.getAttribute('data-ps'); if (ps) return ps;
  if (t === 'blockquote') return 'Quote';
  // Heading 4–9: đoạn có cấp dàn ý, không gắn kiểu riêng
  const ol = +(el.getAttribute('data-outline') ?? 0); if (t === 'p' && ol >= 4 && ol <= 9 && !el.hasAttribute('data-olp')) return 'Heading' + ol;
  if (el.classList.contains('cv-agency') || el.classList.contains('cv-kicker') || el.classList.contains('cv-sub') || el.classList.contains('cv-place')) return undefined;
  return undefined;
};

/* ---------- danh sách ---------- */
/** Ký hiệu từng cấp của danh sách dấu đầu dòng: data-bu riêng của danh sách cấp đó, hoặc bộ theo cấp (bu-lv, data-bu1..3) */
function ulBullets(top: HTMLElement): (string | undefined)[] {
  const out: (string | undefined)[] = [];
  for (let i = 0; i < 3; i++) out[i] = top.getAttribute('data-bu' + (i + 1)) ?? undefined;
  const walk = (ul: Element, d: number) => {
    const b = ul.getAttribute('data-bu');
    if (b && d < 9) out[d] = b;
    ul.querySelectorAll(':scope > li > ul, :scope > ul').forEach((x) => walk(x, d + 1));
  };
  walk(top, 0);
  return out;
}
/** Dấu hiệu định dạng của một danh sách ở cấp d (khác nhau thì phải là hai định nghĩa đánh số) */
const listSigAt = (l: Element, d: number) => (l.tagName === 'UL' ? `u|${l.getAttribute('data-bu') ?? ''}|${l.getAttribute('data-buc') ?? ''}|${l.getAttribute('data-bup') ?? ''}` : `o|${l.closest('ol.ml-dec') ? 'm' : l.getAttribute('data-nf') ?? 'c' + (d % 3)}`);
/** sau số là dấu cách / không có gì (w:suff) của cấp, lấy theo mục đầu của danh sách */
const suffXml = (l?: Element) => { const li = l?.querySelector(':scope > li'), v = li?.getAttribute('data-suff') || (li?.getAttribute('data-wi') === 's' ? 'space' : ''); return v ? `<w:suff w:val="${v}"/>` : ''; };
/** ảnh làm dấu đầu dòng: ghi vào word/media, trả về số hiệu w:numPicBullet */
function buPicId(c: Ctx, src?: string): number | undefined {
  if (!src || c.basing) return undefined; const b = (c.buPics ??= { base: 0, l: [] }), i = b.l.findIndex((x) => x.src === src); if (i >= 0) return b.base + i;
  const dt = srcData(src); if (!dt || !/^image\/(png|jpeg|gif|svg\+xml|bmp|webp)$/.test(dt.mime)) return undefined;
  const ext = dt.mime.slice(6).replace('svg+xml', 'svg'); let path = `media/image${++c.mediaN}.${ext}`; while (c.m.keep && c.parts['word/' + path] !== undefined) path = `media/image${++c.mediaN}.${ext}`;
  c.media.push({ path: 'word/' + path, data: dt.bytes }); c.ctDefaults.add(ext); const [w, h] = imageSize(dt.bytes) ?? [1, 1]; b.l.push({ src, path, k: w / h || 1 }); return b.base + b.l.length - 1;
}
/** base: cấp của list trong cả danh sách (danh sách con khác kiểu với anh em cùng cấp được tách ra định nghĩa riêng) */
function numIdFor(c: Ctx, list: HTMLElement, base = 0): number {
  const keepId = list.getAttribute('data-num');
  if (keepId && c.existingNums.has(keepId) && !list.hasAttribute('data-bu-edit')) return +keepId;
  const buLv = list.tagName === 'UL' ? ulBullets(list) : [];
  const absId = c.nextAbs++;
  const lvls: string[] = [];
  const startAttr = parseInt(list.getAttribute('start') ?? '', 10);
  const start = !isNaN(startAttr) ? startAttr : 1;
  // danh sách con bắt đầu từ số khác 1 (phần sau của danh sách bị ngắt section/ngắt trang ở giữa)
  const subStart: number[] = [], at: (Element | undefined)[] = [];
  const walk = (l: Element, d: number) => {
    if (d > 8) return;
    at[d] ??= l;
    if (d > base && l.tagName === 'OL') { const v = parseInt(l.getAttribute('start') ?? '', 10); if (v > 1 && !subStart[d]) subStart[d] = v; }
    l.querySelectorAll(':scope > li > ul, :scope > li > ol, :scope > ul, :scope > ol').forEach((x) => walk(x, d + 1));
  };
  walk(list, base);
  for (let i = 0; i < 9; i++) {
    // cấp chưa dùng: theo loại của danh sách gốc
    const l = at[i] ?? (i < base ? undefined : list), isUl = (l ?? list).tagName === 'UL', multi = !isUl && !!(l ?? list).closest('ol.ml-dec');
    const buCol = cssColorHex(l?.getAttribute('data-buc') ?? list.getAttribute('data-buc') ?? '');
    const fmt = !isUl && at[i] ? (c.m.numFmts ?? []).find((x) => x.id === at[i]!.getAttribute('data-nf')) : undefined;
    let numFmt = 'decimal', text = `%${i + 1}.`, rpr = '';
    const picId = isUl ? buPicId(c, ulPicSrc(at[i])) : undefined;
    const bu = isUl ? (at[i]?.getAttribute('data-bu') || buLv[i - base]) : undefined;
    if (picId !== undefined) { numFmt = 'bullet'; text = '\uf0b7'; rpr = '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/><w:color w:val="auto"/></w:rPr>'; }
    else if (bu) { numFmt = 'bullet'; text = bu; rpr = buCol ? `<w:rPr><w:color w:val="${buCol}"/></w:rPr>` : ''; }
    else if (isUl) { numFmt = 'bullet'; const b = [['\uf0b7', 'Symbol'], ['o', 'Courier New'], ['\uf0a7', 'Wingdings']][i % 3]; text = b[0]; rpr = `<w:rPr><w:rFonts w:ascii="${b[1]}" w:hAnsi="${b[1]}" w:hint="default"/>${buCol ? `<w:color w:val="${buCol}"/>` : ''}</w:rPr>`; }
    else if (multi) text = Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join('.') + '.';
    else if (fmt) { numFmt = CSS_TO_NUMFMT[fmt.style] ?? 'decimal'; text = `${fmt.before.replace(/%/g, '')}%${i + 1}${fmt.after.replace(/%/g, '')}`; if (fmt.bold || fmt.color) rpr = `<w:rPr>${fmt.bold ? '<w:b/>' : ''}${fmt.color ? `<w:color w:val="${cssColorHex(fmt.color) ?? '000000'}"/>` : ''}</w:rPr>`; }
    else numFmt = ['decimal', 'lowerLetter', 'lowerRoman'][i % 3];
    const left = 720 * (i + 1) + (multi ? 180 * i : 0);
    lvls.push(`<w:lvl w:ilvl="${i}"><w:start w:val="${i === base ? start : subStart[i] ?? 1}"/><w:numFmt w:val="${numFmt}"/>${suffXml(at[i])}<w:lvlText w:val="${esc(text)}"/>${picId !== undefined ? `<w:lvlPicBulletId w:val="${picId}"/>` : ''}<w:lvlJc w:val="${fmt?.align === 'right' ? 'right' : 'left'}"/><w:pPr><w:ind w:left="${left}" w:hanging="${multi ? 540 : 360}"/></w:pPr>${rpr}</w:lvl>`);
  }
  c.absNums.push(`<w:abstractNum w:abstractNumId="${absId}"><w:multiLevelType w:val="${list.classList.contains('ml-dec') ? 'multilevel' : 'hybridMultilevel'}"/>${lvls.join('')}</w:abstractNum>`);
  const numId = c.nextNum++;
  c.nums.push(`<w:num w:numId="${numId}"><w:abstractNumId w:val="${absId}"/></w:num>`);
  (c.lvSig ??= new Map()).set(numId, at.map((l, d) => (l ? listSigAt(l, d) : '')));
  return numId;
}
/** Danh sách nhiều cấp nối với Heading 1–3 cho Đánh số đề mục tự động (Word tự sinh số, chạy liên tục) */
function headNumIdFor(c: Ctx): number | undefined {
  const sp = c.m.headNum ? extendSpec(c.m.headNum) : null;
  if (!sp) return undefined;
  if (c.headNumId !== undefined) return c.headNumId;
  // tệp mở ra chưa đổi cách đánh số đề mục: dùng lại đúng danh sách của tệp (không thêm danh sách mới mỗi lần lưu, đoạn đề mục giữ numPr gốc)
  const src = c.m.src;
  if (src?.headNumId && c.existingNums.has(src.headNumId) && JSON.stringify(c.m.headNum) === JSON.stringify(src.headNum)) return (c.headNumId = +src.headNumId);
  const absId = c.nextAbs++;
  const lvls = Array.from({ length: 9 }, (_, i) => {
    const l = sp.lv[i];
    const fmt = l ? CSS_TO_NUMFMT[l.fmt] ?? 'decimal' : 'decimal';
    const text = l ? l.text : Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join('.') + '.';
    // khoảng từ số đến chữ: Word dùng ký tự tab + thụt treo (số ở lề trái − treo); không đặt → một khoảng trắng
    const tw = (cm: number) => Math.round(cm * 566.929);
    const g = l?.gap, a = l?.at ?? 0;
    const suff = g === undefined && !l?.tab ? `<w:suff w:val="${l?.suff ?? 'space'}"/>` : '';
    const ind = g === undefined ? `<w:ind w:left="${tw(a)}" w:firstLine="0"/>` : `<w:tabs><w:tab w:val="num" w:pos="${tw(a + g)}"/></w:tabs><w:ind w:left="${tw(a + g)}" w:hanging="${tw(g)}"/>`;
    return `<w:lvl w:ilvl="${i}"><w:start w:val="${l?.start ?? 1}"/><w:numFmt w:val="${fmt}"/><w:pStyle w:val="Heading${i + 1}"/>${suff}<w:lvlText w:val="${esc(text)}"/><w:lvlJc w:val="left"/><w:pPr>${ind}</w:pPr></w:lvl>`;
  });
  c.absNums.push(`<w:abstractNum w:abstractNumId="${absId}"><w:multiLevelType w:val="multilevel"/>${lvls.join('')}</w:abstractNum>`);
  const numId = c.nextNum++;
  c.nums.push(`<w:num w:numId="${numId}"><w:abstractNumId w:val="${absId}"/></w:num>`);
  c.headNumId = numId;
  return numId;
}
/** w:lvl của một cấp đánh số theo kiểu (pStyle chỉ ở cấp của chính kiểu) */
function styleLvlXml(k: number, l: FullLv, styleId: string | null, jc?: string, suff?: string): string {
  const tw = (cm: number) => Math.round(cm * 566.929);
  const fmt = l.fmt === 'bullet' ? 'bullet' : CSS_TO_NUMFMT[l.fmt] ?? 'decimal';
  const text = l.fmt === 'bullet' ? l.sym || '•' : l.text;
  return `<w:lvl w:ilvl="${k}"><w:start w:val="${l.start}"/><w:numFmt w:val="${fmt}"/>${styleId ? `<w:pStyle w:val="${esc(styleId)}"/>` : ''}${suff ? `<w:suff w:val="${suff}"/>` : ''}<w:lvlText w:val="${esc(text)}"/><w:lvlJc w:val="${jc === 'right' || jc === 'center' ? jc : 'left'}"/><w:pPr><w:ind w:left="${tw(l.left)}" w:hanging="${tw(l.hang)}"/></w:pPr></w:lvl>`;
}
/** Danh sách nhiều cấp cho kiểu có đánh số/dấu đầu dòng (cấp của kiểu + các cấp con khi đoạn Tăng thụt lề, như Word). Nhiều kiểu cùng
    một danh sách (Đề mục 1., 1.1., 1.1.1.) thì chung một w:abstractNum, mỗi kiểu nối đúng cấp của nó – tách riêng là mất số cấp trên */
function styleNumIdFor(c: Ctx, sts: StyleDef[]): number {
  const absId = c.nextAbs++;
  const lvs = sts.map((s) => numLevels(s.para.num!, s.para)), at = (k: number) => sts.findIndex((s) => (s.para.num!.lvl ?? 0) === k);
  const lv = lvs[0].map((l, k) => { const i = at(k); return i < 0 ? styleLvlXml(k, l, null) : styleLvlXml(k, lvs[i][k], sts[i].id, sts[i].para.num!.jc, sts[i].para.num!.suff); });
  c.absNums.push(`<w:abstractNum w:abstractNumId="${absId}"><w:multiLevelType w:val="multilevel"/>${lv.join('')}</w:abstractNum>`);
  const numId = c.nextNum++;
  c.nums.push(`<w:num w:numId="${numId}"><w:abstractNumId w:val="${absId}"/></w:num>`);
  return numId;
}
/** Sửa đánh số của kiểu trong tệp Word: vá ngay danh sách sẵn có (kiểu dạng số, mẫu số, số bắt đầu, căn số) để các kiểu khác cùng danh
    sách vẫn đếm chung. null = danh sách không vá được */
function patchStyleList(x: string, s: StyleDef, others: StyleDef[]): string | null {
  const n = s.para.num!, base = n.lvl ?? 0;
  const abs = new RegExp(`<w:num w:numId="${n.nid}"[^>]*>\\s*<w:abstractNumId w:val="(\\d+)"`).exec(x)?.[1]; if (!abs) return null;
  const m = new RegExp(`<w:abstractNum\\b[^>]*w:abstractNumId="${abs}"[^>]*>[\\s\\S]*?</w:abstractNum>`).exec(x); if (!m || /<w:numStyleLink/.test(m[0])) return null;
  let a = m[0];
  const linked = new Set(others.filter((o) => o.id !== s.id && o.para.num && o.para.num.nid === n.nid).map((o) => o.para.num!.lvl ?? 0));
  numLevels(n, s.para).forEach((l, k) => {
    if (k !== base && (linked.has(k) || !n.lv?.[k])) return;
    const re = new RegExp(`<w:lvl\\b[^>]*w:ilvl="${k}"[^>]*>[\\s\\S]*?</w:lvl>`), o = re.exec(a)?.[0]; if (!o) return;
    const f = styleLvlXml(k, l, k === base ? s.id : null, k === base ? n.jc : undefined, k === base ? n.suff : undefined);
    const tag = (y: string, t: string) => new RegExp(`<w:${t}\\b[^>]*/>`).exec(y)?.[0] ?? '';
    const suffOf = (y: string) => /w:val="(space|nothing)"/.exec(tag(y, 'suff'))?.[1] ?? '', same = k !== base || suffOf(o) === (n.suff ?? '');
    if (same && ['start', 'numFmt', 'lvlText', 'lvlJc'].every((t) => /w:val="([^"]*)"/.exec(tag(o, t))?.[1] === /w:val="([^"]*)"/.exec(tag(f, t))?.[1])) return;
    let y = f;
    if (l.fmt !== 'bullet' && tag(o, 'numFmt') && !/w:val="bullet"/.test(tag(o, 'numFmt'))) { y = o; for (const t of ['start', 'numFmt', 'lvlText', 'lvlJc']) if (tag(y, t)) y = y.replace(tag(y, t), () => tag(f, t)); if (!same) { if (tag(y, 'suff')) y = y.replace(tag(y, 'suff'), ''); if (n.suff) y = y.replace(/<w:lvlText\b/, `<w:suff w:val="${n.suff}"/><w:lvlText`); } }
    a = a.replace(o, () => y);
  });
  return x.replace(m[0], () => a);
}
/** Ngắt trang vừa chèn: đặt vào cuối đoạn đứng trước như Word – để thành đoạn riêng thì mở lại có thêm một dòng trống trước chỗ ngắt */
const NEW_BRK = '<w:p><w:r><w:br w:type="page" /></w:r></w:p>', BRK = '<w:r><w:br w:type="page"/></w:r>';
function joinNewBrk(x: string): string {
  const s = x.split(NEW_BRK); let o = s[0];
  for (let i = 1; i < s.length; i++) {
    const p = o.endsWith('</w:p>') ? o.slice(Math.max(o.lastIndexOf('<w:p>'), o.lastIndexOf('<w:p '))) : '';
    o = (p && !/<w:sectPr[\s>]|<w:br w:type="page"/.test(p) ? `${o.slice(0, -6)}${BRK}</w:p>` : `${o}<w:p>${BRK}</w:p>`) + s[i];
  }
  return o;
}
const headOpts = (c: Ctx, el: HTMLElement): { numId?: number; ilvl?: number } => {
  // đề mục đánh số theo danh sách riêng của tệp (numPr tại đoạn) → ghi lại đúng numPr gốc
  const pn = el.getAttribute('data-pnum');
  if (pn && c.existingNums.has(pn) && el.tagName !== 'LI') return { numId: +pn, ilvl: +(el.getAttribute('data-pilvl') ?? 0) };
  if (!c.m.headNum || c.inCover || el.classList.contains('title') || el.hasAttribute('data-nonum')) return {};
  const ol = +(el.getAttribute('data-outline') ?? 0);
  const lvl = ol >= 1 && ol <= 9 ? ol : /^H[1-3]$/.test(el.tagName) ? +el.tagName[1] : 0;
  if (!lvl || el.tagName === 'LI') return {};
  const id = headNumIdFor(c);
  return id === undefined ? {} : { numId: id, ilvl: lvl - 1 };
};
/** kiểu của mục danh sách: kiểu gốc; mục của tệp vốn mang kiểu Normal (data-np) không ghi w:pStyle; mục tạo mới → List Paragraph như Word */
const liStyle = (li: Element) => li.getAttribute('data-ps') || (li.hasAttribute('data-np') ? undefined : 'ListParagraph');
/** cấp thật trong danh sách gốc của tệp: danh sách bắt đầu ngay ở cấp 2, hoặc nhảy từ cấp 1 sang cấp 3 */
const srcLvl = (c: Ctx, list: HTMLElement, lv: number) => { const n = list.getAttribute('data-num'), k = parseInt(list.getAttribute('data-ilvl') ?? '', 10); return n && c.existingNums.has(n) && !list.hasAttribute('data-bu-edit') && k > lv && k < 9 ? k : lv; };
function listXml(c: Ctx, list: HTMLElement, out: string[], numId?: number, ilvl0 = 0, inherited?: RunFmt) {
  // danh sách con khác kiểu với định nghĩa chung ở cấp này: dùng định nghĩa riêng
  { const g = numId === undefined ? undefined : c.lvSig?.get(numId)?.[ilvl0]; if (g !== undefined && g !== listSigAt(list, ilvl0)) numId = numIdFor(c, list, ilvl0); }
  const id = numId ?? numIdFor(c, list), ilvl = numId === undefined || list.getAttribute('data-num') === String(numId) ? srcLvl(c, list, ilvl0) : ilvl0;
  for (const li of Array.from(list.children)) {
    if (li.tagName.toLowerCase() !== 'li') { if (li.tagName.toLowerCase() === 'ol' || li.tagName.toLowerCase() === 'ul') listXml(c, li as HTMLElement, out, id, ilvl + 1, inherited); continue; }
    const own: Node[] = []; const nested: HTMLElement[] = []; const blocks: HTMLElement[] = [];
    for (const ch of Array.from(li.childNodes)) {
      const t = ch.nodeType === 1 ? (ch as Element).tagName.toLowerCase() : '';
      if (t === 'ol' || t === 'ul') nested.push(ch as HTMLElement);
      else if (t === 'table' || t === 'div' || t === 'p') blocks.push(ch as HTMLElement);
      else own.push(ch);
    }
    // giữ kiểu đoạn gốc của mục danh sách (List Bullet, List Number…), không thì List Paragraph như Word
    out.push(paraXml(c, li as HTMLElement, own, { style: liStyle(li), numId: id, ilvl }, inherited));
    for (const b of blocks) blockXml(c, b, out);
    for (const n of nested) listXml(c, n, out, id, ilvl + 1, inherited);
  }
}

/* ---------- bảng ---------- */
function cellBorders(st: CSSStyleDeclaration | undefined, tag: 'tcBorders' | 'tblBorders', diag?: string | null): string {
  if (!st) return '';
  const bd: string[] = [];
  for (const side of ['top', 'left', 'bottom', 'right'] as const) {
    const bs = st.getPropertyValue(`border-${side}-style`); const bw = cssLenPt(st.getPropertyValue(`border-${side}-width`)); const bc = cssColorHex(st.getPropertyValue(`border-${side}-color`));
    if (!bs) continue;
    bd.push(bs === 'none' || bs === 'hidden' ? `<w:${side} w:val="nil"/>` : `<w:${side} w:val="${CSS_TO_BORDER_VAL[bs] ?? 'single'}" w:sz="${bw === 1.125 ? 8 : Math.max(2, Math.round(((bw ?? 0.75) * 8) / (bs === 'double' ? 3 : 1)))}" w:space="0" w:color="${bc ?? '000000'}"/>`); // 1 pt đọc vào là 1,5 px (tròn nửa px)
  }
  // viền chéo của ô (Viền chéo xuống / lên)
  const dg = `w:val="single" w:sz="${Math.max(2, Math.round((parseFloat(st.getPropertyValue('--dgw')) || 0.5) * 8))}" w:space="0" w:color="${(st.getPropertyValue('--dgc').trim() || '#000000').slice(1).toUpperCase()}"/>`;
  if (diag === 'down' || diag === 'both') bd.push(`<w:tl2br ${dg}`);
  if (diag === 'up' || diag === 'both') bd.push(`<w:tr2bl ${dg}`);
  return bd.length ? `<w:${tag}>${bd.join('')}</w:${tag}>` : '';
}
function tableXml(c: Ctx, tbl: HTMLTableElement, out: string[]) {
  const rows = (Array.from(tbl.children).flatMap((x) => (x.tagName === 'TR' ? [x] : /^T(BODY|HEAD|FOOT)$/.test(x.tagName) ? Array.from(x.children).filter((r) => r.tagName === 'TR') : [])) as HTMLTableRowElement[]).filter((r) => !r.classList.contains('pg-gap'));
  if (!rows.length) return;
  // lưới cột
  let ncol = 0;
  for (const r of rows) { let n = 0; for (const td of Array.from(r.children)) n += +(td.getAttribute('colspan') ?? 1); ncol = Math.max(ncol, n); }
  const cols = Array.from(tbl.children).filter((x) => x.tagName === 'COLGROUP').flatMap((x) => Array.from(x.children).filter((c) => c.tagName === 'COL')) as HTMLElement[];
  const st = tbl.style;
  const wPct = st.width?.endsWith('%') ? parseFloat(st.width) : undefined;
  const wPt = cssLenPt(st.width);
  const totalTw = wPt ? ptToTw(wPt) : wPct ? Math.round((c.textWidthTw * wPct) / 100) : c.textWidthTw;
  let grid: number[] = [];
  if (cols.length === ncol) grid = cols.map((col) => { const w = cssLenPt(col.style.width); return w ? ptToTw(w) : 0; });
  if (grid.length !== ncol || grid.some((g) => !g)) {
    const first = rows[0]; const ws: number[] = []; let ok = true;
    for (const td of Array.from(first.children) as HTMLElement[]) { const w = cssLenPt(td.style.width); const span = +(td.getAttribute('colspan') ?? 1); if (!w || span > 1) { ok = false; break; } ws.push(ptToTw(w)); }
    grid = ok && ws.length === ncol ? ws : Array.from({ length: ncol }, () => Math.round(totalTw / ncol));
  }
  const styleId = tbl.getAttribute('data-tblstyle');
  const tblBorders = cellBorders(st, 'tblBorders') || (styleId || tbl.hasAttribute('data-nb') ? '' : (() => { const td = rows[0].children[0] as HTMLElement | undefined; const b = td ? cellBorders(td.style, 'tblBorders') : ''; return b ? b.replace('</w:tblBorders>', '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders>') : '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders>'; })());
  const jc = st.marginLeft === 'auto' ? (st.marginRight === 'auto' ? 'center' : 'right') : undefined;
  const bg = cssColorHex(st.backgroundColor);
  // thụt bảng (kéo cạnh trái/nút dời bảng, kể cả tràn ra lề trái – số âm) → w:tblInd
  // Word trước 2013 (chế độ tương thích < 15) đo tới chữ ô đầu → cộng lề trái của ô (đọc vào là data-indb; bảng mới: 108 tw)
  const nested = !!tbl.parentElement?.closest('td, th');
  const indb = jc || nested ? 0 : tbl.dataset.indb ? +tbl.dataset.indb || 0 : (c.compat ?? 15) < 15 ? 108 : 0;
  const indPt = !jc && st.marginLeft && st.marginLeft !== 'auto' ? cssLenPt(st.marginLeft) ?? 0 : 0;
  const indTw = ptToTw(indPt) + indb;
  const tblInd = indTw ? `<w:tblInd w:w="${indTw}" w:type="dxa"/>` : '';
  // lề trong ô đọc từ tệp (data-cm: trên, trái, dưới, phải – twip) → ghi lại ở bảng
  const cmv = (tbl.dataset.cm ?? '').split(',').map(Number);
  const tblCellMar = cmv.length === 4 && cmv.every((v) => isFinite(v)) ? `<w:tblCellMar>${(['top', 'left', 'bottom', 'right'] as const).map((k, i) => `<w:${k} w:w="${Math.round(cmv[i])}" w:type="dxa"/>`).join('')}</w:tblCellMar>` : '';
  // Thuộc tính bảng: chữ bao quanh (bảng nổi w:tblpPr), khoảng cách giữa các ô, tự đổi kích thước, văn bản thay thế
  const fd = (tbl.dataset.fd ?? '').split(',').map(Number);
  const [fl, fr, ft, fb] = fd.length === 4 && fd.every((v) => isFinite(v)) ? fd : [180, 180, 0, 0];
  const tblpPr = tbl.dataset.float === '1' ? `<w:tblpPr w:leftFromText="${fl}" w:rightFromText="${fr}" w:topFromText="${ft}" w:bottomFromText="${fb}" w:vertAnchor="text" w:horzAnchor="margin" ${tbl.dataset.tpx !== undefined ? `w:tblpX="${Math.round(+tbl.dataset.tpx) || 1}"` : `w:tblpXSpec="${tbl.dataset.fx === 'right' ? 'right' : tbl.dataset.fx === 'center' ? 'center' : 'left'}"`} w:tblpY="${Math.max(1, Math.round(+(tbl.dataset.fy ?? 1)) || 1)}"/>` : '';
  const spPt = st.borderCollapse === 'separate' ? cssLenPt(st.borderSpacing?.split(' ')[0]) : undefined;
  const tblCellSpacing = spPt ? `<w:tblCellSpacing w:w="${Math.round(ptToTw(spPt) / 2)}" w:type="dxa"/>` : '';
  const altXml = (tbl.dataset.altTitle ? `<w:tblCaption w:val="${esc(tbl.dataset.altTitle)}"/>` : '') + (tbl.dataset.altDesc ? `<w:tblDescription w:val="${esc(tbl.dataset.altDesc)}"/>` : '');
  const tblPr = `<w:tblPr>${styleId ? `<w:tblStyle w:val="${esc(styleId)}"/>` : ''}${tblpPr}<w:tblW w:w="${wPct ? wPct * 50 : wPt ? totalTw : 0}" w:type="${wPct ? 'pct' : wPt ? 'dxa' : 'auto'}"/>${jc && !tblpPr ? `<w:jc w:val="${jc}"/>` : ''}${tblCellSpacing}${tblInd}${tblBorders}${bg ? `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>` : ''}<w:tblLayout w:type="${tbl.dataset.autofit === '1' ? 'autofit' : 'fixed'}"/>${tblCellMar}<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>${altXml}</w:tblPr>`;
  const tblGrid = `<w:tblGrid>${grid.map((g) => `<w:gridCol w:w="${g}"/>`).join('')}</w:tblGrid>`;
  // rowspan → vMerge
  const open: { left: number; cell: HTMLElement; span: number }[] = []; // ô đang mở rộng theo cột lưới
  const trs: string[] = [];
  let hdrRun = false;
  rows.forEach((tr, ri) => {
    const tcs: string[] = [];
    let col = 0;
    const cells = Array.from(tr.children) as HTMLElement[];
    let ci = 0;
    const cont = (span: number, cell: HTMLElement, k?: string) => { const w = grid.slice(col, col + span).reduce((a, b) => a + b, 0); const pr = `<w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}<w:vMerge/>${cellBorders(cell.style, 'tcBorders')}</w:tcPr>`; tcs.push(keepAs(k ? 'c' + k : undefined, `<w:tc>${keepAs(k ? 'cp' + k : undefined, pr)}<w:p/></w:tc>`)); col += span; };
    while (col < ncol) {
      const o = open.find((x) => x.left === col && x.cell !== undefined);
      if (o) { const oo = o as unknown as { q?: number }; cont(o.span, o.cell, o.cell.dataset.oxm?.split(' ')[(oo.q = (oo.q ?? 0) + 1) - 1]); continue; }
      const td = cells[ci++];
      if (!td) { tcs.push(`<w:tc><w:tcPr><w:tcW w:w="${grid[col] ?? 0}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`); col++; continue; }
      const span = +(td.getAttribute('colspan') ?? 1);
      const rs = +(td.getAttribute('rowspan') ?? 1);
      const w = grid.slice(col, col + span).reduce((a, b) => a + b, 0);
      const cs = td.style;
      const bgc = cssColorHex(cs.backgroundColor);
      const va = cs.verticalAlign;
      const mar = cssLenPt(cs.paddingTop) !== undefined ? `<w:tcMar>${(['top', 'left', 'bottom', 'right'] as const).map((k) => `<w:${k} w:w="${ptToTw(cssLenPt(cs.getPropertyValue('padding-' + k)) ?? 0)}" w:type="dxa"/>`).join('')}</w:tcMar>` : '';
      // viền chưa sửa từ lúc mở tệp → ghi lại đúng tcBorders gốc (hoặc không ghi: viền theo kiểu bảng)
      const bd0 = td.getAttribute('data-bd0');
      const bxml = bd0 !== null && bd0 === ['top', 'right', 'bottom', 'left'].map((k) => cs.getPropertyValue('border-' + k)).join('|') ? (td.getAttribute('data-tcb') ?? '') : cellBorders(cs, 'tcBorders', td.getAttribute('data-diag'));
      const tcPr = `<w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${rs > 1 ? '<w:vMerge w:val="restart"/>' : ''}${bxml}${bgc ? `<w:shd w:val="clear" w:color="auto" w:fill="${bgc}"/>` : ''}${cs.whiteSpace === 'nowrap' || td.hasAttribute('data-nw') ? '<w:noWrap/>' : ''}${mar}${va ? `<w:vAlign w:val="${va === 'middle' ? 'center' : va === 'bottom' ? 'bottom' : 'top'}"/>` : ''}${td.hasAttribute('data-hm') ? '<w:hideMark/>' : ''}</w:tcPr>`;
      const inner: string[] = [];
      const hasBlock = Array.from(td.children).some((k) => isBlockTag(k.tagName.toLowerCase()));
      const inh: RunFmt = td.tagName === 'TH' ? { b: true } : {}; // hàng tiêu đề lặp lại không tự đậm: màn hình thế nào ghi thế ấy
      if (hasBlock) { const loose: Node[] = [], sdt = sdtRun(c, inner); for (const ch of Array.from(td.childNodes)) { if (ch.nodeType === 1 && !loose.length) sdt(ch as Element); if (ch.nodeType === 1 && isBlockTag((ch as Element).tagName.toLowerCase())) { if (loose.length && looseMarks(c, loose, inner)) loose.length = 0; if (loose.length) { inner.push(paraXml(c, null, loose.splice(0), {}, inh)); } blockXml(c, ch as HTMLElement, inner, inh); } else loose.push(ch); } if (loose.length && looseMarks(c, loose, inner)) loose.length = 0; if (loose.length && loose.some((n) => (n.textContent ?? '').trim() || n.nodeType === 1)) inner.push(paraXml(c, null, loose, {}, inh)); sdt(null); }
      else inner.push(paraXml(c, td, Array.from(td.childNodes), {}, inh));
      if (!inner.some((x) => /^(?:\u0001[^\u0002]*\u0002)*<w:p[\s>/]/.test(x)) || /^(?:\u0001[^\u0002]*\u0002)*<w:tbl/.test(inner[inner.length - 1])) inner.push('<w:p/>');
      tcs.push(keepAs(oxOf(td, 'c'), `<w:tc>${keepAs(oxOf(td, 'cp'), tcPr)}${inner.join('')}</w:tc>`));
      if (rs > 1) open.push({ left: col, cell: td, span });
      col += span;
      // giảm rowspan còn lại
      const idx = open.findIndex((x) => x.left === col - span && x.cell === td);
      if (idx >= 0) (open[idx] as unknown as { n: number }).n = rs - 1;
    }
    // cập nhật bộ đếm ô mở rộng sau mỗi hàng
    for (let i = open.length - 1; i >= 0; i--) { const o = open[i] as unknown as { n: number; cell: HTMLElement }; if (o.cell !== undefined && cells.includes(o.cell as HTMLElement)) continue; o.n = (o.n ?? 1) - 1; if (o.n <= 0) open.splice(i, 1); }
    // hàng tiêu đề lặp lại: các hàng liên tiếp từ đầu bảng (Word chỉ lặp khối hàng tiêu đề ở đầu bảng)
    hdrRun = (ri === 0 || hdrRun) && (tr.parentElement?.tagName.toLowerCase() === 'thead' || cells.some((x) => x.getAttribute('data-hdr') === '1'));
    const isHdr = hdrRun;
    const noSplit = tr.getAttribute('data-nosplit') === '1';
    // chiều cao hàng (ít nhất): từ hàng hoặc ô có chiều cao riêng (bảng vẽ bằng bút, tệp gốc)
    const hPt = Math.max(0, ...[tr, ...cells.filter((x) => +(x.getAttribute('rowspan') ?? 1) === 1)].map((x) => rowLenPt(x)));
    const rowHid = tr.classList.contains('hidr'); // hàng ẩn (w:hidden)
    // hàng thêm/xóa có theo dõi (data-rv – fmt-track.ts)
    const rv = tr.dataset.rv === 'ins' || tr.dataset.rv === 'del' ? `<w:${tr.dataset.rv} w:id="${++c.revId}" w:author="${esc(tr.dataset.rva || 'P.Office')}" w:date="${esc((tr.dataset.rvt || new Date().toISOString().slice(0, 16)) + ':00Z')}"/>` : '';
    const trPr = isHdr || hPt || noSplit || rowHid || rv ? `<w:trPr>${noSplit ? '<w:cantSplit/>' : ''}${hPt ? `<w:trHeight w:val="${ptToTw(hPt)}" w:hRule="${tr.dataset.hrule === 'exact' ? 'exact' : 'atLeast'}"/>` : ''}${isHdr ? '<w:tblHeader/>' : ''}${rowHid ? '<w:hidden/>' : ''}${rv}</w:trPr>` : '';
    trs.push(keepAs(oxOf(tr, 'r'), `<w:tr>${keepAs(oxOf(tr, 'rp'), trPr)}${tcs.join('')}</w:tr>`));
  });
  out.push(keepAs(oxOf(tbl, 't'), `<w:tbl>${keepAs(oxOf(tbl, 'tp'), tblPr)}${keepAs(oxOf(tbl, 'tg'), tblGrid)}${trs.join('')}</w:tbl>`));
}

/** Thay numId tạm bằng numId thật khi đã biết danh sách của kiểu:
    @@NRGn@@ → w:num mới cùng abstractNum, kèm startOverride (Đánh số lại như Word);
    @@NST<kiểu>@@ → numId của kiểu (đoạn ở cấp con); danh sách gốc thiếu cấp đó (tệp chỉ có một cấp) → thêm w:lvl như Word */
function resolveRestarts(c: Ctx, styleNums: Record<string, number>, numOrig?: string, styles?: StyleDef[]) {
  const parts = Object.keys(c.parts).filter((p) => /^word\/(document|header[^/]*|footer[^/]*)\.xml$/.test(p) && /@@N(RG|ST)/.test(c.parts[p]));
  if (!parts.length) return;
  const sty = c.parts['word/styles.xml'] ?? '';
  let numX = c.parts['word/numbering.xml'] ?? numOrig ?? '';
  const drop = () => { for (const p of parts) c.parts[p] = c.parts[p].replace(/<w:numPr><w:ilvl w:val="\d+"\/><w:numId w:val="@@N(RG|ST)[^@]+@@"\/><\/w:numPr>/g, ''); };
  if (!numX) return drop();
  const styleNumId = (id: string): string | undefined => {
    for (let k = 0, cur: string | undefined = id; k < 8 && cur; k++) {
      if (styleNums[cur] !== undefined) return String(styleNums[cur]);
      const m = new RegExp(`<w:style\\b[^>]*w:styleId="${cur.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*>([\\s\\S]*?)</w:style>`).exec(sty);
      if (!m) return undefined;
      const n = /<w:numId w:val="(\d+)"/.exec(m[1]); if (n) return n[1];
      cur = /<w:basedOn w:val="([^"]+)"/.exec(m[1])?.[1];
    }
    return undefined;
  };
  const absOf = (numId: string) => new RegExp(`<w:num w:numId="${numId}"[^>]*>\\s*<w:abstractNumId w:val="(\\d+)"`).exec(numX)?.[1];
  // cấp con mà danh sách gốc chưa có: dựng từ định nghĩa cấp của kiểu
  const all = styles ? allStyles(styles) : [];
  const ensureLvl = (styleId: string, abs: string, k: number) => {
    const re = new RegExp(`(<w:abstractNum\\b[^>]*w:abstractNumId="${abs}"[^>]*>)([\\s\\S]*?)(</w:abstractNum>)`);
    const m = re.exec(numX); if (!m || new RegExp(`<w:lvl\\b[^>]*w:ilvl="${k}"`).test(m[2])) return;
    const e = effective(styleId, all); const n = e?.para.num; if (!n) return;
    const L = numLevels(n, e!.para)[k];
    let body = m[2].replace(/<w:multiLevelType w:val="singleLevel"\/>/, '<w:multiLevelType w:val="multilevel"/>');
    // w:lvl theo thứ tự ilvl, sau các cấp nhỏ hơn
    const lvls = [...body.matchAll(/<w:lvl\b[^>]*w:ilvl="(\d+)"[\s\S]*?<\/w:lvl>/g)];
    const after = lvls.filter((x) => +x[1] < k).pop();
    const at = after ? after.index! + after[0].length : (lvls[0]?.index ?? body.length);
    body = body.slice(0, at) + styleLvlXml(k, L, null) + body.slice(at);
    numX = numX.replace(re, (_x, a: string, _b: string, z: string) => a + body + z);
  };
  let next = Math.max(c.nextNum, ...Array.from(numX.matchAll(/w:numId="(\d+)"/g), (m) => +m[1] + 1));
  const ids = new Map<string, string>();
  for (const [g, r] of c.nrg ?? []) {
    const sid = styleNumId(r.style); const a = sid ? absOf(sid) : undefined;
    if (!a) continue;
    const id = String(next++);
    numX = numX.replace(/<\/w:numbering>\s*$/, `<w:num w:numId="${id}"><w:abstractNumId w:val="${a}"/><w:lvlOverride w:ilvl="${r.lvl}"><w:startOverride w:val="${r.start}"/></w:lvlOverride></w:num></w:numbering>`);
    ids.set(g, id);
  }
  // nhóm sau Đánh số lại có đoạn ở cấp con → danh sách cũng phải có cấp đó
  const nrgStyle = new Map(Array.from(c.nrg ?? [], ([g, r]) => [g, r.style]));
  const xmlUnesc = (v: string) => v.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
  for (const p of parts) {
    c.parts[p] = c.parts[p].replace(/<w:numPr><w:ilvl w:val="(\d+)"\/><w:numId w:val="@@N(RG|ST)([^@]+)@@"\/><\/w:numPr>/g, (all0, k: string, t: string, g: string) => {
      const style = t === 'ST' ? xmlUnesc(g) : nrgStyle.get(g);
      const id = t === 'ST' ? (style ? styleNumId(style) : undefined) : ids.get(g);
      if (!id || !style) return '';
      const a = absOf(t === 'ST' ? id : styleNumId(style) ?? '');
      if (a) ensureLvl(style, a, +k);
      return all0.replace(/@@N(RG|ST)[^@]+@@/, id);
    });
  }
  c.parts['word/numbering.xml'] = numX;
}
/** Tên biến tài liệu (w:docVar) giữ các dòng người dùng bỏ khỏi mục lục – Word giữ nguyên biến này khi lưu lại */
export const TOC_SKIP_VAR = 'POfficeTocSkip';
/** như trên, cho danh mục hình, bảng */
export const TOF_EDIT_VAR = 'POfficeTofEdit';
/** phần sửa tay của một mục lục: dòng đã bỏ (s), chỗ đổi chữ, cấp, số trang (o), dòng tự thêm (a); chỉ có dòng bỏ thì ghi gọn thành mảng như trước */
export type TocMan = string[] | { s?: string[]; o?: Record<string, unknown>; a?: unknown[] };
const hasMan = (x: TocMan) => !Array.isArray(x) || x.length > 0;
/** Đặt/xóa một w:docVar trong settings.xml, đúng thứ tự lược đồ (docVars đứng sau w:compat) */
export function putDocVar(s: string, name: string, val: string | null): string {
  s = s.replace(new RegExp(`<w:docVar w:name="${name}"[^>]*/>`, 'g'), '').replace(/<w:docVars>\s*<\/w:docVars>|<w:docVars\/>/, '');
  if (val == null) return s;
  const dv = `<w:docVar w:name="${name}" w:val="${esc(val)}"/>`;
  if (s.includes('<w:docVars>')) return s.replace('<w:docVars>', '<w:docVars>' + dv);
  const blk = `<w:docVars>${dv}</w:docVars>`;
  const cm = s.match(/<\/w:compat>|<w:compat\/>/);
  if (cm) return s.replace(cm[0], cm[0] + blk);
  for (const t of ['w:rsids', 'm:mathPr', 'w:attachedSchema', 'w:themeFontLang', 'w:clrSchemeMapping', 'w:doNotIncludeSubdocsInStats', 'w:doNotAutoCompressPictures', 'w:forceUpgrade', 'w:captions', 'w:readModeInkLockDown', 'w:smartTagType', 'sl:schemaLibrary', 'w:shapeDefaults', 'w:doNotEmbedSmartTags', 'w:decimalSymbol', 'w:listSeparator']) {
    const m = new RegExp(`<${t}[\\s/>]`).exec(s);
    if (m) return s.slice(0, m.index) + blk + s.slice(m.index);
  }
  return s.replace('</w:settings>', blk + '</w:settings>');
}
/* ---------- khối ---------- */
/** bề rộng vùng chữ (tw) của section chứa khối cấp thân el */
function secTextTw(c: Ctx, el: Element): number {
  for (let n = el.nextElementSibling; n; n = n.nextElementSibling) if (n.matches('.brk[data-brk^="sec"]')) { const g = readSecGeo(n as HTMLElement); if (!g) break; const s = { ...c.m.setup, ...g }; return mmToTw(pageSize(s)[0] - s.m.l - s.m.r - s.m.gutter); }
  return c.textWidthTw;
}
/** đoạn ngay sau mục lục mang dấu kết thúc trường TOC (như Word lưu) */
const tocEndOf = (toc: Element) => { const n = toc.nextElementSibling; return n?.hasAttribute('data-tocend') && /^(P|H[1-6])$/.test(n.tagName) ? n : null; };
function tocXml(c: Ctx, toc: HTMLElement, out: string[]) {
  if (c.basing) return; // mục lục có cách giữ riêng theo từng dòng
  const instr = toc.getAttribute('data-instr') ?? `TOC \\o "1-${toc.getAttribute('data-toc') ?? 3}" \\h \\z \\u`;
  { let sk: TocMan = []; try { const g = JSON.parse(toc.getAttribute('data-cfg') ?? '{}'); sk = g.ov || g.add ? { ...(g.skip ? { s: g.skip } : {}), ...(g.ov ? { o: g.ov } : {}), ...(g.add ? { a: g.add } : {}) } : g.skip ?? []; } catch { /* không có */ } if (toc.hasAttribute('data-tof') || /\\c\b/.test(instr)) (c.tofEdits ??= []).push(sk); else (c.tocSkips ??= []).push(sk); }
  const rows = Array.from(toc.querySelectorAll('.toc-row:not(.off)')) as HTMLElement[]; // đang Sửa mục lục: dòng đã bỏ không ghi
  const head = toc.querySelector('.toc-h');
  if (head) out.push(`<w:p><w:pPr><w:pStyle w:val="TOCHeading"/>${(head as HTMLElement).style.textAlign === 'center' ? '<w:jc w:val="center"/>' : ''}</w:pPr>${runXml(head.textContent ?? '', { b: true })}</w:p>`);
  const begin = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${esc(instr)} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
  const end = tocEndOf(toc) ? '' : FLD_END; // đoạn trống sau mục lục giữ dấu kết thúc trường
  if (!rows.length) { out.push(`<w:p>${begin}${runXml('Mục lục – nhấn F9 để cập nhật', {})}${end}</w:p>`); return; }
  // dòng mục lục như Word: liên kết tới dấu trang _Toc của đề mục (\h) + trường PAGEREF số trang (F9 cập nhật được trong Word)
  const tof = toc.getAttribute('data-tof'), host = toc.closest('.ed') ?? toc.parentElement;
  const heads: Element[] = !host ? [] : tof ? captionsOf(host, tof) : Array.from(host.querySelectorAll('h1:not(.title),h2,h3,[data-outline]')); // danh mục hình, bảng: đích là đoạn chú thích
  const link = /\\h\b/.test(instr);
  let seq = 0;
  const bmOf = (h: Element | undefined): string | undefined => {
    if (!h) return undefined;
    const own = h.querySelector<HTMLElement>('a.bm[id^="_Toc"]')?.id; if (own) return own;
    if (h.id) return h.id;
    c.tocBm ??= new Map();
    let nm = c.tocBm.get(h);
    if (!nm) { do nm = `_Toc9${String(++seq).padStart(8, '0')}`; while (document.getElementById(nm) || Array.from(c.tocBm.values()).includes(nm)); c.tocBm.set(h, nm); }
    return nm;
  };
  const tabPos = secTextTw(c, toc);
  const psEls = Array.from((toc.closest('.ed') ?? toc.parentElement)?.querySelectorAll<HTMLElement>('[data-ps]') ?? []).filter((e) => !e.closest('.toc')); // mục lục theo kiểu: data-hi âm = thứ tự đoạn có kiểu
  const target = (r: HTMLElement) => { const v = r.dataset.hi; return v === undefined || v === '' ? undefined : +v < 0 ? psEls[-1 - +v] : heads[+v]; };
  const textOf = (r: HTMLElement, sel: string) => { const e = r.querySelector(sel)?.cloneNode(true) as HTMLElement | undefined; e?.querySelectorAll('.tabst').forEach((t) => t.replaceWith('\t')); return (e?.textContent ?? '').replace(/\u00a0/g, ' '); };
  const HEAD_P = /^<w:p(?:\s[^>]*)?>(?:<w:pPr\s*\/>|<w:pPr[\s>][\s\S]*?<\/w:pPr>)?/;
  // nét nối tới số trang người dùng đã đổi: sửa điểm dừng tab phải của dòng gốc
  const lead = (v?: string) => (v === 'none' ? '' : ` w:leader="${v === 'dash' ? 'hyphen' : v === 'line' ? 'underscore' : 'dot'}"`);
  const relead = (x: string, r: HTMLElement) => {
    const v = r.dataset.ld; if (!v) return x; const tabs = /<w:tabs>[\s\S]*?<\/w:tabs>/.exec(x), own = tabs ? Array.from(tabs[0].matchAll(/<w:tab\b[^>]*w:val="(?:right|end)"[^>]*\/>/g)).pop() : undefined;
    if (tabs && own) return x.replace(tabs[0], tabs[0].replace(own[0], own[0].replace(/ w:leader="[^"]*"/, '').replace('<w:tab', '<w:tab' + lead(v))));
    let pos = tabPos; try { const s = (JSON.parse(r.dataset.tabs ?? '[]') as { pos: number; align: string }[]).filter((t) => t.align === 'right').pop(); if (s) pos = Math.round(s.pos * 566.929); } catch { /* lề phải */ }
    const tab = `<w:tab w:val="right"${lead(v)} w:pos="${pos}"/>`; if (tabs) return x.replace('</w:tabs>', tab + '</w:tabs>');
    const pp = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(x); if (!pp) return x.replace(/^<w:p(?:\s[^>]*)?>/, (m) => `${m}<w:pPr><w:tabs>${tab}</w:tabs></w:pPr>`);
    // đúng thứ tự lược đồ: w:tabs đứng sau các thẻ này
    const head = /^<w:pPr>(?:<w:(?:pStyle|keepNext|keepLines|pageBreakBefore|widowControl|suppressLineNumbers|shd)\b[^>]*\/>|<w:(framePr|numPr|pBdr)\b[\s\S]*?(?:<\/w:\1>|\/>))*/.exec(pp[0])![0];
    return x.replace(head, `${head}<w:tabs>${tab}</w:tabs>`);
  };
  const ldOf = (r: HTMLElement) => Array.from(r.querySelector('.toc-d')?.classList ?? []).find((x) => /^(dots|dash|line|none)$/.test(x));
  rows.forEach((r, i) => {
    // dòng đọc từ tệp Word: XML gốc của dòng đó (chỉ thay số trang); dòng thêm khi cập nhật (data-oxt): theo mẫu một dòng gốc cùng cấp
    const isLast = i === rows.length - 1, ox = r.dataset.ox ?? r.dataset.oxt, src = ox && c.raw ? c.raw.at('p', +ox) : undefined;
    if (src) {
      const x0 = tocRowXml(src, {}), x = r.dataset.ox ? tocRowXml(src, { ...(r.querySelector('.toc-t') ? { text: textOf(r, '.toc-t') } : {}), ...(r.querySelector('.toc-p') ? { page: textOf(r, '.toc-p') } : {}) }) : tocRowXml(src, { text: textOf(r, '.toc-t'), page: textOf(r, '.toc-p'), bm: bmOf(target(r)) });
      if (x && x === x0 && !r.dataset.ld) { // không đổi: nguyên văn nếu mã trường TOC của dòng gốc đúng chỗ (begin ở dòng đầu, end ở dòng cuối)
        const n = (k: string) => src.split(`w:fldCharType="${k}"`).length - 1, hasBegin = /<w:instrText[^>]*>[^<]*\bTOC\b/.test(src), hasEnd = hasBegin ? n('end') === n('begin') : n('end') > n('begin');
        if (hasBegin === (i === 0) && hasEnd === (isLast && !!end)) { out.push(src); return; }
      }
      if (x) { const h0 = relead(x, r), h = i === 0 ? h0.replace(HEAD_P, (m) => m + begin) : h0; out.push(isLast && end ? h.replace(/<\/w:p>$/, end + '</w:p>') : h); return; }
    }
    const l = Math.max(1, Math.min(9, +(r.getAttribute('data-l') ?? 1)));
    const text = r.querySelector('.toc-t')?.textContent ?? r.textContent ?? '';
    const page = r.querySelector('.toc-p')?.textContent ?? '';
    const ps = r.getAttribute('data-ps'); // mục lục đọc từ Word: định dạng theo kiểu TOC n của tệp, không ghi định dạng trực tiếp
    const f = ps ? {} : fmtFromEl(r, {});
    const nm = bmOf(target(r));
    const pg = page ? (nm ? `<w:r>${rPrXml(f)}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rPrXml(f)}<w:instrText xml:space="preserve"> PAGEREF ${esc(nm)} \\h </w:instrText></w:r><w:r>${rPrXml(f)}<w:fldChar w:fldCharType="separate"/></w:r>${runXml(page, f)}<w:r>${rPrXml(f)}<w:fldChar w:fldCharType="end"/></w:r>` : runXml(page, f)) : '';
    const body = `${runXml(text, f)}${page ? `<w:r>${rPrXml(f)}<w:tab/></w:r>${pg}` : ''}`;
    out.push(`<w:p><w:pPr><w:pStyle w:val="${ps ? esc(ps) : `TOC${l}`}"/><w:tabs><w:tab w:val="right"${lead(ldOf(r))} w:pos="${tabPos}"/></w:tabs></w:pPr>${i === 0 ? begin : ''}${nm && link ? `<w:hyperlink w:anchor="${esc(nm)}" w:history="1">${body}</w:hyperlink>` : body}${i === rows.length - 1 ? end : ''}</w:p>`);
  });
}
/** Tài liệu tham khảo: khối w:sdt (Bibliographies) gồm tiêu đề Heading 1 + trường BIBLIOGRAPHY, mỗi mục một đoạn kiểu Bibliography;
 *  khối đọc từ Word chưa đổi nội dung → ghi lại XML gốc */
function biblioXml(c: Ctx, el: HTMLElement, out: string[]) {
  const k = el.getAttribute('data-kobj'); const orig = k ? c.m.objs?.[k] : undefined;
  if (orig && el.getAttribute('data-sig') === bibSig(el.innerHTML)) { out.push(orig); return; }
  const head = el.querySelector('.biblio-h')?.textContent ?? '';
  const entries = Array.from(el.querySelectorAll<HTMLElement>('.biblio-e:not(.empty)'));
  const num = entries.some((e) => e.classList.contains('num'));
  const ind = num ? '<w:ind w:left="567" w:hanging="567"/>' : '<w:ind w:left="720" w:hanging="720"/>';
  const begin = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> BIBLIOGRAPHY </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
  const end = `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const paras: string[] = [];
  if (head) paras.push(`<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${runXml(head, {})}</w:p>`);
  if (!entries.length) paras.push(`<w:p>${begin}${runXml('Không có nguồn nào trong tài liệu hiện tại.', {})}${end}</w:p>`);
  entries.forEach((e, i) => {
    const o: Inline = { xml: [], hasText: false };
    inlineXml(c, Array.from(e.childNodes), {}, o, {});
    paras.push(`<w:p><w:pPr><w:pStyle w:val="Bibliography"/>${ind}</w:pPr>${i === 0 ? begin : ''}${o.xml.join('')}${i === entries.length - 1 ? end : ''}</w:p>`);
  });
  out.push(`<w:sdt><w:sdtPr><w:id w:val="${100000 + ++c.bookmarkId}"/><w:docPartObj><w:docPartGallery w:val="Bibliographies"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>${paras.join('')}</w:sdtContent></w:sdt>`);
}
/** dấu trang đứng giữa các đoạn (con trực tiếp của thân/ô bảng trong tệp Word): ghi lại đúng cấp khối, không tạo đoạn trống */
function looseMarks(c: Ctx, loose: Node[], out: string[]): boolean {
  const real = loose.filter((n) => n.nodeType === 1 || (n.nodeType === 3 && (n.textContent ?? '').trim()));
  if (!real.length || !real.every((n) => n.nodeType === 1 && (n as Element).matches('a.bm[id]') && !n.textContent)) return false;
  for (const n of real) { const id = c.bookmarkId++; out.push(`<w:bookmarkStart w:id="${id}" w:name="${esc((n as Element).id)}"/><w:bookmarkEnd w:id="${id}"/>`); }
  return true;
}
function blockXml(c: Ctx, el: HTMLElement, out: string[], inh: RunFmt = {}) {
  const tag = el.tagName.toLowerCase();
  if (tag === 'table') { tableXml(c, el as HTMLTableElement, out); return; }
  if (tag === 'ol' || tag === 'ul') { listXml(c, el, out, undefined, 0, inh); return; }
  if (el.classList.contains('brk')) {
    const kind = el.getAttribute('data-brk') ?? 'page';
    if (kind === 'page') { const k = oxOf(el, 'p'); out.push(k ? keepAs(k, '<w:p><w:r><w:br w:type="page"/></w:r></w:p>') : NEW_BRK); return; }
    if (kind === 'col') { out.push(keepAs(oxOf(el, 'p'), '<w:p><w:r><w:br w:type="column"/></w:r></w:p>')); return; }
    const pre = c.secXml?.[c.secI ?? 0], same = c.secSame?.[c.secI ?? 0];
    c.secI = (c.secI ?? 0) + 1;
    const oxa = el.dataset.oxa; if (oxa) out.push(mark('p' + oxa, '')); // dấu ngắt trang gốc đứng ngay trước ngắt section (không hiện) – còn trong XML gốc
    const sx = pre ?? `<w:sectPr><w:type w:val="${secType(kind)}"/>${sectBody(c, c.m.setup, {})}</w:sectPr>`;
    out.push(keepAs(oxOf(el, 'p'), `<w:p><w:pPr>${same || c.basing ? extra(sx) : sx}</w:pPr></w:p>`));
    return;
  }
  if (el.classList.contains('toc')) { tocXml(c, el, out); return; }
  if (el.classList.contains('biblio')) { biblioXml(c, el, out); return; }
  if (el.classList.contains('footnotes') || el.classList.contains('obj-layer')) return;
  if (tag === 'hr') { out.push('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr></w:pPr></w:p>'); return; }
  if (tag === 'div' || tag === 'section' || tag === 'blockquote' || tag === 'figure' || tag === 'article') {
    // khung chứa (vd. .cols nhiều cột, .cover) → các khối con
    const kids = Array.from(el.childNodes);
    const hasBlock = kids.some((k) => k.nodeType === 1 && isBlockTag((k as Element).tagName.toLowerCase()));
    if (!hasBlock) { out.push(paraXml(c, el, kids, { style: styleOfBlock(el), ...headOpts(c, el) }, inh)); return; }
    const loose: Node[] = [];
    const flushLoose = () => { if (looseMarks(c, loose, out)) { loose.length = 0; return; } if (loose.some((n) => (n.textContent ?? '').trim() || (n.nodeType === 1 && (n as Element).tagName.toLowerCase() === 'img'))) out.push(paraXml(c, null, loose, {}, fmtFromEl(el, inh))); loose.length = 0; };
    for (const k of kids) { if (k.nodeType === 1 && isBlockTag((k as Element).tagName.toLowerCase())) { flushLoose(); blockXml(c, k as HTMLElement, out, fmtFromEl(el, inh)); } else loose.push(k); }
    flushLoose();
    return;
  }
  if (tag === 'pre') { out.push(paraXml(c, el, Array.from(el.childNodes), {}, { ...inh, font: 'Consolas' })); return; }
  // p, h1-h6, li lẻ, khác
  if (el.classList.contains('dropcap') && !oxOf(el, 'p')?.includes(':')) { const dc = dropCapXml(c, el, inh); if (dc) out.push(dc); }
  out.push(paraXml(c, el, Array.from(el.childNodes), { style: styleOfBlock(el), ...headOpts(c, el) }, inh));
}
/** vỏ điều khiển nội dung (w:sdt) quanh các khối liền nhau cùng data-sdt: gọi với từng khối, gọi lần cuối với null */
function sdtRun(c: Ctx, out: string[]): (el: Element | null) => void {
  let cur = '';
  return (el) => {
    const k = el?.getAttribute('data-sdt') ?? '';
    if (k === cur) return;
    if (cur) out.push('</w:sdtContent></w:sdt>');
    cur = '';
    const pr = k ? c.m.objs?.[k] : undefined;
    if (pr !== undefined && !(c.usedK ??= new Set()).has(k)) { c.usedK.add(k); out.push(`<w:sdt>${pr}<w:sdtContent>`); cur = k; }
  };
}
function bodyXml(c: Ctx, html: string, out: string[]) {
  const doc = new DOMParser().parseFromString(`<!doctype html><body>${html}</body>`, 'text/html');
  if (c.basing) stampStyleNums(doc.body, allStyles(c.m.styles ?? [])); // nhóm Đánh số lại (data-nrg) – trang đang mở đã gắn sẵn
  const loose: Node[] = [];
  const flushLoose = () => { if (looseMarks(c, loose, out)) { loose.length = 0; return; } if (loose.some((n) => (n.textContent ?? '').trim() || (n.nodeType === 1 && (n as Element).tagName.toLowerCase() === 'img'))) out.push(paraXml(c, null, loose, {})); loose.length = 0; };
  const sdt = sdtRun(c, out);
  for (const k of Array.from(doc.body.childNodes)) {
    if (k.nodeType === 1 && !loose.length) sdt(k as Element);
    if (k.nodeType === 1 && isBlockTag((k as Element).tagName.toLowerCase())) { flushLoose(); blockXml(c, k as HTMLElement, out); }
    else if (k.nodeType === 1 && ((k as Element).classList.contains('brk') || (k as Element).classList.contains('toc'))) { flushLoose(); blockXml(c, k as HTMLElement, out); }
    else loose.push(k);
  }
  flushLoose(); sdt(null);
}

/* ---------- đầu/chân trang ---------- */
/** Một đoạn chữ có mã trường → các run (trường PAGE/NUMPAGES/DATE/TITLE thành fldSimple) */
const fieldRuns = (s: string, title: string, f: RunFmt = {}): string => s.split(HF_TOK).filter(Boolean).map((part) => {
  const rp = rPrXml(f), mf = mfOfTok(part);
  if (mf) return `<w:fldSimple w:instr="${esc(mfInstr(mf))}"><w:r>${rp}<w:t>«${escT(mf)}»</w:t></w:r></w:fldSimple>`;
  if (part === '{PAGE}') return `<w:fldSimple w:instr="PAGE"><w:r>${rp}<w:t>1</w:t></w:r></w:fldSimple>`;
  if (part === '{PAGES}') return `<w:fldSimple w:instr="NUMPAGES"><w:r>${rp}<w:t>1</w:t></w:r></w:fldSimple>`;
  if (part === '{DATE}') return `<w:fldSimple w:instr="DATE \\@ &quot;dd/MM/yyyy&quot;"><w:r>${rp}<w:t>${new Date().toLocaleDateString('vi-VN', { day: '2-digit', month: '2-digit', year: 'numeric' })}</w:t></w:r></w:fldSimple>`;
  if (part === '{TITLE}') return `<w:fldSimple w:instr="TITLE"><w:r>${rp}<w:t${xmlSpace(title)}>${escT(title)}</w:t></w:r></w:fldSimple>`;
  return runXml(part, f);
}).join('');
/** Nội dung ô đầu/chân trang (HTML định dạng giới hạn + mã trường) → danh sách dòng, mỗi dòng là chuỗi run */
function slotLines(c: Ctx, html: string, title: string, f: RunFmt = {}): string[] {
  const lines: string[] = [''];
  if (!/[<&]/.test(html)) { lines[0] = fieldRuns(html, title, f); return lines; }
  const doc = new DOMParser().parseFromString(`<!doctype html><body>${html}</body>`, 'text/html');
  const walk = (n: Node, fm: RunFmt) => {
    for (const k of Array.from(n.childNodes)) {
      if (k.nodeType === 3) { lines[lines.length - 1] += fieldRuns(k.textContent ?? '', title, fm); continue; }
      if (k.nodeType !== 1) continue;
      const el = k as HTMLElement;
      const t = el.tagName;
      if (t === 'BR') lines.push('');
      else if (t === 'IMG') lines[lines.length - 1] += imageXml(c, el, fm);
      else if (t === 'DIV' || t === 'P') { if (lines[lines.length - 1]) lines.push(''); walk(el, fmtFromEl(el, fm)); }
      else walk(el, fmtFromEl(el, fm));
    }
  };
  walk(doc.body, f);
  return lines;
}
/** Phần đầu/chân trang: ba ô trái/giữa/phải. Một dòng → một đoạn dùng tab; nhiều dòng hoặc có logo → bảng 3 cột không viền.
    Ảnh trong đầu/chân trang có quan hệ riêng (word/_rels/headerN.xml.rels). */
export const HF_OWN_RSID = '00B0FF1C';
/** ảnh (tô hình, hình đầu trang) → tệp trong word/media và rId của phần đang ghi; không đọc được ảnh → rỗng */
function imgRel(c: Ctx, src: string): string {
  const d = srcData(src); if (!d || !/^image\//.test(d.mime)) return '';
  const ext = ({ 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/svg+xml': 'svg', 'image/bmp': 'bmp', 'image/webp': 'webp' } as Record<string, string>)[d.mime] ?? 'png';
  let path = `media/image${++c.mediaN}.${ext}`; while (c.m.keep && c.parts['word/' + path] !== undefined) path = `media/image${++c.mediaN}.${ext}`;
  c.media.push({ path: 'word/' + path, data: d.bytes }); c.ctDefaults.add(ext);
  return addRel(c, REL('image'), path);
}
function hfPartXml(c: Ctx, slots: Slots, style: HF['hs'], isHeader: boolean, extra = '', partName = '', deco?: HfDeco, geo?: HfGeo): string {
  const title = c.m.title ?? 'Tài liệu';
  const saved = { rels: c.rels, nextRel: c.nextRel };
  const own: Rel[] = [];
  c.rels = own; c.nextRel = 1;
  let body: string, shX = '';
  const pStyle = `<w:pStyle w:val="${isHeader ? 'Header' : 'Footer'}"/>`;
  const bdrSide = isHeader ? 'bottom' : 'top';
  const shd = style === 'band' || deco?.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${(deco?.fill ?? '#E7E6E6').slice(1).toUpperCase()}"/>` : '';
  const line = style === 'line' || !!deco?.bd, bdAttr = (sp: number) => (deco?.bd ? `w:val="${deco.bd[0]}" w:sz="${deco.bd[1]}" w:space="${sp ? deco.bd[2] : 0}" w:color="${deco.bd[3].slice(1).toUpperCase()}"` : `w:val="single" w:sz="6" w:space="${sp}" w:color="auto"`);
  const ink = deco?.ink && deco.ink !== (deco.fill ? inkOn(deco.fill) : '#000000') ? { color: deco.ink } : {}; // chữ Tự động trên nền này Word hiện màu khác → ghi màu
  try {
    if (deco?.sh?.length) shX = shapesXml(deco.sh, (src) => imgRel(c, src));
    const cells = slots.map((sl) => slotLines(c, sl, title, ink));
    const one = cells.every((l) => l.length <= 1) && !slots.some((sl) => /<img/i.test(sl));
    if (deco?.v) body = designXml(deco, isHeader, geo ?? { tw: c.textWidthTw, ml: 1440, mr: 1440, compat: 15 }, pStyle, cells, one, (t, own) => slotLines(c, t, title, own ? {} : ink));
    else if (one) {
      const bdr = line ? `<w:pBdr><w:${bdrSide} ${bdAttr(1)}/></w:pBdr>` : '';
      const tabs = hfTabs(Math.round(c.textWidthTw / 2), c.textWidthTw);
      body = `<w:p><w:pPr>${pStyle}${bdr}${shd}${tabs}</w:pPr>${cells[0][0] ?? ''}<w:r><w:tab/></w:r>${cells[1][0] ?? ''}<w:r><w:tab/></w:r>${cells[2][0] ?? ''}</w:p>`;
    } else {
      const used = cells.map((l) => l.some(Boolean));
      // độ rộng cột: ô trống hẹp lại để ô có nội dung đủ chỗ
      const wts = used.map((u) => (u ? 3 : 1));
      const sum = wts.reduce((a, b) => a + b, 0);
      const ws = wts.map((x) => Math.round((c.textWidthTw * x) / sum));
      const JC = ['left', 'center', 'right'];
      const none = '<w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/>';
      const tblB = line ? none.replace(`<w:${bdrSide} w:val="nil"/>`, `<w:${bdrSide} ${bdAttr(0)}/>`) : none;
      const tc = (i: number) => `<w:tc><w:tcPr><w:tcW w:w="${ws[i]}" w:type="dxa"/>${shd}<w:vAlign w:val="${isHeader ? 'bottom' : 'top'}"/></w:tcPr>${cells[i].map((ln) => `<w:p><w:pPr>${pStyle}<w:spacing w:before="0" w:after="0"/><w:jc w:val="${JC[i]}"/></w:pPr>${ln}</w:p>`).join('')}</w:tc>`;
      body = `<w:tbl><w:tblPr><w:tblW w:w="${c.textWidthTw}" w:type="dxa"/><w:tblBorders>${tblB}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000"/></w:tblPr><w:tblGrid>${ws.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid><w:tr>${[0, 1, 2].map(tc).join('')}</w:tr></w:tbl><w:p><w:pPr>${pStyle}<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>`;
    }
  } finally {
    c.rels = saved.rels; c.nextRel = saved.nextRel;
  }
  if (own.length && partName) c.parts[relsPath('word/' + partName)] = writeRels(own.map((r) => ({ ...r, target: r.target })));
  const tag = isHeader ? 'hdr' : 'ftr';
  // dấu "đầu/chân trang do P.Office dựng" (HF_OWN_RSID): khi đọc lại giữ cách ghi ô gọn (chữ + mã trường), không dựng từng dòng theo số đo Word
  // hình vẽ: neo theo trang giấy, đặt ở đoạn cấp ngoài cùng (đoạn sau bảng, hoặc chính dòng chữ)
  if (shX) { const i = body.lastIndexOf('<w:p><w:pPr>'), j = body.indexOf('</w:pPr>', i) + 8; body = body.slice(0, j) + shX + body.slice(j); }
  body = body.replace(/<w:p>(?=<w:pPr><w:pStyle )/g, `<w:p w:rsidR="${HF_OWN_RSID}">`);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${tag} ${NS_DECL}>${extra}${body}</w:${tag}>`;
}
/** Số trang ở vị trí tùy chỉnh: khung (framePr) theo mép giấy; cạnh bên → hộp văn bản chữ xoay (trang ngang đóng quyển) */
/** bề rộng vùng chữ, lề trái, phải (twip) của section – cho dải màu hết bề ngang giấy */
const hfGeoOf = (c: Ctx, s: PageSetup): HfGeo => { const [w] = pageSize(s), ml = mmToTw(s.m.l), mr = mmToTw(s.m.r); return { tw: mmToTw(w) - ml - mr, ml, mr, compat: c.compat ?? 15 }; };
let pnShapeId = 9000;
function pnPosXml(c: Ctx, p: PnPos, odd: boolean): string {
  const [pw, ph] = pageSize(c.m.setup);
  const side = pnPosSide(p, odd ? 1 : 2);
  const size = p.size ?? 11;
  const runs = fieldRuns(p.tpl, c.m.title ?? 'Tài liệu', { size });
  const H = Math.round(size * 1.3 * 0.3528 * 10) / 10; // chiều cao dòng (mm)
  if (p.zone === 'side') {
    const L = 60; // chiều dài khung dọc theo cạnh (mm)
    const x = side === 'left' ? p.side : pw - p.side - H;
    const y = (ph - L) / 2;
    const E = (mm: number) => Math.round(mm * 36000);
    return `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251660000" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${E(x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${E(y)}</wp:posOffset></wp:positionV><wp:extent cx="${E(H)}" cy="${E(L)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${pnShapeId++}" name="Số trang"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${E(H)}" cy="${E(L)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr>${runs}</w:p></w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="${side === 'left' ? 'vert' : 'vert270'}" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr" anchorCtr="0"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`;
  }
  const W = 40; // bề rộng khung (mm)
  const x = side === 'left' ? p.side : side === 'right' ? pw - p.side - W : (pw - W) / 2;
  const y = p.zone === 'hdr' ? p.edge : ph - p.edge - H;
  return `<w:p><w:pPr><w:framePr w:w="${mmToTw(W)}" w:h="${mmToTw(H)}" w:hRule="exact" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="${mmToTw(x)}" w:y="${mmToTw(y)}"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="${side}"/></w:pPr>${runs}</w:p>`;
}

/* ---------- sectPr ---------- */
const secType = (kind: string) => kind === 'sec-cont' ? 'continuous' : kind === 'sec-even' ? 'evenPage' : kind === 'sec-odd' ? 'oddPage' : 'nextPage';
const PN_FMT: Record<string, string> = { '1': 'decimal', i: 'lowerRoman', I: 'upperRoman', a: 'lowerLetter', A: 'upperLetter' };
const pgNumXml = (pn: SecPn) => `<w:pgNumType w:fmt="${PN_FMT[pn.fmt] ?? 'decimal'}"${pn.restart ? ` w:start="${pn.start}"` : ''}${pn.chap ? ` w:chapStyle="${pn.chap.l}" w:chapSep="${CHAP_SEP[pn.chap.s] ?? 'hyphen'}"` : ''}/>`;
const CHAP_SEP: Record<string, string> = { '-': 'hyphen', '.': 'period', ':': 'colon', '\u2013': 'enDash', '\u2014': 'emDash' };
type SectOpts = { final?: boolean; refs?: string; pgb?: string; pn?: SecPn; first?: boolean; vAlign?: string };
function sectBody(c: Ctx, s: PageSetup, o: SectOpts): string {
  const [w, h] = pageSize(s);
  const m = s.m;
  let x = o.refs ?? '';
  if (o.final && c.fnUsed) x += '<w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr>';
  x += `<w:pgSz w:w="${mmToTw(w)}" w:h="${mmToTw(h)}"${s.landscape ? ' w:orient="landscape"' : ''}/>`;
  x += `<w:pgMar w:top="${mmToTw(m.t)}" w:right="${mmToTw(m.r)}" w:bottom="${mmToTw(m.b)}" w:left="${mmToTw(m.l)}" w:header="${mmToTw(s.hdrDist)}" w:footer="${mmToTw(s.ftrDist)}" w:gutter="${mmToTw(m.gutter)}"/>`;
  x += o.pgb ?? '';
  if (s.lineNums !== 'none') x += `<w:lnNumType w:countBy="1" w:restart="${s.lineNums === 'page' ? 'newPage' : s.lineNums === 'section' ? 'newSection' : 'continuous'}"/>`;
  if (o.pn) x += pgNumXml(o.pn);
  x += '<w:cols w:space="708"/>';
  const va = o.vAlign ?? (s.vAlignBody && s.vAlignBody !== 'top' ? (s.vAlignBody === 'justify' ? 'both' : s.vAlignBody) : '');
  if (va && va !== 'top') x += `<w:vAlign w:val="${va}"/>`;
  if (o.first) x += '<w:titlePg/>';
  x += '<w:docGrid w:linePitch="360"/>';
  return x;
}
/** Chèn khối XML vào sectPr gốc trước phần tử đầu tiên trong danh sách (đúng thứ tự lược đồ) */
function insertInSect(x: string, ins: string, before: string[]): string {
  const m = new RegExp(`<w:(${before.join('|')})\\b`).exec(x);
  return m ? x.slice(0, m.index) + ins + x.slice(m.index) : x.replace(/<\/w:sectPr>\s*$/, ins + '</w:sectPr>');
}
/** Thay tham chiếu đầu/chân trang, đánh số trang, "trang đầu khác" trong sectPr gốc; phần còn lại giữ nguyên */
function patchSect(raw: string, refs: string, pn: SecPn, first: boolean): string {
  let x = raw.replace(/^(<w:sectPr\b[^>]*?)\s*\/>\s*$/, '$1></w:sectPr>');
  const head = /^<w:sectPr\b[^>]*>/.exec(x)?.[0] ?? '<w:sectPr>';
  let rest = x.slice(head.length).replace(/<w:(headerReference|footerReference)\b[^>]*\/>/g, '');
  // sectPrChange (theo dõi thay đổi) giữ nguyên phần bên trong
  const chg = /<w:sectPrChange\b[\s\S]*<\/w:sectPrChange>/.exec(rest)?.[0] ?? '';
  if (chg) rest = rest.replace(chg, '\u0000');
  rest = rest.replace(/<w:pgNumType\b[^>]*\/>|<w:pgNumType\b[^>]*>[\s\S]*?<\/w:pgNumType>/g, '').replace(/<w:titlePg\b[^>]*\/>/g, '');
  x = head + refs + rest;
  x = insertInSect(x, pgNumXml(pn), ['cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', '\u0000']);
  if (first) x = insertInSect(x, '<w:titlePg/>', ['textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', '\u0000']);
  return chg ? x.replace('\u0000', chg) : x;
}
/** Số cột của từng section: section mà nội dung là một khung .cols (Bố cục › Cột) */
type SecCols = { n: number; sep: boolean; gap: number };
function secCols(body: HTMLElement): (SecCols | null)[] {
  const out: (SecCols | null)[] = []; let cur: SecCols | null = null, other = false;
  const end = () => { out.push(other ? null : cur); cur = null; other = false; };
  for (const el of Array.from(body.children) as HTMLElement[]) {
    if (el.matches('.brk[data-brk^="sec"]')) { end(); continue; }
    if (el.classList.contains('cols') && !cur) {
      const g = el.style.columnGap;
      cur = { n: Math.max(1, parseInt(el.style.columnCount, 10) || 1), sep: /solid/.test(el.style.columnRule || el.style.columnRuleStyle), gap: Math.round((/pt$/.test(g) ? parseFloat(g) : 22.7) * 20) };
    } else if (!el.matches('.footnotes, .obj-layer, .brk, .cols') && !(el.tagName === 'P' && !el.textContent && !el.querySelector('img, svg, .kobj, .eq'))) other = true; // ngắt trang chia vùng cột thành nhiều khung liền nhau
  }
  end();
  return out;
}
const TAG1 = (t: string) => new RegExp(`<w:${t}\\b[^>]*/>|<w:${t}\\b[^>]*>[\\s\\S]*?</w:${t}>`);
/** Sửa phần của chính sectPr, không đụng bản cũ trong sectPrChange */
function onSect(x: string, fn: (x: string) => string): string {
  const chg = /<w:sectPrChange\b[\s\S]*<\/w:sectPrChange>/.exec(x)?.[0];
  return chg ? fn(x.replace(chg, '\u0000')).replace('\u0000', () => chg) : fn(x);
}
/** w:type là cách bắt đầu của chính section mang nó = loại dấu ngắt đứng trước section */
function patchSectType(x0: string, kind: string, prevRaw?: string): string {
  return onSect(x0, (x) => {
    const old = /<w:type\b[^>]*w:val="(\w+)"/.exec(x)?.[1] ?? 'nextPage', want = secType(kind);
    if (old === want) return x;
    // "Liên tục" giữa hai khổ giấy khác nhau hiện như sang trang mới (docx-read): giữ nguyên loại gốc
    const sheet = (s: string) => /<w:pgSz\b[^>]*w:w="(\d+)"/.exec(s)?.[1];
    if (old === 'continuous' && want === 'nextPage' && prevRaw && sheet(prevRaw) !== sheet(x)) return x;
    const y = x.replace(TAG1('type'), '');
    return want === 'nextPage' ? y : insertInSect(y, `<w:type w:val="${want}"/>`, ['pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'docGrid', '\u0000']);
  });
}
function patchSectCols(x0: string, want: SecCols | null | undefined, keep: boolean): string {
  return onSect(x0, (x) => {
    const old = TAG1('cols').exec(x)?.[0] ?? '', a = (n: string) => new RegExp(`w:${n}="([^"]*)"`).exec(/^<[^>]*>/.exec(old)?.[0] ?? '')?.[1];
    const n0 = +(a('num') ?? 1), sep0 = !/^(0|false|off)$/.test(a('sep') ?? '0'), gap0 = +(a('space') ?? 720);
    if (!want) {
      if (n0 < 2 || keep) return x;
    } else if (want.n === n0 && (n0 < 2 || (want.sep === sep0 && Math.abs(want.gap - gap0) < 2))) return x;
    const xml = want && want.n > 1 ? `<w:cols w:num="${want.n}"${want.sep ? ' w:sep="1"' : ''} w:space="${want.gap}"/>` : `<w:cols w:space="${gap0}"/>`;
    return insertInSect(x.replace(TAG1('cols'), ''), xml, ['formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', '\u0000']);
  });
}
/** Khổ giấy, hướng, lề của section đã đổi (trang ngang xen trang dọc, Thiết lập trang › Áp dụng cho…): thay w:pgSz/w:pgMar
    trong sectPr gốc, phần còn lại (đầu/chân trang, cột, viền trang…) giữ nguyên */
function patchSectGeo(raw: string, s: PageSetup): string {
  const [w, h] = pageSize(s); const m = s.m;
  const code = /<w:pgSz\b[^>]*\bw:code="(\d+)"/.exec(raw)?.[1];
  const geo = `<w:pgSz w:w="${mmToTw(w)}" w:h="${mmToTw(h)}"${s.landscape ? ' w:orient="landscape"' : ''}${code ? ` w:code="${code}"` : ''}/>`
    + `<w:pgMar w:top="${mmToTw(m.t)}" w:right="${mmToTw(m.r)}" w:bottom="${mmToTw(m.b)}" w:left="${mmToTw(m.l)}" w:header="${mmToTw(s.hdrDist)}" w:footer="${mmToTw(s.ftrDist)}" w:gutter="${mmToTw(m.gutter)}"/>`;
  let x = raw.replace(/^(<w:sectPr\b[^>]*?)\s*\/>\s*$/, '$1></w:sectPr>');
  // chỉ phần tử của chính sectPr (sectPrChange ở cuối giữ nguyên bản cũ bên trong)
  const chg = /<w:sectPrChange\b[\s\S]*<\/w:sectPrChange>/.exec(x)?.[0] ?? '';
  if (chg) x = x.replace(chg, '\u0000');
  x = x.replace(/<w:pgSz\b[^>]*\/>/, '').replace(/<w:pgMar\b[^>]*\/>/, '');
  x = insertInSect(x, geo, ['paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', '\u0000']);
  return chg ? x.replace('\u0000', chg) : x;
}
/** khổ giấy và lề trong sectPr gốc trùng thiết lập (sai số 0,2 mm) */
function sameRawGeo(raw: string, s: PageSetup): boolean {
  const sz = /<w:pgSz\b[^>]*>/.exec(raw)?.[0], mar = /<w:pgMar\b[^>]*>/.exec(raw)?.[0];
  if (!sz || !mar) return false;
  const a = (t: string, k: string) => Math.abs(+(new RegExp(`w:${k}="(-?\\d+)"`).exec(t)?.[1] ?? 0)) / 56.6929;
  const [w, h] = pageSize(s);
  const want = [w, h, s.m.t, s.m.b, s.m.l, s.m.r, s.m.gutter, s.hdrDist, s.ftrDist];
  const got = [a(sz, 'w'), a(sz, 'h'), a(mar, 'top'), a(mar, 'bottom'), a(mar, 'left'), a(mar, 'right'), a(mar, 'gutter'), a(mar, 'header'), a(mar, 'footer')];
  return want.every((v, i) => Math.abs(v - got[i]) < 0.2);
}
const withNs = (raw: string) => raw.replace(/^<w:sectPr[^>]*>/, (m) => m.includes('xmlns:w=') ? m : m.replace('<w:sectPr', `<w:sectPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`));
/** Thiết lập trang không kể phần đầu/chân trang và số trang (các phần đó vá riêng trong sectPr gốc) */
const geoKey = (s: PageSetup | undefined) => (s ? JSON.stringify({ ...s, hfLink: undefined, pnLast: undefined, diffFirst: undefined, start: undefined, pnChap: undefined, numFmt: undefined, pnPos: undefined }) : '');

/* ---------- gói ---------- */
const CT_OVR: Record<string, string> = {
  document: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  styles: 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
  settings: 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
  numbering: 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
  header: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
  footer: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
  footnotes: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
  comments: 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
  commentsExtended: 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml',
  fontTable: 'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
};
const CT_DEF: Record<string, string> = { glb: M3_MIME, png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', xml: 'application/xml', rels: 'application/vnd.openxmlformats-package.relationships+xml' };

function stylesXml(c: Ctx): string {
  const d = c.m.html ? undefined : undefined; void d;
  const font = (c.m as unknown as { defaults?: { font: string; size: number; before: number; after: number; lh: number; align?: string; ti?: number } }).defaults ?? { font: 'Times New Roman', size: 13, before: 0, after: 6, lh: 1.15 };
  const sz = Math.round(font.size * 2);
  const acc = (c.m.accents?.[0] ?? '#3C81B5').replace('#', '');
  // căn lề, thụt dòng đầu mặc định đang hiện trên màn hình (Bố cục đoạn › Đặt làm mặc định) là của Normal
  const jc = ({ justify: 'both', center: 'center', right: 'right', end: 'right' } as Record<string, string>)[font.align ?? ''], npr = (font.ti ? `<w:ind w:firstLine="${ptToTw(font.ti)}"/>` : '') + (jc ? `<w:jc w:val="${jc}"/>` : '');
  const HSP: Record<number, [number, number]> = { 1: [210, 90], 2: [150, 60], 3: [120, 60], 4: [120, 45], 5: [90, 45], 6: [90, 45], 7: [90, 45], 8: [90, 45], 9: [90, 45] };
  const H = (n: number, size: number, extra = '', bold = true) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${HSP[n][0]}" w:after="${HSP[n][1]}"/><w:ind w:firstLine="0"/><w:jc w:val="left"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr>${bold ? '<w:b/><w:bCs/>' : ''}${extra}${n === 1 ? `<w:color w:val="${acc}"/>` : ''}<w:sz w:val="${size * 2}"/><w:szCs w:val="${size * 2}"/></w:rPr></w:style>`;
  const TOC = (n: number) => `<w:style w:type="paragraph" w:styleId="TOC${n}"><w:name w:val="toc ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="60"/><w:ind w:left="${(n - 1) * 283}" w:firstLine="0"/></w:pPr></w:style>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles ${NS_DECL}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${esc(font.font)}" w:hAnsi="${esc(font.font)}" w:cs="${esc(font.font)}" w:eastAsia="${esc(font.font)}"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/><w:lang w:val="vi-VN" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="${ptToTw(font.before)}" w:after="${ptToTw(font.after)}" w:line="${Math.round(font.lh * 240)}" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>${npr ? `<w:pPr>${npr}</w:pPr>` : ''}</w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="210" w:after="90" w:line="271" w:lineRule="auto"/><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="${acc}"/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr></w:style>
${H(1, 15)}${H(2, 13.5)}${H(3, 13, '<w:i/><w:iCs/>')}${H(4, 13, '<w:i/><w:iCs/>')}${H(5, 13)}${H(6, 13, '<w:i/><w:iCs/>', false)}${H(7, 13, '<w:i/><w:iCs/>', false)}${H(8, 13, '<w:i/><w:iCs/>', false)}${H(9, 13, '<w:i/><w:iCs/>', false)}
<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr><w:rPr><w:i/><w:iCs/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="29"/><w:qFormat/><w:pPr><w:spacing w:before="200" w:after="160"/><w:ind w:left="864" w:right="864"/></w:pPr><w:rPr><w:i/><w:iCs/><w:color w:val="404040"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:left="720" w:firstLine="0"/><w:contextualSpacing/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>
${TOC(1)}${TOC(2)}${TOC(3)}${TOC(4)}${TOC(5)}${TOC(6)}
<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs><w:spacing w:before="0" w:after="0"/><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs><w:spacing w:before="0" w:after="0"/><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="CommentText"><w:name w:val="annotation text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/><w:rPr><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style>
</w:styles>`;
}
/** Bổ sung kiểu còn thiếu vào styles.xml gốc (chỉ những kiểu bộ ghi có thể tham chiếu) */
function ensureStyles(orig: string, c: Ctx, docXml: string): string {
  const need = ['Title', 'Heading1', 'Heading2', 'Heading3', 'Heading4', 'Heading5', 'Heading6', 'Heading7', 'Heading8', 'Heading9', 'Caption', 'Quote', 'ListParagraph', 'TOCHeading', 'TOC1', 'TOC2', 'TOC3', 'TOC4', 'TOC5', 'TOC6', 'Header', 'Footer', 'FootnoteText', 'FootnoteReference', 'CommentText', 'CommentReference', 'Hyperlink', 'TableGrid'];
  const gen = stylesXml(c);
  const have = new Set(Array.from(orig.matchAll(/w:styleId="([^"]+)"/g)).map((m) => m[1]));
  // chỉ thêm kiểu mà các phần vừa ghi có dùng (và kiểu chúng dựa vào): tệp Word mở ra rồi lưu, styles.xml không phình thêm kiểu thừa
  const used = new Set<string>();
  const refs = (x: string) => { for (const m of x.matchAll(/<w:(?:pStyle|rStyle|tblStyle|basedOn|next|link) w:val="([^"]+)"/g)) used.add(m[1]); };
  refs(docXml); // document.xml chưa nằm trong c.parts lúc này
  for (const x of Object.values(c.parts)) if (typeof x === 'string') refs(x);
  let add = '';
  for (let more = true; more;) {
    more = false;
    for (const id of need) if (!have.has(id) && used.has(id)) { const m = gen.match(new RegExp(`<w:style [^>]*w:styleId="${id}">[\\s\\S]*?</w:style>`)); have.add(id); if (m) { add += m[0]; refs(m[0]); more = true; } }
  }
  return add ? orig.replace(/<\/w:styles>\s*$/, add + '</w:styles>') : orig;
}

/** out: (tùy chọn) nhận sectPr cuối + chữ ký đầu/chân trang của tệp vừa ghi – tệp vừa lưu thành bản gốc cho lần lưu sau
    (đầu/chân trang không sửa tiếp thì giữ nguyên phần đã ghi, không dựng lại) */
export async function writeDocx(m0: DocxModel, out?: { lastSect?: string; hfSig0?: string; objs?: Record<string, string> }): Promise<Uint8Array> {
  const m = { ...m0 };
  const zip = m.keep ? await JSZip.loadAsync(m.keep) : new JSZip();
  const text = async (p: string) => { const f = zip.file(p); return f ? await f.async('string') : undefined; };
  const docPart = 'word/document.xml';
  const origRelsXml = await text(relsPath(docPart));
  const rels = readRels(origRelsXml);
  const [pw] = pageSize(m.setup);
  const textWidthTw = mmToTw(pw - m.setup.m.l - m.setup.m.r - m.setup.m.gutter);
  const existingNums = new Set<string>();
  // Phần lấy từ tệp gốc mang mã kiểu của tệp; mọi phần ghi ra đều được đổi mã chuẩn → mã của tệp ở cuối (localizeStyleRefs). Khi hai kiểu
  // đổi mã cho nhau (styleAliases), mã của tệp cũng là một mã chuẩn nên XML gốc phải về mã chuẩn TRƯỚC, không thì bị đổi nhầm sang kiểu kia
  const stylesOrig = await text('word/styles.xml');
  const sAlias = stylesOrig ? styleAliases(stylesOfXml(stylesOrig)) : new Map<string, string>();
  const canonSrc = (x: string | undefined) => (x === undefined ? x : canonStyleRefs(x, sAlias));
  const numberingXml = canonSrc(await text('word/numbering.xml'));
  if (numberingXml) for (const mm of numberingXml.matchAll(/<w:num w:numId="(\d+)"/g)) existingNums.add(mm[1]);
  let nextNum = 1, nextAbs = 0;
  if (numberingXml) { for (const mm of numberingXml.matchAll(/w:numId="(\d+)"/g)) nextNum = Math.max(nextNum, +mm[1] + 1); for (const mm of numberingXml.matchAll(/w:abstractNumId="(\d+)"/g)) nextAbs = Math.max(nextAbs, +mm[1] + 1); }
  let mediaN = 0;
  let modelN = 0; // tệp GLB đã có trong tệp gốc: mô hình mới lấy số kế tiếp, không ghi đè
  zip.forEach((p) => { const mm = p.match(/^word\/media\/image(\d+)\./); if (mm) mediaN = Math.max(mediaN, +mm[1]); const m3 = p.match(/^word\/media\/model3d(\d+)\./i); if (m3) modelN = Math.max(modelN, +m3[1]); });
  charStyleIds = new Map((m.styles ?? []).filter((x) => kindOf(x) === 'linked').map((x) => [x.id, x.id + 'Char']));
  const c: Ctx = { m, modelN, lhf: fontLineFactor((m as unknown as { defaults?: { font?: string } }).defaults?.font), rels, nextRel: rels.length + 1, media: [], parts: {}, nums: [], absNums: [], nextNum, nextAbs, existingNums, fnUsed: 0, cmts: [], revId: 1000, textWidthTw, mediaN, ctDefaults: new Set(), bookmarkId: 100, rsidSeed: '', buPics: { base: Math.max(-1, ...Array.from((numberingXml ?? '').matchAll(/w:numPicBulletId="(\d+)"/g), (q) => +q[1])) + 1, l: [] } };
  { const d = (m as unknown as { defaults?: { align?: string; ti?: number } }).defaults; c.normalJc = !!d?.align && !/^(left|start)$/.test(d.align); c.normalTi = !!d?.ti; }
  if (!m.keep) rels.push({ id: 'rId1', type: REL('styles'), target: 'styles.xml' }, { id: 'rId2', type: REL('settings'), target: 'settings.xml' }, { id: 'rId3', type: REL('fontTable'), target: 'fontTable.xml' });
  { const so = await text('word/settings.xml'); const mm = so?.match(/w:name="compatibilityMode"[^>]*?w:val="(\d+)"/) ?? so?.match(/w:val="(\d+)"[^>]*?w:name="compatibilityMode"/); c.compat = so ? (mm ? +mm[1] : 0) : 15; }
  c.nextRel = rels.length + 1;
  // đối tượng dán từ tài liệu khác: chép phần nó cần sang gói này
  const carryCt = new Map<string, string>();
  if (m.xsrc && m.objs) {
    const o = await carryObjs(m.objs, m.xsrc, m.html + (m.cover ?? ''), {
      has: (p) => !!zip.file(p), put: (p, d, t) => { zip.file(p, d, { createFolders: false }); if (t) carryCt.set('/' + p, t); }, rel: (t, g, x) => addRel(c, t, g, x),
    });
    if (o) { m.objs = o; if (out) out.objs = o; }
  }

  await progStep(0.15);
  // --- thân ---
  const body: string[] = [];
  const coverHtml = m.cover?.trim();
  const hasCover = !!coverHtml; // trang bìa trống (hoặc chỉ có khung) vẫn là một trang
  if (hasCover) {
    const cov: string[] = [];
    c.inCover = true; bodyXml(c, coverInline(coverHtml!), cov); c.inCover = false;
    // section bìa: căn dọc, không đầu/chân trang (titlePg với phần trống)
    const emptyId = addRel(c, REL('header'), 'header_cover.xml');
    c.parts['word/header_cover.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr ${NS_DECL}><w:p/></w:hdr>`;
    const emptyF = addRel(c, REL('footer'), 'footer_cover.xml');
    c.parts['word/footer_cover.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr ${NS_DECL}><w:p/></w:ftr>`;
    const va = m.setup.coverVAlign === 'justify' ? 'both' : m.setup.coverVAlign;
    const sect = `<w:sectPr><w:headerReference w:type="first" r:id="${emptyId}"/><w:footerReference w:type="first" r:id="${emptyF}"/><w:type w:val="nextPage"/>${sectBody(c, m.setup, { pgb: pgBordersXml(m.coverBorder), first: true, vAlign: va })}</w:sectPr>`;
    body.push(coverXml(cov, sect));
  }

  // --- đầu/chân trang + số trang theo từng section ---
  // Section i < cuối lưu trên dấu ngắt kết thúc nó; section cuối là trạng thái chung (sections.ts).
  // Mỗi loại (mặc định/trang đầu/trang chẵn) × (đầu/chân): không đổi so với lúc mở → giữ tham chiếu gốc;
  // giống phần đang có hiệu lực ở section trước → không ghi (Word tự "Liên kết với trước"); khác → ghi phần mới.
  const brkEls = Array.from(new DOMParser().parseFromString(`<!doctype html><body>${m.html}</body>`, 'text/html').body.querySelectorAll<HTMLElement>('.brk[data-brk^="sec"]'));
  const secs = buildSecs(brkEls.map(readSecData), m.hf, m.setup);
  const types = hfTypes(secs, m.setup);
  const nSec = secs.length;
  const EMPTY_KEY = partKey({ hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' }, 'hdr');
  const live: Record<string, string> = {}; // loại|phần → nội dung đang có hiệu lực (theo thứ tự section)
  const hfNo = { hdr: 1, ftr: 1 };
  const hfName = (part: 'hdr' | 'ftr') => { const base = part === 'hdr' ? 'header' : 'footer'; let k = hfNo[part]; while (zip.file(`word/${base}_po${k}.xml`) || c.parts[`word/${base}_po${k}.xml`]) k++; hfNo[part] = k; return `${base}_po${k}.xml`; };
  // nội dung lúc mở tệp → r:id của phần gốc: section mới tách ra (hoặc section mất chỗ "Liên kết với trước") có cùng đầu/chân trang thì trỏ
  // về đúng phần gốc như Word, không dựng lại (dựng lại mất tab, bảng, khoảng cách riêng của phần gốc)
  const rawSectOf = (i: number) => { if (i === nSec - 1) return m.lastSect ? dropNs(m.lastSect, NS_DECL) : ''; const r = brkEls[i]?.getAttribute('data-sect'); return r ? withNs(r) : ''; };
  const sigOf = (i: number) => parseSig(i === nSec - 1 ? m.hfSig0 : brkEls[i].getAttribute('data-hf0'));
  const rawPart = new Map<string, string>();
  for (let i = 0; i < nSec; i++) {
    const src = rawSectOf(i), sig = src ? sigOf(i) : null; if (!sig) continue;
    for (const mm of src.matchAll(/<w:(header|footer)Reference\b[^>]*\/>/g)) {
      const T = /w:type="(\w+)"/.exec(mm[0])?.[1], id = /r:id="([^"]*)"/.exec(mm[0])?.[1], part = mm[1] === 'header' ? 'hdr' : 'ftr', k = sig.k[`${T}|${part}`];
      if (id && k !== undefined && !rawPart.has(`${part}|${k}`)) rawPart.set(`${part}|${k}`, id);
    }
  }
  const secXml: string[] = []; const secSame: boolean[] = [];
  const colsAt = secCols(brkEls[0]?.ownerDocument.body ?? new DOMParser().parseFromString(`<!doctype html><body>${m.html}</body>`, 'text/html').body);
  let finalSect = '';
  const setupSame = !!m.setupOrig && geoKey(m.setup) === geoKey(m.setupOrig);
  const borderSame = m.pageBorder === undefined || sameBorder(m.pageBorder, m.pageBorderOrig);
  const origPgb = m.lastSect?.match(/<w:pgBorders[\s\S]*?<\/w:pgBorders>/)?.[0] ?? '';
  const pgb = borderSame && origPgb ? dropNs(origPgb, NS_DECL) : pgBordersXml(m.pageBorder);
  for (let i = 0; i < nSec; i++) {
    const last = i === nSec - 1;
    const d = secs[i];
    const eff = effHF(secs, i);
    const pn = secPn(secs, i, hasCover);
    const rawSect = brkEls[i]?.getAttribute('data-sect');
    const refSrc = rawSectOf(i);
    const raw = last && !setupSame ? '' : refSrc; // sectPr gốc còn dùng được (section cuối: khi thiết lập trang không đổi)
    const orig = sigOf(i);
    const keys = secKeys(eff, types, m.setup.pnPos);
    let refs = '', kept = 0;
    for (const T of types) for (const part of ['hdr', 'ftr'] as const) {
      const id = `${T}|${part}`;
      const tag = part === 'hdr' ? 'headerReference' : 'footerReference';
      const rawRef = refSrc ? new RegExp(`<w:${tag}\\b[^>]*w:type="${T}"[^>]*/>`).exec(refSrc)?.[0] : undefined;
      const same = keys[id] === (live[id] ?? EMPTY_KEY);
      if (refSrc && orig && orig.k[id] === keys[id] && (rawRef || same)) { // không có tham chiếu gốc mà section liền trước đã khác → phải ghi tham chiếu
        if (rawRef) { refs += rawRef; live[id] = keys[id]; }
        kept++;
        continue;
      }
      // bật Trang đầu khác mà để trống: vẫn ghi phần trống, không thì phần mềm khác hiện đầu/chân trang của các trang sau ở trang đầu
      if (same && !(T === 'first' && d.first && live[id] === undefined && !refSrc)) continue;
      const rid = rawPart.get(`${part}|${keys[id]}`);
      if (rid) { refs += `<w:${tag} w:type="${T}" r:id="${rid}"/>`; live[id] = keys[id]; continue; }
      const h = T === 'first' ? eff.first : T === 'even' ? eff.even : eff.def;
      const name = hfName(part);
      c.parts['word/' + name] = hfPartXml(c, h[part], part === 'hdr' ? h.hs : h.fs, part === 'hdr', part === 'hdr' && m.setup.pnPos ? pnPosXml(c, m.setup.pnPos, T !== 'even') : '', name, part === 'hdr' ? h.hx : h.fx, hfGeoOf(c, last ? m.setup : { ...m.setup, ...(readSecGeo(brkEls[i]) ?? {}) }));
      refs += `<w:${tag} w:type="${T}" r:id="${addRel(c, REL(part === 'hdr' ? 'header' : 'footer'), name)}"/>`;
      live[id] = keys[id];
    }
    const metaSame = !!orig && orig.m === JSON.stringify({ f: d.first, p: pn });
    // khổ giấy/lề riêng của section (W29): dấu ngắt mang data-pg; không có = theo thiết lập chung
    const gi = last ? null : readSecGeo(brkEls[i]);
    const sGeo: PageSetup = gi ? { ...m.setup, ...gi } : m.setup;
    // so với khổ/lề ghi trong chính sectPr gốc của dấu ngắt (không theo khóa nhớ lúc mở: sau mỗi lần lưu thiết lập chung đổi mốc)
    const geoChanged = !last && !!raw && !sameRawGeo(raw, sGeo);
    let xml: string;
    if (raw && kept === types.length * 2 && metaSame && Object.keys(orig!.k).length === types.length * 2) xml = raw;
    else if (raw) xml = patchSect(raw, refs, pn, d.first);
    else xml = last ? '' : `<w:sectPr>${refs}${sectBody(c, sGeo, { pn, first: d.first })}</w:sectPr>`;
    if (geoChanged) xml = patchSectGeo(xml, sGeo);
    if (!last && brkEls[i].hasAttribute('data-pgb')) xml = withPgBorders(xml, pgBordersXml(brkBorder(brkEls[i])));
    const keepCols = last ? !!m.setup.rawCols : !!brkEls[i].dataset.rawcols;
    const done = (x: string) => patchSectCols(i ? patchSectType(x, brkEls[i - 1].dataset.brk ?? '', brkEls[i - 1].dataset.sect) : x, colsAt[i], keepCols);
    if (last) {
      if (raw) { if (!borderSame) xml = withPgBorders(xml, pgb); finalSect = done(xml); }
      else finalSect = done(`<w:sectPr>${sectBody(c, m.setup, { final: true, refs, pgb, pn, first: d.first })}</w:sectPr>`);
    } else { xml = done(xml); secXml.push(xml); secSame.push(!!rawSect && xml === raw); }
  }
  c.secXml = secXml; c.secSame = secSame; c.secI = 0;
  if (out) { out.lastSect = finalSect; out.hfSig0 = secSig(secs, nSec - 1, types, hasCover, m.setup.pnPos); }
  // phần không sửa kể từ lúc mở tệp → XML gốc của Word (docx-keep.ts)
  const src = m.src; let root = `<w:document ${NS_DECL}>`, lead = '', content: string;
  const srcXml = canonSrc(src ? await JSZip.loadAsync(src.bytes).then((z) => z.file(docPart)?.async('string')) : undefined);
  const dr = srcXml ? docRoot(srcXml, NS_DECL) : null;
  if (src && srcXml && dr) {
    root = dr.open; lead = dr.lead;
    for (const mm of srcXml.matchAll(/<w:(?:ins|del|\w+Change)\s[^>]*?w:id="(\d+)"/g)) c.revId = Math.max(c.revId, +mm[1] + 1); // dấu theo dõi của tệp giữ số hiệu gốc
    for (const mm of srcXml.matchAll(/<w:bookmarkStart\b[^>]*?w:id="(\d+)"/g)) c.bookmarkId = Math.max(c.bookmarkId, +mm[1] + 1);
    const fnSame = !!m.fnOrig && JSON.stringify(m.footnotes) === JSON.stringify(m.fnOrig) && !!zip.file('word/footnotes.xml');
    if (!src.base) {
      const o: string[] = [];
      bodyXml({ ...c, m: { ...m, html: src.html, headNum: src.headNum }, rels: c.rels.map((r) => ({ ...r })), media: [], parts: {}, nums: [], absNums: [], cmts: [], cmtLeft: undefined, basing: true, secXml: undefined, secSame: undefined, usedK: undefined, skipBr: undefined, tocBm: undefined, tocSkips: undefined, tofEdits: undefined, nrg: undefined, headNumId: undefined }, src.html, o);
      src.base = baseOf(o.join('')); src.html = '';
    }
    const raw = (c.raw = new RawDoc(srcXml, (id) => c.rels.some((r) => r.id === id), fnSame));
    bodyXml(c, m.html, body);
    // kiểu (hoặc kiểu nó dựa trên) đã sửa trong phiên này → danh sách đánh số của kiểu có thể đã đổi
    const stById = new Map((m.styles ?? []).map((x) => [x.id, x]));
    const styleDirty = (id: string) => { for (let k = 0, cur: string | undefined = id; k < 12 && cur; k++) { const x = stById.get(cur); if (!x) return false; if (x.mod) return true; cur = x.up ?? x.base; } return false; };
    content = fixBookmarks(resolveKeep(body.join(''), src.base, raw, (globalThis as { __keepStat?: Record<string, [number, number]> }).__keepStat, styleDirty));
  } else { bodyXml(c, m.html, body); content = stripMarks(body.join('')); }
  if (!content) content = '<w:p/>';
  await progStep(0.55);
  content = joinNewBrk(content);
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${root}${lead}<w:body>${content}${finalSect}</w:body></w:document>`;
  // phần đầu/chân trang không còn section nào tham chiếu (đã thay bằng phần mới) → bỏ khỏi gói
  // (sectPr gốc tách riêng có thể mang tiền tố khác r:, vd. ns1:id)
  const usedIds = new Set(Array.from(documentXml.matchAll(/\s[\w.-]+:id="([^"]+)"/g), (x) => x[1]));
  for (let i = c.rels.length - 1; i >= 0; i--) {
    const r = c.rels[i];
    if ((r.type !== REL('header') && r.type !== REL('footer')) || usedIds.has(r.id)) continue;
    c.rels.splice(i, 1);
    if (c.rels.some((x) => x.target === r.target)) continue;
    const path = r.target.startsWith('/') ? r.target.slice(1) : 'word/' + r.target;
    zip.remove(path); zip.remove(relsPath(path)); delete c.parts[path];
  }

  // --- chú thích ---
  if (c.fnUsed) {
    const fnChanged = !m.fnOrig || JSON.stringify(m.footnotes) !== JSON.stringify(m.fnOrig) || !zip.file('word/footnotes.xml');
    if (fnChanged) {
      const notes = Array.from({ length: c.fnUsed }, (_, i) => { // "()" ở đầu: số tự động nằm giữa hai dấu ngoặc
        const tx = m.footnotes[i] ?? '', par = tx.startsWith('()'), sup = (t: string) => (par ? `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>${t}</w:t></w:r>` : '');
        return `<w:footnote w:id="${i + 1}"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>${sup('(')}<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>${sup(')')}${runXml(par ? tx.slice(2) : ' ' + tx, {})}</w:p></w:footnote>`;
      }).join('');
      c.parts['word/footnotes.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes ${NS_DECL}><w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>${notes}</w:footnotes>`;
    }
    addRel(c, REL('footnotes'), 'footnotes.xml');
  }
  // --- nhận xét ---
  if (c.cmts.length) {
    const cmXml = c.cmts.map((cm) => { const d = m.comments.find((x) => x.id === cm.key); const pid = (0x10000000 + cm.id * 7919).toString(16).toUpperCase().padStart(8, '0'); return `<w:comment w:id="${cm.id}" w:author="${esc(d?.author ?? 'P.Office')}" w:date="${esc((d?.time ?? new Date().toISOString().slice(0, 16)) + ':00Z')}" w:initials="${esc((d?.author ?? 'P').split(/\s+/).map((w) => w[0] ?? '').join('').slice(0, 3))}"><w:p w14:paraId="${pid}"><w:pPr><w:pStyle w:val="CommentText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>${runXml(d?.text ?? '', {})}</w:p></w:comment>`; }).join('');
    c.parts['word/comments.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments ${NS_DECL}>${cmXml}</w:comments>`;
    addRel(c, REL('comments'), 'comments.xml');
    const ext = c.cmts.map((cm) => { const d = m.comments.find((x) => x.id === cm.key); const pid = (0x10000000 + cm.id * 7919).toString(16).toUpperCase().padStart(8, '0'); return `<w15:commentEx w15:paraId="${pid}" w15:done="${d?.resolved ? 1 : 0}"/>`; }).join('');
    c.parts['word/commentsExtended.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w15:commentsEx ${NS_DECL}>${ext}</w15:commentsEx>`;
    addRel(c, 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'commentsExtended.xml');
  } else if (zip.file('word/comments.xml')) {
    // không còn nhận xét: bỏ phần cũ để Word không báo lỗi tham chiếu
    zip.remove('word/comments.xml'); zip.remove('word/commentsExtended.xml');
    for (let i = c.rels.length - 1; i >= 0; i--) if (c.rels[i].type === REL('comments') || c.rels[i].type.endsWith('/commentsExtended')) c.rels.splice(i, 1);
  }
  // --- đánh số theo kiểu (Sửa kiểu › Đánh số): mỗi kiểu một danh sách một cấp ---
  const styleNums: Record<string, number> = {};
  let numX0 = numberingXml, numPatched = false;
  const fresh = new Map<string, StyleDef[]>();
  for (const st of m.styles ?? []) {
    const n = st.mod ? st.para.num : undefined; if (!n) continue;
    if (n.nid && numX0 && c.existingNums.has(n.nid)) {
      const x = n.sig === numKey(n) ? numX0 : patchStyleList(numX0, st, m.styles ?? []);
      if (x !== null) { if (x !== numX0) { numX0 = x; numPatched = true; } styleNums[st.id] = +n.nid; continue; }
    }
    // cùng danh sách và khác cấp → chung một danh sách
    let k = n.list ?? 'ps:' + st.id; while (fresh.get(k)?.some((o) => (o.para.num!.lvl ?? 0) === (n.lvl ?? 0))) k += '+';
    fresh.set(k, [...(fresh.get(k) ?? []), st]);
  }
  for (const g of fresh.values()) { const id = styleNumIdFor(c, g); for (const st of g) styleNums[st.id] = id; }
  // --- đánh số ---
  if (c.nums.length || !numberingXml || numPatched) {
    if (numberingXml) {
      let x = numX0!;
      // abstractNum phải đứng trước num
      const firstNum = x.indexOf('<w:num ');
      x = firstNum >= 0 ? x.slice(0, firstNum) + c.absNums.join('') + x.slice(firstNum) : x.replace(/<\/w:numbering>\s*$/, c.absNums.join('') + '</w:numbering>');
      x = x.replace(/<\/w:numbering>\s*$/, c.nums.join('') + '</w:numbering>');
      c.parts['word/numbering.xml'] = x;
    } else if (c.nums.length) {
      c.parts['word/numbering.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering ${NS_DECL}>${c.absNums.join('')}${c.nums.join('')}</w:numbering>`;
      addRel(c, REL('numbering'), 'numbering.xml');
    }
  }
  if (c.buPics?.l.length && c.parts['word/numbering.xml']) { // ảnh làm dấu đầu dòng: w:numPicBullet đứng đầu tệp, ảnh nối qua numbering.xml.rels
    const rp = 'word/_rels/numbering.xml.rels', old = c.parts[rp] ?? (await text(rp)) ?? '', add = c.buPics.l.map((p, i) => `<Relationship Id="rIdPoBu${c.buPics!.base + i}" Type="${REL('image')}" Target="${p.path}"/>`).join('');
    c.parts[rp] = /<\/Relationships>/.test(old) ? old.replace('</Relationships>', add + '</Relationships>') : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${add}</Relationships>`;
    const px = c.buPics.l.map((p, i) => { const n = c.buPics!.base + i; return `<w:numPicBullet w:numPicBulletId="${n}"><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" id="_x0000_i${1200 + n}" style="width:${(9 * p.k).toFixed(1)}pt;height:9pt" o:bullet="t"><v:imagedata xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdPoBu${n}" o:title=""/></v:shape></w:pict></w:numPicBullet>`; }).join('');
    c.parts['word/numbering.xml'] = c.parts['word/numbering.xml'].replace(/(<w:numbering\b[^>]*>(?:\s*<w:numPicBullet\b[\s\S]*?<\/w:numPicBullet>)*)/, (z) => z + px);
  }
  // --- styles, settings, fontTable ---
  // Word bản địa hóa: mã kiểu dựng sẵn của tệp khác mã chuẩn (tiếng Việt "Binhthng", "u1"…) – dựng ở mã chuẩn rồi đổi ngược về mã của tệp
  const toFile = new Map(Array.from(sAlias, ([f, k]) => [k, f] as [string, string]));
  c.parts['word/styles.xml'] = upsertStyles(removeStyles(stylesOrig ? ensureStyles(canonStyleRefs(stylesOrig, sAlias), c, documentXml) : stylesXml(c), m.stylesDeleted ?? []), m.styles, styleNums);
  const settingsOrig = await text('word/settings.xml');
  const settingsFlags = `${m.setup.diffOddEven ? '<w:evenAndOddHeaders/>' : ''}${m.setup.multi === 'mirror' || m.setup.multi === 'book' ? '<w:mirrorMargins/>' : ''}${m.setup.gutterPos === 'top' ? '<w:gutterAtTop/>' : ''}${m.track ? '<w:trackRevisions/>' : ''}${protectXml(m.protect ?? 'none', m.protectOrig)}${m.setup.hyphen ? '<w:autoHyphenation/>' : ''}`;
  if (settingsOrig) {
    let s = stripProtect(settingsOrig).replace(/<w:evenAndOddHeaders[^>]*\/>|<w:mirrorMargins[^>]*\/>|<w:gutterAtTop[^>]*\/>|<w:trackRevisions[^>]*\/>|<w:autoHyphenation[^>]*\/>/g, '');
    // các cờ này đứng đầu settings theo lược đồ; chèn sau <w:settings ...>
    s = s.replace(/(<w:settings[^>]*>)/, `$1${settingsFlags}`);
    c.parts['word/settings.xml'] = s;
  } else c.parts['word/settings.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings ${NS_DECL}>${settingsFlags}<w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`;
  // settings trỏ tới chú thích phân cách (w:footnotePr/w:endnotePr › w:footnote id -1, 0) mà tài liệu không có footnotes.xml/endnotes.xml
  // → Word báo "nội dung không đọc được" (Footnotes 1). Bản 1.0.9 trở về trước ghi nhầm khối này vào tài liệu mới → gỡ khi lưu lại.
  for (const [k, part] of [['footnote', 'footnotes'], ['endnote', 'endnotes']] as const) {
    const has = c.rels.some((r) => r.type.endsWith('/' + part)) && (!!c.parts[`word/${part}.xml`] || !!zip.file(`word/${part}.xml`));
    if (!has) c.parts['word/settings.xml'] = c.parts['word/settings.xml'].replace(new RegExp(`<w:${k}Pr>[\\s\\S]*?</w:${k}Pr>|<w:${k}Pr/>`, 'g'), '');
  }
  c.parts['word/settings.xml'] = putDocVar(c.parts['word/settings.xml'], TOC_SKIP_VAR, c.tocSkips?.some(hasMan) ? JSON.stringify(c.tocSkips) : null);
  c.parts['word/settings.xml'] = putDocVar(c.parts['word/settings.xml'], TOF_EDIT_VAR, c.tofEdits?.some(hasMan) ? JSON.stringify(c.tofEdits) : null);
  if (!zip.file('word/fontTable.xml')) c.parts['word/fontTable.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:fonts ${NS_DECL}><w:font w:name="Times New Roman"><w:panose1 w:val="02020603050405020304"/><w:family w:val="roman"/><w:pitch w:val="variable"/></w:font><w:font w:name="Calibri"><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font></w:fonts>`;
  // footnotes.xml mới cần quan hệ ngay cả khi giữ nguyên
  // --- docProps ---
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const coreOrig = await text('docProps/core.xml');
  const title = m.title ?? '';
  if (coreOrig) c.parts['docProps/core.xml'] = coreOrig.replace(/(<dcterms:modified[^>]*>)[^<]*(<\/dcterms:modified>)/, `$1${now}$2`).replace(/(<dc:title>)[^<]*(<\/dc:title>)/, `$1${escT(title)}$2`);
  else c.parts['docProps/core.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${escT(title)}</dc:title><dc:creator>P.Office Writer</dc:creator><cp:lastModifiedBy>P.Office Writer</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`;
  if (!zip.file('docProps/app.xml')) c.parts['docProps/app.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>P.Office Writer</Application></Properties>`;
  // --- nguồn trích dẫn: customXml/itemN.xml (b:Sources) như Word ---
  if (m.sources && (m.sources.length || m.bibPart)) {
    const xml = sourcesXml(m.sources, m.bibStyle ?? 'APA');
    if (m.bibPart && zip.file(m.bibPart)) c.parts[m.bibPart] = xml;
    else {
      let n = 1; while (zip.file(`customXml/item${n}.xml`) || zip.file(`customXml/itemProps${n}.xml`)) n++;
      c.parts[`customXml/item${n}.xml`] = xml;
      c.parts[`customXml/itemProps${n}.xml`] = `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="${newGuid()}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"/></ds:schemaRefs></ds:datastoreItem>`;
      c.parts[`customXml/_rels/item${n}.xml.rels`] = writeRels([{ id: 'rId1', type: REL('customXmlProps'), target: `itemProps${n}.xml` }]);
      c.rels.push({ id: 'rId' + c.nextRel++, type: REL('customXml'), target: `../customXml/item${n}.xml` });
    }
  }
  // --- tab Thiết kế: màu trang, hình mờ (nằm trong đầu trang), màu và phông chủ đề ---
  c.parts[docPart] = m.pageColor === undefined ? documentXml : putBackground(documentXml, m.pageColor);
  if (m.pageColor !== undefined) c.parts['word/settings.xml'] = putBgFlag(c.parts['word/settings.xml'], !!m.pageColor);
  if (m.watermark !== undefined && (m.watermark || m.wmOrig)) {
    const hx = new Map<string, string>(), ims = new Map<string, Map<string, string>>();
    for (const r of c.rels) if (r.type === REL('header')) { const p = r.target.startsWith('/') ? r.target.slice(1) : 'word/' + r.target, x = c.parts[p] ?? await text(p); if (x) { hx.set(p, x); ims.set(p, await imgsOfPart(zip, p)); } }
    const [gw, gh] = pageSize(m.setup), g = m.setup.m;
    c.parts[docPart] = putWatermark(c.parts[docPart], m.watermark, {
      get: (p) => hx.get(p), set: (p, x) => { hx.set(p, x); c.parts[p] = x; },
      path: (id) => { const r = c.rels.find((x) => x.id === id); return r && (r.target.startsWith('/') ? r.target.slice(1) : 'word/' + r.target); },
      addHeader: (name) => addRel(c, REL('header'), name),
      img: (p) => (id) => ims.get(p)?.get(id),
      addImg: (p, src) => {
        const mm = /^data:(image\/[a-z+]+);base64,(.*)$/s.exec(src)!, ext = mm[1] === 'image/jpeg' ? 'jpeg' : mm[1] === 'image/gif' ? 'gif' : 'png';
        const known = c.media.find((x) => x.path.startsWith('word/media/watermark')), name = known ? known.path.slice(5) : `media/watermark${++c.mediaN}.${ext}`;
        if (!known) { c.media.push({ path: 'word/' + name, data: b64ToBytes(mm[2]) }); c.ctDefaults.add(ext); }
        const rp = relsPath(p), own = readRels(c.parts[rp] ?? hx.get(rp)); let k = 1; while (own.some((r) => r.id === 'rIdWm' + k)) k++;
        own.push({ id: 'rIdWm' + k, type: REL('image'), target: name }); c.parts[rp] = writeRels(own); return 'rIdWm' + k;
      },
      evenOdd: !!m.setup.diffOddEven, area: { w: (gw - g.l - g.r - g.gutter) * 72 / 25.4, h: (gh - g.t - g.b) * 72 / 25.4 },
      ...(m.keep && sameWm(m.watermark, m.wmOrig ?? null) ? { only: (p: string) => /\/header_(?:po|wm)\d+\.xml$/.test(p) } : {}),
    });
  }
  if (m.accents) {
    const tr = c.rels.find((r) => r.type === REL('theme')), tp = tr ? (tr.target.startsWith('/') ? tr.target.slice(1) : 'word/' + tr.target) : 'word/theme/theme1.xml';
    const old = tr ? await text(tp) : undefined, same = JSON.stringify(m.accents) === JSON.stringify(m.accentsOrig);
    if (old ? !same || m.themeFonts : !m.keep || !same || m.themeFonts) c.parts[tp] = patchTheme(old ?? themeXml(undefined, 'Times New Roman'), m.accents, m.themeFonts);
    if (!tr && c.parts[tp]) addRel(c, REL('theme'), 'theme/theme1.xml');
  }
  resolveRestarts(c, styleNums, numberingXml, m.styles);
  const NF = { createFolders: false }; // không thêm mục thư mục vào gói (tệp Word không có)
  // đầu/chân trang, chú thích… không qua resolveKeep: đoạn dán từ thân tài liệu còn mang data-ox thì bỏ dấu giữ nguyên văn (ký tự điều khiển) ở đây
  const noMarks = (x: string) => (/[\u0001-\u0005]/.test(x) ? stripMarks(x) : x);
  for (const [p, x0] of Object.entries(c.parts)) { const x = /\.xml$/i.test(p) ? noMarks(x0) : x0; zip.file(p, toFile.size && /\.xml$/i.test(p) && !p.includes('_rels/') ? localizeStyleRefs(x, toFile) : x, NF); }
  for (const md of c.media) zip.file(md.path, md.data, NF);
  zip.file(relsPath(docPart), writeRels(c.rels), NF);
  if (!zip.file('_rels/.rels')) zip.file('_rels/.rels', writeRels([{ id: 'rId1', type: REL('officeDocument'), target: 'word/document.xml' }, { id: 'rId2', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' }, { id: 'rId3', type: REL('extended-properties'), target: 'docProps/app.xml' }]), NF);
  // content types
  const ctOrig = await text('[Content_Types].xml');
  const defaults = new Map<string, string>(); const overrides = new Map<string, string>();
  if (ctOrig) { const d = parseXml(ctOrig); for (const e of Array.from(d.getElementsByTagName('Default'))) defaults.set(e.getAttribute('Extension')!.toLowerCase(), e.getAttribute('ContentType')!); for (const e of Array.from(d.getElementsByTagName('Override'))) overrides.set(e.getAttribute('PartName')!, e.getAttribute('ContentType')!); }
  defaults.set('rels', CT_DEF.rels); defaults.set('xml', CT_DEF.xml);
  for (const e of c.ctDefaults) defaults.set(e, CT_DEF[e]);
  for (const [p, t] of carryCt) overrides.set(p, t);
  zip.forEach((p) => { const ext = p.slice(p.lastIndexOf('.') + 1).toLowerCase(); if (p.startsWith('word/media/') && CT_DEF[ext] && !defaults.has(ext)) defaults.set(ext, CT_DEF[ext]); });
  const ov = (p: string, t: string) => { if (zip.file(p)) overrides.set('/' + p, t); else overrides.delete('/' + p); };
  ov('word/document.xml', CT_OVR.document); ov('word/styles.xml', CT_OVR.styles); ov('word/settings.xml', CT_OVR.settings); ov('word/fontTable.xml', CT_OVR.fontTable);
  ov('word/numbering.xml', CT_OVR.numbering); ov('word/footnotes.xml', CT_OVR.footnotes); ov('word/comments.xml', CT_OVR.comments); ov('word/commentsExtended.xml', CT_OVR.commentsExtended);
  ov('docProps/core.xml', CT_OVR.core); ov('docProps/app.xml', CT_OVR.app);
  zip.forEach((p) => { if (/^word\/header[^/]*\.xml$/.test(p)) overrides.set('/' + p, CT_OVR.header); if (/^word\/footer[^/]*\.xml$/.test(p)) overrides.set('/' + p, CT_OVR.footer); });
  zip.forEach((p) => { if (/^word\/theme\/theme\d+\.xml$/.test(p) && !overrides.has('/' + p)) overrides.set('/' + p, 'application/vnd.openxmlformats-officedocument.theme+xml'); });
  zip.forEach((p) => { if (/^word\/charts\/[^/]*\.xml$/.test(p) && !overrides.has('/' + p)) overrides.set('/' + p, CHART_CT); });
  zip.forEach((p) => { if (/^customXml\/itemProps\d+\.xml$/.test(p) && !overrides.has('/' + p)) overrides.set('/' + p, 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'); });
  for (const k of Array.from(overrides.keys())) if (!zip.file(k.slice(1))) overrides.delete(k);
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${Array.from(defaults).map(([e, t]) => `<Default Extension="${e}" ContentType="${t}"/>`).join('')}${Array.from(overrides).map(([p, t]) => `<Override PartName="${esc(p)}" ContentType="${t}"/>`).join('')}</Types>`, NF);
  for (const k of Object.keys(zip.files)) if (zip.files[k].dir) delete zip.files[k]; // mục thư mục trong gói: có dịch vụ mở Word từ chối
  return noDirs(zip).generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }, progZip(0.6));
}
export { P_ };
