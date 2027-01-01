/* =====================================================================
   Bộ ghi PPTX từ mô hình P.Office Slide.
   Tệp đã mở: giữ nguyên master, bố cục, chủ đề, media và đối tượng chưa hỗ trợ;
   sinh lại từng slide (giữ chuyển tiếp/hiệu ứng gốc nếu không sửa).
   Tệp mới: sinh gói tối thiểu (theme, master, layouts, slides, notes).
   ===================================================================== */
import { progStep, progZip } from '../../shell/save-progress';
import { smartParts } from '../ooxml/smart-view';
import { parseColor, withAlpha } from '../../shell/color-alpha';
import JSZip from 'jszip';
import { srcData } from '../../shell/blobs';
import { REL, at, atn, dropNs, esc, escT, joinPath, kid, kids, parseXml, readRels, relsPath, writeRels } from '../writer/docx-common';
import type { Rel } from '../writer/docx-common';
import type { Anim, Comment, HF, Layout, Master, Ph, Shape, SlideT, Transition } from './model';
import type { ChartSpec } from '../writer/chart';
import { timeline } from './model';
import { CANVAS_H, CANVAS_W, stylePrint } from './pptx-read';
import { chartXml } from '../ooxml/chart-xml';
import { BAR_NAME, LOGO_NAME, syncMaster } from './pptx-master';
import { patchTable, tablePrint } from './table-xml';
import { ownRich } from './cell-ops';
import { custGeomXml, fillColor, shadowXml } from './dml';
import { levelsXml, phBodyPr, phListXml, titleStyleXml } from './template';
import { richFromPlain, richPrint, richXml } from './rich';
import { MEDIA_MIME, REL_AUDIO, REL_MEDIA, REL_VIDEO, mediaExt, mediaNodeXml, mediaPartPrint, mediaTimingSig, p14MediaXml, playDur, playFromXml, toggleSeqXml } from './media';
import { noDirs } from '../../shell/zip-clean';

const P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main', A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main', R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** a:txBody/p:txBody sinh từ Rich → phần tử DOM để thay vào XML gốc */
const richEl = (doc: Document, xml: string): Element => doc.importNode(parseXml(xml.replace(/^<p:txBody/, `<p:txBody xmlns:p="${P_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}"`)).documentElement, true);
/** vá XML gốc của hình: chỉ đổi phần người dùng đã sửa (vị trí, màu tô, màu viền, chữ, ẩn) – còn lại giữ nguyên */
const geomKey = (prst: string, adj: number[] = []) => prst + '|' + adj.map((v) => Math.round(v)).join(',');
/** hình dạng có sẵn kèm số chỉnh (adj1, adj2…) */
const prstXml = (prst: string, adj: number[] = []) => `<a:prstGeom prst="${esc(prst)}">${adj.length ? `<a:avLst>${adj.map((v, i) => `<a:gd name="adj${i + 1}" fmla="val ${Math.round(v)}"/>`).join('')}</a:avLst>` : '<a:avLst/>'}</a:prstGeom>`;
function patchRaw(raw: string, sh: Shape, emu: (v: number, axis: 'x' | 'y' | 'w' | 'h') => number, resize: boolean, txBody: () => string | undefined, fillOf: () => string): string {
  const o: unknown[] | undefined = sh.orig ? JSON.parse(sh.orig) : undefined;
  if (o && resize) o[0] = o[1] = o[2] = o[3] = null; // đổi khổ trang: 1 px ứng với số EMU khác, ghi lại toàn bộ khung
  const boxCh = !o || o[0] === null || o[0] !== sh.x || o[1] !== sh.y || o[2] !== sh.w || o[3] !== sh.h || (o[4] ?? 0) !== (sh.rot ?? 0) || o[9] !== !!sh.flipH || o[10] !== !!sh.flipV;
  const [fk, lk, sk, gk, vk] = stylePrint(sh), more = !!o && o.length > 12;
  const fillCh = !!o && (o[5] !== sh.fill || (more && o[12] !== fk)), lineXCh = more && o![13] !== lk, lineCh = !!o && (o[6] !== sh.stroke || lineXCh), shadCh = more && o![14] !== sk;
  const textCh = !!o && (o[7] !== (sh.text ?? '') || o[8] !== (sh.rich ? richPrint(richFromPlain(sh.rich, sh.text ?? '')) : '') || (o.length > 16 && o[16] !== vk));
  const hidCh = !!sh.hidden !== /<p:cNvPr\b[^>]*\shidden="(1|true)"/.test(raw);
  // đường nối đổi kiểu (thẳng, gấp khúc, cong) hoặc đổi chỗ gấp
  const geomCh = (more && !sh.kids && sh.kind !== 'line' && !sh.path && !!sh.prst && sh.prst !== 'custom' && o![15] !== gk) || sh.kind === 'line' && !sh.path && !!sh.prst && sh.prst !== 'custom' && geomKey(/<a:prstGeom\b[^>]*?\sprst="([^"]*)"/.exec(raw)?.[1] ?? '', Array.from(raw.matchAll(/<a:gd\b[^>]*?\sfmla="val (-?\d+)"/g)).map((m) => +m[1])) !== geomKey(sh.prst, sh.adj);
  if (!boxCh && !fillCh && !lineCh && !textCh && !hidCh && !geomCh && !shadCh) return raw;
  const doc = parseXml(raw); const root = doc.documentElement;
  if (doc.getElementsByTagName('parsererror').length) return raw;
  const first = (el: Element | null, name: string) => (el ? Array.from(el.getElementsByTagNameNS('*', name))[0] ?? null : null);
  const spPr = kid(root, 'spPr') ?? kid(root, 'grpSpPr');
  if (boxCh) {
    const xf = first(root, 'xfrm');
    if (xf) {
      const off = kid(xf, 'off'), ext = kid(xf, 'ext');
      // chỉ ghi trục đã đổi (dời theo độ lệch) – trục không đổi giữ nguyên số EMU gốc, không làm tròn theo px
      const mv = (el: Element | null, attr: string, i: number, v: number, axis: 'x' | 'y' | 'w' | 'h') => { if (!el || (o && o[i] === v)) return; const was = atn(el, attr); const pv = o && o[i] !== null ? (o[i] as number) : undefined; el.setAttribute(attr, String(was !== undefined && pv !== undefined ? Math.max(axis === 'w' || axis === 'h' ? 0 : -Infinity, was + emu(v, axis === 'x' || axis === 'y' ? 'w' : axis) - emu(pv, axis === 'x' || axis === 'y' ? 'w' : axis)) : emu(v, axis))); };
      mv(off, 'x', 0, sh.x, 'x'); mv(off, 'y', 1, sh.y, 'y'); mv(ext, 'cx', 2, sh.w, 'w'); mv(ext, 'cy', 3, sh.h, 'h');
      if (sh.rot) xf.setAttribute('rot', String(Math.round(sh.rot * 60000))); else xf.removeAttribute('rot');
      if (sh.flipH) xf.setAttribute('flipH', '1'); else xf.removeAttribute('flipH');
      if (sh.flipV) xf.setAttribute('flipV', '1'); else xf.removeAttribute('flipV');
    }
  }
  if (geomCh && spPr) {
    const old = kid(spPr, 'prstGeom') ?? kid(spPr, 'custGeom'); const g = doc.importNode(parseXml(prstXml(sh.prst!, sh.adj).replace('<a:prstGeom', `<a:prstGeom xmlns:a="${A_NS}"`)).documentElement, true);
    if (old) spPr.replaceChild(g, old); else spPr.insertBefore(g, kid(spPr, 'xfrm')?.nextSibling ?? spPr.firstChild);
  }
  const FILL = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
  const elOf = (x: string) => doc.importNode(parseXml(x.replace(/^<a:\w+/, (m) => `${m} xmlns:a="${A_NS}" xmlns:r="${R_NS}"`)).documentElement, true);
  const solidEl = (c: string) => { const p = /^rgba?/.test(c) ? parseColor(c) : null, h = p ? withAlpha(c, 1).slice(1) : hex(c); if (!h || c === 'transparent') return doc.createElementNS(A_NS, 'a:noFill'); const sf = doc.createElementNS(A_NS, 'a:solidFill'); const v = doc.createElementNS(A_NS, 'a:srgbClr'); v.setAttribute('val', h); if (p && p.a < 0.999) { const al = doc.createElementNS(A_NS, 'a:alpha'); al.setAttribute('val', String(Math.round(p.a * 100000))); v.appendChild(al); } sf.appendChild(v); return sf; };
  if (fillCh && spPr) {
    Array.from(spPr.children).filter((c) => FILL.includes(c.localName)).forEach((c) => c.remove());
    const after = Array.from(spPr.children).find((c) => ['ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(c.localName)) ?? null;
    spPr.insertBefore(elOf(fillOf()), after);
  }
  if (lineXCh && spPr) {
    kid(spPr, 'ln')?.remove(); spPr.insertBefore(elOf(lnXml(sh, (v) => emu(v, 'w'))), Array.from(spPr.children).find((c) => ['effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(c.localName)) ?? null);
  } else if (lineCh && spPr) {
    let ln = kid(spPr, 'ln');
    if (!ln) { ln = doc.createElementNS(A_NS, 'a:ln'); spPr.insertBefore(ln, Array.from(spPr.children).find((c) => ['effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(c.localName)) ?? null); }
    Array.from(ln.children).filter((c) => FILL.includes(c.localName)).forEach((c) => c.remove());
    ln.insertBefore(solidEl(sh.stroke), ln.firstChild);
  }
  if (shadCh && spPr) {
    kid(spPr, 'effectLst')?.remove(); spPr.insertBefore(elOf(shadowXml(sh.shadow, (v) => emu(v, 'w'))), Array.from(spPr.children).find((c) => ['effectDag', 'scene3d', 'sp3d', 'extLst'].includes(c.localName)) ?? null);
  }
  if (textCh) {
    const x = txBody();
    if (x) { const nb = richEl(doc, x); const old = kid(root, 'txBody'); if (old) root.replaceChild(nb, old); else root.insertBefore(nb, kid(root, 'extLst')); }
    else {
      // chữ đã xóa hoặc cắt hết: giữ khung chữ, một đoạn rỗng (trước đây giữ nguyên XML gốc nên chữ cũ còn trong tệp)
      const old = kid(root, 'txBody'), ps = old ? Array.from(old.children).filter((c) => c.localName === 'p') : [];
      ps.slice(1).forEach((p) => p.remove());
      if (ps[0]) Array.from(ps[0].children).forEach((c) => { if (c.localName !== 'pPr') c.remove(); });
    }
  }
  if (hidCh) { const nv = first(root, 'cNvPr'); if (sh.hidden) nv?.setAttribute('hidden', '1'); else nv?.removeAttribute('hidden'); }
  return new XMLSerializer().serializeToString(root);
}
/** thuộc tính trỏ quan hệ (r:id, r:embed…); tiền tố của không gian tên quan hệ có thể khác "r" tùy phần mềm tạo tệp */
const relAttr = (xml: string) => {
  const px = new Set(['r', ...Array.from(xml.matchAll(/xmlns:([\w.-]+)="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships"/g)).map((m) => m[1])]);
  return new RegExp(`(\\s(?:${[...px].join('|')}):[a-z]+=")([^"]+)(")`, 'gi');
};
const hasRelRef = (xml: string) => relAttr(xml).test(xml);

export interface PptxModel {
  slides: SlideT[]; master: Master; layouts: Layout[]; hf: HF; title?: string; /** trình chiếu tùy chỉnh: trang theo mã trang */ shows?: { name: string; ids: string[] }[];
  size?: { cx: number; cy: number }; scale?: number; offX?: number; offY?: number;
  /** kích thước canvas P.Office (px); khi khác tỷ lệ tệp gốc thì sldSz được ghi lại */
  canvas?: { w: number; h: number; cx?: number; cy?: number };
  keep?: Uint8Array; objs?: Record<string, string>; layoutParts?: Record<string, string>; masterPart?: string;
  /** master, bố cục lúc đọc/lúc lưu gần nhất – phần khác đi được vá vào tệp; kyO: chiều cao trang lúc đó (px) */
  masterO?: Master; layoutsO?: Layout[]; hO?: number;

}
type Ctx = { m: PptxModel; zip: JSZip; emu: (px: number, axis: 'x' | 'y' | 'w' | 'h') => number; pt: (px: number) => number; media: { path: string; data: Uint8Array }[]; mediaN: number; ctDefaults: Set<string>; layoutRef: (id: string) => string; extra: Record<string, string>; chartN: number; slidePart: (n: number) => string | undefined;
  /** phần trang chiếu đang ghi và có giữ quan hệ (rels) gốc không – XML gốc có r:id chỉ dùng được khi giữ */
  cur: { part: string; kept: boolean; rels: Rel[] };
  /** quan hệ gốc của các trang trong gói (để mang XML gốc sang trang khác); việc chép phần kèm theo (biểu đồ, sơ đồ) */
  /** hình vừa ghi lấy từ XML gốc (giữ số hiệu gốc) */
  isRaw: boolean;
  /** trang đang ghi có đường nối bám hình */ hasGlue?: boolean;
  resize: boolean; /** 1 pt = ptPx px */ ptPx: number;
  /** ghi ảnh vào gói khác PPTX (bảng tính) → mã quan hệ */ addImg?: (src: string) => string | undefined;
  relsOf: Map<string, Rel[]>; clone: (path: string) => string; imgs: Map<string, string> };

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const hex = (c: string) => { const m = c.trim().match(/^#?([0-9a-f]{6})/i); if (m) return m[1].toUpperCase(); const m3 = c.trim().match(/^#([0-9a-f]{3})$/i); if (m3) return m3[1].split('').map((x) => x + x).join('').toUpperCase(); const r = c.match(/rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/); return r ? [r[1], r[2], r[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('').toUpperCase() : undefined; };
/** a:srgbClr từ #RRGGBB hoặc rgba(…) (giữ độ trong suốt) */
const srgb = (c: string | undefined): string | undefined => {
  const m = c?.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/);
  if (m) return `<a:srgbClr val="${[m[1], m[2], m[3]].map((v) => (+v).toString(16).padStart(2, '0')).join('').toUpperCase()}"${m[4] !== undefined && +m[4] < 1 ? `><a:alpha val="${Math.round(+m[4] * 100000)}"/></a:srgbClr>` : '/>'}`;
  const h = c ? hex(c) : undefined; return h ? `<a:srgbClr val="${h}"/>` : undefined;
};
const solid = (c: string | undefined) => { const x = srgb(c); return x ? `<a:solidFill>${x}</a:solidFill>` : '<a:noFill/>'; };
/** viền của hình không còn XML gốc: đúng bề dày, nét đứt, đầu mũi tên đang hiện */
function lnXml(sh: Shape, emu: (px: number) => number): string {
  if (!sh.stroke || sh.stroke === 'transparent') return '<a:ln><a:noFill/></a:ln>';
  const l = sh.lineX; const same = l && l.c === sh.stroke;
  return `<a:ln w="${Math.max(1, emu(l?.w ?? 2))}"${same && l.cap === 'round' ? ' cap="rnd"' : same && l.cap === 'square' ? ' cap="sq"' : ''}${l?.cm ? ` cmpd="${l.cm}"` : ''}>${solid(sh.stroke)}${same && l.pd ? `<a:prstDash val="${l.pd}"/>` : ''}<a:round/>${l?.head ? `<a:headEnd type="${l.head}"/>` : ''}${l?.tail ? `<a:tailEnd type="${l.tail}"/>` : ''}</a:ln>`;
}
/** tô của hình không còn XML gốc: chuyển sắc giữ nguyên, còn lại tô một màu */
function fillXml(sh: Shape, img?: (src: string) => string | undefined): string {
  const f = sh.fillX;
  if (f?.kind === 'img' && (!sh.fill || sh.fill === 'transparent')) { const rid = img?.(f.src); return rid ? `<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${rid}"/>${f.tile ? '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>' : '<a:stretch><a:fillRect/></a:stretch>'}</a:blipFill>` : '<a:noFill/>'; }
  if (f?.kind === 'grad' && fillColor(f) === sh.fill && f.stops.every((s) => srgb(s[1]))) return `<a:gradFill rotWithShape="1"><a:gsLst>${f.stops.map(([pos, c]) => `<a:gs pos="${Math.round(pos * 100000)}">${srgb(c)}</a:gs>`).join('')}</a:gsLst>${f.path ? '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>' : `<a:lin ang="${Math.round((((f.ang % 360) + 360) % 360) * 60000)}" scaled="0"/>`}</a:gradFill>`;
  return !sh.fill || sh.fill === 'transparent' ? '<a:noFill/>' : solid(sh.fill);
}
const KIND_PRST: Record<string, string> = { rect: 'rect', ellipse: 'ellipse', arrow: 'rightArrow', star: 'star5', triangle: 'triangle', text: 'rect', image: 'rect', keep: 'rect', line: 'line' };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/* ---------- chữ ---------- */
function paraXml(line: string, o: { size?: number; color?: string; align?: string; bold?: boolean; italic?: boolean; font?: string; bullet?: boolean }): string {
  let lvl = 0, t = line;
  const m = t.match(/^(\s*)(?:[–\-•▪]\s)?(.*)$/);
  // chỉ dòng có dấu đầu dòng trên màn hình mới có dấu trong tệp (chỗ giữ chỗ nội dung vốn kế thừa dấu từ Slide Master)
  const marked = /^\s*[–\-•▪]\s/.test(t);
  if (m) { lvl = Math.min(8, Math.floor(m[1].length / 2)); if (marked) t = m[2]; else t = t.trimStart(); }
  const pPr = `<a:pPr${lvl ? ` lvl="${lvl}"` : ''}${!marked && t && o.bullet !== false ? ' marL="0" indent="0"' : ''}${o.align ? ` algn="${o.align === 'center' ? 'ctr' : o.align === 'right' ? 'r' : 'l'}"` : ''}>${o.bullet === false || (!marked && t) ? '<a:buNone/>' : ''}</a:pPr>`;
  const rPr = `<a:rPr lang="vi-VN"${o.size ? ` sz="${Math.round(o.size * 100)}"` : ''}${o.bold ? ' b="1"' : ''}${o.italic ? ' i="1"' : ''} dirty="0">${o.color ? solid(o.color) : ''}${o.font ? `<a:latin typeface="${esc(o.font)}"/>` : ''}</a:rPr>`;
  return `<a:p>${pPr}${t ? `<a:r>${rPr}<a:t>${escT(t)}</a:t></a:r>` : `<a:endParaRPr lang="vi-VN"${o.size ? ` sz="${Math.round(o.size * 100)}"` : ''}/>`}</a:p>`;
}
const txBody = (text: string, o: Parameters<typeof paraXml>[1], bodyPr = '<a:bodyPr wrap="square" rtlCol="0"><a:normAutofit/></a:bodyPr>') => `<p:txBody>${bodyPr}<a:lstStyle/>${(text || '').split('\n').map((l) => paraXml(l, o)).join('')}</p:txBody>`;

/* ---------- hình ---------- */
/** Thay khung vị trí trong XML gốc (a:xfrm của hình hoặc p:xfrm của graphicFrame) */
const withXfrm = (xml: string, xfrm: string) => (/<a:xfrm[^>]*>[\s\S]*?<\/a:xfrm>/.test(xml) ? xml.replace(/<a:xfrm[^>]*>[\s\S]*?<\/a:xfrm>/, xfrm) : xml.replace(/<p:xfrm[^>]*>[\s\S]*?<\/p:xfrm>/, xfrm.replace(/^<a:xfrm[^>]*>/, '<p:xfrm>').replace(/<\/a:xfrm>$/, '</p:xfrm>')));
function shapeXml(c: Ctx, sh: Shape, id: number, slideRels: Rel[], nextRel: () => string): string {
  const name = esc(sh.name ?? `Hình ${id}`);
  let xml = shapeXmlInner(c, sh, id, name, slideRels, nextRel);
  if (!xml) return xml;
  if (c.hasGlue) xml = xml.replace(/<p:cNvPr\b/, `<p:cNvPr poid="${esc(sh.id)}"`); // dấu tạm để tìm số hiệu của hình, bỏ khi ghi xong trang
  // đổi tên trong ngăn Chọn: hình giữ XML gốc cũng phải mang tên mới
  if (c.isRaw && sh.name !== undefined) xml = xml.replace(/(<p:cNvPr\b[^>]*?\sname=")([^"]*)(")/, (m, a: string, was: string, z: string) => (was === name || parseXml(`<x n="${was}"/>`).documentElement.getAttribute('n') === sh.name ? m : a + name + z));
  // liên kết không đổi so với tệp gốc (cùng trang đích dù số thứ tự đã khác) và hình giữ XML gốc: để nguyên
  const now = sh.href?.startsWith('slide:') ? 'part:' + (c.slidePart(+sh.href.slice(6)) ?? '') : sh.href;
  const raw = c.isRaw;
  const keepLink = raw && (sh.hrefO ?? '') === (now ?? '');
  if (keepLink && !!sh.hidden === /<p:cNvPr\b[^>]*\shidden="(1|true)"/.test(/<p:cNvPr\b[^>]*>/.exec(xml)?.[0] ?? '')) return xml;
  let hl = '';
  if (now && !keepLink) {
    const jump = ({ next: 'nextslide', prev: 'previousslide', first: 'firstslide', last: 'lastslide' } as Record<string, string>)[now];
    if (jump) hl = `<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=${jump}"/>`;
    else if (now.startsWith('part:')) { if (now.length > 5) { const rid = nextRel(); slideRels.push({ id: rid, type: REL('slide'), target: '../slides/' + now.replace(/^.*\//, '') }); hl = `<a:hlinkClick r:id="${rid}" action="ppaction://hlinksldjump"/>`; } }
    else { const rid = nextRel(); slideRels.push({ id: rid, type: REL('hyperlink'), target: /^[a-z][a-z0-9+.-]+:/i.test(now) ? now : encodeURI(now.replace(/\\/g, '/')), mode: 'External' }); hl = `<a:hlinkClick r:id="${rid}"/>`; }
  }
  // ẩn / liên kết: đặt vào cNvPr của chính đối tượng (thẻ đầu tiên)
  return xml.replace(/<p:cNvPr\b([^>]*?)(\/>|>([\s\S]*?)<\/p:cNvPr>)/, (_m, at0: string, _t: string, inner = '') => {
    const attrs = at0.replace(/\shidden="[^"]*"/, '') + (sh.hidden ? ' hidden="1"' : '');
    const rest = keepLink || (sh.media && !now) ? inner : inner.replace(/<a:hlinkClick\b[^>]*?(\/>|>[\s\S]*?<\/a:hlinkClick>)/, '');
    return hl || rest ? `<p:cNvPr${attrs}>${hl}${rest}</p:cNvPr>` : `<p:cNvPr${attrs}/>`;
  });
}
/** XML gốc dùng được trên trang đang ghi: cùng trang gốc thì để nguyên; trang khác (nhân bản, dán) thì mang quan hệ theo */
function rawFor(c: Ctx, raw: string, from: string | undefined, slideRels: Rel[], nextRel: () => string): string | undefined {
  if (!hasRelRef(raw)) return raw;
  const ids = [...new Set(Array.from(raw.matchAll(relAttr(raw))).map((m) => m[2]))];
  if (from && c.cur.kept && from === c.cur.part) return ids.every((id) => slideRels.some((r) => r.id === id)) ? raw : undefined;
  const src = from ? c.relsOf.get(from) : undefined; if (!src) return undefined;
  const map = new Map<string, string>();
  for (const id of ids) {
    const rel = src.find((r) => r.id === id); if (!rel) return undefined;
    // liên kết sang trang đã xóa thì bước dọn cuối cùng bỏ
    const same = slideRels.find((r) => r.type === rel.type && r.target === rel.target && r.mode === rel.mode && [REL('image'), REL('slide'), REL('hyperlink')].includes(r.type));
    if (same) { map.set(id, same.id); continue; }
    const nid = nextRel();
    const share = rel.mode === 'External' || /\/(image|slide|hyperlink|media|video|audio)$/.test(rel.type);
    slideRels.push({ ...rel, id: nid, target: share ? rel.target : c.clone(joinPath(from!, rel.target)).replace(/^ppt\//, '../') }); map.set(id, nid);
  }
  return raw.replace(relAttr(raw), (_m, a: string, id: string, z: string) => a + (map.get(id) ?? id) + z);
}
/** ảnh của hình → tệp trong gói (cùng một ảnh ghi một tệp) và quan hệ của trang */
function imgRel(c: Ctx, src: string, slideRels: Rel[], nextRel: () => string): string | undefined {
  if (c.addImg) return c.addImg(src);
  const m = srcData(src); if (!m) return undefined;
  const ext = m.mime === 'image/jpeg' ? 'jpeg' : m.mime === 'image/gif' ? 'gif' : m.mime === 'image/svg+xml' ? 'svg' : 'png';
  let path = c.imgs.get(src);
  if (!path) { path = `ppt/media/image${++c.mediaN}.${ext}`; c.imgs.set(src, path); c.media.push({ path, data: m.bytes }); c.ctDefaults.add(ext); }
  const rid = nextRel();
  slideRels.push({ id: rid, type: REL('image'), target: '../media/' + path.replace(/^.*\//, '') });
  return rid;
}
/** hình vẽ của bảng tính → XML xdr:sp, xdr:cxnSp, xdr:grpSp. raw: XML gốc (tiền tố xdr) để chỉ vá phần đã sửa; hình mới thì bỏ trống */
export function sheetShapeXml(sh0: Shape, o: { name: string; raw?: string; rels: Rel[]; nextId: () => number; nextRel: () => string; addImg: (src: string) => string | undefined }): string {
  const X = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"', raw = o.raw && /^<xdr:/.test(o.raw) && sh0.orig ? o.raw.replace(/(<\/?)xdr:/g, '$1p:').replace(X, `xmlns:p="${P_NS}"`) : undefined;
  const c = { m: { keep: raw ? new Uint8Array() : undefined, objs: { k: raw ?? '' } }, emu: (v: number) => Math.round(v * 9525), pt: (v: number) => v * 0.75, media: [], mediaN: 0, ctDefaults: new Set(), extra: {}, chartN: 0, cur: { part: 'd', kept: true, rels: o.rels }, isRaw: false, resize: false, ptPx: 4 / 3, relsOf: new Map([['d', o.rels]]), imgs: new Map(), addImg: o.addImg } as unknown as Ctx;
  let xml = shapeXmlInner(c, { ...sh0, ...(raw ? { kobj: 'k', kpart: 'd' } : { kobj: undefined, orig: undefined }) }, 1, esc(o.name), o.rels, o.nextRel);
  const fresh = !c.isRaw;
  xml = xml.replace(/(<\/?)p:/g, '$1xdr:').replace(/\sxmlns:\w+="[^"]*"/g, (m) => (/xmlns:(p|xdr|a|r)=/.test(m) ? '' : m));
  if (fresh) xml = xml.replace(/<xdr:nvPr\/>/g, '').replace(/<xdr:sp>/g, '<xdr:sp macro="" textlink="">').replace(/<xdr:cxnSp>/g, '<xdr:cxnSp macro="">').replace(/(<xdr:cNvPr id=")\d+"/g, (_m, a: string) => `${a}${o.nextId()}"`);
  return xml;
}
function shapeXmlInner(c: Ctx, sh: Shape, id: number, name: string, slideRels: Rel[], nextRel: () => string): string {
  const x = c.emu(sh.x, 'x'), y = c.emu(sh.y, 'y'), w = c.emu(sh.w, 'w'), h = c.emu(sh.h, 'h');
  const xfrm = `<a:xfrm${sh.rot ? ` rot="${Math.round(sh.rot * 60000)}"` : ''}${sh.flipH ? ' flipH="1"' : ''}${sh.flipV ? ' flipV="1"' : ''}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;
  /** đối tượng giữ XML gốc và không dời/đổi cỡ: giữ đúng số EMU của tệp (tọa độ px đã làm tròn) */
  const boxOfRaw = (r: string) => {
    if (c.resize) return xfrm;
    const off = /<a:off\b[^>]*?\sx="(-?\d+)"\s+y="(-?\d+)"/.exec(r), ext = /<a:ext\b[^>]*?\scx="(\d+)"\s+cy="(\d+)"/.exec(r); if (!off || !ext) return xfrm;
    const near = (v: number, o: string) => (Math.abs(v - +o) <= c.emu(0.51, 'w') ? +o : v);
    return xfrm.replace(/<a:off[^>]*\/><a:ext[^>]*\/>/, `<a:off x="${near(x, off[1])}" y="${near(y, off[2])}"/><a:ext cx="${near(w, ext[1])}" cy="${near(h, ext[2])}"/>`);
  };
  c.isRaw = false;
  const raw0 = sh.kobj && c.m.keep ? c.m.objs?.[sh.kobj] : undefined;
  // XML gốc có quan hệ (ảnh, biểu đồ…) chỉ dùng lại trên đúng trang chiếu gốc còn giữ rels
  // video/âm thanh: XML gốc chỉ dùng khi tệp, cắt, mờ dần, ảnh bìa chưa đổi (phần đó nằm trong XML hình)
  const mediaSame = !sh.media || sh.media.orig === mediaPartPrint(sh.media, sh.src);
  // SmartArt đã đổi cỡ, xoay, lật: ghi thành nhóm hình (khung SmartArt không mang được bản vẽ đã co giãn)
  const smartCh = !!raw0 && !!sh.kids && !!sh.orig && /^<p:graphicFrame\b/.test(raw0) && (() => { const o = JSON.parse(sh.orig!); return c.resize || o[2] !== sh.w || o[3] !== sh.h || !!sh.rot || !!sh.flipH || !!sh.flipV; })();
  const raw = raw0 && mediaSame && !smartCh ? rawFor(c, raw0, sh.kpart, slideRels, nextRel) : undefined;
  c.isRaw = !!raw;
  if (raw && (sh.kind === 'table' || sh.kind === 'chart')) {
    const unchanged = sh.kind === 'table' ? !sh.tmap && sh.cellFmt === sh.cellFmt0 && sh.orig === tablePrint({ ...sh, w: JSON.parse(sh.orig ?? '{}').w, h: JSON.parse(sh.orig ?? '{}').h }) : sh.orig === JSON.stringify(sh.chart);
    if (unchanged && (sh.kind === 'chart' || sh.orig === tablePrint(sh))) return withXfrm(raw, boxOfRaw(raw));
    if (sh.kind === 'table') { const p = patchTable(raw, sh, (v) => c.emu(v, 'w')); if (p) return withXfrm(p, boxOfRaw(raw)); }
    c.isRaw = false;
  } else if (raw && sh.orig) {
    // hình/ảnh/nhóm đọc từ tệp: giữ XML gốc, chỉ vá phần đã sửa
    return patchRaw(raw, sh, c.emu, c.resize, () => (sh.rich ? richXml(richFromPlain(sh.rich, sh.text ?? '')) : sh.text ? txBody(sh.text, { bullet: false }) : undefined), () => fillXml(sh, (src) => imgRel(c, src, slideRels, nextRel)));
  } else if (raw) return withXfrm(raw, boxOfRaw(raw));
  if (sh.kids) {
    // nhóm hình tạo trong P.Office (hoặc nhóm dán từ tệp khác): tọa độ hình con tính từ góc nhóm
    const kidsXml = sh.kids.map((k) => shapeXml(c, k, id, slideRels, nextRel)).join('');
    c.isRaw = false;
    return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name}"${sh.alt ? ` descr="${esc(sh.alt).replace(/\n/g, '&#10;')}"` : ''}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrm.replace('</a:xfrm>', `<a:chOff x="0" y="0"/><a:chExt cx="${w}" cy="${h}"/></a:xfrm>`)}</p:grpSpPr>${kidsXml}</p:grpSp>`;
  }
  if (sh.kind === 'keep' && raw0) return '';
  if (sh.kind === 'table' && sh.rows) return tableXml(c, sh, id, name, x, y, w, h);
  if (sh.kind === 'chart' && sh.chart) {
    const path = `ppt/charts/chart${++c.chartN}.xml`;
    c.extra[path] = chartXml(sh.chart, c.m.master.accent);
    const rid = nextRel();
    slideRels.push({ id: rid, type: REL('chart'), target: `../charts/chart${c.chartN}.xml` });
    return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame>`;
  }
  if (sh.kind === 'image' && sh.src && sh.media) {
    // video/âm thanh như PowerPoint: a:videoFile|a:audioFile r:link + p14:media r:embed (cùng tệp trong ppt/media), ảnh bìa là blip
    const md = sh.media;
    const mm = srcData(md.src), pm = srcData(sh.src);
    if (!mm || !pm) return '';
    const ext = mediaExt(md);
    const mp = `ppt/media/media${++c.mediaN}.${ext}`;
    c.media.push({ path: mp, data: mm.bytes }); c.ctDefaults.add(ext);
    const linkRid = nextRel(); slideRels.push({ id: linkRid, type: md.type === 'video' ? REL_VIDEO : REL_AUDIO, target: '../media/' + mp.replace(/^.*\//, '') });
    const embRid = nextRel(); slideRels.push({ id: embRid, type: REL_MEDIA, target: '../media/' + mp.replace(/^.*\//, '') });
    const pext = pm.mime === 'image/jpeg' ? 'jpeg' : pm.mime === 'image/gif' ? 'gif' : pm.mime === 'image/svg+xml' ? 'svg' : 'png';
    const ip = `ppt/media/image${++c.mediaN}.${pext}`;
    c.media.push({ path: ip, data: pm.bytes }); c.ctDefaults.add(pext);
    const imgRid = nextRel(); slideRels.push({ id: imgRid, type: REL('image'), target: '../media/' + ip.replace(/^.*\//, '') });
    return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}"${sh.hidden ? ' hidden="1"' : ''}><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr><a:${md.type}File r:link="${linkRid}"/>${p14MediaXml(md, embRid)}</p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="${imgRid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
  }
  if (sh.kind === 'image' && sh.src) {
    const rid = imgRel(c, sh.src, slideRels, nextRel); if (!rid) return '';
    const crop = sh.crop ? `<a:srcRect ${(['l', 't', 'r', 'b'] as const).map((k, i) => `${k}="${Math.round(sh.crop![i] * 100000)}"`).join(' ')}/>` : '';
    return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/>${crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm}<a:prstGeom prst="${esc(sh.prst && sh.prst !== 'custom' ? sh.prst : 'rect')}"><a:avLst/></a:prstGeom>${sh.stroke && sh.stroke !== 'transparent' ? lnXml(sh, (v) => c.emu(v, 'w')) : ''}</p:spPr></p:pic>`;
  }
  if (sh.kind === 'line') return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm}${sh.path ? custGeomXml(sh.path) : prstXml(sh.prst && sh.prst !== 'custom' ? sh.prst : 'line', sh.adj)}${lnXml(sh, (v) => c.emu(v, 'w'))}${sh.shadow ? shadowXml(sh.shadow, (v) => c.emu(v, 'w')) : ''}</p:spPr></p:cxnSp>`;
  if (sh.kind === 'keep') return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill><a:prstDash val="dash"/></a:ln></p:spPr>${txBody(sh.label ?? 'Đối tượng', { size: 12, color: '#475569' })}</p:sp>`;
  const prst = sh.prst ?? KIND_PRST[sh.kind] ?? 'rect';
  const isText = sh.kind === 'text';
  const fill = fillXml(sh, (src) => imgRel(c, src, slideRels, nextRel));
  const ln = lnXml(sh, (v) => c.emu(v, 'w')) + (sh.shadow ? shadowXml(sh.shadow, (v) => c.emu(v, 'w')) : '');
  const avLst = sh.adj?.length ? `<a:avLst>${sh.adj.map((v, i) => `<a:gd name="adj${sh.adj!.length > 1 ? i + 1 : ''}" fmla="val ${Math.round(v)}"/>`).join('')}</a:avLst>` : '<a:avLst/>';
  const geom = sh.path ? custGeomXml(sh.path) : `<a:prstGeom prst="${esc(prst === 'custom' ? 'rect' : prst)}">${avLst}</a:prstGeom>`;
  if (sh.rich && sh.text) {
    const tx = richXml(richFromPlain(sh.rich, sh.text)).replace(/\s+r:id="[^"]*"/g, '');
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr${isText ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm}${geom}${fill}${ln}</p:spPr>${tx}</p:sp>`;
  }
  const txt = sh.text ? txBody(sh.text, { size: sh.textSize ?? 18 / c.ptPx, color: sh.textColor ?? (isText ? undefined : '#000000'), align: sh.textAlign ?? (isText ? 'left' : 'center'), bold: sh.bold, italic: sh.italic, font: sh.font, bullet: false }, `<a:bodyPr wrap="square" rtlCol="0" anchor="${isText ? 't' : 'ctr'}">${isText ? '<a:spAutoFit/>' : '<a:normAutofit/>'}</a:bodyPr>`) : '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="vi-VN"/></a:p></p:txBody>';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr${isText ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm}${geom}${fill}${ln}</p:spPr>${txt}</p:sp>`;
}

/* ---------- bảng ---------- */
function tableXml(c: Ctx, sh: Shape, id: number, name: string, x: number, y: number, w: number, h: number): string {
  const rows = sh.rows!; const n = rows[0].length;
  const colW = sh.colW && sh.colW.length === n ? sh.colW : Array(n).fill(1 / n);
  const ws = colW.map((f) => Math.max(1, Math.round(w * f)));
  ws[ws.length - 1] += w - ws.reduce((a, b) => a + b, 0);
  const rh = Math.max(1, Math.round(h / rows.length));
  const sz = Math.round((sh.textSize ?? 18 / c.ptPx) * 100);
  const hasBd = !!sh.stroke && sh.stroke !== 'transparent';
  const border = ['lnL', 'lnR', 'lnT', 'lnB'].map((k) => (hasBd ? `<a:${k} w="12700">${solid(sh.stroke)}</a:${k}>` : `<a:${k}><a:noFill/></a:${k}>`)).join('');
  // ô gộp: ô gốc ghi gridSpan/rowSpan, ô bị gộp ghi hMerge (cùng hàng) hoặc vMerge (hàng dưới) như PowerPoint
  const spanAt = (ri: number, ci: number): [number, number] | undefined => { const f = sh.cellFmt?.[ri]?.[ci]?.span; if (f) return f; const v = sh.span?.[ri]?.[ci]; return v ? v : undefined; };
  const cover = new Map<string, 'h' | 'v'>();
  rows.forEach((r, ri) => r.forEach((_, ci) => { const sp = spanAt(ri, ci); if (!sp) return; for (let a = 0; a < sp[1]; a++) for (let b = 0; b < sp[0]; b++) if (a || b) cover.set(`${ri + a},${ci + b}`, a ? 'v' : 'h'); }));
  const trs = rows.map((r, ri) => {
    const hdr = ri === 0 && !!sh.hdr;
    const tcs = r.map((cell, ci) => {
      const sp = spanAt(ri, ci), cv = cover.get(`${ri},${ci}`);
      const tcA = sp ? `${sp[0] > 1 ? ` gridSpan="${sp[0]}"` : ''}${sp[1] > 1 ? ` rowSpan="${sp[1]}"` : ''}` : cv === 'h' ? ' hMerge="1"' : cv === 'v' ? ' vMerge="1"' : '';
      // ô có định dạng riêng (dán từ Word/Excel, chép từ bài khác): chữ nhiều định dạng, tô, viền từng cạnh, neo, lề
      const cf = sh.cellFmt?.[ri]?.[ci];
      if (cf?.rich || cf?.bd || cf?.fill || cf?.anchor) {
        const E1 = 12700 / c.ptPx, m = cf.mar;
        const ln = (k: string, v: string | undefined) => { const q = /^([\d.]+)px \w+ (.+)$/.exec(v ?? ''); return q ? `<a:${k} w="${Math.max(3175, Math.round(+q[1] * E1))}">${solid(q[2])}</a:${k}>` : v === 'none' ? `<a:${k}><a:noFill/></a:${k}>` : hasBd ? `<a:${k} w="12700">${solid(sh.stroke)}</a:${k}>` : ''; };
        const own = ownRich(sh, ri, ci), txt = own ? { ...own, bRaw: undefined, lRaw: undefined } : undefined;
        const hd = hdr && !!sh.over, rp = (t: string) => `<a:${t} lang="vi-VN" sz="${sz}"${hd || sh.bold ? ' b="1"' : ''}${sh.italic ? ' i="1"' : ''} dirty="0">${solid(hd ? '#FFFFFF' : sh.textColor ?? '#000000')}${sh.font ? `<a:latin typeface="${esc(sh.font)}"/>` : ''}</a:${t}>`;
        const p0 = (cell || '').split('\n').map((l) => `<a:p>${l ? `<a:r>${rp('rPr')}<a:t>${escT(l)}</a:t></a:r>` : rp('endParaRPr')}</a:p>`).join('');
        const f = cf.fill ?? (hdr && (sh.over || !cf.rich) ? sh.fill : undefined), an = cf.anchor ?? (sh.over ? 'ctr' : undefined);
        return `<a:tc${tcA}>${txt ? richXml(txt, 'a:txBody') : `<a:txBody><a:bodyPr/><a:lstStyle/>${p0}</a:txBody>`}<a:tcPr${m ? ` marL="${Math.round(m[0] * E1)}" marR="${Math.round(m[2] * E1)}" marT="${Math.round(m[1] * E1)}" marB="${Math.round(m[3] * E1)}"` : ''}${an && an !== 't' ? ` anchor="${an}"` : ''}>${ln('lnL', cf.bd?.[3])}${ln('lnR', cf.bd?.[1])}${ln('lnT', cf.bd?.[0])}${ln('lnB', cf.bd?.[2])}${!f ? '' : f === 'transparent' ? '<a:noFill/>' : /^(#|rgb)/.test(f) ? solid(f) : ''}</a:tcPr></a:tc>`;
      }
      const rPr = `<a:rPr lang="vi-VN" sz="${sz}"${hdr || sh.bold ? ' b="1"' : ''}${sh.italic ? ' i="1"' : ''} dirty="0">${hdr ? solid('#FFFFFF') : solid(sh.textColor ?? '#000000')}${sh.font ? `<a:latin typeface="${esc(sh.font)}"/>` : ''}</a:rPr>`;
      const ps = (cell || '').split('\n').map((l) => `<a:p>${l ? `<a:r>${rPr}<a:t>${escT(l)}</a:t></a:r>` : `<a:endParaRPr lang="vi-VN" sz="${sz}"/>`}</a:p>`).join('');
      return `<a:tc${tcA}><a:txBody><a:bodyPr/><a:lstStyle/>${ps}</a:txBody><a:tcPr anchor="ctr">${border}${hdr ? solid(sh.fill) : ''}</a:tcPr></a:tc>`;
    }).join('');
    return `<a:tr h="${sh.rowH?.length === rows.length && sh.rowH.every((v) => v > 0) ? Math.max(1, Math.round((h * sh.rowH[ri]) / sh.rowH.reduce((a, b) => a + b, 0))) : rh}">${tcs}</a:tr>`;
  }).join('');
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr${sh.hdr ? ' firstRow="1"' : ''}${sh.band === false ? '' : ' bandRow="1"'}><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid>${ws.map((cw) => `<a:gridCol w="${cw}"/>`).join('')}</a:tblGrid>${trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}
/* ---------- biểu đồ (c:chartSpace, dữ liệu ghi trực tiếp strLit/numLit) ---------- */
/* ---------- nhận xét (p:cmLst kiểu cũ – PowerPoint và LibreOffice đều đọc) ---------- */
function commentsXml(cms: Comment[], authorId: (name: string) => number, startIdx: { n: number }): string {
  const one = (author: string, text: string, time: string, x: number, y: number) => `<p:cm authorId="${authorId(author)}" dt="${esc(time.replace(/Z$/, ''))}" idx="${++startIdx.n}"><p:pos x="${Math.round(((x * 72) / 96) * 8)}" y="${Math.round(((y * 72) / 96) * 8)}"/><p:text>${escT(text)}</p:text></p:cm>`;
  const body = cms.map((cm) => one(cm.author, cm.text, cm.time, cm.x, cm.y) + (cm.replies ?? []).map((r) => one(r.author, '↳ ' + r.text, r.time, cm.x, cm.y)).join('')).join('');
  return `${XML}<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">${body}</p:cmLst>`;
}

/* ---------- chuyển tiếp, hiệu ứng ---------- */
const TR_EL: Record<string, string> = { 'Mờ dần': 'fade', 'Đẩy': 'push', 'Quét': 'wipe', 'Tách': 'split', 'Che': 'cover', 'Hiện ra': 'wedge', 'Thu phóng': 'zoom' };
const DIR_OUT: Record<string, string> = { right: 'l', left: 'r', bottom: 'u', top: 'd' };
function transitionXml(s: SlideT): string {
  const t: Transition = s.transition;
  if (s.trRaw && s.trOrig === JSON.stringify(t)) return dropNs(s.trRaw, NS);
  if (t.type === 'Không' && t.after === null) return '';
  const el = TR_EL[t.type];
  const dirAttr = ['push', 'wipe', 'cover'].includes(el ?? '') ? ` dir="${DIR_OUT[t.dir] ?? 'l'}"` : el === 'split' ? ' orient="vert" dir="out"' : el === 'zoom' ? ' dir="in"' : '';
  const spd = t.dur <= 0.3 ? 'fast' : t.dur >= 1 ? 'slow' : 'med';
  const inner = el ? `<p:${el}${dirAttr}/>` : '';
  const attrs = ` spd="${spd}"${t.onClick ? '' : ' advClick="0"'}${t.after !== null ? ` advTm="${Math.round(t.after * 1000)}"` : ''}`;
  return `<mc:AlternateContent><mc:Choice Requires="p14"><p:transition${attrs} p14:dur="${Math.round(t.dur * 1000)}">${inner}</p:transition></mc:Choice><mc:Fallback><p:transition${attrs}>${inner}</p:transition></mc:Fallback></mc:AlternateContent>`;
}
const PRESET: Record<string, [string, number, number]> = { // effect → [class, presetID, subtype]
  'Xuất hiện': ['entr', 1, 0], 'Mờ dần': ['entr', 10, 0], 'Bay vào': ['entr', 2, 4], 'Thu phóng': ['entr', 53, 16], 'Nảy lên': ['entr', 26, 0],
  'Phóng to': ['emph', 6, 0], 'Nhấp nháy': ['emph', 35, 0], 'Đổi màu chữ': ['emph', 3, 0],
  'Biến mất': ['exit', 1, 0], 'Mờ dần ra': ['exit', 10, 0], 'Bay ra': ['exit', 2, 4],
};
const SUB_DIR: Record<string, number> = { top: 1, right: 2, bottom: 4, left: 8 };
function behaviors(a: Anim, spid: number, idRef: { n: number }, master: Master): string {
  const dur = Math.max(1, Math.round(a.dur * 1000));
  const tgt = `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>`;
  const cTn = (d: number | string, extra = '') => `<p:cTn id="${++idRef.n}" dur="${d}"${extra}/>`;
  const setVis = (v: string, atEnd = false) => `<p:set><p:cBhvr><p:cTn id="${++idRef.n}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${atEnd ? dur - 1 : 0}"/></p:stCondLst></p:cTn>${tgt}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${v}"/></p:to></p:set>`;
  const anim = (attr: string, from: string, to: string, extra = '') => `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base">${cTn(dur, ' fill="hold"' + extra)}${tgt}<p:attrNameLst><p:attrName>${attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="${from}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="${to}"/></p:val></p:tav></p:tavLst></p:anim>`;
  const fade = (dirn: 'in' | 'out') => `<p:animEffect transition="${dirn}" filter="fade"><p:cBhvr>${cTn(dur)}${tgt}</p:cBhvr></p:animEffect>`;
  const fly = (dirn: 'in' | 'out') => {
    const far: Record<string, [string, string]> = { bottom: ['#ppt_x', '1+#ppt_h/2'], top: ['#ppt_x', '0-#ppt_h/2'], left: ['0-#ppt_w/2', '#ppt_y'], right: ['1+#ppt_w/2', '#ppt_y'] };
    const [fx, fy] = far[a.dir] ?? far.bottom;
    return dirn === 'in' ? anim('ppt_x', fx, '#ppt_x') + anim('ppt_y', fy, '#ppt_y') : anim('ppt_x', '#ppt_x', fx) + anim('ppt_y', '#ppt_y', fy);
  };
  const scale = (fromS: string, toS: string) => `<p:animScale><p:cBhvr>${cTn(dur, ' fill="hold"')}${tgt}</p:cBhvr><p:from x="${fromS}" y="${fromS}"/><p:to x="${toS}" y="${toS}"/></p:animScale>`;
  switch (a.effect) {
    case 'Xuất hiện': return setVis('visible');
    case 'Mờ dần': return setVis('visible') + fade('in');
    case 'Bay vào': case 'Nảy lên': return setVis('visible') + fly('in');
    case 'Thu phóng': return setVis('visible') + scale('0', '100000') + fade('in');
    case 'Phóng to': return scale('100000', '150000') + scale('150000', '100000');
    case 'Nhấp nháy': return `<p:set><p:cBhvr><p:cTn id="${++idRef.n}" dur="${Math.round(dur / 2)}"/>${tgt}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set>` + setVis('visible', true);
    case 'Đổi màu chữ': return `<p:animClr clrSpc="rgb"><p:cBhvr>${cTn(dur, ' fill="hold"')}${tgt}<p:attrNameLst><p:attrName>style.color</p:attrName></p:attrNameLst></p:cBhvr><p:to><a:srgbClr val="${hex(master.accent) ?? 'C00000'}"/></p:to></p:animClr>`;
    case 'Biến mất': return setVis('hidden');
    case 'Mờ dần ra': return fade('out') + setVis('hidden', true);
    case 'Bay ra': return fly('out') + setVis('hidden', true);
  }
  return setVis('visible') + fade('in');
}
function timingXml(s: SlideT, spidOf: (target: string) => number | undefined, master: Master): string {
  const med = s.shapes.filter((sh) => sh.media && spidOf(sh.id) !== undefined);
  if (!s.anims.length && !med.length) return '';
  if (s.timingRaw && s.animsOrig === JSON.stringify(s.anims.map((a) => ({ ...a, id: '' }))) && (s.mediaOrig ?? '[]') === mediaTimingSig(s.shapes)) return dropNs(s.timingRaw, NS);
  const { items, groups } = timeline(s.anims);
  const idRef = { n: 2 };
  const groupEffs: string[][] = [];
  const groupAuto: boolean[] = [];
  const built = new Set<number>();
  for (let g = 0; g < groups; g++) {
    const mine = items.filter((x) => x.g === g);
    const effs = mine.map((a) => {
      const spid = spidOf(a.target.split('#')[0]); if (spid === undefined) return '';
      built.add(spid);
      const [pc, pid, sub] = PRESET[a.effect] ?? ['entr', 10, 0];
      const subtype = pid === 2 ? SUB_DIR[a.dir] ?? 4 : sub;
      const nodeType = a.start === 'with' ? 'withEffect' : a.start === 'after' ? 'afterEffect' : 'clickEffect';
      return `<p:par><p:cTn id="${++idRef.n}" presetID="${pid}" presetClass="${pc}" presetSubtype="${subtype}" fill="hold" nodeType="${nodeType}" grpId="0"><p:stCondLst><p:cond delay="${Math.round(a.delay * 1000) + (a.start === 'after' ? Math.round((a.t - a.delay * 1000)) : 0)}"/></p:stCondLst><p:childTnLst>${behaviors(a, spid, idRef, master)}</p:childTnLst></p:cTn></p:par>`;
    }).join('');
    groupEffs.push([effs]); groupAuto.push(g === 0 && s.anims[0]?.start !== 'click');
  }
  // video/âm thanh (như PowerPoint): Tự động = playFrom ngay khi vào trang; Theo trình tự bấm = một lần bấm sau các hiệu ứng
  //   phương tiện Tự động đầu tiên = afterEffect (sau khi vào trang), các cái sau phát cùng lúc = withEffect
  for (const sh of med.filter((x) => x.media!.start === 'auto')) {
    const fx = playFromXml(spidOf(sh.id)!, groupAuto[0] ? 'withEffect' : 'afterEffect', playDur(sh.media!), idRef);
    if (groupAuto[0]) groupEffs[0].push(fx); else { groupEffs.unshift([fx]); groupAuto.unshift(true); }
  }
  for (const sh of med.filter((x) => x.media!.start === 'seq')) { groupEffs.push([playFromXml(spidOf(sh.id)!, 'clickEffect', playDur(sh.media!), idRef)]); groupAuto.push(false); }
  const groupsXml = groupEffs.map((effs, g) => {
    const auto = groupAuto[g];
    return `<p:par><p:cTn id="${++idRef.n}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>${auto ? '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' : ''}</p:stCondLst><p:childTnLst><p:par><p:cTn id="${++idRef.n}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${effs.join('')}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
  });
  // bấm vào video/biểu tượng âm thanh: Phát/Tạm dừng; nút phương tiện giữ âm lượng, lặp, ẩn…
  const extra = med.filter((x) => !(x.media!.type === 'audio' && x.media!.hide)).map((x) => toggleSeqXml(spidOf(x.id)!, idRef)).join('') + med.map((x) => mediaNodeXml(x.media!, spidOf(x.id)!, idRef)).join('');
  const bld = Array.from(built).map((id) => `<p:bldP spid="${id}" grpId="0"/>`).join('');
  const main = groupsXml.length ? `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${groupsXml.join('')}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>` : '';
  return renumberCTn(`<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${main}${extra}</p:childTnLst></p:cTn></p:par></p:tnLst>${bld ? `<p:bldLst>${bld}</p:bldLst>` : ''}</p:timing>`);
}
/** đánh lại số p:cTn theo thứ tự trong tài liệu (như PowerPoint ghi) và sửa p:tn val trỏ tới */
function renumberCTn(xml: string): string {
  const map = new Map<string, number>(); let n = 0;
  const out = xml.replace(/<p:cTn id="(\d+)"/g, (_m, id: string) => { const v = ++n; if (!map.has(id)) map.set(id, v); return `<p:cTn id="${v}"`; });
  return out.replace(/<p:tn val="(\d+)"\/>/g, (m, id: string) => (map.has(id) ? `<p:tn val="${map.get(id)}"/>` : m));
}

/* ---------- slide ---------- */
type LayoutPh = { title?: { type: string; idx?: string }; bodies: { type: string; idx: string }[]; dt?: string; ftr?: string; num?: string };
async function layoutPhOf(xml: string | undefined): Promise<LayoutPh> {
  const out: LayoutPh = { bodies: [] };
  if (!xml) return out;
  const el = parseXml(xml).documentElement;
  for (const ph of Array.from(el.getElementsByTagNameNS('*', 'ph'))) {
    const type = at(ph, 'type') ?? '', idx = at(ph, 'idx') ?? '';
    if (type === 'title' || type === 'ctrTitle') out.title = { type, idx: idx || undefined };
    else if (type === 'body' || type === 'subTitle' || type === 'obj' || type === '') out.bodies.push({ type, idx });
    else if (type === 'dt') out.dt = idx; else if (type === 'ftr') out.ftr = idx; else if (type === 'sldNum') out.num = idx;
  }
  return out;
}
/** ghi hai đầu bám của đường nối (stCxn, endCxn) theo số hiệu cuối cùng của hình */
function glueXml(shapes: Shape[], keys: string[], tree: string[], spid: Map<string, number>, renum: Map<string, Map<string, number>>): string[] {
  const ids = new Map<string, number>(spid);
  for (const xml of tree) for (const m of xml.matchAll(/<p:cNvPr\b[^>]*?\spoid="([^"]*)"[^>]*?\sid="(\d+)"/g)) if (!ids.has(m[1])) ids.set(m[1], +m[2]);
  // hình con của nhóm giữ XML gốc: theo số hiệu gốc
  const kidsOf = (top: string, l: Shape[]) => l.forEach((k) => { if (k.sp && !ids.has(k.id)) { const r = renum.get(top); const n = r ? r.get(k.sp) : +k.sp; if (n) ids.set(k.id, n); } if (k.kids) kidsOf(top, k.kids); });
  shapes.forEach((x) => { if (x.kids) kidsOf(x.id, x.kids); });
  const put = (xml: string, sh: Shape, top: boolean): string => {
    if (sh.kids) return sh.kids.reduce((a, k) => put(a, k, false), xml);
    if (sh.kind !== 'line') return xml;
    const mark = xml.indexOf(` poid="${esc(sh.id)}"`); if (mark < 0 && !top) return xml;
    const from = mark < 0 ? 0 : mark; const m = /<p:cNvCxnSpPr\b[^>]*?(?:\/>|>([\s\S]*?)<\/p:cNvCxnSpPr>)/.exec(xml.slice(from)); if (!m) return xml;
    const was = m[1] ?? '', tag = (k: 'stCxn' | 'endCxn') => {
      const g = k === 'stCxn' ? sh.cx?.st : sh.cx?.end; if (!g) return '';
      if (g.id[0] === '#') return new RegExp(`<a:${k}\\b[^>]*/>`).exec(was)?.[0] ?? '';
      const id = ids.get(g.id); if (!id) return '';
      const o = new RegExp(`<a:${k}\\b[^>]*/>`).exec(was)?.[0];
      return o && o.includes(` id="${id}"`) && o.includes(` idx="${g.idx}"`) ? o : `<a:${k} id="${id}" idx="${g.idx}"/>`;
    };
    const old = Array.from(was.matchAll(/<a:(?:stCxn|endCxn)\b[^>]*(?:\/>|>[\s\S]*?<\/a:(?:stCxn|endCxn)>)/g)).map((x) => x[0]).join(''), now = tag('stCxn') + tag('endCxn');
    if (old === now) return xml;
    const rest = was.replace(/<a:(?:stCxn|endCxn)\b[^>]*(?:\/>|>[\s\S]*?<\/a:(?:stCxn|endCxn)>)/g, ''); const lock = /^\s*<a:cxnSpLocks\b[^>]*(?:\/>|>[\s\S]*?<\/a:cxnSpLocks>)/.exec(rest)?.[0] ?? '';
    const body = lock + now + rest.slice(lock.length); const i = from + m.index;
    return xml.slice(0, i) + (body ? `<p:cNvCxnSpPr>${body}</p:cNvCxnSpPr>` : '<p:cNvCxnSpPr/>') + xml.slice(i + m[0].length);
  };
  const by = new Map(shapes.map((x) => [x.id, x]));
  return tree.map((xml, i) => { const sh = by.get(keys[i]); return (sh ? put(xml, sh, true) : xml).replace(/(<p:cNvPr\b[^>]*?) poid="[^"]*"/g, '$1'); });
}
function slideXml(c: Ctx, s: SlideT, layout: Layout, lph: LayoutPh, slideRels: Rel[], nextRel: () => string, num: number): string {
  const m = c.m.master;
  let id = 1;
  // mục của cây hình theo thứ tự lớp; raw = XML gốc (giữ số hiệu gốc để hiệu ứng gốc vẫn trỏ đúng)
  type Item = { key: string; xml: string; raw: boolean };
  const items: Item[] = [];
  const phItems = new Map<string, Item>();
  const boxXml = (b: { x: number; y: number; w: number; h: number }) => `<a:xfrm><a:off x="${c.emu(b.x, 'x')}" y="${c.emu(b.y, 'y')}"/><a:ext cx="${c.emu(b.w, 'w')}" cy="${c.emu(b.h, 'h')}"/></a:xfrm>`;
  const phSp = (type: string | undefined, idx: string | undefined, key: 'title' | 'body' | 'body2', ph: Ph | undefined, text: string) => {
    const sid = ++id;
    const rawPh = c.m.keep ? s.phRaw?.[key] : undefined; const raw0 = rawPh ? rawFor(c, rawPh, s.phFrom ?? s.part, slideRels, nextRel) : undefined;
    const rich = s.phRich?.[key] ? richFromPlain(s.phRich[key]!, text) : layout.phRich?.[key] && text ? richFromPlain(layout.phRich[key]!, text) : undefined;
    if (raw0) {
      // chỗ giữ chỗ gốc: giữ nguyên XML (vị trí riêng, định dạng), chỉ thay phần chữ nếu đã sửa
      let xml = raw0; const own = s.phBox?.[key];
      if (rich && richPrint(rich) !== s.phOrig?.[key]) {
        const doc = parseXml(raw0); const root = doc.documentElement; const nb = richEl(doc, richXml(rich));
        const old = kid(root, 'txBody'); if (old) root.replaceChild(nb, old); else root.appendChild(nb);
        xml = new XMLSerializer().serializeToString(root);
      }
      if ((c.resize && own) || JSON.stringify(own ?? null) !== JSON.stringify(s.phBoxO ? JSON.parse(s.phBoxO)[key] ?? null : null)) {
        // vị trí riêng của trang: dời/đổi cỡ thì ghi a:xfrm, đặt lại theo bố cục thì bỏ
        xml = xml.replace(/<a:xfrm\b[^>]*>[\s\S]*?<\/a:xfrm>|<a:xfrm\b[^>]*\/>/, '');
        if (own) xml = xml.replace(/<p:spPr\b([^>]*?)(\/>|>)/, (_m, a: string, z: string) => `<p:spPr${a}>${boxXml(own)}${z === '/>' ? '</p:spPr>' : ''}`);
      }
      phItems.set(key, { key, xml: dropNs(xml, NS), raw: true });
      return;
    }
    const nv = `<p:nvPr><p:ph${type && type !== 'obj' ? ` type="${type}"` : ''}${idx ? ` idx="${idx}"` : ''}/></p:nvPr>`; // không có type = khung nội dung chung (obj), khớp bố cục theo idx
    // tệp mới: vị trí theo bố cục của P.Office; tệp đã mở: kế thừa từ bố cục gốc
    const xfrm = s.phBox?.[key] ? boxXml(s.phBox[key]!) : !c.m.keep && ph ? `<a:xfrm><a:off x="${c.emu(ph.x, 'x')}" y="${c.emu(ph.y, 'y')}"/><a:ext cx="${c.emu(ph.w, 'w')}" cy="${c.emu(ph.h, 'h')}"/></a:xfrm>` : '';
    const o = key === 'title' ? { bullet: false as const, align: ph?.align } : {};
    const body = rich ? richXml(rich) : txBody(text, o);
    phItems.set(key, { key, xml: `<p:sp><p:nvSpPr><p:cNvPr id="${sid}" name="${key === 'title' ? 'Tiêu đề' : 'Nội dung'} ${sid}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>${nv}</p:nvSpPr><p:spPr>${xfrm}</p:spPr>${body}</p:sp>`, raw: false });
  };
  const phOf = (t: Ph['type']) => layout.ph.find((p) => p.type === t);
  const isTitleLayout = layout.kind === 'title';
  // bố cục do P.Office ghi: chỗ giữ chỗ của trang phải cùng loại và chỉ số với bố cục (phSpXml) thì PowerPoint mới cho kế thừa
  const newPh = (t: 'body' | 'body2', idx: string) => { const i = layout.ph.findIndex((p) => p.type === t); return i < 0 ? ['body', idx] : [isTitleLayout ? 'subTitle' : BODY_KIND.includes(layout.kind) ? 'body' : undefined, String(phNo(layout.ph, i))]; };
  const nb = newPh('body', '13'), nb2 = newPh('body2', '14');
  if (phOf('title') || lph.title || s.title || s.phRaw?.title) phSp(lph.title?.type ?? (isTitleLayout ? 'ctrTitle' : 'title'), lph.title?.idx, 'title', phOf('title'), s.title);
  if (phOf('body') || lph.bodies[0] || s.body || s.phRaw?.body) phSp(lph.bodies[0] ? lph.bodies[0].type : nb[0], lph.bodies[0]?.idx ?? nb[1], 'body', phOf('body'), s.body);
  if (phOf('body2') || lph.bodies[1] || s.body2 || s.phRaw?.body2) phSp(lph.bodies[1] ? lph.bodies[1].type : nb2[0], lph.bodies[1]?.idx ?? nb2[1], 'body2', phOf('body2'), s.body2);
  // chỗ giữ chỗ đứng trước mọi hình (hoặc ngay sau hình gốc đứng trước nó trong tệp)
  const after = (k: string) => { const a = s.phAfter?.[k as 'title']; return a && s.shapes.some((x) => x.id === a) ? a : ''; };
  for (const [k, it] of phItems) if (!after(k)) items.push(it);
  // chân trang
  const hf = c.m.hf;
  if (layout.showFooter && !(hf.notOnTitle && isTitleLayout)) {
    const foot = (type: 'dt' | 'ftr' | 'sldNum', idx: string | undefined, inner: string, pos: [number, number, number, number]) => {
      const sid = ++id;
      const xfrm = !c.m.keep ? `<a:xfrm><a:off x="${c.emu(pos[0], 'x')}" y="${c.emu(pos[1], 'y')}"/><a:ext cx="${c.emu(pos[2], 'w')}" cy="${c.emu(pos[3], 'h')}"/></a:xfrm>` : '';
      items.push({ key: type, xml: `<p:sp><p:nvSpPr><p:cNvPr id="${sid}" name="${type} ${sid}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${type}" sz="half" idx="${idx ?? (type === 'dt' ? 10 : type === 'ftr' ? 11 : 12)}"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="${type === 'dt' ? 'l' : type === 'ftr' ? 'ctr' : 'r'}"/>${inner}</a:p></p:txBody></p:sp>`, raw: false });
    };
    if (hf.date && (lph.dt || !c.m.keep)) foot('dt', lph.dt, hf.dateAuto ? `<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="datetime1"><a:rPr lang="vi-VN" sz="1200"/><a:t>${escT(new Date().toLocaleDateString('vi-VN'))}</a:t></a:fld>` : `<a:r><a:rPr lang="vi-VN" sz="1200"/><a:t>${escT(hf.dateFixed)}</a:t></a:r>`, [40, 500, 260, 30]);
    if (hf.footer && hf.footerText.trim() && (lph.ftr || !c.m.keep)) foot('ftr', lph.ftr, `<a:r><a:rPr lang="vi-VN" sz="1200"/><a:t>${escT(hf.footerText)}</a:t></a:r>`, [330, 500, 300, 30]);
    if (hf.num && (lph.num || !c.m.keep)) foot('sldNum', lph.num, `<a:fld id="{8F1A4C2E-0C5B-4D7A-9E3F-2B6C1D0A5E71}" type="slidenum"><a:rPr lang="vi-VN" sz="1200"/><a:t>${num}</a:t></a:fld>`, [660, 500, 260, 30]);
  }
  const anyGlue = (l: Shape[]): boolean => l.some((x) => !!x.cx || (!!x.kids && anyGlue(x.kids)));
  c.hasGlue = anyGlue(s.shapes);
  for (const sh of s.shapes) {
    const sid = ++id;
    const x = shapeXml(c, sh, sid, slideRels, nextRel);
    if (x) items.push({ key: sh.id, xml: dropNs(x, NS), raw: c.isRaw });
    for (const [k, it] of phItems) if (after(k) === sh.id) items.push(it);
  }
  // số hiệu hình: XML gốc giữ số hiệu cũ (trùng thì đánh lại), phần sinh mới lấy số chưa dùng
  const ID_RE = /(<p:cNvPr\b[^>]*?\sid=")(\d+)(")/g;
  const used = new Set<number>([1]);
  const keepIds = new Set<Item>();
  for (const it of items) {
    if (!it.raw) continue;
    const ids = Array.from(it.xml.matchAll(ID_RE)).map((mm) => +mm[2]);
    if (ids.length && ids.every((v) => !used.has(v))) { ids.forEach((v) => used.add(v)); keepIds.add(it); }
  }
  let nextId = 2;
  const fresh = () => { while (used.has(nextId)) nextId++; used.add(nextId); return nextId; };
  const spid = new Map<string, number>();
  /** số hiệu mới của từng hình gốc, theo từng mục (mục được đánh số lại) */
  const renum = new Map<string, Map<string, number>>();
  const tree0 = items.map((it) => {
    let xml = it.xml;
    if (!keepIds.has(it)) {
      const to = new Map<string, number>(); renum.set(it.key, to);
      xml = xml.replace(ID_RE, (_m, a: string, v: string, b: string) => { const n = fresh(); if (!to.has(v)) to.set(v, n); return a + n + b; });
      // đường nối nằm trong nhóm gốc: trỏ theo số hiệu mới
      if (it.raw) xml = xml.replace(/(<a:(?:stCxn|endCxn)\b[^>]*?\sid=")(\d+)(")/g, (m0, a: string, v: string, b: string) => (to.has(v) ? a + to.get(v) + b : m0));
    }
    const first = ID_RE.exec(xml); ID_RE.lastIndex = 0;
    if (first) spid.set(it.key, +first[2]);
    return xml;
  });
  const tree = c.hasGlue ? glueXml(s.shapes, items.map((it) => it.key), tree0, spid, renum) : tree0;
  // XML gốc của nền, chuyển tiếp, hiệu ứng: trang nhân bản thì mang quan hệ (ảnh nền, âm thanh) theo
  const own = (x: string | undefined) => (x ? rawFor(c, x, s.phFrom ?? s.part, slideRels, nextRel) : undefined);
  const bgRaw = own(s.bgRaw);
  const bg = bgRaw ? dropNs(bgRaw, NS) : s.bgCss && hex(s.bgCss) ? `<p:bg><p:bgPr>${solid(s.bgCss)}<a:effectLst/></p:bgPr></p:bg>` : '';
  const spTree = `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm></p:grpSpPr>${tree.join('')}</p:spTree>`;
  // hiệu ứng gốc trỏ tới số hiệu hình gốc: chỉ dùng lại khi mọi hình nó nhắc tới còn giữ số hiệu
  const kept = new Set([...keepIds].flatMap((it) => Array.from(it.xml.matchAll(ID_RE)).map((mm) => mm[2])));
  const tmRaw = s.timingRaw && Array.from(s.timingRaw.matchAll(/\bspid="(\d+)"/g)).every((mm) => kept.has(mm[1])) ? own(s.timingRaw) : undefined;
  const tr = transitionXml({ ...s, trRaw: own(s.trRaw) }), timing = timingXml({ ...s, timingRaw: tmRaw }, (t) => spid.get(t), m);
  return `${XML}<p:sld ${NS}${s.hidden ? ' show="0"' : ''}><p:cSld>${bg}${spTree}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${tr}${timing}</p:sld>`;
}
const notesXml = (text: string, slideRid: string) => `${XML}<p:notes ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Hình ảnh trang chiếu 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Ghi chú 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>${txBody(text, { bullet: false })}</p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`.replace('SLIDE_RID', slideRid);

/* ---------- master, layout, theme cho tệp mới ---------- */
const LAYOUT_TYPE: Record<string, string> = { title: 'title', content: 'obj', section: 'secHead', two: 'twoObj', compare: 'twoTxTwoObj', titleOnly: 'titleOnly', blank: 'blank', picture: 'picTx', custom: 'cust' };
/** bố cục có khung chữ thuần (loại body); còn lại là khung nội dung chung (không ghi loại) */
const BODY_KIND: Layout['kind'][] = ['section', 'picture'];
/** số idx của chỗ giữ chỗ trong bố cục tạo ở P.Office: khung nội dung đầu là 1, khung sau là 2… như PowerPoint */
const phNo = (l: Ph[], i: number) => l.slice(0, i).filter((p) => p.type !== 'title').length + 1;
function phSpXml(c: Ctx, ph: Ph, id: number, idx: number, kind: Layout['kind'], m: Master, inMaster = false): string {
  const isTitleLayout = kind === 'title';
  const type = ph.type === 'title' ? (isTitleLayout ? 'ctrTitle' : 'title') : ph.type === 'pic' ? 'pic' : isTitleLayout ? 'subTitle' : 'body';
  const xfrm = `<a:xfrm><a:off x="${c.emu(ph.x, 'x')}" y="${c.emu(ph.y, 'y')}"/><a:ext cx="${c.emu(ph.w, 'w')}" cy="${c.emu(ph.h, 'h')}"/></a:xfrm>`;
  const isT = ph.type === 'title';
  const lst = `<a:lstStyle>${phListXml(ph, kind, m, c.pt)}</a:lstStyle>`;
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${isT ? 'Tiêu đề' : 'Nội dung'} ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${type !== 'body' || inMaster || BODY_KIND.includes(kind) ? ` type="${type}"` : ''}${!isT ? ` idx="${idx}"` : ''}/></p:nvPr></p:nvSpPr><p:spPr>${xfrm}</p:spPr><p:txBody>${phBodyPr(ph)}${lst}<a:p><a:r><a:rPr lang="vi-VN"/><a:t>${isT ? 'Bấm để sửa tiêu đề' : 'Bấm để sửa nội dung'}</a:t></a:r></a:p></p:txBody></p:sp>`;
}
function footerSps(c: Ctx, startId: number): string {
  const f = (id: number, type: string, idx: number, pos: [number, number, number, number], algn: string, inner: string) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${type} ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${type}" sz="half" idx="${idx}"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${c.emu(pos[0], 'x')}" y="${c.emu(pos[1], 'y')}"/><a:ext cx="${c.emu(pos[2], 'w')}" cy="${c.emu(pos[3], 'h')}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr algn="${algn}"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p>${inner}</a:p></p:txBody></p:sp>`;
  return f(startId, 'dt', 10, [40, 500, 260, 30], 'l', '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="datetime1"><a:rPr lang="vi-VN"/><a:t>15/12/2026</a:t></a:fld>') + f(startId + 1, 'ftr', 11, [330, 500, 300, 30], 'ctr', '<a:endParaRPr lang="vi-VN"/>') + f(startId + 2, 'sldNum', 12, [660, 500, 260, 30], 'r', '<a:fld id="{8F1A4C2E-0C5B-4D7A-9E3F-2B6C1D0A5E71}" type="slidenum"><a:rPr lang="vi-VN"/><a:t>‹#›</a:t></a:fld>');
}
function decorSps(c: Ctx, m: Master, kind: Layout['kind'], startId: number): string {
  let out = '';
  if (m.showBar) { const top = kind === 'section' ? 210 : kind === 'title' ? 120 : 60; out += `<p:sp><p:nvSpPr><p:cNvPr id="${startId}" name="${BAR_NAME}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${c.emu(70, 'x')}" y="${c.emu(top, 'y')}"/><a:ext cx="${c.emu(110, 'w')}" cy="${c.emu(10, 'h')}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${solid(m.accent)}<a:ln><a:noFill/></a:ln></p:spPr></p:sp>`; }
  if (m.showLogo && m.logo) out += `<p:sp><p:nvSpPr><p:cNvPr id="${startId + 1}" name="${LOGO_NAME}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${c.emu(CANVAS_W - 200, 'x')}" y="${c.emu(14, 'y')}"/><a:ext cx="${c.emu(180, 'w')}" cy="${c.emu(30, 'h')}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>${txBody(m.logo, { size: 14, color: m.accent, align: 'right', bold: true, font: m.titleFont, bullet: false })}</p:sp>`;
  return out;
}
function masterXml(c: Ctx, m: Master, layoutRids: string[], themeRid: string): string {
  const content = c.m.layouts.find((l) => l.kind === 'content') ?? c.m.layouts[0];
  let id = 1;
  const sps = (content?.ph ?? []).filter((p) => p.type === 'title' || p.type === 'body').map((p, i) => phSpXml(c, p, ++id, i, 'content', m, true)).join('') + footerSps(c, id + 1);
  const tsz = Math.round(c.pt(content?.ph.find((p) => p.type === 'title')?.size ?? 38) * 100), bsz = Math.round(c.pt(content?.ph.find((p) => p.type === 'body')?.size ?? 24) * 100);
  return `${XML}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgPr>${solid(m.bg)}<a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm></p:grpSpPr>${sps}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst>${layoutRids.map((r, i) => `<p:sldLayoutId id="${2147483649 + i}" r:id="${r}"/>`).join('')}</p:sldLayoutIdLst><p:hf dt="${c.m.hf.date ? 1 : 0}" ftr="${c.m.hf.footer ? 1 : 0}" sldNum="${c.m.hf.num ? 1 : 0}"/><p:txStyles><p:titleStyle>${titleStyleXml(tsz, m)}</p:titleStyle><p:bodyStyle>${levelsXml(bsz, m.textColor, m.bodyFont, true)}</p:bodyStyle><p:otherStyle>${levelsXml(1800, m.textColor, m.bodyFont, false)}</p:otherStyle></p:txStyles></p:sldMaster>`.replace('THEME_RID', themeRid);
}
function layoutXml(c: Ctx, l: Layout, m: Master): string {
  let id = 1;
  const sps = l.ph.map((p, i) => phSpXml(c, p, ++id, phNo(l.ph, i), l.kind, m)).join('') + (l.hideBg ? '' : decorSps(c, m, l.kind, id + 1)) + (l.showFooter ? footerSps(c, id + 10) : '');
  return `${XML}<p:sldLayout ${NS} type="${LAYOUT_TYPE[l.kind] ?? 'cust'}" preserve="1"${l.hideBg ? ' showMasterSp="0"' : ''}><p:cSld name="${esc(l.name)}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm></p:grpSpPr>${sps}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr><p:hf dt="${c.m.hf.date ? 1 : 0}" ftr="${c.m.hf.footer ? 1 : 0}" sldNum="${c.m.hf.num ? 1 : 0}"/></p:sldLayout>`;
}
function themeXml(m: Master, name = 'P.Office'): string {
  const C = (k: string, v: string) => `<a:${k}><a:srgbClr val="${v}"/></a:${k}>`;
  const dk1 = hex(m.textColor) ?? '000000', lt1 = hex(m.bg) ?? 'FFFFFF', acc = hex(m.accent) ?? '9D174D';
  const F = (f: string) => `<a:latin typeface="${esc(f)}"/><a:ea typeface=""/><a:cs typeface=""/>`;
  return `${XML}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${esc(name)}"><a:themeElements><a:clrScheme name="${esc(name)}">${C('dk1', dk1)}${C('lt1', lt1)}${C('dk2', hex(m.titleColor) ?? '1E293B')}${C('lt2', 'E7E6E6')}${C('accent1', acc)}${C('accent2', '3C81B5')}${C('accent3', '0F766E')}${C('accent4', 'F59E0B')}${C('accent5', '7C3AED')}${C('accent6', '64748B')}${C('hlink', '0563C1')}${C('folHlink', '954F72')}</a:clrScheme><a:fontScheme name="${esc(name)}"><a:majorFont>${F(m.titleFont)}</a:majorFont><a:minorFont>${F(m.bodyFont)}</a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
}
const notesMasterXml = () => `${XML}<p:notesMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Hình ảnh trang chiếu"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="1143000" y="685800"/><a:ext cx="4572000" cy="2571750"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Ghi chú"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4343400"/><a:ext cx="5486400" cy="4114800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="vi-VN"/><a:t>Ghi chú</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:notesStyle><a:lvl1pPr marL="0" algn="l" defTabSz="914400"><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>`;

/* ---------- điểm vào ---------- */
export async function writePptx(m: PptxModel): Promise<Uint8Array> {
  const zip = m.keep ? await JSZip.loadAsync(m.keep) : new JSZip();
  const text = async (p: string) => { const f = zip.file(p); return f ? await f.async('string') : undefined; };
  const keep = !!m.keep;
  const cw = m.canvas?.w ?? CANVAS_W, ch = m.canvas?.h ?? CANVAS_H;
  const cx = m.canvas?.cx ?? m.size?.cx ?? 12192000;
  // khổ không đổi thì giữ đúng số EMU của tệp (chiều cao px đã làm tròn)
  const cy = m.size && m.size.cx === cx && Math.abs(ch - Math.round((cw * m.size.cy) / m.size.cx)) <= 0.5 ? m.size.cy : m.canvas?.cy && Math.abs(ch - (cw * m.canvas.cy) / cx) <= 0.51 ? m.canvas.cy : Math.round((cx * ch) / cw);
  const sizeChanged = !!m.size && (m.size.cx !== cx || Math.abs(ch - Math.round((cw * m.size.cy) / m.size.cx)) > 0.5);
  const cxChanged = !!m.size && m.size.cx !== cx;
  const scale = cw / cx; // px canvas → EMU: v / scale
  const offX = 0, offY = 0;
  void m.scale; void m.offX; void m.offY;
  const emu = (v: number, axis: 'x' | 'y' | 'w' | 'h') => Math.round((v - (axis === 'x' ? offX : axis === 'y' ? offY : 0)) / scale);
  const pt = (px: number) => px / (scale * 12700);
  let mediaN = 0;
  zip.forEach((p) => { const mm = p.match(/^ppt\/media\/(?:image|media)(\d+)\./); if (mm) mediaN = Math.max(mediaN, +mm[1]); });
  let chartN = 0;
  zip.forEach((p) => { const mm = p.match(/^ppt\/charts\/chart(\d+)\.xml$/); if (mm) chartN = Math.max(chartN, +mm[1]); });
  const partFor: string[] = [];
  // phần kèm theo (biểu đồ, sơ đồ…) của trang nhân bản: chép thành phần mới để hai trang không dùng chung
  const clones: [string, string][] = []; const cloned = new Set<string>();
  const clonePath = (p0: string) => { const mm = /^(.*?)(\d*)(\.\w+)$/.exec(p0)!; let k = 1, p1 = ''; do p1 = `${mm[1]}${k++}${mm[3]}`; while (zip.file(p1) || cloned.has(p1)); cloned.add(p1); if (/^ppt\/charts\/chart\d+\.xml$/.test(p1)) c.chartN = Math.max(c.chartN, +/(\d+)\.xml$/.exec(p1)![1]); return p1; };
  const c: Ctx = { m, zip, emu, pt, media: [], mediaN, ctDefaults: new Set(), layoutRef: (id) => m.layoutParts?.[id] ?? '', extra: {}, chartN, slidePart: (n) => partFor[n - 1], cur: { part: '', kept: false, rels: [] }, isRaw: false, resize: cxChanged, ptPx: scale * 12700, relsOf: new Map(), imgs: new Map(), clone: (p0) => { const p1 = clonePath(p0); clones.push([p0, p1]); return p1; } };
  const parts: Record<string, string> = {};
  const presPart = 'ppt/presentation.xml';
  const presRels: Rel[] = keep ? readRels(await text(relsPath(presPart))) : [];
  const oldIds = new Set(presRels.map((r) => r.id)); // số cũ của trang (trình chiếu tùy chỉnh trỏ tới) không cấp lại
  let relN = presRels.length + 1;
  const nextPresRel = () => { let id = 'rId' + relN++; while (presRels.some((r) => r.id === id) || oldIds.has(id)) id = 'rId' + relN++; return id; };
  // xóa quan hệ slide/notes cũ (sinh lại)
  const oldSlideRels = presRels.filter((r) => r.type === REL('slide'));
  for (const r of oldSlideRels) { const i = presRels.indexOf(r); presRels.splice(i, 1); }
  const oldRid = new Map(oldSlideRels.map((r) => [joinPath(presPart, r.target), r.id]));
  // layouts
  let layoutPart = (id: string) => m.layoutParts?.[id] ?? Object.values(m.layoutParts ?? {})[0] ?? 'ppt/slideLayouts/slideLayout1.xml';
  let masterPart = m.masterPart ?? 'ppt/slideMasters/slideMaster1.xml';
  let notesMasterPart = 'ppt/notesMasters/notesMaster1.xml';
  if (!keep) {
    // chủ đề, master, bố cục mới
    parts['ppt/theme/theme1.xml'] = themeXml(m.master);
    parts['ppt/theme/theme2.xml'] = themeXml(m.master, 'Ghi chú');
    const masterRels: Rel[] = [];
    const layoutRids: string[] = [];
    m.layouts.forEach((l, i) => {
      const p = `ppt/slideLayouts/slideLayout${i + 1}.xml`;
      parts[p] = layoutXml(c, l, m.master);
      parts[relsPath(p)] = writeRels([{ id: 'rId1', type: REL('slideMaster'), target: '../slideMasters/slideMaster1.xml' }]);
      const rid = 'rId' + (i + 1); layoutRids.push(rid); masterRels.push({ id: rid, type: REL('slideLayout'), target: `../slideLayouts/slideLayout${i + 1}.xml` });
    });
    const themeRid = 'rId' + (m.layouts.length + 1);
    masterRels.push({ id: themeRid, type: REL('theme'), target: '../theme/theme1.xml' });
    parts[masterPart] = masterXml(c, m.master, layoutRids, themeRid);
    parts[relsPath(masterPart)] = writeRels(masterRels);
    parts[notesMasterPart] = notesMasterXml();
    parts[relsPath(notesMasterPart)] = writeRels([{ id: 'rId1', type: REL('theme'), target: '../theme/theme2.xml' }]);
    const lp: Record<string, string> = {}; m.layouts.forEach((l, i) => (lp[l.id] = `ppt/slideLayouts/slideLayout${i + 1}.xml`));
    layoutPart = (id) => lp[id] ?? lp[m.layouts[0]?.id] ?? 'ppt/slideLayouts/slideLayout1.xml';
    presRels.push({ id: nextPresRel(), type: REL('slideMaster'), target: 'slideMasters/slideMaster1.xml' });
    presRels.push({ id: nextPresRel(), type: REL('notesMaster'), target: 'notesMasters/notesMaster1.xml' });
    presRels.push({ id: nextPresRel(), type: REL('presProps'), target: 'presProps.xml' }, { id: nextPresRel(), type: REL('viewProps'), target: 'viewProps.xml' }, { id: nextPresRel(), type: REL('theme'), target: 'theme/theme1.xml' }, { id: nextPresRel(), type: REL('tableStyles'), target: 'tableStyles.xml' });
    parts['ppt/presProps.xml'] = `${XML}<p:presentationPr ${NS}/>`;
    parts['ppt/viewProps.xml'] = `${XML}<p:viewPr ${NS}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>`;
    parts['ppt/tableStyles.xml'] = `${XML}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`;
  } else {
    if (m.masterO && m.layoutsO && m.layoutParts) {
      const put = (p: string, x: string) => { parts[p] = x; };
      const lp = await syncMaster({
        text: async (p) => parts[p] ?? (await text(p)), put, drop: (p) => { delete parts[p]; zip.remove(p); }, exists: (p) => !!zip.file(p) || !!parts[p],
        master: m.master, masterO: m.masterO, layouts: m.layouts, layoutsO: m.layoutsO, layoutParts: m.layoutParts, masterPart, emu, kx: m.size ? cx / m.size.cx : 1, ky: m.size && sizeChanged ? cy / m.size.cy : 1, kpx: m.hO ? ch / m.hO : 1,
        kf: sizeChanged && m.size ? (() => { for (const l of m.layouts) { const a = l.ph[0], b = m.layoutsO!.find((x) => x.id === l.id)?.ph.find((p) => p.type === a?.type); if (a && b?.size) return ((a.size / b.size) * cx) / m.size!.cx; } return 1; })() : 1,
        phXml: (ph, id, idx, t) => phSpXml(c, ph, id, idx, t, m.master), footXml: (id) => footerSps(c, id), decorXml: (k, id) => decorSps(c, m.master, k, id), layoutXml: (l) => layoutXml(c, l, m.master),
      });
      layoutPart = (id) => lp[id] ?? Object.values(lp)[0] ?? 'ppt/slideLayouts/slideLayout1.xml';
    }
    const nm = presRels.find((r) => r.type === REL('notesMaster'));
    if (nm) notesMasterPart = joinPath(presPart, nm.target);
    else { parts[notesMasterPart] = notesMasterXml(); const th = presRels.find((r) => r.type === REL('theme')); parts[relsPath(notesMasterPart)] = writeRels([{ id: 'rId1', type: REL('theme'), target: th ? '../' + th.target : '../theme/theme1.xml' }]); presRels.push({ id: nextPresRel(), type: REL('notesMaster'), target: 'notesMasters/notesMaster1.xml' }); }
  }
  // slide: giữ tên phần cũ cho slide đã có; slide mới dùng số chưa dùng
  const used = new Set<string>();
  zip.forEach((p) => { if (/^ppt\/slides\/slide\d+\.xml$/.test(p)) used.add(p); });
  let nextSlideN = 1;
  const freshSlidePart = () => { let p = ''; do { p = `ppt/slides/slide${nextSlideN++}.xml`; } while (used.has(p)); used.add(p); return p; };
  const slideParts: string[] = [];
  const lphCache = new Map<string, LayoutPh>();
  const keptParts = new Set<string>();
  for (const s of m.slides) { const part = keep && s.part && zip.file(s.part) && !keptParts.has(s.part) ? s.part : freshSlidePart(); keptParts.add(part); partFor.push(part); }
  // tác giả nhận xét
  const authorIds = new Map<string, number>();
  const authorId = (name: string) => { if (!authorIds.has(name)) authorIds.set(name, authorIds.size); return authorIds.get(name)!; };
  const cmtIdx = { n: 0 };
  if (keep) for (const p of new Set(m.slides.flatMap((s) => [s.part, s.phFrom, ...s.shapes.flatMap((x) => [x.kpart, ...(x.kids ?? []).map((k) => k.kpart)])]))) if (p) { const x = await text(relsPath(p)); if (x) c.relsOf.set(p, readRels(x)); }
  // trang ghi chú luôn dựng lại từ mô hình: bỏ bản cũ để không còn trang ghi chú của trang đã xóa
  if (keep) for (const p of Object.keys(zip.files)) if (/^ppt\/notesSlides\//.test(p)) zip.remove(p);
  for (let i = 0; i < m.slides.length; i++) {
    const s = m.slides[i];
    await progStep(0.1 + (0.5 * i) / m.slides.length);
    const part = partFor[i];
    slideParts.push(part);
    const lp = layoutPart(s.layout);
    const layout = m.layouts.find((l) => l.id === s.layout) ?? m.layouts[0];
    if (!lphCache.has(lp)) lphCache.set(lp, keep ? await layoutPhOf(parts[lp] ?? (await text(lp))) : { bodies: [] });
    const cmtSame = keep && part === s.part && s.cmtOrig !== undefined && s.cmtOrig === JSON.stringify(s.comments ?? []);
    const rels: Rel[] = keep && part === s.part ? readRels(await text(relsPath(part))).filter((r) => r.type !== REL('notesSlide') && (cmtSame || !/\/comments$/.test(r.type))) : [];
    if (!rels.some((r) => r.type === REL('slideLayout'))) rels.push({ id: 'rId1', type: REL('slideLayout'), target: '../' + lp.replace(/^ppt\//, '') });
    { const lr = rels.find((r) => r.type === REL('slideLayout')); if (lr) lr.target = '../' + lp.replace(/^ppt\//, ''); }
    let n = rels.length + 1;
    const nextRel = () => { let id = 'rId' + n++; while (rels.some((r) => r.id === id)) id = 'rId' + n++; return id; };
    // ghi chú
    if (s.notes.trim()) {
      const np = part.replace('/slides/', '/notesSlides/').replace(/slide(\d+)\.xml$/, 'notesSlide$1.xml');
      const nrid = nextRel();
      rels.push({ id: nrid, type: REL('notesSlide'), target: '../notesSlides/' + np.replace(/^.*\//, '') });
      parts[np] = notesXml(s.notes, nrid);
      parts[relsPath(np)] = writeRels([{ id: 'rId1', type: REL('notesMaster'), target: '../notesMasters/' + notesMasterPart.replace(/^.*\//, '') }, { id: 'rId2', type: REL('slide'), target: '../slides/' + part.replace(/^.*\//, '') }]);
    } else if (keep) { const np = part.replace('/slides/', '/notesSlides/').replace(/slide(\d+)\.xml$/, 'notesSlide$1.xml'); if (zip.file(np)) { zip.remove(np); zip.remove(relsPath(np)); } }
    // nhận xét
    const cp = part.replace('/slides/', '/comments/').replace(/slide(\d+)\.xml$/, 'comment$1.xml');
    if (!cmtSame) {
      if (s.comments?.length) { rels.push({ id: nextRel(), type: REL('comments'), target: '../comments/' + cp.replace(/^.*\//, '') }); parts[cp] = commentsXml(s.comments, authorId, cmtIdx); }
      else if (keep && zip.file(cp)) zip.remove(cp);
    } else (s.comments ?? []).forEach((cm) => authorId(cm.author));
    c.cur = { part, kept: keep && part === s.part, rels };
    let sx = slideXml(c, s, layout, lphCache.get(lp)!, rels, nextRel, i + 1);
    // liên kết (trên hình hoặc trong chữ) tới trang đã xóa: bỏ, nếu không PowerPoint báo tệp hỏng
    for (const r of rels.filter((x) => x.type === REL('slide') && !keptParts.has(joinPath(part, x.target)))) sx = sx.replace(new RegExp(`<a:hlink(?:Click|Hover|MouseOver)\\b[^>]*\\s[\\w.-]+:id="${r.id}"[^>]*?(?:/>|>[\\s\\S]*?</a:hlink(?:Click|Hover|MouseOver)>)`, 'g'), '');
    // bỏ quan hệ không còn dùng (ảnh, biểu đồ đã xóa hoặc đã ghi lại) để tệp không phình qua mỗi lần lưu
    const refs = new Set(Array.from(sx.matchAll(relAttr(sx))).map((x) => x[2]));
    const FREE = /\/(image|chart|hyperlink|slide|video|audio|media|diagram\w+|oleObject|package)$/;
    // bản vẽ của SmartArt chỉ được nhắc tên trong phần dữ liệu, không có trong XML trang
    if (rels.some((r) => /\/diagramDrawing$/.test(r.type))) for (const [id, v] of await smartParts(part, rels, text)) if (refs.has(id)) rels.forEach((r) => { if (/\/diagramDrawing$/.test(r.type) && joinPath(part, r.target) === v.part) refs.add(r.id); });
    const live = rels.filter((r) => !FREE.test(r.type) || refs.has(r.id));
    parts[part] = sx; parts[relsPath(part)] = writeRels(live);
  }
  // xóa slide không còn dùng
  if (keep) zip.forEach((p) => { if (/^ppt\/slides\/slide\d+\.xml$/.test(p) && !keptParts.has(p)) { zip.remove(p); zip.remove(relsPath(p)); const np = p.replace('/slides/', '/notesSlides/').replace(/slide(\d+)\.xml$/, 'notesSlide$1.xml'); zip.remove(np); zip.remove(relsPath(np)); } });
  // presentation.xml
  const sldIds = slideParts.map((p, i) => { const rid = oldRid.get(p) ?? nextPresRel(); presRels.push({ id: rid, type: REL('slide'), target: p.replace(/^ppt\//, '') }); return { id: 256 + i, rid }; });
  const sections: { name: string; ids: number[] }[] = [];
  m.slides.forEach((s, i) => { if (s.section || !sections.length) sections.push({ name: s.section ?? 'Phần mặc định', ids: [] }); sections[sections.length - 1].ids.push(sldIds[i].id); });
  const hasSections = m.slides.some((s) => s.section);
  const secXml = hasSections ? `<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">${sections.map((sec, i) => `<p14:section name="${esc(sec.name)}" id="{A7B1C2D3-0000-4000-8000-${String(i + 1).padStart(12, '0')}}"><p14:sldIdLst>${sec.ids.map((id) => `<p14:sldId id="${id}"/>`).join('')}</p14:sldIdLst></p14:section>`).join('')}</p14:sectionLst></p:ext>` : '';
  const sldIdLst = `<p:sldIdLst>${sldIds.map((s) => `<p:sldId id="${s.id}" r:id="${s.rid}"/>`).join('')}</p:sldIdLst>`;
  const custXml = (() => { const l = (m.shows ?? []).map((c) => ({ name: c.name, r: c.ids.map((id) => m.slides.findIndex((q) => q.id === id)).filter((i) => i >= 0).map((i) => sldIds[i].rid) })).filter((c) => c.r.length); return l.length ? `<p:custShowLst>${l.map((c, i) => `<p:custShow name="${esc(c.name)}" id="${i}"><p:sldLst>${c.r.map((r) => `<p:sld r:id="${r}"/>`).join('')}</p:sldLst></p:custShow>`).join('')}</p:custShowLst>` : ''; })();
  const presOrig = keep ? await text(presPart) : undefined;
  if (presOrig) {
    let x = presOrig.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>|<p:sldIdLst\/>/, sldIdLst);
    if (!/<p:sldIdLst/.test(x)) x = x.replace(/(<\/p:sldMasterIdLst>|<\/p:notesMasterIdLst>)/, `$1${sldIdLst}`);
    if (!/<p:notesMasterIdLst/.test(x) && parts[notesMasterPart]) { const nmRid = presRels.find((r) => r.type === REL('notesMaster'))!.id; x = x.replace(/(<\/p:sldMasterIdLst>)/, `$1<p:notesMasterIdLst><p:notesMasterId r:id="${nmRid}"/></p:notesMasterIdLst>`); }
    // phần
    x = x.replace(/<p:ext uri="\{521415D9-36F7-43E2-AB2F-B90AF26B5E84\}">[\s\S]*?<\/p:ext>/, '');
    if (secXml) { if (/<p:extLst>/.test(x)) x = x.replace('<p:extLst>', '<p:extLst>' + secXml); else x = x.replace(/<\/p:presentation>\s*$/, `<p:extLst>${secXml}</p:extLst></p:presentation>`); }
    x = x.replace(/<p:extLst>\s*<\/p:extLst>/, '');
    // trình chiếu tùy chỉnh của tệp: bỏ các trang đã xóa
    { const live = new Set(sldIds.map((y) => y.rid)); x = x.replace(/<p:custShowLst>[\s\S]*?<\/p:custShowLst>/, (cs) => { const y = cs.replace(/<p:sld r:id="([^"]+)"\s*\/>/g, (mm: string, id: string) => (live.has(id) ? mm : '')).replace(/<p:custShow\b[^>]*>\s*<p:sldLst>\s*<\/p:sldLst>[\s\S]*?<\/p:custShow>/g, ''); return /<p:custShow\b/.test(y) ? y : ''; }); }
    if (m.shows) { x = x.replace(/<p:custShowLst>[\s\S]*?<\/p:custShowLst>|<p:custShowLst\s*\/>/, ''); if (custXml) x = x.replace(/<p:(?:photoAlbum|custDataLst|kinsoku|defaultTextStyle|modifyVerifier|extLst)\b|<\/p:presentation>/, (q) => custXml + q); }
    if (sizeChanged) x = x.replace(/<p:sldSz[^>]*\/>/, `<p:sldSz cx="${cx}" cy="${cy}"/>`);
    parts[presPart] = x;
  } else {
    const mRid = presRels.find((r) => r.type === REL('slideMaster'))!.id, nmRid = presRels.find((r) => r.type === REL('notesMaster'))!.id;
    parts[presPart] = `${XML}<p:presentation ${NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="${mRid}"/></p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="${nmRid}"/></p:notesMasterIdLst>${sldIdLst}<p:sldSz cx="${cx}" cy="${cy}"/><p:notesSz cx="6858000" cy="9144000"/>${custXml}<p:defaultTextStyle><a:defPPr><a:defRPr lang="vi-VN"/></a:defPPr></p:defaultTextStyle>${secXml ? `<p:extLst>${secXml}</p:extLst>` : ''}</p:presentation>`;
  }
  if (authorIds.size) {
    const exist = presRels.find((r) => r.type === REL('commentAuthors'));
    if (!exist) presRels.push({ id: nextPresRel(), type: REL('commentAuthors'), target: 'commentAuthors.xml' });
    parts[exist ? joinPath(presPart, exist.target) : 'ppt/commentAuthors.xml'] = `${XML}<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">${Array.from(authorIds).map(([name, id]) => `<p:cmAuthor id="${id}" name="${esc(name)}" initials="${esc(name.split(/\s+/).map((w) => w[0] ?? '').join('').slice(0, 3).toUpperCase() || 'ND')}" lastIdx="${cmtIdx.n}" clrIdx="${id % 8}"/>`).join('')}</p:cmAuthorLst>`;
  }
  parts[relsPath(presPart)] = writeRels(presRels);
  // docProps
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const coreOrig = await text('docProps/core.xml');
  const title = m.title ?? '';
  parts['docProps/core.xml'] = coreOrig ? coreOrig.replace(/(<dcterms:modified[^>]*>)[^<]*(<\/dcterms:modified>)/, `$1${now}$2`).replace(/(<dc:title>)[^<]*(<\/dc:title>)/, `$1${escT(title)}$2`)
    : `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${escT(title)}</dc:title><dc:creator>P.Office Slide</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`;
  if (!zip.file('docProps/app.xml')) parts['docProps/app.xml'] = `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>P.Office Slide</Application><Slides>${m.slides.length}</Slides></Properties>`;
  if (!zip.file('_rels/.rels')) parts['_rels/.rels'] = writeRels([{ id: 'rId1', type: REL('officeDocument'), target: 'ppt/presentation.xml' }, { id: 'rId2', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' }, { id: 'rId3', type: REL('extended-properties'), target: 'docProps/app.xml' }]);
  Object.assign(parts, c.extra);
  // chép phần kèm theo cho trang nhân bản/dán
  const ctCopy: [string, string][] = [];
  for (const [p0, p1] of clones) {
    const f = zip.file(p0); if (!f) continue;
    zip.file(p1, await f.async('uint8array')); ctCopy.push([p0, p1]);
    const rx = await text(relsPath(p0)); if (rx) parts[relsPath(p1)] = rx;
  }
  for (const [p, x] of Object.entries(parts)) zip.file(p, x);
  for (const md of c.media) zip.file(md.path, md.data);
  // dọn phần không còn ai trỏ tới (ảnh, biểu đồ, tệp nhúng, video)
  if (keep) {
    const live = new Set<string>();
    for (const p of Object.keys(zip.files)) {
      if (!p.endsWith('.rels')) continue;
      const own = p.replace(/_rels\/([^/]+)\.rels$/, '$1'); if (own && !zip.file(own)) { zip.remove(p); continue; }
      for (const r of readRels(await text(p))) if (r.mode !== 'External') live.add(joinPath(own, r.target));
    }
    for (const p of Object.keys(zip.files)) if (/^ppt\/(media|charts|embeddings|diagrams|drawings)\/[^/]+$/.test(p) && !live.has(p)) { zip.remove(p); zip.remove(relsPath(p)); }
  }
  // content types
  const CT: Record<string, string> = { chart: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml', comments: 'application/vnd.openxmlformats-officedocument.presentationml.comments+xml', commentAuthors: 'application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml', presentation: 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml', slide: 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml', slideLayout: 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml', slideMaster: 'application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml', notesSlide: 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml', notesMaster: 'application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml', theme: 'application/vnd.openxmlformats-officedocument.theme+xml', presProps: 'application/vnd.openxmlformats-officedocument.presentationml.presProps+xml', viewProps: 'application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml', tableStyles: 'application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml', core: 'application/vnd.openxmlformats-package.core-properties+xml', app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml' };
  const DEF: Record<string, string> = { ...MEDIA_MIME, png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', bmp: 'image/bmp', xml: 'application/xml', rels: 'application/vnd.openxmlformats-package.relationships+xml' };
  const ctOrig = await text('[Content_Types].xml');
  const defaults = new Map<string, string>(); const overrides = new Map<string, string>();
  if (ctOrig) { const d = parseXml(ctOrig); for (const e of Array.from(d.getElementsByTagName('Default'))) defaults.set(e.getAttribute('Extension')!.toLowerCase(), e.getAttribute('ContentType')!); for (const e of Array.from(d.getElementsByTagName('Override'))) overrides.set(e.getAttribute('PartName')!, e.getAttribute('ContentType')!); }
  defaults.set('rels', DEF.rels); defaults.set('xml', DEF.xml);
  for (const e of c.ctDefaults) defaults.set(e, DEF[e]);
  zip.forEach((p) => {
    const ext = p.slice(p.lastIndexOf('.') + 1).toLowerCase();
    if (p.startsWith('ppt/media/') && DEF[ext] && !defaults.has(ext)) defaults.set(ext, DEF[ext]);
    const set = (t: string) => overrides.set('/' + p, t);
    if (/^ppt\/charts\/chart\d+\.xml$/.test(p)) set(CT.chart); else if (/^ppt\/comments\/comment\d+\.xml$/.test(p)) set(CT.comments); else if (p === 'ppt/commentAuthors.xml') set(CT.commentAuthors);
    else if (/^ppt\/slides\/slide\d+\.xml$/.test(p)) set(CT.slide); else if (/^ppt\/slideLayouts\//.test(p) && p.endsWith('.xml')) set(CT.slideLayout); else if (/^ppt\/slideMasters\//.test(p) && p.endsWith('.xml')) set(CT.slideMaster);
    else if (/^ppt\/notesSlides\//.test(p) && p.endsWith('.xml')) set(CT.notesSlide); else if (/^ppt\/notesMasters\//.test(p) && p.endsWith('.xml')) set(CT.notesMaster); else if (/^ppt\/theme\//.test(p) && p.endsWith('.xml')) set(CT.theme);
    else if (p === 'ppt/presentation.xml') set(CT.presentation); else if (p === 'ppt/presProps.xml') set(CT.presProps); else if (p === 'ppt/viewProps.xml') set(CT.viewProps); else if (p === 'ppt/tableStyles.xml') set(CT.tableStyles); else if (p === 'docProps/core.xml') set(CT.core); else if (p === 'docProps/app.xml') set(CT.app);
  });
  for (const [a, b] of ctCopy) { const t = overrides.get('/' + a); if (t) overrides.set('/' + b, t); }
  for (const k of Array.from(overrides.keys())) if (!zip.file(k.slice(1))) overrides.delete(k);
  zip.file('[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${Array.from(defaults).map(([e, t]) => `<Default Extension="${e}" ContentType="${t}"/>`).join('')}${Array.from(overrides).map(([p, t]) => `<Override PartName="${esc(p)}" ContentType="${t}"/>`).join('')}</Types>`);
  for (const k of Object.keys(zip.files)) if (zip.files[k].dir) delete zip.files[k]; // không ghi mục thư mục vào gói
  return noDirs(zip).generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }, progZip(0.6));
}
export { kid, kids };
