/* Phần vẽ (xl/drawings/drawingN.xml) của trang tính: ảnh, nét vẽ tay (ghi thành PNG) và đối tượng giữ nguyên.
   Dùng chung tiện ích XML với bộ đọc/ghi DOCX. */
import type JSZip from 'jszip';
import { zipBytes } from '../../shell/blobs';
import { at, atn, b64ToBytes, bytesToB64, esc, joinPath, kid, kids, parseXml, readRels, relsPath, ser, writeRels, REL } from '../writer/docx-common';
import type { Rel } from '../writer/docx-common';
import type { Pic, Place, SChart, SheetData, Stroke } from './model';
import type { ChartSpec } from '../writer/chart';
import { CHART_REL, CHART_URI, chartXml, readChartX, type ChartRefs } from '../ooxml/chart-xml';
import { CW, RH } from './model';
import { loadTheme } from '../slide/dml';
import { smartParts, smartRid } from '../ooxml/smart-view';
import { readSheetShape, readSmart, shapePrint } from '../slide/pptx-read';
import { sheetShapeXml } from '../slide/pptx-write';
import { scaleKids } from '../slide/ops';
import { srcData } from '../../shell/blobs';
import { SLE, slicerFrame, type SlOut } from './slicer-xlsx';
import { addr, parseAddr } from '../formula';

export const EMU_PX = 9525;
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const MIME_EXT: Record<string, string> = { png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', bmp: 'image/bmp', webp: 'image/webp', emf: 'image/x-emf', wmf: 'image/x-wmf', tif: 'image/tiff', tiff: 'image/tiff' };
type Rect4 = { x: number; y: number; w: number; h: number };
export const INK_NAME = 'P.Office Ink';

/** Hình học lưới: px cộng dồn theo cột/hàng (lưới 100%, kể cả tiêu đề 40×24 không tính) */
export const geomOf = (sd: SheetData) => {
  const cw = (c: number) => sd.colW?.[c] ?? sd.defColW ?? CW;
  const rh = (r: number) => sd.rowH?.[r] ?? sd.defRowH ?? RH;
  const toPx = (col: number, colOff: number, row: number, rowOff: number) => {
    let x = 0; for (let c = 0; c < col; c++) x += cw(c);
    let y = 0; for (let r = 0; r < row; r++) y += rh(r);
    return { x: x + colOff / EMU_PX, y: y + rowOff / EMU_PX };
  };
  const toAnchor = (x: number, y: number) => {
    let c = 0, acc = 0; while (c < 16000 && acc + cw(c) <= x) { acc += cw(c); c++; }
    const colOff = Math.round((x - acc) * EMU_PX);
    let r = 0, accY = 0; while (r < 1000000 && accY + rh(r) <= y) { accY += rh(r); r++; }
    const rowOff = Math.round((y - accY) * EMU_PX);
    return { col: c, colOff, row: r, rowOff };
  };
  return { cw, rh, toPx, toAnchor };
};

const markerOf = (el: Element | null) => ({ col: atn(el, 'col') ?? +(kid(el, 'col')?.textContent ?? 0), colOff: +(kid(el, 'colOff')?.textContent ?? 0), row: atn(el, 'row') ?? +(kid(el, 'row')?.textContent ?? 0), rowOff: +(kid(el, 'rowOff')?.textContent ?? 0) });

/** hình xoay gần 90° hoặc 270°: neo ô của Excel ghi khung đã đổi chỗ rộng, cao quanh tâm hình */
const turned = (rot?: number) => { const a = (((rot ?? 0) % 180) + 180) % 180; return a >= 45 && a < 135; };
const swapBox = <T extends Rect4>(p: T): T => ({ ...p, x: p.x + (p.w - p.h) / 2, y: p.y + (p.h - p.w) / 2, w: p.h, h: p.w });
/** hình đang hiện: khung theo Pic, hình con của nhóm co giãn theo */
export const shapeOfPic = (p: Pic) => scaleKids({ ...p.shape!, x: 0, y: 0 }, p.w, p.h);
/** Đọc phần vẽ của một trang tính → ảnh + đối tượng giữ nguyên; kèm danh sách nhãn chưa hỗ trợ */
/** theme: bảng màu chủ đề (12 màu theo thứ tự lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink) – màu chuỗi biểu đồ không ghi riêng */
export async function readDrawing(zip: JSZip, drawingPath: string, sd: SheetData, theme?: string[], mySlicers?: { has(name: string): boolean }, themeXml?: string): Promise<{ pics: Pic[]; charts: SChart[]; unsupported: string[]; slicers: (Rect4 & { name: string })[] }> {
  const slicers: (Rect4 & { name: string })[] = [];
  const pics: Pic[] = []; const charts: SChart[] = []; const unsupported: string[] = [];
  const f = zip.file(drawingPath); if (!f) return { pics, charts, unsupported, slicers };
  const doc = parseXml(await f.async('string')).documentElement;
  const rels = readRels(await zip.file(relsPath(drawingPath))?.async('string'));
  const g = geomOf(sd);
  const dml = loadTheme(themeXml ? parseXml(themeXml) : null), imgs = new Map<string, string>();
  for (const r of rels) if (r.type === REL('image')) { const p = joinPath(drawingPath, r.target), e = p.slice(p.lastIndexOf('.') + 1).toLowerCase(), z = zip.file(p); if (z && MIME_EXT[e] && !/emf|wmf|tif/.test(e) && Array.from(doc.getElementsByTagNameNS('*', 'blip')).some((b) => (b.getAttributeNS(R, 'embed') ?? b.getAttribute('r:embed')) === r.id && b.parentElement?.parentElement?.parentElement?.localName !== 'twoCellAnchor')) imgs.set(r.id, `data:${MIME_EXT[e]};base64,${bytesToB64(await zipBytes(z))}`); }
  let n = 0, smarts: Awaited<ReturnType<typeof smartParts>> | undefined;
  for (const top of Array.from(doc.children)) {
    // Excel bọc hình có phương trình, nét bút… trong mc:AlternateContent: đọc phần Choice, giữ nguyên cả khối khi ghi lại
    const anc = top.localName === 'AlternateContent' ? Array.from(kid(top, 'Choice')?.children ?? kid(top, 'Fallback')?.children ?? []).find((k) => /Anchor$/.test(k.localName)) : top; if (!anc) continue;
    const kind = anc.localName; // twoCellAnchor | oneCellAnchor | absoluteAnchor
    if (!/Anchor$/.test(kind)) continue;
    n++;
    let x = 0, y = 0, w = 0, h = 0;
    if (kind === 'absoluteAnchor') { const pos = kid(anc, 'pos'), ext = kid(anc, 'ext'); x = (atn(pos, 'x') ?? 0) / EMU_PX; y = (atn(pos, 'y') ?? 0) / EMU_PX; w = (atn(ext, 'cx') ?? 0) / EMU_PX; h = (atn(ext, 'cy') ?? 0) / EMU_PX; }
    else {
      const fm = markerOf(kid(anc, 'from')); const p0 = g.toPx(fm.col, fm.colOff, fm.row, fm.rowOff); x = p0.x; y = p0.y;
      if (kind === 'twoCellAnchor') { const to = markerOf(kid(anc, 'to')); const p1 = g.toPx(to.col, to.colOff, to.row, to.rowOff); w = p1.x - x; h = p1.y - y; }
      else { const ext = kid(anc, 'ext'); w = (atn(ext, 'cx') ?? 0) / EMU_PX; h = (atn(ext, 'cy') ?? 0) / EMU_PX; }
    }
    // slicer P.Office vận hành được: chỉ lấy vị trí; slicer khác giữ nguyên XML
    const slc = kid(anc, 'AlternateContent')?.getElementsByTagNameNS(SLE, 'slicer')[0], slName = at(slc, 'name');
    if (slName !== undefined && mySlicers?.has(slName)) { slicers.push({ name: slName, x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(h) }); continue; }
    const pic = kid(anc, 'pic');
    // ẩn trong Ngăn Chọn của Excel: cNvPr hidden="1"
    const cnv = anc.getElementsByTagNameNS('*', 'cNvPr')[0];
    const hid = at(cnv, 'hidden') === '1' || at(cnv, 'hidden') === 'true' ? { hidden: true } : {};
    // cách đi theo ô khi chèn hàng, đổi cỡ cột: editAs của neo hai ô (không ghi = dời và co giãn)
    const ea = at(anc, 'editAs'), place: Place = kind === 'absoluteAnchor' || ea === 'absolute' ? 'abs' : kind === 'oneCellAnchor' || ea === 'oneCell' ? 'one' : 'two';
    const base: Pic = { place, id: `d${n}`, x: Math.round(x), y: Math.round(y), w: Math.max(4, Math.round(w)), h: Math.max(4, Math.round(h)) };
    if (pic) {
      const name = at(kid(kid(pic, 'nvPicPr'), 'cNvPr'), 'name') ?? '';
      const blip = kid(kid(pic, 'blipFill'), 'blip');
      const rid = blip?.getAttributeNS(R, 'embed') ?? blip?.getAttribute('r:embed') ?? '';
      const rel = rels.find((r) => r.id === rid);
      const mediaPath = rel ? joinPath(drawingPath, rel.target) : '';
      const mf = mediaPath ? zip.file(mediaPath) : null;
      const ext = mediaPath.slice(mediaPath.lastIndexOf('.') + 1).toLowerCase();
      if (mf && MIME_EXT[ext] && !/emf|wmf|tif/.test(ext)) pics.push({ ...base, ...hid, name, rid, src: `data:${MIME_EXT[ext]};base64,${bytesToB64(await zipBytes(mf))}` });
      else { pics.push({ ...base, ...hid, name, raw: ser(top), label: 'Ảnh (' + (ext || 'không rõ') + ')' }); unsupported.push('Ảnh ' + ext.toUpperCase()); }
      continue;
    }
    const gf = kid(anc, 'graphicFrame'); const sp = kid(anc, 'sp'); const grp = kid(anc, 'grpSp'); const cxn = kid(anc, 'cxnSp'); const alt = kid(anc, 'AlternateContent') ?? kid(anc, 'contentPart');
    const one = sp ?? cxn ?? grp;
    if (one) {
      const rot = (atn(one.getElementsByTagNameNS('*', 'xfrm')[0], 'rot') ?? 0) / 60000, line = !!cxn || /<(?:\w+:)?prstGeom[^>]*prst="line"/.test(ser(one));
      let q: Rect4 = { x, y, w: line ? Math.max(0, w) : Math.max(4, w), h: line ? Math.max(0, h) : Math.max(4, h) }; if (kind !== 'absoluteAnchor' && turned(rot)) q = swapBox(q);
      const rd = (v: number) => Math.round(v * 100) / 100, box = { x: rd(q.x), y: rd(q.y), w: rd(q.w), h: rd(q.h) };
      let shape = null as ReturnType<typeof readSheetShape>;
      try { shape = readSheetShape(one, { theme: dml, w: box.w, h: box.h, imgs }); } catch { shape = null; }
      if (shape) { pics.push({ ...base, ...box, ...hid, name: at(cnv, 'name'), raw: ser(top), shape }); continue; }
    }
    const dm = gf ? smartRid(gf) : undefined, spart = dm ? (smarts ??= await smartParts(drawingPath, rels, async (p) => zip.file(p)?.async('string'))).get(dm) : undefined;
    if (spart) {
      const sr = readRels(await zip.file(relsPath(spart.part))?.async('string')), im = new Map<string, string>(); for (const r of sr) { const p = joinPath(spart.part, r.target), e = p.slice(p.lastIndexOf('.') + 1).toLowerCase(), z = r.type === REL('image') ? zip.file(p) : null; if (z && MIME_EXT[e] && !/emf|wmf|tif/.test(e)) im.set(r.id, `data:${MIME_EXT[e]};base64,${bytesToB64(await zipBytes(z))}`); }
      const shape = readSmart(spart, { theme: dml, ext: [Math.round(w * EMU_PX), Math.round(h * EMU_PX)], w: base.w, h: base.h, name: at(cnv, 'name') ?? 'SmartArt', imgs: im });
      if (shape) { pics.push({ ...base, ...hid, name: at(cnv, 'name'), raw: ser(top), shape }); continue; }
    }
    let label = 'Đối tượng vẽ';
    if (gf && /chart$/.test(at(kid(kid(gf, 'graphic'), 'graphicData'), 'uri') ?? '')) {
      // biểu đồ Excel → biểu đồ P.Office sửa được; giữ XML gốc để ghi lại nguyên vẹn khi không sửa
      const cEl = gf.getElementsByTagNameNS('*', 'chart')[0];
      const rid = cEl?.getAttributeNS(R, 'id') ?? cEl?.getAttribute('r:id') ?? '';
      const rel = rels.find((r) => r.id === rid);
      const cPath = rel ? joinPath(drawingPath, rel.target) : '';
      const xml = cPath ? await zip.file(cPath)?.async('string') : undefined;
      const rc = xml ? readChartX(xml, theme?.length ? theme.slice(4, 10).map((h) => (h.startsWith('#') ? h : '#' + h)) : undefined) : null;
      if (rc) {
        const cname = at(cnv, 'name');
        charts.push({ place, spec: { ...rc.spec, w: base.w, h: base.h }, x: base.x + 40, y: base.y + 24, refs: rc.refs, refs0: rc.refs, raw: ser(top), orig: JSON.stringify({ ...rc.spec, w: base.w, h: base.h }), rid, part: cPath, ...(cname ? { name: cname } : {}), ...hid });
        continue;
      }
    }
    if (gf) { const uri = kid(kid(kid(gf, 'graphic'), 'graphicData'), '*' as never) as Element | null; const u = at(kid(kid(gf, 'graphic'), 'graphicData'), 'uri') ?? ''; label = /chart/.test(u) ? 'Biểu đồ' : /diagram/.test(u) ? 'SmartArt' : /ole/.test(u) ? 'Đối tượng nhúng' : 'Khung đồ họa'; void uri; }
    else if (sp) { label = kid(sp, 'txBody') ? 'Hộp văn bản / hình có chữ' : 'Hình vẽ'; }
    else if (grp) label = 'Nhóm hình';
    else if (cxn) label = 'Đường nối';
    else if (slName !== undefined) label = `Slicer “${slName}”`;
    else if (alt) label = 'Nét vẽ / đối tượng mở rộng';
    const nm = at(anc.getElementsByTagNameNS('*', 'cNvPr')[0], 'name');
    pics.push({ ...base, ...hid, name: nm, raw: ser(top), label });
    unsupported.push(slName !== undefined ? 'Slicer' : label);
  }
  return { pics, charts, unsupported, slicers };
}

/** Vẽ các nét tay ra PNG (chỉ khi có canvas – trình duyệt); trả null nếu không vẽ được */
export async function rasterInk(strokes: Stroke[]): Promise<{ png: Uint8Array; x: number; y: number; w: number; h: number } | null> {
  if (!strokes.length || typeof document === 'undefined' || /jsdom/i.test(navigator.userAgent)) return null;
  let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
  for (const s of strokes) for (const [x, y] of s.pts) { x0 = Math.min(x0, x); y0 = Math.min(y0, y); x1 = Math.max(x1, x); y1 = Math.max(y1, y); }
  const pad = 12; x0 = Math.max(0, Math.floor(x0 - pad)); y0 = Math.max(0, Math.floor(y0 - pad)); x1 = Math.ceil(x1 + pad); y1 = Math.ceil(y1 + pad);
  const w = Math.max(1, x1 - x0), h = Math.max(1, y1 - y0);
  const cv = document.createElement('canvas'); cv.width = w * 2; cv.height = h * 2;
  let ctx: CanvasRenderingContext2D | null = null; try { ctx = cv.getContext('2d'); } catch { return null; } if (!ctx) return null;
  ctx.scale(2, 2); ctx.lineCap = 'round'; ctx.lineJoin = 'round';
  for (const s of strokes) {
    ctx.strokeStyle = s.color; ctx.globalAlpha = s.tool === 'hl' ? 0.4 : 1; ctx.lineWidth = s.width ?? (s.tool === 'hl' ? 18 : 3);
    ctx.beginPath(); s.pts.forEach(([x, y], i) => (i ? ctx.lineTo(x - x0, y - y0) : ctx.moveTo(x - x0, y - y0))); ctx.stroke();
  }
  const url = cv.toDataURL('image/png');
  return { png: b64ToBytes(url.split(',')[1]), x: x0, y: y0, w, h };
}

export interface DrawingWrite { path: string; xml: string; rels: Rel[]; media: { path: string; data: Uint8Array }[]; charts: { path: string; xml: string }[]; /** phần biểu đồ gốc giữ nguyên nhưng vùng nguồn đã dời: tham chiếu cũ → mới */ reref: { path: string; map: Map<string, string> }[]; removeParts: string[] }

/** Dựng XML phần vẽ từ ảnh/đối tượng của trang. origRels: quan hệ gốc của phần vẽ (giữ cho ảnh đã có và đối tượng raw). */
export async function buildDrawing(sd: SheetData, drawingPath: string, origRels: Rel[], nextMedia: (ext: string) => string, nextChart: () => string = () => 'xl/charts/chart1.xml', slicers: SlOut[] = [], pivotOf?: (c: SChart) => { source: string; refs?: ChartRefs } | null): Promise<DrawingWrite | null> {
  const g = geomOf(sd);
  const rels: Rel[] = origRels.slice();
  const media: DrawingWrite['media'] = [];
  const charts: DrawingWrite['charts'] = [];
  const removeParts: string[] = [];
  const reref: DrawingWrite['reref'] = [];
  const parts: string[] = [];
  let relN = rels.length + 1, id = 1;
  const nextRel = () => { let r = 'rId' + relN++; while (rels.some((x) => x.id === r)) r = 'rId' + relN++; return r; };
  const anchorXml = (p: { x: number; y: number; w: number; h: number }) => { const a = g.toAnchor(p.x, p.y), b = g.toAnchor(p.x + p.w, p.y + p.h); return `<xdr:from><xdr:col>${a.col}</xdr:col><xdr:colOff>${a.colOff}</xdr:colOff><xdr:row>${a.row}</xdr:row><xdr:rowOff>${a.rowOff}</xdr:rowOff></xdr:from><xdr:to><xdr:col>${b.col}</xdr:col><xdr:colOff>${b.colOff}</xdr:colOff><xdr:row>${b.row}</xdr:row><xdr:rowOff>${b.rowOff}</xdr:rowOff></xdr:to>`; };
  const editAs = (p?: Place) => (p === 'two' ? '' : ` editAs="${p === 'abs' ? 'absolute' : 'oneCell'}"`);
  const picXml = (p: { x: number; y: number; w: number; h: number; name?: string; hidden?: boolean; place?: Place }, rid: string) => `<xdr:twoCellAnchor${editAs(p.place)}>${anchorXml(p)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${++id}" name="${esc(p.name ?? 'Ảnh ' + id)}"${p.hidden ? ' hidden="1"' : ''}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${R}" r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="${Math.round(p.x * EMU_PX)}" y="${Math.round(p.y * EMU_PX)}"/><a:ext cx="${Math.round(p.w * EMU_PX)}" cy="${Math.round(p.h * EMU_PX)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`;
  const addMedia = (src: string) => {
    const m = src.match(/^data:(image\/[a-z+.-]+);base64,(.*)$/s) ?? (() => { const d = srcData(src); return d ? ['', d.mime, bytesToB64(d.bytes)] : null; })(); if (!m) return null;
    const ext = m[1] === 'image/jpeg' ? 'jpeg' : m[1] === 'image/gif' ? 'gif' : m[1] === 'image/svg+xml' ? 'svg' : m[1] === 'image/webp' ? 'webp' : 'png';
    const path = nextMedia(ext); media.push({ path, data: b64ToBytes(m[2]) });
    const rid = nextRel(); rels.push({ id: rid, type: REL('image'), target: '../media/' + path.slice(path.lastIndexOf('/') + 1) });
    return rid;
  };
  /** đối tượng giữ nguyên XML gốc – cập nhật vị trí/kích thước nếu đã di chuyển */
  const rawWithAnchor = (rawIn: string, p: { x: number; y: number; w: number; h: number }) => {
    let raw = rawIn.replace(/\s+xmlns(:\w+)?="[^"]*"/g, (m) => (/xmlns:(xdr|a|r|mc|c)=/.test(m) ? '' : m));
    const pre = /<(\w+:)?from>/.exec(raw)?.[1] ?? '';
    const ax = anchorXml(p).replace(/xdr:/g, pre);
    if (new RegExp(`<${pre}to>`).test(raw)) raw = raw.replace(new RegExp(`<${pre}from>[\\s\\S]*?</${pre}to>`, 'g'), ax);
    else if (pre !== null && new RegExp(`<${pre}from>`).test(raw)) raw = raw.replace(new RegExp(`<${pre}from>[\\s\\S]*?</${pre}from>`), ax.slice(0, ax.indexOf(`<${pre}to>`)));
    return raw;
  };
  /** đặt/bỏ hidden="1" và tên ở cNvPr đầu tiên của XML gốc (Ngăn Chọn) */
  const rawProps = (raw: string, o: { hidden?: boolean; name?: string }) => raw.replace(/<((?:\w+:)?cNvPr)\b([^>]*?)(\/?)>/, (_m, tag: string, attrs: string, sl: string) => {
    let a = attrs.replace(/\shidden="[^"]*"/, '');
    if (o.name !== undefined) a = /\sname="/.test(a) ? a.replace(/\sname="[^"]*"/, ` name="${esc(o.name)}"`) : a + ` name="${esc(o.name)}"`;
    return `<${tag}${a}${o.hidden ? ' hidden="1"' : ''}${sl}>`;
  });
  for (const p of sd.pics ?? []) {
    if (p.shape) {
      // hình vẽ: chưa sửa kiểu, chữ, cỡ thì giữ nguyên XML gốc; đã sửa thì chỉ vá phần đó; hình mới thì ghi đủ
      const sh = shapeOfPic(p), box = turned(sh.rot) ? swapBox(p) : p, name = p.name ?? sh.name ?? `Hình ${id + 1}`;
      if (p.raw && sh.orig === shapePrint(sh)) { parts.push(rawProps(rawWithAnchor(p.raw, box), { hidden: p.hidden, name: p.name })); continue; }
      const el = p.raw ? (() => { let e: Element | null = parseXml(p.raw!).documentElement; if (e.localName === 'AlternateContent') e = kid(e, 'Choice')?.firstElementChild ?? null; return Array.from(e?.children ?? []).find((k) => ['sp', 'cxnSp', 'grpSp'].includes(k.localName)); })() : undefined;
      const x = sheetShapeXml(sh, { name, raw: el ? ser(el) : undefined, rels, nextId: () => ++id, nextRel, addImg: (src) => addMedia(src) ?? undefined });
      if (x) { parts.push(rawProps(`<xdr:twoCellAnchor${editAs(p.place)}>${anchorXml(box)}${x}<xdr:clientData/></xdr:twoCellAnchor>`, { hidden: p.hidden, name })); continue; }
    }
    if (p.raw) { parts.push(rawProps(rawWithAnchor(p.raw, p), { hidden: p.hidden, name: p.name })); continue; }
    if (!p.src) continue;
    const rid = p.rid && origRels.some((r) => r.id === p.rid) ? p.rid : addMedia(p.src);
    if (rid) parts.push(picXml(p, rid));
  }
  // biểu đồ P.Office: chưa sửa → giữ nguyên anchor + phần biểu đồ gốc; đã sửa/mới → ghi chartN.xml mới
  for (const ch of sd.charts ?? []) {
    const pos = { x: ch.x - 40, y: ch.y - 24, w: ch.spec.w, h: ch.spec.h };
    const o = ch.orig ? JSON.parse(ch.orig) as { w: number; h: number } : ch.spec; // chỉ đổi kích thước thì vẫn giữ phần biểu đồ gốc, kích thước nằm ở neo
    const pv = ch.pivot ? pivotOf?.(ch) : null;
    const keep = !pv && ch.raw && ch.rid && ch.orig === JSON.stringify({ ...ch.spec, w: o.w, h: o.h }) && origRels.some((r) => r.id === ch.rid);
    if (keep) {
      const map = refMap(ch.refs0, ch.refs); if (map.size && ch.part) reref.push({ path: ch.part, map });
      parts.push(rawProps(rawWithAnchor(ch.raw!, pos), { hidden: ch.hidden, name: ch.name })); continue;
    }
    if (ch.rid && ch.part) { const k = rels.findIndex((r) => r.id === ch.rid); if (k >= 0) rels.splice(k, 1); removeParts.push(ch.part); }
    const path = nextChart();
    const rid = nextRel(); rels.push({ id: rid, type: CHART_REL, target: '../charts/' + path.slice(path.lastIndexOf('/') + 1) });
    charts.push({ path, xml: pv ? chartXml(ch.spec, '#3C81B5', pv.refs?.ser.length === ch.spec.series.length ? pv.refs : undefined, pv.source) : chartXml(ch.spec, '#3C81B5', ch.refs) });
    parts.push(`<xdr:twoCellAnchor${editAs(ch.place ?? 'two')}>${anchorXml(pos)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${++id}" name="${esc(ch.name || ch.spec.title || 'Biểu đồ ' + id)}"${ch.hidden ? ' hidden="1"' : ''}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${CHART_URI}"><c:chart xmlns:c="${CHART_URI}" xmlns:r="${R}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`);
  }
  for (const s of slicers) parts.push(`<xdr:twoCellAnchor editAs="oneCell">${anchorXml(s.q)}${slicerFrame(++id, s)}<xdr:clientData/></xdr:twoCellAnchor>`);
  if (sd.ink?.length) {
    const r = await rasterInk(sd.ink);
    if (r) { const rid = addMedia(`data:image/png;base64,${bytesToB64(r.png)}`); if (rid) parts.push(picXml({ x: r.x, y: r.y, w: r.w, h: r.h, name: INK_NAME }, rid)); }
  }
  if (!parts.length) return null;
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${R}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">${parts.join('')}</xdr:wsDr>`;
  return { path: drawingPath, xml, rels, media, charts, reref, removeParts };
}
/** tham chiếu của phần biểu đồ gốc → tham chiếu hiện hành (sau khi chèn/xóa hàng cột, đổi tên trang) */
function refMap(a?: ChartRefs, b?: ChartRefs) {
  const m = new Map<string, string>(); if (!a || !b || a.ser.length !== b.ser.length) return m;
  const add = (x?: string, y?: string) => { if (x && y !== undefined && x !== y) m.set(x, y); };
  add(a.cat, b.cat); a.ser.forEach((s, i) => { add(s.name, b.ser[i].name); add(s.vals, b.ser[i].vals); });
  return m;
}
/** đổi các <c:f> của phần biểu đồ theo bảng tham chiếu */
export const patchChartRefs = (xml: string, map: Map<string, string>) => xml.replace(/(<(?:\w+:)?f>)([^<]*)(<\/(?:\w+:)?f>)/g, (all, o: string, t: string, c: string) => { const n = map.get(t.replace(/&apos;/g, "'").replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&')); return n === undefined ? all : o + esc(n) + c; });
export const drawingRelsXml = (rels: Rel[]) => writeRels(rels);
export { kids };

/** Phân tích công thức vùng 'Trang'!$A$2:$B$5 → trang + rect; null nếu không hiểu */
export function parseRangeRef(f: string): { sheet?: string; r0: number; c0: number; r1: number; c1: number } | null {
  const m = /^(?:'((?:[^']|'')*)'|([^'!]+))?!?(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?$/.exec(f.trim());
  if (!m) return null;
  const a = parseAddr(m[3].replace(/\$/g, '').toUpperCase()), b = m[4] ? parseAddr(m[4].replace(/\$/g, '').toUpperCase()) : a;
  if (!a || !b) return null;
  const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
  return { sheet, r0: Math.min(a[0], b[0]), r1: Math.max(a[0], b[0]), c0: Math.min(a[1], b[1]), c1: Math.max(a[1], b[1]) };
}
/** Số liệu biểu đồ theo ô nguồn: get(tên trang | undefined = trang chứa biểu đồ, hàng, cột) trả chữ/giá trị ô */
export function liveChartSpec(spec: ChartSpec, refs: ChartRefs, get: (sheet: string | undefined, r: number, c: number, text: boolean) => string): ChartSpec {
  const cellsOf = (f: string, text = true): string[] | null => {
    const r = parseRangeRef(f); if (!r) return null;
    const out: string[] = [];
    for (let rr = r.r0; rr <= r.r1; rr++) for (let c = r.c0; c <= r.c1; c++) out.push(get(r.sheet, rr, c, text));
    return out;
  };
  const cats = refs.cat ? cellsOf(refs.cat) : null;
  const series = spec.series.map((s, i) => {
    const rf = refs.ser[i]; if (!rf) return s;
    const vals = cellsOf(rf.vals, false);
    const nm = rf.name ? cellsOf(rf.name)?.[0] : undefined;
    const gaps = vals?.flatMap((v, k) => (v === '' ? [k] : [])) ?? [];
    return { name: nm || s.name, values: vals && vals.length ? vals.map((v) => +String(v).replace(',', '.') || 0) : s.values, ...(gaps.length ? { gaps } : {}) };
  });
  const out = { ...spec, series, cats: cats && cats.length ? cats : spec.cats };
  if (!out.cats.length) out.cats = (series[0]?.values ?? []).map((_, i) => String(i + 1));
  return out;
}
/** Điền số liệu biểu đồ từ ô nguồn trên sổ (Excel cũng tính lại khi mở; openpyxl không ghi bộ đệm). Chụp orig sau khi điền.
 *  Ô công thức chưa có giá trị lưu sẵn: giữ số trong bộ đệm biểu đồ – lúc vẽ, Sheet tính lại bằng liveChartSpec. */
export function resolveChartRefs(book: SheetData[]) {
  for (const sd of book) for (const ch of sd.charts ?? []) {
    if (ch.refs) ch.spec = liveChartSpec(ch.spec, ch.refs, (sh, r, c) => { const s2 = sh ? book.find((x) => x.name === sh) : sd; const cell = s2?.cells[addr(r, c)]; return cell ? (cell.v.startsWith('=') ? cell.cv ?? '' : cell.v) : ''; });
    if (ch.raw) ch.orig = JSON.stringify(ch.spec);
  }
}
