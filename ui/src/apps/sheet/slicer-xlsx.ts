/* Slicer ↔ XLSX theo chuẩn của Excel ([MS-XLSX] 2.3.2):
   - xl/slicerCaches/slicerCacheN.xml: nguồn lọc (trường của PivotTable hoặc cột của bảng) và mục đang chọn; khai ở workbook.xml (extLst) và tên Slicer_*;
   - xl/slicers/slicerN.xml: các slicer của một trang tính; khai ở extLst của trang tính;
   - khung slicer nằm trong phần vẽ (xl/drawings) dưới dạng mc:AlternateContent.
   P.Office ghi lại từ mô hình các slicer nó vận hành được: slicer của bảng cùng trang tính và slicer của PivotTable do P.Office tạo ("mine").
   Slicer khác (của PivotTable do Excel tạo, mô hình dữ liệu) giữ nguyên XML gốc. */
import type JSZip from 'jszip';
import { at, atn, esc, joinPath, kid, kids, parseXml, readRels, relsPath, ser } from '../writer/docx-common';
import type { Slicer } from './model';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const X15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const XM = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const XR10 = 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision10';
export const SLE = 'http://schemas.microsoft.com/office/drawing/2010/slicer';
export const REL_SLICER = 'http://schemas.microsoft.com/office/2007/relationships/slicer';
export const REL_SLICER_CACHE = 'http://schemas.microsoft.com/office/2007/relationships/slicerCache';
export const CT_SLICER = 'application/vnd.ms-excel.slicer+xml', CT_SLICER_CACHE = 'application/vnd.ms-excel.slicerCache+xml';
const EXT_PV_CACHE = '{725AE2AE-9491-48be-B2B4-4EB974FC3084}', EXT_TBL = '{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}';
/** thứ tự phần mở rộng mà Excel ghi ở trang tính và ở sổ */
const WS_EXT = ['{78C0D931-6437-407d-A8EE-F0AAD7539E65}', '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}', '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}', '{A8765BA9-456A-4dab-B4F3-ACF838C121DE}', '{FC87AEE6-9EDD-4A0A-B7FB-166176984837}', '{01252117-D84E-4E92-8308-4BE1C098FCBB}', '{F7C9EE02-42E1-4005-9D12-6889AFFD525C}', '{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}', '{7E03D99C-DC04-49d9-9315-930204A7B6E9}'];
const WB_EXT = ['{876F7934-8845-4945-9796-88D515C7AA90}', '{BBE1A952-AA13-448e-AADC-164F8A28A991}', '{46BE6895-7355-4a93-B00E-2C351335B9C9}', '{79F54976-1DA5-4618-B147-4CDE4B953A38}'];
const U = (u: string) => u.toUpperCase();

/** Kiểu slicer theo màu chủ đề nhấn 1–6 */
export const SL_STYLE: [string, string][] = [['#4472C4', 'SlicerStyleLight1'], ['#ED7D31', 'SlicerStyleLight2'], ['#A5A5A5', 'SlicerStyleLight3'], ['#FFC000', 'SlicerStyleLight4'], ['#5B9BD5', 'SlicerStyleLight5'], ['#70AD47', 'SlicerStyleLight6']];
const colorOfStyle = (s?: string) => SL_STYLE[+(/^SlicerStyle(?:Light|Dark)([1-6])$/.exec(s ?? '')?.[1] ?? 0) - 1]?.[0];
/** Kiểu ghi ra tệp: giữ kiểu gốc của Excel khi người dùng chưa đổi màu */
const styleOf = (q: Slicer) => (q.style && (colorOfStyle(q.style) ?? undefined) === q.color ? q.style : SL_STYLE.find((x) => x[0] === q.color)?.[1]);

/** Tên (Slicer_…, NativeTimeline_…) mà Excel tự đặt cho bộ nhớ đệm: không phải tên vùng người dùng đặt */
export const isSlicerName = (n: string, v: string) => /^(Slicer|NativeTimeline)_/i.test(n) && /^=?#N\/A$/.test(v.trim());

export interface SlCache { path: string; rid: string; name: string; mine: boolean; /** slicer dùng bộ nhớ đệm này: [đường dẫn trang tính, tên slicer] */ users: [string, string][] }
export interface SlicerPkg {
  caches: SlCache[];
  /** phần slicers của từng trang tính (theo đường dẫn trang tính) */
  parts: Map<string, { rid: string; path: string }[]>;
  /** slicer P.Office vận hành được, theo trang tính rồi theo tên */
  mine: Map<string, Map<string, Omit<Slicer, 'x' | 'y' | 'w' | 'h'>>>;
  /** tên slicer còn lại (giữ nguyên XML) */
  others: Set<string>;
}
/** Đọc mọi slicer của gói. sheets: đường dẫn các trang tính; pvMark: dấu refreshedBy của bộ nhớ đệm PivotTable do P.Office ghi */
export async function scanSlicers(zip: JSZip, wbPath: string, sheets: string[], pvMark: string): Promise<SlicerPkg | null> {
  if (!Object.keys(zip.files).some((f) => /slicerCaches\/[^/]+\.xml$/.test(f))) return null;
  const text = async (p?: string) => (p && zip.file(p) ? zip.file(p)!.async('string') : undefined);
  const wbRels = readRels(await text(relsPath(wbPath)));
  const out: SlicerPkg = { caches: [], parts: new Map(), mine: new Map(), others: new Set() };
  // bộ nhớ đệm PivotTable của P.Office: pivotCacheId (x14)
  const pvIds = new Set<number>();
  for (const r of wbRels) {
    if (!/\/pivotCacheDefinition$/.test(r.type)) continue;
    const x = await text(joinPath(wbPath, r.target)); if (!x?.includes(`refreshedBy="${pvMark}"`)) continue;
    const id = /pivotCacheDefinition\b[^>]*\spivotCacheId="(\d+)"/.exec(x)?.[1]; if (id) pvIds.add(+id);
  }
  const src = new Map<string, { c: SlCache; pv?: string; tbl?: number; col?: number; f: string }>();
  for (const r of wbRels) {
    if (r.type !== REL_SLICER_CACHE) continue;
    const path = joinPath(wbPath, r.target), x = await text(path); if (!x) continue;
    const d = parseXml(x).documentElement, name = at(d, 'name') ?? '', c: SlCache = { path, rid: r.id, name, mine: false, users: [] };
    const tab = kid(kid(d, 'data'), 'tabular'), tc = d.getElementsByTagNameNS(X15, 'tableSlicerCache')[0], pts = kids(kid(d, 'pivotTables'), 'pivotTable');
    out.caches.push(c);
    src.set(name.toLowerCase(), { c, f: at(d, 'sourceName') ?? '', ...(tc ? { tbl: atn(tc, 'tableId'), col: atn(tc, 'column') } : tab && pts.length === 1 && pvIds.has(atn(tab, 'pivotCacheId') ?? 0) ? { pv: at(pts[0], 'name') } : {}) });
  }
  const found: { sheet: string; el: Element; s: NonNullable<ReturnType<typeof src.get>> }[] = [], tables = new Map<string, Map<number, { name: string; cols: Map<number, string> }>>();
  for (const sp of sheets) {
    const rels = readRels(await text(relsPath(sp)));
    for (const r of rels) {
      if (r.type !== REL_SLICER) continue;
      const path = joinPath(sp, r.target), x = await text(path); if (!x) continue;
      out.parts.set(sp, [...(out.parts.get(sp) ?? []), { rid: r.id, path }]);
      for (const el of kids(parseXml(x).documentElement, 'slicer')) {
        const s = src.get((at(el, 'cache') ?? '').toLowerCase()), nm = at(el, 'name') ?? '';
        if (s) { s.c.users.push([sp, nm]); found.push({ sheet: sp, el, s }); } else out.others.add(nm);
      }
    }
    if (out.parts.has(sp)) for (const r of rels) if (/\/table$/.test(r.type)) {
      const x = await text(joinPath(sp, r.target)); if (!x) continue;
      const t = parseXml(x).documentElement, m = tables.get(sp) ?? new Map(); tables.set(sp, m);
      m.set(atn(t, 'id') ?? 0, { name: at(t, 'displayName') ?? at(t, 'name') ?? '', cols: new Map(kids(kid(t, 'tableColumns'), 'tableColumn').map((c) => [atn(c, 'id') ?? 0, at(c, 'name') ?? ''])) });
    }
  }
  const tblOf = (sp: string, s: { tbl?: number; col?: number }) => { const t = s.tbl === undefined ? undefined : tables.get(sp)?.get(s.tbl), f = t?.cols.get(s.col ?? 0); return t && f !== undefined ? { tbl: t.name, f } : null; };
  for (const s of src.values()) s.c.mine = s.c.users.length > 0 && (s.pv !== undefined || s.c.users.every(([sp]) => tblOf(sp, s)));
  found.forEach(({ sheet, el, s }, i) => {
    const name = at(el, 'name') ?? '';
    if (!s.c.mine) { out.others.add(name); return; }
    const style = at(el, 'style'), color = colorOfStyle(style), cols = atn(el, 'columnCount') ?? 1, rowH = atn(el, 'rowHeight');
    const m = out.mine.get(sheet) ?? new Map(); out.mine.set(sheet, m);
    m.set(name, { id: `x${i + 1}`, name, ...(s.pv !== undefined ? { pv: s.pv, f: s.f } : tblOf(sheet, s)!), cap: at(el, 'caption') ?? name, ...(cols > 1 ? { cols } : {}), ...(color ? { color } : {}), ...(style ? { style } : {}), ...(rowH ? { rowH } : {}), ...(at(el, 'showCaption') === '0' || at(el, 'showCaption') === 'false' ? { noCap: true } : {}) });
  });
  return out;
}

/** Gỡ khỏi gói các slicer P.Office sẽ ghi lại; trả mã quan hệ đã bỏ ở sổ và ở từng trang tính */
export async function dropMine(zip: JSZip, pkg: SlicerPkg, removeOverride: (p: string) => void) {
  const wb = new Set<string>(), sheets = new Map<string, Set<string>>();
  for (const c of pkg.caches) if (c.mine) { zip.remove(c.path); removeOverride(c.path); wb.add(c.rid); }
  for (const [sp, parts] of pkg.parts) for (const p of parts) {
    const d = parseXml(await zip.file(p.path)!.async('string')), mine = pkg.mine.get(sp);
    kids(d.documentElement, 'slicer').forEach((el) => { if (mine?.has(at(el, 'name') ?? '')) el.remove(); });
    if (kids(d.documentElement, 'slicer').length) zip.file(p.path, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ser(d.documentElement));
    else { zip.remove(p.path); removeOverride(p.path); sheets.set(sp, (sheets.get(sp) ?? new Set()).add(p.rid)); }
  }
  return { wb, sheets };
}

/** Một bộ nhớ đệm slicer sẽ ghi: mọi slicer cùng nguồn, cùng trường dùng chung */
export interface SlOut { cache: string; q: Slicer; name: string }
/** Đặt tên (không trùng trong sổ, không phân biệt hoa thường) cho slicer và bộ nhớ đệm của từng trang tính */
export function planSlicers(sheets: { slicers?: Slicer[] }[], ok: (q: Slicer, si: number) => boolean, usedNames: Iterable<string>, usedSlicers: Iterable<string>): SlOut[][] {
  const low = (s: Iterable<string>) => new Set([...s].map((x) => x.toLowerCase()));
  const names = low(usedNames), sl = low(usedSlicers), caches = new Map<string, string>();
  const uniq = (set: Set<string>, base: string, sep: string) => { let n = base, k = 1; while (set.has(n.toLowerCase())) n = `${base}${sep}${k++}`; set.add(n.toLowerCase()); return n; };
  return sheets.map((s, si) => (s.slicers ?? []).filter((q) => ok(q, si)).map((q) => {
    const key = `${q.pv ? 'p' : 't' + si}\u0001${q.pv ?? q.tbl}\u0001${q.f}`;
    let cache = caches.get(key); if (!cache) { cache = uniq(names, 'Slicer_' + q.f.replace(/[^\p{L}\p{N}.]/gu, '_'), ''); caches.set(key, cache); }
    return { cache, q, name: uniq(sl, q.name || q.cap || q.f, ' ') };
  }));
}

/** GUID cố định theo tên: lưu nhiều lần ra cùng một tệp */
const uid = (s: string) => {
  let out = ''; for (let k = 0; k < 4; k++) { let h = 2166136261 ^ (k * 0x9e3779b1); for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 16777619); h ^= h >>> 15; h = Math.imul(h, 0x85ebca6b); h ^= h >>> 13; out += (h >>> 0).toString(16).padStart(8, '0'); }
  return `{${out.slice(0, 8)}-${out.slice(8, 12)}-4${out.slice(13, 16)}-A${out.slice(17, 20)}-${out.slice(20)}}`.toUpperCase();
};
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS = `xmlns="${X14}" xmlns:mc="${MC}" mc:Ignorable="x xr10" xmlns:x="${XM}" xmlns:xr10="${XR10}"`;
export const slicersXml = (list: SlOut[]) => `${HEAD}<slicers ${NS}>${list.map(({ q, name, cache }) => { const st = styleOf(q); return `<slicer name="${esc(name)}" xr10:uid="${uid('s' + name)}" cache="${esc(cache)}" caption="${esc(q.cap ?? q.f)}"${(q.cols ?? 1) > 1 ? ` columnCount="${q.cols}"` : ''}${q.noCap ? ' showCaption="0"' : ''}${st ? ` style="${esc(st)}"` : ''} rowHeight="${q.rowH ?? 241300}"/>`; }).join('')}</slicers>`;
/** items: chỉ số mục trong trường của bộ nhớ đệm PivotTable, s = đang chọn, nd = không có dữ liệu do bộ lọc khác */
export const pvCacheXml = (name: string, f: string, tabId: number, pivot: string, pivotCacheId: number, items: { x: number; s: boolean; nd: boolean }[]) =>
  `${HEAD}<slicerCacheDefinition ${NS} name="${esc(name)}" xr10:uid="${uid('c' + name)}" sourceName="${esc(f)}"><pivotTables><pivotTable tabId="${tabId}" name="${esc(pivot)}"/></pivotTables><data><tabular pivotCacheId="${pivotCacheId}"><items count="${items.length}">${items.map((i) => `<i x="${i.x}"${i.s ? ' s="1"' : ''}${i.nd ? ' nd="1"' : ''}/>`).join('')}</items></tabular></data></slicerCacheDefinition>`;
export const tblCacheXml = (name: string, f: string, tableId: number, column: number) =>
  `${HEAD}<slicerCacheDefinition ${NS} name="${esc(name)}" xr10:uid="${uid('c' + name)}" sourceName="${esc(f)}"><extLst><x:ext uri="${EXT_TBL}" xmlns:x15="${X15}"><x15:tableSlicerCache tableId="${tableId}" column="${column}"/></x:ext></extLst></slicerCacheDefinition>`;
/** phần mở rộng của pivotCacheDefinition: mã để slicer trỏ tới */
export const pvCacheExt = (id: number) => `<extLst><ext uri="${EXT_PV_CACHE}" xmlns:x14="${X14}"><x14:pivotCacheDefinition pivotCacheId="${id}"/></ext></extLst>`;

/** Đặt lại một phần mở rộng (uri) trong extLst, giữ các phần khác và đúng thứ tự của Excel; body rỗng = bỏ */
function setExt(extLst: string | undefined, uri: string, body: string, order: string[]): string | undefined {
  const list = extLst ? kids(parseXml(extLst).documentElement, 'ext').map((e) => ({ u: U(at(e, 'uri') ?? ''), x: ser(e) })).filter((e) => e.u !== U(uri)) : [];
  if (body) {
    const rank = (u: string) => { const i = order.findIndex((o) => U(o) === u); return i < 0 ? order.length : i; };
    const k = list.findIndex((e) => rank(e.u) > rank(U(uri))); list.splice(k < 0 ? list.length : k, 0, { u: U(uri), x: body });
  }
  return list.length ? `<extLst>${list.map((e) => e.x).join('')}</extLst>` : undefined;
}
const ridsIn = (extLst: string | undefined, uri: string, tag: string) => (extLst ? kids(parseXml(extLst).documentElement, 'ext').filter((e) => U(at(e, 'uri') ?? '') === U(uri)).flatMap((e) => Array.from(e.getElementsByTagNameNS(X14, tag))).map((e) => e.getAttributeNS(R_NS, 'id') ?? '') : []);
const refs = (rids: string[], tag: string) => rids.map((r) => `<x14:${tag} r:id="${r}"/>`).join('');
/** Khai báo slicer ở trang tính (pv: phần slicer của PivotTable, tbl: của bảng) hoặc bộ nhớ đệm ở sổ; bỏ các mã đã gỡ */
export function slicerExt(where: 'sheet' | 'book', extLst: string | undefined, dropped: Set<string>, pv: string[], tbl: string[]): string | undefined {
  const [uris, order, list, item] = where === 'sheet' ? [[WS_EXT[3], WS_EXT[7]], WS_EXT, 'slicerList', 'slicer'] as const : [[WB_EXT[1], WB_EXT[2]], WB_EXT, 'slicerCaches', 'slicerCache'] as const;
  let x = extLst;
  uris.forEach((uri, i) => {
    const old = ridsIn(x, uri, item), rids = [...old.filter((r) => !dropped.has(r)), ...(i ? tbl : pv)];
    if (!old.length && !rids.length) return;
    // slicer của bảng ở sổ khai bằng x15:slicerCaches, còn lại dùng x14
    const tag = i && where === 'book' ? 'x15:slicerCaches' : `x14:${list}`;
    x = setExt(x, uri, rids.length ? `<ext uri="${uri}" ${i ? `xmlns:x15="${X15}"` : `xmlns:x14="${X14}"`}><${tag}${i ? ` xmlns:x14="${X14}"` : ''} xmlns:r="${R_NS}">${refs(rids, item)}</${tag}></ext>` : '', order);
  });
  return x;
}

/** Khung slicer trong phần vẽ; ứng dụng không hiểu slicer hiện khung chữ thay thế */
export const slicerFrame = (id: number, { q, name }: SlOut, hidden?: boolean) => {
  const req = q.pv ? 'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"' : 'xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15"';
  const nv = `<xdr:cNvPr id="${id}" name="${esc(name)}"${hidden ? ' hidden="1"' : ''}/>`;
  return `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice ${req}><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${nv}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${SLE}"><sle:slicer xmlns:sle="${SLE}" name="${esc(name)}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>`
    + `<mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr>${nv.replace(/ name="[^"]*"/, ' name=""')}<xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(q.w * 9525)}" cy="${Math.round(q.h * 9525)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="vi-VN" sz="1100"/><a:t>${esc(`Slicer “${q.cap ?? q.f}”. Phiên bản ứng dụng này không hiện được slicer.`)}</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>`;
};
/** Bỏ khỏi bộ nhớ đệm slicer giữ nguyên các PivotTable nằm ở trang tính đã xóa (tabId không còn): Excel báo hỏng tệp nếu còn trỏ tới */
export const dropTabs = (xml: string, alive: (tabId: number) => boolean) => xml.replace(/<((?:\w+:)?)pivotTable\b[^>]*\btabId="(\d+)"[^>]*?(?:\/>|><\/\1pivotTable>)/g, (m, _p, id: string) => (alive(+id) ? m : '')).replace(/<((?:\w+:)?)pivotTables\b[^>]*>\s*<\/\1pivotTables>/, '');
