/* PivotTable ↔ XLSX: ghi phần pivotTable + pivotCacheDefinition + pivotCacheRecords đúng chuẩn OOXML để Excel mở được báo cáo
   (refreshOnLoad="1": Excel dựng lại từ nguồn khi mở). Mô hình đầy đủ của P.Office (kể cả slicer) lưu kèm ở poffice.json để mở lại
   trong P.Office giữ nguyên. Bộ nhớ đệm do P.Office ghi được đánh dấu refreshedBy="P.Office" – lần lưu sau thay bằng bản mới;
   PivotTable do Excel tạo (không có dấu này) giữ nguyên XML gốc. */
import { fieldItems, itemId, renderPivot, valName, type Pivot, type PvCache } from './pivot';
import { colName, maxOf, minOf } from '../formula';

export const PV_MARK = 'P.Office';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** 'Trang 1'!$A$1:$D$7 → { sheet, ref }; tên bảng → { name } */
export function splitSrc(src: string): { sheet?: string; ref?: string; name?: string } {
  const m = /^\s*(?:'((?:[^']|'')+)'|([^!']+))!(.+)$/.exec(src);
  if (m) return { sheet: (m[1] ?? m[2]).replace(/''/g, "'"), ref: m[3].replace(/\$/g, '').trim() };
  const t = src.trim();
  return /^[A-Za-z]{1,3}\d+(:[A-Za-z]{1,3}\d+)?$/.test(t.replace(/\$/g, '')) ? { ref: t.replace(/\$/g, '') } : { name: t };
}

const isNum = (v: string | number): v is number => typeof v === 'number';
/** các thuộc tính contains* của sharedItems theo kiểu giá trị trong trường */
function sharedAttrs(vals: (string | number)[]): string {
  const nums = vals.filter(isNum), strs = vals.filter((v) => !isNum(v) && v !== ''), blank = vals.some((v) => v === '');
  const a: string[] = [];
  if (!strs.length && nums.length) { if (!blank) a.push('containsSemiMixedTypes="0"'); a.push('containsString="0"'); }
  if (strs.length && nums.length) a.push('containsMixedTypes="1"');
  if (blank) a.push('containsBlank="1"');
  if (nums.length) {
    a.push('containsNumber="1"');
    if (nums.every((n) => Number.isInteger(n))) a.push('containsInteger="1"');
    a.push(`minValue="${minOf(nums)}"`, `maxValue="${maxOf(nums)}"`);
  }
  return a.length ? ' ' + a.join(' ') : '';
}
const itemXml = (v: string | number) => (v === '' ? '<m/>' : isNum(v) ? `<n v="${v}"/>` : `<s v="${esc(String(v))}"/>`);

const SHOW: Record<string, string> = { pctGrand: 'percentOfTotal', pctCol: 'percentOfCol', pctRow: 'percentOfRow' };

export type PivotXml = { table: string; cache: string; records: string };

/** Sinh ba phần XML cho một PivotTable. `cacheId` duy nhất trong sổ; rId của records trong rels của cache luôn là rId1. */
export function pivotXml(p: Pivot, cacheId: number): PivotXml {
  const c: PvCache = p.cache;
  const fi = (f: string) => c.fields.indexOf(f);
  const rf = p.rows.filter((x) => fi(x.f) >= 0), cf = p.cols.filter((x) => fi(x.f) >= 0), vf = p.vals.filter((x) => fi(x.f) >= 0), pf = p.filters.filter((x) => fi(x.f) >= 0);
  const axisOf = new Map<number, string>();
  rf.forEach((x) => axisOf.set(fi(x.f), 'axisRow')); cf.forEach((x) => axisOf.set(fi(x.f), 'axisCol')); pf.forEach((x) => axisOf.set(fi(x.f), 'axisPage'));
  const sortOf = new Map<number, 'asc' | 'desc' | undefined>();
  [...rf, ...cf, ...pf].forEach((x) => sortOf.set(fi(x.f), x.sort));
  const dataF = new Set(vf.map((x) => fi(x.f)));
  const hideOf = (j: number) => new Set(p.hide?.[c.fields[j]] ?? []);
  // trường có danh sách mục: trường nằm ở hàng/cột/bộ lọc hoặc đang bị lọc (slicer)
  const listed = c.fields.map((_, j) => axisOf.has(j) || hideOf(j).size > 0);
  const items = c.fields.map((f, j) => (listed[j] ? fieldItems(c, f) : []));
  const idx = items.map((list) => new Map(list.map((v, i) => [itemId(v), i])));
  // --- pivotCacheDefinition
  const src = splitSrc(p.src);
  const ws = src.name ? `<worksheetSource name="${esc(src.name)}"/>` : `<worksheetSource ref="${esc(src.ref ?? 'A1')}"${src.sheet ? ` sheet="${esc(src.sheet)}"` : ''}/>`;
  const cacheFields = c.fields.map((f, j) => {
    const col = c.recs.map((r) => r[j] ?? '');
    const shared = listed[j] ? `<sharedItems${sharedAttrs(col)} count="${items[j].length}">${items[j].map(itemXml).join('')}</sharedItems>` : `<sharedItems${sharedAttrs(col)}/>`;
    return `<cacheField name="${esc(f)}" numFmtId="0">${shared}</cacheField>`;
  });
  const days = (Date.now() / 86400000 + 25569).toFixed(6);
  const cache = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition xmlns="${NS}" xmlns:r="${R_NS}" r:id="rId1" refreshOnLoad="1" refreshedBy="${PV_MARK}" refreshedDate="${days}" createdVersion="8" refreshedVersion="8" minRefreshableVersion="3" recordCount="${c.recs.length}"><cacheSource type="worksheet">${ws}</cacheSource><cacheFields count="${c.fields.length}">${cacheFields.join('')}</cacheFields></pivotCacheDefinition>`;
  const records = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheRecords xmlns="${NS}" xmlns:r="${R_NS}" count="${c.recs.length}">${c.recs.map((r) => `<r>${c.fields.map((_, j) => { const v = r[j] ?? ''; return listed[j] ? `<x v="${idx[j].get(itemId(v)) ?? 0}"/>` : itemXml(v); }).join('')}</r>`).join('')}</pivotCacheRecords>`;
  // --- vị trí báo cáo (không gồm vùng bộ lọc phía trên)
  const layout = p.layout ?? 'compact';
  const rd = renderPivot(p);
  const nR = rf.length, nC = cf.length, nV = vf.length, multiV = nV > 1;
  const labelCols = nR ? (layout === 'compact' ? 1 : nR) : nC ? 1 : 0;
  const hRows = nC ? 1 + nC + (multiV ? 1 : 0) : 1;
  const top = rd.top, out = rd.out;
  const ref = `${colName(p.c)}${top + 1}:${colName(Math.max(p.c, out.c1))}${Math.max(top, out.r1) + 1}`;
  const loc = `<location ref="${ref}" firstHeaderRow="${nC || !multiV ? 1 : 0}" firstDataRow="${hRows}" firstDataCol="${labelCols}"${pf.length ? ` rowPageCount="${pf.length}" colPageCount="1"` : ''}/>`;
  // --- pivotFields
  const sub = p.subtotals ?? (layout === 'tabular' ? 'bottom' : 'top');
  const fieldsXml = c.fields.map((_, j) => {
    const a: string[] = [];
    const ax = axisOf.get(j);
    if (ax) a.push(`axis="${ax}"`);
    if (dataF.has(j)) a.push('dataField="1"');
    if (layout !== 'compact') a.push('compact="0"');
    if (layout === 'tabular') a.push('outline="0"');
    a.push('showAll="0"');
    const hid = hideOf(j);
    if (ax === 'axisPage' && hid.size && items[j].length - hid.size > 1) a.push('multipleItemSelectionAllowed="1"');
    const so = sortOf.get(j);
    if (so === 'desc') a.push('sortType="descending"'); else if (ax && ax !== 'axisPage') a.push('sortType="ascending"');
    if (sub === 'none') a.push('defaultSubtotal="0"'); else if (sub === 'bottom' && layout !== 'tabular') a.push('subtotalTop="0"');
    if (!listed[j]) return `<pivotField ${a.join(' ')}/>`;
    const its = items[j].map((v, i) => `<item x="${i}"${hid.has(itemId(v)) ? ' h="1"' : ''}/>`);
    if (sub !== 'none') its.push('<item t="default"/>');
    return `<pivotField ${a.join(' ')}><items count="${its.length}">${its.join('')}</items></pivotField>`;
  });
  const rowFields = nR ? `<rowFields count="${nR}">${rf.map((x) => `<field x="${fi(x.f)}"/>`).join('')}</rowFields>` : '';
  const colIdx = [...cf.map((x) => fi(x.f)), ...(multiV ? [-2] : [])];
  const colFields = colIdx.length ? `<colFields count="${colIdx.length}">${colIdx.map((x) => `<field x="${x}"/>`).join('')}</colFields>` : '';
  const pageFields = pf.length ? `<pageFields count="${pf.length}">${pf.map((x) => {
    const j = fi(x.f), hid = hideOf(j), vis = items[j].filter((v) => !hid.has(itemId(v)));
    return `<pageField fld="${j}"${vis.length === 1 && hid.size ? ` item="${idx[j].get(itemId(vis[0]))}"` : ''} hier="-1"/>`;
  }).join('')}</pageFields>` : '';
  const dataFields = nV ? `<dataFields count="${nV}">${vf.map((v) => `<dataField name="${esc(valName(v))}" fld="${fi(v.f)}"${v.fn !== 'sum' ? ` subtotal="${v.fn}"` : ''}${v.show && SHOW[v.show] ? ` showDataAs="${SHOW[v.show]}"` : ''} baseField="0" baseItem="0"/>`).join('')}</dataFields>` : '';
  const style = `<pivotTableStyleInfo name="${esc(p.style ?? 'PivotStyleLight16')}" showRowHeaders="1" showColHeaders="1" showRowStripes="${p.bandRows ? 1 : 0}" showColStripes="${p.bandCols ? 1 : 0}" showLastColumn="1"/>`;
  const attrs = [
    `name="${esc(p.name)}"`, `cacheId="${cacheId}"`, 'applyNumberFormats="0"', 'applyBorderFormats="0"', 'applyFontFormats="0"', 'applyPatternFormats="0"', 'applyAlignmentFormats="0"', 'applyWidthHeightFormats="1"',
    'dataCaption="Giá trị"', 'grandTotalCaption="Tổng Cuối"', 'rowHeaderCaption="Nhãn Hàng"', 'colHeaderCaption="Nhãn Cột"',
    'updatedVersion="8"', 'minRefreshableVersion="3"', 'useAutoFormatting="1"', 'itemPrintTitles="1"', 'createdVersion="8"', 'indent="0"',
    ...(layout === 'compact' ? ['outline="1"', 'outlineData="1"'] : layout === 'outline' ? ['compact="0"', 'compactData="0"', 'outline="1"', 'outlineData="1"'] : ['compact="0"', 'compactData="0"', 'gridDropZones="0"']),
    ...(p.grandCol === false ? ['rowGrandTotals="0"'] : []), ...(p.grandRow === false ? ['colGrandTotals="0"'] : []),
    ...(p.headers === false ? ['showHeaders="0"'] : []), 'multipleFieldFilters="0"',
  ];
  const table = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition xmlns="${NS}" ${attrs.join(' ')}>${loc}<pivotFields count="${c.fields.length}">${fieldsXml.join('')}</pivotFields>${rowFields}${colFields}${pageFields}${dataFields}${style}</pivotTableDefinition>`;
  return { table, cache, records };
}
