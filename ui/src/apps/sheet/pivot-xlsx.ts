/* PivotTable ↔ XLSX: ghi phần pivotTable + pivotCacheDefinition + pivotCacheRecords đúng chuẩn OOXML để Excel mở được báo cáo
   (refreshOnLoad="1": Excel dựng lại từ nguồn khi mở). Mô hình đầy đủ của P.Office lưu kèm ở poffice.json để mở lại
   trong P.Office giữ nguyên. Bộ nhớ đệm do P.Office ghi được đánh dấu refreshedBy="P.Office" – lần lưu sau thay bằng bản mới;
   PivotTable do Excel tạo (không có dấu này) giữ nguyên XML gốc. */
import { fieldItems, itemId, renderPivot, valName, type Pivot, type PvCache } from './pivot';
import { groupItems, groupOf, plainCache } from './pivot-group';
import { pvCacheExt } from './slicer-xlsx';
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
/** số sê-ri ngày → ngày giờ ISO (giá trị kiểu ngày của bộ nhớ đệm) */
const iso = (n: number) => new Date(Math.round((n - 25569) * 86400) * 1000).toISOString().slice(0, 19);
const itemXml = (v: string | number) => (v === '' ? '<m/>' : isNum(v) ? `<n v="${v}"/>` : `<s v="${esc(String(v))}"/>`);

const SHOW: Record<string, string> = { pctGrand: 'percentOfTotal', pctCol: 'percentOfCol', pctRow: 'percentOfRow' };

export type PivotXml = { table: string; cache: string; records: string; /** mục của từng trường có slicer, theo thứ tự mục của bộ nhớ đệm */ slicers: Map<string, { x: number; s: boolean; nd: boolean }[]> };

/** Sinh ba phần XML cho một PivotTable. `cacheId` duy nhất trong sổ; rId của records trong rels của cache luôn là rId1.
    sl: các trường có slicer và mã bộ nhớ đệm mà slicer trỏ tới */
export function pivotXml(p: Pivot, cacheId: number, sl?: { fields: string[]; id: number }): PivotXml {
  const c: PvCache = p.cache;
  const fi = (f: string) => c.fields.indexOf(f);
  const rf = p.rows.filter((x) => fi(x.f) >= 0), cf = p.cols.filter((x) => fi(x.f) >= 0), vf = p.vals.filter((x) => fi(x.f) >= 0), pf = p.filters.filter((x) => fi(x.f) >= 0);
  const axisOf = new Map<number, string>();
  rf.forEach((x) => axisOf.set(fi(x.f), 'axisRow')); cf.forEach((x) => axisOf.set(fi(x.f), 'axisCol')); pf.forEach((x) => axisOf.set(fi(x.f), 'axisPage'));
  const sortOf = new Map<number, 'asc' | 'desc' | undefined>();
  [...rf, ...cf, ...pf].forEach((x) => sortOf.set(fi(x.f), x.sort));
  const dataF = new Set(vf.map((x) => fi(x.f)));
  const hideOf = (j: number) => new Set(p.hide?.[c.fields[j]] ?? []);
  // trường có danh sách mục: trường nằm ở hàng/cột/bộ lọc, có slicer hoặc đang bị lọc
  const listed = c.fields.map((f, j) => axisOf.has(j) || hideOf(j).size > 0 || !!sl?.fields.includes(f));
  // trường nhóm luôn có danh sách mục = các khoảng của nhóm; bản ghi trỏ vào giá trị gốc (sharedItems) của trường gốc
  const grp = c.fields.map((f) => groupOf(c, f)), plain = plainCache(c), nBase = plain.fields.length;
  grp.forEach((g, j) => { if (g) listed[j] = true; });
  const items: (string | number)[][] = c.fields.map((f, j) => (grp[j] ? groupItems(c, f).map((x) => x.key) : listed[j] ? fieldItems(c, f) : []));
  const live = c.fields.map((f, j) => (grp[j] && hideOf(j).size ? new Set(fieldItems(c, f).map(itemId)) : null));
  const idx = items.map((list) => new Map(list.map((v, i) => [itemId(v), i])));
  // --- pivotCacheDefinition
  const src = splitSrc(p.src);
  const ws = src.name ? `<worksheetSource name="${esc(src.name)}"/>` : `<worksheetSource ref="${esc(src.ref ?? 'A1')}"${src.sheet ? ` sheet="${esc(src.sheet)}"` : ''}/>`;
  const baseItems = c.fields.map((f, j) => (grp[j] && j < nBase ? fieldItems(plain, f) : null));
  const baseIdx = baseItems.map((l) => l && new Map(l.map((v, i) => [itemId(v), i])));
  const cacheFields = c.fields.map((f, j) => {
    const g = grp[j];
    if (g) {
      const isDate = !!g.u, bi = baseItems[j], gi = groupItems(c, f);
      const range = isDate ? `<rangePr${g.g.autoStart ? '' : ' autoStart="0"'}${g.g.autoEnd ? '' : ' autoEnd="0"'} groupBy="${g.u}" startDate="${iso(g.g.start)}" endDate="${iso(g.g.end)}"${g.u === 'days' && (g.g.days ?? 1) > 1 ? ` groupInterval="${g.g.days}"` : ''}/>`
        : `<rangePr${g.g.autoStart ? '' : ' autoStart="0"'}${g.g.autoEnd ? '' : ' autoEnd="0"'} startNum="${g.g.start}" endNum="${g.g.end}" groupInterval="${g.g.by ?? 1}"/>`;
      const items0 = `${range}<groupItems count="${gi.length}">${gi.map((x) => `<s v="${esc(x.label)}"/>`).join('')}</groupItems>`, base = c.fields.indexOf(g.g.f);
      if (!bi) return `<cacheField name="${esc(f)}" numFmtId="0" databaseField="0"><fieldGroup base="${base}">${items0}</fieldGroup></cacheField>`;
      const last = Math.max(...Object.values(g.g.names ?? {}).map((n) => fi(n!)), -1), ns = bi.filter(isNum), blank = bi.includes('');
      const attrs = isDate ? `${blank ? '' : ' containsSemiMixedTypes="0"'} containsNonDate="0" containsDate="1" containsString="0"${blank ? ' containsBlank="1"' : ''} minDate="${iso(minOf(ns))}" maxDate="${iso(maxOf(ns))}"` : sharedAttrs(bi);
      return `<cacheField name="${esc(f)}" numFmtId="${isDate ? 14 : 0}"><sharedItems${attrs} count="${bi.length}">${bi.map((v) => (isDate && isNum(v) ? `<d v="${iso(v)}"/>` : itemXml(v))).join('')}</sharedItems><fieldGroup${last >= 0 ? ` par="${last}"` : ''} base="${base}">${items0}</fieldGroup></cacheField>`;
    }
    const col = c.recs.map((r) => r[j] ?? '');
    const shared = listed[j] ? `<sharedItems${sharedAttrs(col)} count="${items[j].length}">${items[j].map(itemXml).join('')}</sharedItems>` : `<sharedItems${sharedAttrs(col)}/>`;
    return `<cacheField name="${esc(f)}" numFmtId="0">${shared}</cacheField>`;
  });
  const days = (Date.now() / 86400000 + 25569).toFixed(6);
  const cache = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition xmlns="${NS}" xmlns:r="${R_NS}" r:id="rId1" refreshOnLoad="1" refreshedBy="${PV_MARK}" refreshedDate="${days}" createdVersion="8" refreshedVersion="8" minRefreshableVersion="3" recordCount="${c.recs.length}"><cacheSource type="worksheet">${ws}</cacheSource><cacheFields count="${c.fields.length}">${cacheFields.join('')}</cacheFields>${sl?.fields.length ? pvCacheExt(sl.id) : ''}</pivotCacheDefinition>`;
  const records = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheRecords xmlns="${NS}" xmlns:r="${R_NS}" count="${c.recs.length}">${c.recs.map((r, i) => `<r>${plain.fields.map((_, j) => { const bx = baseIdx[j]; if (bx) return `<x v="${bx.get(itemId(plain.recs[i][j] ?? '')) ?? 0}"/>`; const v = r[j] ?? ''; return listed[j] ? `<x v="${idx[j].get(itemId(v)) ?? 0}"/>` : itemXml(v); }).join('')}</r>`).join('')}</pivotCacheRecords>`;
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
    const j = fi(x.f), hid = hideOf(j), vis = items[j].filter((v) => !hid.has(itemId(v)) && (!live[j] || live[j]!.has(itemId(v))));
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
  // --- slicer: mục đang chọn, mục không còn dữ liệu do bộ lọc ở trường khác
  const slicers: PivotXml['slicers'] = new Map();
  for (const f of sl?.fields ?? []) {
    const j = fi(f); if (j < 0) continue;
    const others = c.fields.map((_, q) => [q, hideOf(q)] as const).filter(([q, h]) => q !== j && h.size);
    const has = new Set(c.recs.filter((r) => others.every(([q, h]) => !h.has(itemId(r[q] ?? '')))).map((r) => itemId(r[j] ?? ''))), hid = hideOf(j);
    slicers.set(f, items[j].map((v, x) => ({ x, s: !hid.has(itemId(v)), nd: !has.has(itemId(v)) })).sort((a, b) => +a.nd - +b.nd));
  }
  return { table, cache, records, slicers };
}
