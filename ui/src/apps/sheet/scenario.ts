/* Kịch bản (Trình quản lý kịch bản, 31/12/2026): đọc, ghi <scenarios> của trang tính; trang Tóm tắt kịch bản */
import { addr, parseAddr } from '../formula';
import { parseSqref } from './cf';
import type { Scenario, SheetData, Style } from './model';
import { defaultSetup } from './model';

export const MAX_CELLS = 32;
/** "$B$3:$B$5,$D$2" → các ô (null = sai) */
export function cellsOf(ref: string): string[] | null {
  const xs = parseSqref(ref.trim().replace(/^=/, '').replace(/;/g, ',')); if (!xs?.length) return null;
  const o: string[] = [];
  for (const x of xs) for (let r = x.r0; r <= x.r1; r++) for (let c = x.c0; c <= x.c1; c++) { const a = addr(r, c); if (!o.includes(a)) o.push(a); if (o.length > 200) return o; }
  return o;
}
const abs = (a: string) => a.replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2');
/** các ô → tham chiếu ngắn nhất: gộp đoạn liền nhau trong cùng cột hoặc cùng hàng */
export function refOf(cells: string[]): string {
  const ps = cells.map((a) => parseAddr(a)!), out: string[] = [];
  for (let i = 0; i < ps.length;) {
    let j = i; while (ps[j + 1] && ps[j + 1][1] === ps[i][1] && ps[j + 1][0] === ps[j][0] + 1) j++;
    if (j === i) while (ps[j + 1] && ps[j + 1][0] === ps[i][0] && ps[j + 1][1] === ps[j][1] + 1) j++;
    out.push(i === j ? abs(cells[i]) : `${abs(cells[i])}:${abs(cells[j])}`); i = j + 1;
  }
  return out.join(',');
}
export const freeName = (list: Scenario[], n: string) => { if (!list.some((s) => s.name.toLowerCase() === n.toLowerCase())) return n; let i = 2; while (list.some((s) => s.name.toLowerCase() === `${n} (${i})`.toLowerCase())) i++; return `${n} (${i})`; };

const X = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export function scenXml(sd: SheetData): string {
  const l = sd.scen; if (!l?.length) return '';
  const at = sd.scenAt?.shown ?? 0, ref = sd.scenAt?.ref;
  return `<scenarios current="${Math.min(at, l.length - 1)}" show="${Math.min(at, l.length - 1)}"${ref ? ` sqref="${X(ref.replace(/\$/g, '').replace(/,/g, ' '))}"` : ''}>${l.map((s) => `<scenario name="${X(s.name)}"${s.locked === false ? '' : ' locked="1"'}${s.hidden ? ' hidden="1"' : ''} count="${s.cells.length}"${s.user ? ` user="${X(s.user)}"` : ''}${s.note ? ` comment="${X(s.note)}"` : ''}>${s.cells.map((c) => `<inputCells r="${c.a}" val="${X(c.v)}"/>`).join('')}</scenario>`).join('')}</scenarios>`;
}
export function readScen(el: Element | null): Pick<SheetData, 'scen' | 'scenAt'> {
  if (!el) return {};
  const g = (e: Element, k: string) => e.getAttribute(k) ?? undefined, sub = (e: Element, n: string) => Array.from(e.children).filter((x) => x.localName === n), on = (v?: string) => v === '1' || v === 'true';
  const scen = sub(el, 'scenario').map((s): Scenario => ({ name: g(s, 'name') ?? '', cells: sub(s, 'inputCells').filter((c) => !on(g(c, 'deleted'))).map((c) => ({ a: (g(c, 'r') ?? '').replace(/\$/g, ''), v: g(c, 'val') ?? '' })), ...(g(s, 'comment') ? { note: g(s, 'comment') } : {}), ...(g(s, 'user') ? { user: g(s, 'user') } : {}), locked: on(g(s, 'locked')), ...(on(g(s, 'hidden')) ? { hidden: true } : {}) })).filter((s) => s.name && s.cells.length);
  if (!scen.length) return {};
  const ref = g(el, 'sqref'), show = g(el, 'show');
  return { scen, scenAt: { ...(show ? { shown: +show || 0 } : {}), ...(ref ? { ref: refOf(cellsOf(ref.replace(/\s+/g, ',')) ?? []) } : {}) } };
}
export type SumRow = { label: string; now: string; vals: string[]; s?: Style; changed?: boolean[] };
/** trang Tóm tắt kịch bản: giá trị hiện tại và từng kịch bản, phần Ô thay đổi và phần Ô kết quả */
export function summarySheet(name: string, t: { title: string; now: string; change: string; result: string; note: string }, heads: string[], change: SumRow[], result: SumRow[]): SheetData {
  const cells: SheetData['cells'] = {}, n = heads.length, c1 = 2 + n, put = (r: number, c: number, v: string, s?: Style) => { cells[addr(r, c)] = { v, ...(s ? { s } : {}) }; };
  const H: Style = { b: true, fill: '#217346', color: '#FFFFFF' }, S: Style = { b: true, fill: '#E2EFDA' }; let r = 1;
  put(r, 1, t.title, { ...H, size: 12 }); put(r, 2, t.now, { ...H, align: 'right' }); heads.forEach((h, k) => put(r, 3 + k, h, { ...H, align: 'right' }));
  const block = (title: string, rows: SumRow[]) => {
    if (!rows.length) return; r++; for (let c = 1; c <= c1; c++) put(r, c, c === 1 ? title : '', S);
    for (const x of rows) { r++; put(r, 1, x.label, { indent: 1, align: 'left' }); put(r, 2, x.now, { ...x.s, align: 'right' }); x.vals.forEach((v, k) => put(r, 3 + k, v, { ...x.s, align: 'right', ...(x.changed?.[k] ? { fill: '#EDEDED' } : {}) })); }
  };
  block(t.change, change); block(t.result, result);
  for (let c = 1; c <= c1; c++) { const a = addr(r, c); cells[a].s = { ...cells[a].s, bb: 'thin', bbC: '#217346' }; }
  put(r + 1, 1, t.note, { i: true });
  const colW: Record<number, number> = { 0: 24, 1: Math.min(320, Math.max(150, ...[...change, ...result].map((x) => 26 + x.label.length * 7))), 2: 130 }; heads.forEach((h, k) => { colW[3 + k] = Math.min(260, Math.max(100, 20 + h.length * 8)); });
  return { name, cells, setup: defaultSetup(), colW };
}
