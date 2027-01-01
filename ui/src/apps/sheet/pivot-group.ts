/* Nhóm trường của PivotTable (Phân tích PivotTable › Nhóm trường):
   - trường ngày: nhóm theo Giây, Phút, Giờ, Ngày (mỗi N ngày), Tháng, Quý, Năm, chọn được nhiều mức cùng lúc;
   - trường số: nhóm theo khoảng đều nhau.
   Trường gốc giữ tên cũ và mang mức nhỏ nhất, mỗi mức lớn hơn thành một trường mới ("Năm (Ngày bán)") ở cuối danh sách trường.
   Giá trị gốc giữ trong cache.raw nên bỏ nhóm, đổi cách nhóm không mất gì. Khóa của mục nhóm là số để sắp xếp đúng thứ tự thời gian. */
import type { Pivot, PvCache, PvField } from './pivot';

export type PvUnit = 'seconds' | 'minutes' | 'hours' | 'days' | 'months' | 'quarters' | 'years';
export const PV_UNITS: [PvUnit, string][] = [['seconds', 'Giây'], ['minutes', 'Phút'], ['hours', 'Giờ'], ['days', 'Ngày'], ['months', 'Tháng'], ['quarters', 'Quý'], ['years', 'Năm']];
export const unitLabel = (u: PvUnit) => PV_UNITS.find((x) => x[0] === u)![1];
/** Một nhóm: units (từ nhỏ đến lớn) cho trường ngày, by cho trường số; start/end là số sê-ri ngày hoặc số; auto*: tính lại khi Làm mới */
export type PvGroup = { f: string; units?: PvUnit[]; days?: number; by?: number; start: number; end: number; autoStart?: boolean; autoEnd?: boolean; /** tên trường của từng mức, trừ mức nhỏ nhất (trường gốc) */ names?: Partial<Record<PvUnit, string>> };
/** Trường đang mang mức nhóm nào: u của trường ngày, không có u là nhóm số */
export type GroupOf = { g: PvGroup; u?: PvUnit };

export const LOW = -1e12, HIGH = 1e12;
const DAY = 86400000;
const dateOf = (serial: number) => new Date(Math.round((serial - 25569) * DAY));
export const serialOf = (y: number, m: number, d: number) => Date.UTC(y, m - 1, d) / DAY + 25569;
const p2 = (n: number) => String(n).padStart(2, '0');
export const dmy = (serial: number) => { const d = dateOf(serial); return `${p2(d.getUTCDate())}/${p2(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`; };
/** ngày/tháng/năm người dùng gõ → số sê-ri; sai thì null */
export function parseDmy(s: string): number | null {
  const m = /^\s*(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})\s*$/.exec(s); if (!m) return null;
  const v = serialOf(+m[3], +m[2], +m[1]); return dmy(v) === `${p2(+m[1])}/${p2(+m[2])}/${m[3]}` ? v : null;
}
/** số gọn khi hiện và khi cộng dồn bước nhóm (0,1 + 0,2 không thành 0,30000000000000004) */
const tidy = (n: number) => +n.toPrecision(12);
const num = (n: number) => String(tidy(n)).replace('.', ',');

export const groupOf = (c: PvCache, f: string): GroupOf | null => {
  for (const g of c.grp ?? []) {
    if (g.f === f) return g.units ? { g, u: g.units[0] } : { g };
    if (g.units) for (const u of g.units.slice(1)) if (g.names?.[u] === f) return { g, u };
  }
  return null;
};
/** Định dạng số của ô nguồn là ngày (không tính định dạng chỉ có giờ) */
const isDateFmt = (fmt?: string) => !!fmt && (/^date/i.test(fmt) || /^c:/.test(fmt) && /d|y/i.test(fmt.slice(2).replace(/"[^"]*"|\[[^\]]*\]|\\./g, '')));
const colOf = (c: PvCache, f: string): (string | number)[] => c.raw?.[f] ?? c.recs.map((r) => r[c.fields.indexOf(f)] ?? '');
/** Trường nhóm được theo kiểu nào: mọi giá trị có nội dung phải là ngày, hoặc phải là số */
export function groupKind(c: PvCache, f0: string): 'date' | 'number' | null {
  const f = groupOf(c, f0)?.g.f ?? f0, j = c.fields.indexOf(f); if (j < 0) return null;
  const vals = colOf(c, f).filter((v) => v !== '');
  if (!vals.length || vals.some((v) => typeof v !== 'number')) return null;
  return isDateFmt(c.fmts[j]) ? 'date' : 'number';
}
/** Mốc bắt đầu, kết thúc tự động */
export function autoRange(c: PvCache, f: string): { start: number; end: number } {
  let a = Infinity, b = -Infinity; for (const v of colOf(c, f)) if (typeof v === 'number') { if (v < a) a = v; if (v > b) b = v; }
  return groupKind(c, f) === 'date' ? { start: Math.floor(a), end: Math.floor(b) + 1 } : { start: a, end: b };
}

/** Khóa của mục nhóm chứa giá trị v */
export function groupKey(g: PvGroup, u: PvUnit | undefined, v: string | number): string | number {
  if (typeof v !== 'number') return v;
  if (v < g.start) return LOW; if (v > g.end) return HIGH;
  if (!u) { const by = g.by || 1; return tidy(g.start + Math.floor(tidy((v - g.start) / by)) * by); }
  const d = dateOf(v);
  switch (u) {
    case 'seconds': return d.getUTCSeconds();
    case 'minutes': return d.getUTCMinutes();
    case 'hours': return d.getUTCHours();
    case 'days': return (g.days ?? 1) > 1 ? g.start + Math.floor((Math.floor(v) - g.start) / g.days!) * g.days! : (d.getUTCMonth() + 1) * 100 + d.getUTCDate();
    case 'months': return d.getUTCMonth() + 1;
    case 'quarters': return Math.floor(d.getUTCMonth() / 3) + 1;
    case 'years': return d.getUTCFullYear();
  }
}
/** Chữ của mục nhóm; null = trường không nhóm (bên gọi hiện theo định dạng ô nguồn) */
export function groupLabel(c: PvCache, f: string, v: string | number): string | null {
  const x = c.grp?.length && typeof v === 'number' ? groupOf(c, f) : null; if (!x || typeof v !== 'number') return null;
  return keyLabel(x.g, x.u, v, c.raw?.[x.g.f]);
}
function keyLabel(g: PvGroup, u: PvUnit | undefined, v: number, raw?: (string | number)[]): string {
  if (v === LOW) return `<${u ? dmy(g.start) : num(g.start)}`;
  if (v === HIGH) return `>${u ? dmy(g.end) : num(g.end)}`;
  if (!u) { const by = g.by || 1, int = [g.start, by].every(Number.isInteger) && !raw?.some((x) => typeof x === 'number' && !Number.isInteger(x)); return `${num(v)}-${num(int ? v + by - 1 : v + by)}`; }
  switch (u) {
    case 'seconds': return `:${p2(v)}`;
    case 'minutes': return `:${p2(v)}`;
    case 'hours': return `${p2(v)} giờ`;
    case 'days': return (g.days ?? 1) > 1 ? `${dmy(v)} - ${dmy(Math.min(v + g.days! - 1, g.end))}` : `${p2(v % 100)}/${p2(Math.floor(v / 100))}`;
    case 'months': return `Tháng ${v}`;
    case 'quarters': return `Quý ${v}`;
    case 'years': return String(v);
  }
}
/** Mọi mục của một mức theo thứ tự (cả mục trước mốc đầu, sau mốc cuối): danh sách groupItems của tệp Excel */
export function groupItems(c: PvCache, f: string): { key: number; label: string }[] {
  const x = groupOf(c, f); if (!x) return [];
  const { g, u } = x, ks: number[] = [], seq = (a: number, b: number) => { for (let i = a; i <= b; i++) ks.push(i); };
  if (!u) { const by = g.by || 1; for (let i = 0, v = g.start; v <= g.end && i < 100000; v = tidy(g.start + ++i * by)) ks.push(v); }
  else if (u === 'seconds' || u === 'minutes') seq(0, 59);
  else if (u === 'hours') seq(0, 23);
  else if (u === 'days') { if ((g.days ?? 1) > 1) for (let v = g.start; v <= g.end; v += g.days!) ks.push(v); else for (let m = 1; m <= 12; m++) seq(m * 100 + 1, m * 100 + new Date(Date.UTC(2024, m, 0)).getUTCDate()); }
  else if (u === 'months') seq(1, 12);
  else if (u === 'quarters') seq(1, 4);
  else seq(dateOf(g.start).getUTCFullYear(), dateOf(g.end).getUTCFullYear());
  return [LOW, ...ks, HIGH].map((key) => ({ key, label: keyLabel(g, u, key, c.raw?.[g.f]) }));
}

/** Bộ nhớ đệm trước khi nhóm (giá trị gốc của nguồn) */
export function plainCache(c: PvCache): PvCache {
  if (!c.grp?.length) return c;
  const n = c.fields.length - c.grp.reduce((a, g) => a + Object.keys(g.names ?? {}).length, 0);
  const cols = c.fields.slice(0, n).map((f) => c.raw?.[f]);
  return { fields: c.fields.slice(0, n), fmts: c.fmts.slice(0, n), recs: c.recs.map((r, i) => cols.map((col, j) => (col ? col[i] : r[j]))) };
}
/** Dựng bộ nhớ đệm có nhóm từ bộ nhớ đệm gốc; nhóm không còn áp dụng được (cột bị xóa, có chữ xen vào) thì bỏ */
export function groupCache(plain: PvCache, grps: PvGroup[]): PvCache {
  const out: PvCache = { fields: [...plain.fields], fmts: [...plain.fmts], recs: plain.recs.map((r) => [...r]) };
  const used = new Set(plain.fields.map((f) => f.toLowerCase()));
  for (const g0 of grps) {
    const j = plain.fields.indexOf(g0.f), kind = groupKind(plain, g0.f); if (j < 0 || kind !== (g0.units ? 'date' : 'number')) continue;
    const au = autoRange(plain, g0.f), g: PvGroup = { ...g0, start: g0.autoStart ? au.start : g0.start, end: g0.autoEnd ? au.end : g0.end };
    const raw = plain.recs.map((r) => r[j] ?? ''); (out.raw ??= {})[g.f] = raw;
    out.recs.forEach((r, i) => { r[j] = groupKey(g, g.units?.[0], raw[i]); });
    if (g.units) {
      const names: PvGroup['names'] = {};
      for (const u of g.units.slice(1)) {
        const base = g0.names?.[u] ?? `${unitLabel(u)} (${g.f})`; let nm = base, k = 2; while (used.has(nm.toLowerCase())) nm = `${base} ${k++}`;
        used.add(nm.toLowerCase()); names[u] = nm; out.fields.push(nm); out.fmts.push(undefined);
        out.recs.forEach((r, i) => r.push(groupKey(g, u, raw[i])));
      }
      g.names = names;
    }
    (out.grp ??= []).push(g);
  }
  return out;
}
/** Làm mới từ nguồn: giữ các nhóm đang có */
export const regroup = (fresh: PvCache, old: PvCache) => (old.grp?.length ? groupCache(fresh, old.grp) : fresh);

const dropFields = (p: Pivot, fs: string[]) => {
  for (const a of ['rows', 'cols', 'filters'] as const) p[a] = p[a].filter((x) => !fs.includes(x.f));
  p.vals = p.vals.filter((x) => !fs.includes(x.f));
  if (p.hide) for (const f of fs) delete p.hide[f];
};
/** Các trường do nhóm g sinh ra */
const derived = (g?: PvGroup) => Object.values(g?.names ?? {}) as string[];
/** Nhóm (hoặc đổi cách nhóm) trường f; g.f là trường gốc. Các mức mới đứng ngay trước trường gốc, từ lớn đến nhỏ */
export function groupField(p: Pivot, g: Omit<PvGroup, 'names'>) {
  const old = p.cache.grp?.find((x) => x.f === g.f), units = g.units && PV_UNITS.map((x) => x[0]).filter((u) => g.units!.includes(u));
  // trường gốc có thể đã bị bỏ khỏi báo cáo trong khi mức lớn hơn còn: đặt lại vào đúng vùng đó
  const at = (['rows', 'cols', 'filters'] as const).map((a) => [a, p[a].findIndex((x) => x.f === g.f || derived(old).includes(x.f))] as const).find((x) => x[1] >= 0);
  const srt = at ? p[at[0]][at[1]].sort : undefined;
  dropFields(p, derived(old)); if (p.hide) delete p.hide[g.f];
  for (const a of ['rows', 'cols', 'filters'] as const) p[a] = p[a].filter((x) => x.f !== g.f);
  p.cache = groupCache(plainCache(p.cache), [...(p.cache.grp ?? []).filter((x) => x.f !== g.f).map((x) => x), { ...g, ...(units ? { units } : {}) }]);
  if (at) { const now = p.cache.grp?.find((x) => x.f === g.f), fs: PvField[] = [...derived(now).reverse(), g.f].map((f) => ({ f, ...(srt ? { sort: srt } : {}) })); p[at[0]].splice(Math.min(at[1], p[at[0]].length), 0, ...fs); }
}
/** Bỏ nhóm: trường trở về từng giá trị của nguồn */
export function ungroupField(p: Pivot, f: string) {
  const x = groupOf(p.cache, f); if (!x) return;
  dropFields(p, derived(x.g)); if (p.hide) delete p.hide[x.g.f];
  p.cache = groupCache(plainCache(p.cache), (p.cache.grp ?? []).filter((q) => q.f !== x.g.f));
}
/** Đưa trường ngày vào Hàng/Cột: tự nhóm như Excel. Nhiều năm: Năm, Quý, Tháng; trong một năm: Tháng; trong một tháng: giữ từng ngày */
export function autoGroup(p: Pivot, f: string): PvUnit[] | null {
  if (groupOf(p.cache, f) || groupKind(p.cache, f) !== 'date' || ![...p.rows, ...p.cols].some((x) => x.f === f)) return null;
  const r = autoRange(p.cache, f), a = dateOf(r.start), b = dateOf(r.end - 1);
  const units: PvUnit[] | null = a.getUTCFullYear() !== b.getUTCFullYear() ? ['months', 'quarters', 'years'] : a.getUTCMonth() !== b.getUTCMonth() ? ['months'] : null;
  if (units) groupField(p, { f, units, ...r, autoStart: true, autoEnd: true });
  return units;
}
