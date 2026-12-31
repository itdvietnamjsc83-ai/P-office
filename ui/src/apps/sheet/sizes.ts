/* Cỡ hàng, cột của Sheet (duyệt 31/12/2026, S86): đặt và kéo giãn tự do, chữ và số trong ô luôn hiện đủ.
   Sửa 31/12 20:16 (S99): kéo, đặt cỡ cột hay hàng nào thì CHỈ cột, hàng đó đổi, tự do như Excel. Ba công tắc của từng trang tính chỉ chạy khi người dùng
   bật (= true): fitRows (hàng tự co theo cột), fitCols (cột tự co theo hàng), full (không cho kéo hẹp, thấp hơn nội dung). full thiếu: kéo tự do,
   riêng lúc gõ số, chữ thì cột, hàng vẫn nới cho đủ; full = false (tệp cũ): cả lúc gõ cũng không nới.
   lockC, lockR: cột, hàng giữ cỡ đã đặt, không tự co theo thứ khác; hàng giữ cỡ vẫn cao thêm khi chữ cần chỗ.
   Tệp mở ra giữ nguyên cỡ gốc: các hàm ở đây chỉ chạy khi người dùng kéo, đặt cỡ, gõ chữ hoặc bật công tắc. */
import { cellHeightNeed, cellWidthNeed, fitNumber, numTextWidth } from './fit';
import { CW, PAPER_MM, RH, scaleOf, type Rect, type SheetData, type Style } from './model';
import { HEAD_W } from './print';
import { addr, parseAddr } from '../formula';

export type TextAt = (s: SheetData, r: number, c: number) => { t: string; num: boolean; wrap: boolean; s?: Style } | null;
export const MAX_H = 545, MAX_W = 1790; // 409 điểm, 255 ký tự
const PX_PER_MM = 96 / 25.4, inRect = (r: number, c: number, x: Rect) => r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1;
export const wOf = (s: SheetData, c: number) => s.colW?.[c] ?? s.defColW ?? CW;
export const hOf = (s: SheetData, r: number) => s.rowH?.[r] ?? s.defRowH ?? RH;
const lockSet = (s: SheetData, k: 'lockC' | 'lockR', l: number[], on: boolean) => { const o = { ...(s[k] ?? {}) }; l.forEach((i) => { if (on) o[i] = 1; else delete o[i]; }); if (Object.keys(o).length) s[k] = o; else delete s[k]; };
export const setLock = (s: SheetData, axis: 'c' | 'r', l: number[], on: boolean) => lockSet(s, axis === 'c' ? 'lockC' : 'lockR', l, on);
/** số hiện thiếu: ra dấu # hoặc phải viết dạng mũ; bớt số lẻ của định dạng Chung thì vẫn là đủ */
export const numBad = (t: string, w: number, st?: Style) => { const x = fitNumber(t, w, st); return x !== t && (/^#+$/.test(x) || (/E/.test(x) && !/E/.test(t))); };
/** độ rộng nhỏ nhất để số không thành #### */
export function numNeed(t: string, st?: Style): number {
  let hi = Math.ceil(numTextWidth(t, st)) + 8, lo = 4; if (numBad(t, hi, st)) return Math.ceil(cellWidthNeed(t, st));
  while (hi - lo > 1) { const m = (lo + hi) >> 1; if (numBad(t, m, st)) lo = m; else hi = m; } return hi;
}
const mergesOf = (s: SheetData) => s.merges ?? [], mergeAt = (m: Rect[], r: number, c: number) => (m.length ? m.find((x) => inRect(r, c, x)) : undefined);
const filled = (s: SheetData, r: number, c: number) => c < 0 || !!s.cells[addr(r, c)]?.v;
/** các cột mà chữ một dòng của ô (r, c) nằm lên: cột của ô và các cột trống liền sau (căn phải: liền trước) cho tới ô có nội dung; null = không bị ô nào che */
const runOf = (s: SheetData, r: number, c: number, al: string | undefined): number[] | null => {
  if (al === 'center') return filled(s, r, c - 1) || filled(s, r, c + 1) ? [c] : null;
  const d = al === 'right' ? -1 : 1, l = [c]; for (let k = c + d; l.length < 40; k += d) { if (filled(s, r, k)) return l; l.push(k); } return null;
};
const scan = (s: SheetData, f: (r: number, c: number) => void) => { for (const a in s.cells) { const p = parseAddr(a); if (p) f(p[0], p[1]); } };

/** độ rộng nhỏ nhất của từng cột để nội dung đang hiện đủ vẫn hiện đủ: mọi số; chữ một dòng đang đủ chỗ mà bên cạnh có ô khác che */
export function minCols(s: SheetData, cols: number[], txt: TextAt): Map<number, number> {
  const out = new Map<number, number>(), want = new Set(cols), ms = mergesOf(s);
  const put = (c: number, n: number) => { if (n > (out.get(c) ?? 0)) out.set(c, n); };
  const hi = Math.max(...cols), lo = Math.min(...cols);
  scan(s, (r, c) => {
    if (c > hi + 40 || c < lo - 40 || s.rowH?.[r] === 0 || mergeAt(ms, r, c)) return; const x = txt(s, r, c); if (!x?.t || x.s?.shrink || x.s?.rot || x.s?.align === 'ca' || x.s?.align === 'fill') return;
    if (x.num) { if (want.has(c)) put(c, numNeed(x.t, x.s)); return; }
    if (x.wrap) return; const run = runOf(s, r, c, x.s?.align), mine = run?.filter((k) => want.has(k)); if (!run || !mine?.length) return;
    const need = Math.ceil(cellWidthNeed(x.t, x.s)), sum = (l: number[]) => l.reduce((a, k) => a + wOf(s, k), 0), all = sum(run), got = sum(mine);
    if (need <= all + 1 && got > 0) { const left = need - (all - got); if (left > 0) mine.forEach((k) => put(k, Math.floor((wOf(s, k) * left) / got))); }
  });
  return out;
}
/** chiều cao cần của các hàng để đủ chữ (ô gộp trong một hàng tính theo cả bề rộng gộp; ô gộp nhiều hàng: phần thiếu dồn cho hàng cuối) */
export function rowNeeds(s: SheetData, rows: Iterable<number>, txt: TextAt, just?: Set<string>): Map<number, number> {
  const want = new Set(rows), out = new Map<number, number>(), ms = mergesOf(s), put = (r: number, h: number) => { if (h > (out.get(r) ?? 0)) out.set(r, Math.min(MAX_H, h)); };
  if (!want.size) return out;
  scan(s, (r, c) => {
    if (just && !just.has(addr(r, c))) return; const mg = mergeAt(ms, r, c); if (mg && (mg.r0 !== r || mg.c0 !== c)) return;
    let at = r; if (mg) { at = -1; for (let k = mg.r1; k >= mg.r0 && at < 0; k--) if (want.has(k) && s.rowH?.[k] !== 0) at = k; } if (!want.has(at)) return;
    const x = txt(s, r, c); if (!x?.t || x.s?.shrink) return; let w = 0; for (let k = c; k <= (mg ? mg.c1 : c); k++) w += wOf(s, k); const h = Math.round(cellHeightNeed(x.t, x.s, w));
    if (!mg || mg.r0 === mg.r1) put(r, h); else if (s.full !== false && x.wrap) { let up = 0; for (let k = mg.r0; k <= mg.r1; k++) if (k !== at) up += hOf(s, k); if (h - up > 0) put(at, h - up); }
  });
  return out;
}
/** hàng tính lại theo nội dung; hard = 'auto': chỉ hàng tự giãn, hàng có chiều cao đặt sẵn (và mọi hàng khi hard = false) chỉ cao thêm khi thiếu chỗ */
export function fitRowsOf(s: SheetData, rows: Iterable<number>, txt: TextAt, hard: boolean | 'auto' = 'auto', keep?: Set<number>, just?: Set<string>) {
  const list = [...rows], need = rowNeeds(s, list, txt, just), def = s.defRowH ?? RH, H = { ...(s.rowH ?? {}) }, A = { ...(s.autoRows ?? {}) };
  for (const r of list) {
    if (H[r] === 0) continue; const n = need.get(r) ?? 0, had = H[r] !== undefined, free = !s.lockR?.[r] && !keep?.has(r);
    if (free && (hard === true || (hard === 'auto' && (!had || A[r])))) { if (!n && !had) continue; if (n <= def) delete H[r]; else H[r] = n; A[r] = 1; }
    else if (s.full !== false && n > (H[r] ?? def)) { if (!had && free) A[r] = 1; H[r] = n; }
  }
  s.rowH = H; if (s.autoRows || Object.keys(A).length) s.autoRows = A;
}
/** gõ hoặc đổi chữ một ô Xuống dòng: hàng tự giãn thì tính lại; hàng đặt tay chỉ cao thêm khi chính ô này thiếu chỗ */
export function fitTyped(s: SheetData, r: number, a: string, txt: TextAt) {
  const auto = !s.lockR?.[r] && (s.rowH?.[r] === undefined || !!s.autoRows?.[r]), mg = s.merges?.find((m) => { const p = parseAddr(a)!; return inRect(p[0], p[1], m); });
  if (mg) { const rows: number[] = []; for (let k = mg.r0; k <= mg.r1; k++) rows.push(k); fitRowsOf(s, rows, txt, false, undefined, new Set([a])); }
  else if (auto) fitRowsOf(s, [r], txt, true); else fitRowsOf(s, [r], txt, false, undefined, new Set([a]));
}
/** hàng có ô Xuống dòng ở các cột vừa đổi độ rộng */
const wrapRows = (s: SheetData, cols: Set<number>) => {
  const out = new Set<number>(), ms = mergesOf(s);
  for (const a in s.cells) { const x = s.cells[a]; if (!x.v || (!x.s?.wrap && x.s?.align !== 'justify' && x.s?.align !== 'dist')) continue; const p = parseAddr(a); if (!p) continue; const mg = mergeAt(ms, p[0], p[1]); let hit = cols.has(p[1]); if (mg) for (let c = mg.c0; c <= mg.c1 && !hit; c++) hit = cols.has(c); if (hit) out.add(mg ? mg.r1 : p[0]); }
  return out;
};
/** đặt độ rộng cột; ws: một số cho mọi cột hoặc riêng từng cột. 0 = ẩn */
/** ẩn (cỡ 0): nhớ cỡ đang có để hiện lại đúng cỡ đó như Excel; đặt cỡ khác cho chỗ đang ẩn thì quên cỡ đã nhớ */
function remember(s: SheetData, ax: 'c' | 'r', k: number, to: number) {
  const cur = (ax === 'c' ? s.colW : s.rowH)?.[k], key = ax === 'c' ? 'hidW' : 'hidH';
  if (to === 0) { if (cur === 0) return; const m = { ...(s[key] ?? {}) }; if (cur !== undefined) m[k] = cur; else delete m[k]; if (Object.keys(m).length) s[key] = m; else delete s[key]; return; }
  if (s[key]?.[k] !== undefined) { const m = { ...s[key] }; delete m[k]; if (Object.keys(m).length) s[key] = m; else delete s[key]; }
}
/** hiện lại hàng, cột ẩn: trả cỡ đã nhớ lúc ẩn, không có thì về cỡ mặc định */
export function unhideAt(s: SheetData, ax: 'c' | 'r', k: number) {
  const w = ax === 'c' ? s.colW : s.rowH, key = ax === 'c' ? 'hidW' : 'hidH', was = s[key]?.[k]; if (!w) return;
  if (was !== undefined) { w[k] = was; const m = { ...s[key] }; delete m[k]; if (Object.keys(m).length) s[key] = m; else delete s[key]; } else delete w[k];
}
export function putCols(s: SheetData, cols: number[], ws: number | Map<number, number>, txt: TextAt, keepRows?: Set<number>) {
  const min = s.full === true ? minCols(s, cols, txt) : null, ch = new Set<number>(); s.colW = { ...(s.colW ?? {}) };
  for (const c of cols) { const w0 = typeof ws === 'number' ? ws : ws.get(c); if (w0 === undefined) continue; const w = w0 <= 2 ? 0 : Math.round(Math.max(Math.min(min?.get(c) ?? 0, wOf(s, c)), Math.min(MAX_W, w0))); if (w !== s.colW[c]) { remember(s, 'c', c, w); s.colW[c] = w; ch.add(c); } }
  if (ch.size && (s.fitRows === true || s.full === true)) fitRowsOf(s, wrapRows(s, ch), txt, s.fitRows === true, keepRows);
}
/** đặt chiều cao hàng; drag: cột có ô Xuống dòng tự co theo chiều cao mới (công tắc Cột tự co theo hàng) */
export function putRows(s: SheetData, rows: number[], hs: number | Map<number, number>, txt: TextAt, drag = false) {
  s.rowH = { ...(s.rowH ?? {}) }; if (s.autoRows) s.autoRows = { ...s.autoRows }; const on = new Set<number>();
  for (const r of rows) { const h = typeof hs === 'number' ? hs : hs.get(r); if (h === undefined) continue; const h1 = h <= 2 ? 0 : Math.round(Math.min(MAX_H, h)); remember(s, 'r', r, h1); s.rowH[r] = h1; if (s.autoRows) delete s.autoRows[r]; if (s.rowH[r]) on.add(r); }
  if (drag && s.fitCols === true) { const w = colsForRows(s, on, txt); if (w.size) putCols(s, [...w.keys()], w, txt, on); }
  if (s.full === true) { const need = rowNeeds(s, on, txt); on.forEach((r) => { const n = need.get(r) ?? 0; if (n > s.rowH![r]) s.rowH![r] = n; }); }
}
/** cột có ô Xuống dòng ở các hàng vừa đổi chiều cao: độ rộng nhỏ nhất để mọi ô của cột nằm gọn trong chiều cao hàng */
function colsForRows(s: SheetData, rows: Set<number>, txt: TextAt): Map<number, number> {
  const cols = new Set<number>(), ms = mergesOf(s), out = new Map<number, number>();
  for (const a in s.cells) { const p = parseAddr(a); if (p && rows.has(p[0]) && !s.lockC?.[p[1]] && s.colW?.[p[1]] !== 0 && s.cells[a].v && s.cells[a].s?.wrap && !mergeAt(ms, p[0], p[1])) cols.add(p[1]); }
  if (cols.size) scan(s, (r, c) => {
    if (!cols.has(c) || s.rowH?.[r] === 0 || mergeAt(ms, r, c)) return; const x = txt(s, r, c); if (!x?.t || (!x.wrap && !x.num)) return; let w: number; // chữ một dòng tràn sang ô bên cạnh: không ép cột rộng theo
    if (x.wrap && !x.s?.rot) {
      // hàng khác còn tự co được thì không ép cột: chỉ hàng đang kéo quyết định
      if (!rows.has(r) && !s.lockR?.[r]) return;
      const h = hOf(s, r); let lo = 20, hi = Math.max(20, Math.ceil(cellWidthNeed(x.t, x.s)));
      if (cellHeightNeed(x.t, x.s, hi) > h) w = hi; else { while (hi - lo > 1) { const m = (lo + hi) >> 1; if (cellHeightNeed(x.t, x.s, m) <= h) hi = m; else lo = m; } w = hi; }
    } else w = x.num ? numNeed(x.t, x.s) : cellWidthNeed(x.t, x.s);
    out.set(c, Math.max(out.get(c) ?? 20, Math.min(600, Math.round(w))));
  });
  return out;
}
/** bật Luôn hiện đủ nội dung: nới cột có số bị ####, hàng thiếu chữ của cả trang */
export function showAll(s: SheetData, txt: TextAt) {
  const w = new Map<number, number>(), rows = new Set<number>();
  scan(s, (r, c) => { rows.add(r); if (s.colW?.[c] === 0 || mergeAt(mergesOf(s), r, c)) return; const x = txt(s, r, c); if (x?.num && x.t && !x.s?.shrink && numBad(x.t, wOf(s, c), x.s)) w.set(c, Math.max(w.get(c) ?? 0, numNeed(x.t, x.s))); });
  if (w.size) { s.colW = { ...(s.colW ?? {}) }; w.forEach((v, c) => { s.colW![c] = v; }); }
  fitRowsOf(s, rows, txt, false);
}
/** bề ngang vùng in của một trang, quy về cỡ 100% của trang tính */
export function printWidth(s: SheetData): number {
  const st = s.setup, [w, h] = PAPER_MM[st.paper] ?? PAPER_MM.A4, pw = st.orient === 'landscape' ? h : w, sc = scaleOf(st), k = sc.kind === 'pct' ? sc.pct / 100 : 1;
  return Math.floor(Math.max(60, (pw - (st.margins[1] + st.margins[3]) * 10) * PX_PER_MM) / k - (st.headings ? HEAD_W : 0)) - 1;
}
/** chia bề ngang trang in cho các cột theo tỉ lệ đang có, cột nào chạm mức tối thiểu thì giữ mức đó */
export function pageWidths(s: SheetData, cols: number[], total: number, txt: TextAt): Map<number, number> {
  const min = s.full !== false ? minCols(s, cols, txt) : new Map<number, number>(), out = new Map<number, number>(); let free = cols.filter((c) => wOf(s, c) > 0), left = total;
  for (let go = true; go;) { go = false; const sum = free.reduce((a, c) => a + wOf(s, c), 0) || 1, k = left / sum; for (const c of free) { const m = Math.max(16, min.get(c) ?? 0); if (wOf(s, c) * k < m) { out.set(c, m); left -= m; free = free.filter((q) => q !== c); go = true; break; } } if (!go) { let used = 0; free.forEach((c, i) => { const v = i === free.length - 1 ? Math.max(16, Math.floor(left - used)) : Math.floor(wOf(s, c) * k); used += v; out.set(c, v); }); } }
  return out;
}
/* ---------- đơn vị ---------- */
export type SizeUnit = 'cm' | 'mm' | 'xl' | 'px';
const UNITS: SizeUnit[] = ['cm', 'mm', 'xl', 'px'];
/** điểm ảnh ↔ đơn vị đang chọn; cột theo Excel là số ký tự, hàng theo Excel là điểm */
export const toUnit = (px: number, axis: 'c' | 'r', u: SizeUnit, mdw: number) => (u === 'cm' ? (px * 2.54) / 96 : u === 'mm' ? (px * 25.4) / 96 : u === 'px' ? px : axis === 'c' ? Math.max(0, (px - 5) / mdw) : px * 0.75);
export const fromUnit = (v: number, axis: 'c' | 'r', u: SizeUnit, mdw: number) => (v <= 0 ? 0 : u === 'cm' ? (v * 96) / 2.54 : u === 'mm' ? (v * 96) / 25.4 : u === 'px' ? v : axis === 'c' ? v * mdw + 5 : v / 0.75);
export const fmtUnit = (v: number, u: SizeUnit) => String(+v.toFixed(u === 'px' ? 0 : u === 'mm' ? 1 : 2)).replace('.', ',');
/** cỡ chung của các cột, hàng; khác nhau thì null */
export const sameSize = (s: SheetData, axis: 'c' | 'r', l: number[]): number | null => { const f = axis === 'c' ? wOf : hOf, x = l.length ? f(s, l[0]) : 0; return l.every((i) => Math.abs(f(s, i) - x) < 1) ? x : null; };
export const loadUnit = (): SizeUnit => { try { const u = localStorage.getItem('poffice.sheet.sizeUnit') as SizeUnit; return UNITS.includes(u) ? u : 'cm'; } catch { return 'cm'; } };
export const saveUnit = (u: SizeUnit) => { try { localStorage.setItem('poffice.sheet.sizeUnit', u); } catch { /* chỉ giữ trong phiên */ } };
