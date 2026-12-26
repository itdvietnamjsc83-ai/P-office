/* Tìm và chọn như Excel (S22 góp ý sau 1.0.2) – phần thuần (không giao diện):
   - Tìm/Thay thế: ký tự đại diện * ? và ~ (~* ~? ~~), khớp chữ hoa/thường, khớp toàn bộ ô, tìm trong Công thức/Giá trị/Ghi chú,
     theo hàng/theo cột, trong trang tính/cả sổ, trong vùng chọn khi chọn nhiều ô, tìm theo định dạng.
   - Đi tới: tham chiếu A1, vùng, cả cột/hàng (C:C, 5:5), nhiều vùng cách nhau dấu phẩy, tên trang 'Trang 1'!A1, tên vùng.
   - Đi tới đặc biệt: ghi chú, hằng số/công thức (số, chữ, logic, lỗi), ô trống, vùng hiện hành, khác biệt theo hàng/cột,
     ô tiền lệ/phụ thuộc (trực tiếp/mọi cấp), ô cuối, chỉ ô hiện, định dạng có điều kiện, xác thực dữ liệu (tất cả/giống ô hiện hành). */
import type { Cell, Rect, SheetData, Style } from './model';
import { addr, colName, parseAddr, XL_COLS, XL_ROWS } from '../formula';
import { refTokens } from './fedit';

export type LookIn = 'formulas' | 'values' | 'notes' | 'comments';
export type FindOpts = {
  what: string; within: 'sheet' | 'book'; by: 'rows' | 'cols'; look: LookIn;
  matchCase: boolean; whole: boolean;
  /** tìm theo định dạng (các thuộc tính phải trùng); bỏ trống = mọi định dạng */
  fmt?: Style | null;
};
export type Hit = { si: number; a: string; r: number; c: number };

/** Biểu thức chính quy từ chuỗi tìm của Excel: * = chuỗi bất kỳ, ? = một ký tự, ~ thoát ký tự đại diện */
export function wildRegex(what: string, matchCase: boolean, whole: boolean, global = false): RegExp {
  let src = '';
  for (let i = 0; i < what.length; i++) {
    const ch = what[i];
    if (ch === '~' && i + 1 < what.length && '*?~'.includes(what[i + 1])) { src += '\\' + what[++i]; continue; }
    if (ch === '*') src += '[\\s\\S]*';
    else if (ch === '?') src += '[\\s\\S]';
    else src += ch.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&');
  }
  return new RegExp(whole ? `^(?:${src})$` : src, (matchCase ? '' : 'i') + (global ? 'g' : '') + 'u');
}

export const fmtMatches = (s: Style | undefined, f?: Style | null) =>
  !f || Object.entries(f).every(([k, v]) => v === undefined || (s as Record<string, unknown> | undefined)?.[k] === v || (v === false && !(s as Record<string, unknown> | undefined)?.[k]));

export interface FindCtx {
  book: SheetData[];
  /** chữ đang hiển thị của ô (giá trị đã định dạng) */
  text: (si: number, a: string) => string;
  hiddenRow: (si: number, r: number) => boolean;
  hiddenCol: (si: number, c: number) => boolean;
}

/** nội dung đem so theo "Tìm trong" */
export const lookText = (ctx: FindCtx, si: number, a: string, cell: Cell, look: LookIn) =>
  look === 'notes' ? cell.note ?? '' : look === 'comments' ? (cell.cmt ? [cell.cmt.text, ...cell.cmt.replies.map((r) => r.text)].join('\n') : '') : look === 'values' ? (cell.v ? ctx.text(si, a) : '') : cell.v;

/** Tìm tất cả: theo thứ tự hàng/cột; scope.rect = chỉ trong vùng chọn (khi chọn nhiều ô như Excel) */
export function findAll(ctx: FindCtx, o: FindOpts, active: number, rect?: Rect | null): Hit[] {
  if (!o.what && !o.fmt) return [];
  const rx = o.what ? wildRegex(o.what, o.matchCase, o.whole) : null;
  const sheets = o.within === 'book' ? ctx.book.map((_, i) => i) : [active];
  const out: Hit[] = [];
  for (const si of sheets) {
    const sd = ctx.book[si]; if (!sd) continue;
    const hits: Hit[] = [];
    for (const a of Object.keys(sd.cells)) {
      const p = parseAddr(a); if (!p) continue;
      const [r, c] = p;
      if (rect && si === active && (r < rect.r0 || r > rect.r1 || c < rect.c0 || c > rect.c1)) continue;
      const cell = sd.cells[a];
      if (!fmtMatches(cell.s, o.fmt)) continue;
      // như Excel: tìm theo Giá trị bỏ qua ô đang ẩn
      if (o.look === 'values' && (ctx.hiddenRow(si, r) || ctx.hiddenCol(si, c))) continue;
      const t = lookText(ctx, si, a, cell, o.look);
      if (rx ? !t || !rx.test(t) : false) continue;
      hits.push({ si, a, r, c });
    }
    hits.sort(o.by === 'rows' ? (x, y) => x.r - y.r || x.c - y.c : (x, y) => x.c - y.c || x.r - y.r);
    for (const h of hits) out.push(h);
  }
  return out;
}

/** ô tìm thấy kế tiếp sau vị trí hiện hành (back: trước đó), quay vòng như Excel; cả sổ thì đi tiếp sang trang sau */
export function nextHit(hits: Hit[], at: { si: number; r: number; c: number }, by: 'rows' | 'cols', back = false, nSheets = 1): Hit | null {
  if (!hits.length) return null;
  const key = (h: { si: number; r: number; c: number }) => [((h.si - at.si) % nSheets + nSheets) % nSheets, by === 'rows' ? h.r : h.c, by === 'rows' ? h.c : h.r];
  const cmp = (x: number[], y: number[]) => x[0] - y[0] || x[1] - y[1] || x[2] - y[2];
  const k0 = key(at);
  const sorted = hits.slice().sort((x, y) => cmp(key(x), key(y)));
  if (!back) return sorted.find((h) => cmp(key(h), k0) > 0) ?? sorted[0];
  for (let i = sorted.length - 1; i >= 0; i--) if (cmp(key(sorted[i]), k0) < 0) return sorted[i];
  return sorted[sorted.length - 1];
}

/** thay trong một chuỗi: khớp toàn bộ ô → thay cả ô; không thì thay mọi chỗ khớp (chuỗi thay là chữ thường, không ký tự đại diện) */
export function replaceText(src: string, o: Pick<FindOpts, 'what' | 'matchCase' | 'whole'>, repl: string): { out: string; n: number } {
  if (!o.what) return { out: src, n: 0 };
  if (o.whole) return wildRegex(o.what, o.matchCase, true).test(src) ? { out: repl, n: 1 } : { out: src, n: 0 };
  let n = 0;
  const out = src.replace(wildRegex(o.what, o.matchCase, false, true), (m) => { if (!m) return m; n++; return repl; });
  return { out, n };
}

/* ---------- Đi tới ---------- */
export type GotoTarget = { sheet?: string; rects: Rect[] };
/** đọc tham chiếu của hộp Đi tới / hộp Tên: A1, A1:B5, C:E, 5:7, 'Trang 1'!A1, nhiều vùng cách nhau "," hoặc ";" */
export function parseGoto(ref: string): GotoTarget | null {
  const s = ref.trim().replace(/^=/, '');
  if (!s) return null;
  let sheet: string | undefined;
  const rects: Rect[] = [];
  for (const part0 of s.split(/[,;]/)) {
    let part = part0.trim();
    const m = /^(?:'((?:[^']|'')+)'|([^!'\s]+))!(.+)$/.exec(part);
    if (m) { sheet = (m[1] ?? m[2]).replace(/''/g, "'"); part = m[3]; }
    part = part.replace(/\$/g, '').toUpperCase();
    let r: Rect | null = null;
    let mm: RegExpExecArray | null;
    if ((mm = /^([A-Z]{1,3})(?::([A-Z]{1,3}))?$/.exec(part)) && !/^\d/.test(part)) {
      const a = parseAddr(mm[1] + '1'), b = parseAddr((mm[2] ?? mm[1]) + '1');
      if (a && b) r = { r0: 0, r1: XL_ROWS - 1, c0: Math.min(a[1], b[1]), c1: Math.max(a[1], b[1]) };
    } else if ((mm = /^(\d+)(?::(\d+))?$/.exec(part))) {
      const a = +mm[1] - 1, b = +(mm[2] ?? mm[1]) - 1;
      if (a >= 0 && b >= 0) r = { r0: Math.min(a, b), r1: Math.max(a, b), c0: 0, c1: XL_COLS - 1 };
    } else {
      const [x, y] = part.split(':'); const a = parseAddr(x), b = parseAddr(y ?? x);
      if (a && b) r = { r0: Math.min(a[0], b[0]), r1: Math.max(a[0], b[0]), c0: Math.min(a[1], b[1]), c1: Math.max(a[1], b[1]) };
    }
    if (!r) return null;
    rects.push(r);
  }
  return rects.length ? { sheet, rects } : null;
}
/** chữ tham chiếu tuyệt đối như danh sách Đi tới của Excel ($A$1, $A$1:$C$5, 'Trang 1'!$B$2) */
export function refLabel(rect: Rect, sheet?: string): string {
  const one = (r: number, c: number) => `$${colName(c)}$${r + 1}`;
  const body = rect.r0 === 0 && rect.r1 >= XL_ROWS - 1 ? `$${colName(rect.c0)}:$${colName(rect.c1)}`
    : rect.c0 === 0 && rect.c1 >= XL_COLS - 1 ? `$${rect.r0 + 1}:$${rect.r1 + 1}`
    : rect.r0 === rect.r1 && rect.c0 === rect.c1 ? one(rect.r0, rect.c0) : `${one(rect.r0, rect.c0)}:${one(rect.r1, rect.c1)}`;
  return sheet ? `${/^[\wÀ-ỹ]+$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`}!${body}` : body;
}

/* ---------- Đi tới đặc biệt ---------- */
export type GsKind = 'notes' | 'constants' | 'formulas' | 'blanks' | 'region' | 'array' | 'objects' | 'rowdiff' | 'coldiff' | 'precedents' | 'dependents' | 'last' | 'visible' | 'cf' | 'valid';
export type GsTypes = { num: boolean; text: boolean; logical: boolean; err: boolean };
export type GsOpts = { types?: GsTypes; levels?: 'direct' | 'all'; same?: boolean };
export const ALL_TYPES: GsTypes = { num: true, text: true, logical: true, err: true };

export interface GsCtx {
  sd: SheetData;
  /** vùng tìm: vùng chọn (khi chọn nhiều ô) hoặc vùng đã dùng của trang */
  scope: Rect;
  /** ô hiện hành (ô so sánh của Khác biệt theo hàng/cột, ô mẫu của "Giống ô hiện hành") */
  active: [number, number];
  /** vùng chọn (ô gốc của Tiền lệ/Phụ thuộc) */
  sel: Rect[];
  /** giá trị đã tính: số/chữ/logic hoặc { err } */
  value: (a: string) => number | string | boolean | { err: string };
  hiddenRow: (r: number) => boolean;
  hiddenCol: (c: number) => boolean;
}

const inR = (r: number, c: number, x: Rect) => r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1;
const typeOk = (v: ReturnType<GsCtx['value']>, t: GsTypes) =>
  typeof v === 'object' ? t.err : typeof v === 'number' ? t.num : typeof v === 'boolean' ? t.logical : t.text;

/** ô của trang được tham chiếu bởi công thức (cùng trang; vùng lớn chỉ lấy ô có dữ liệu) */
function refsOf(f: string, sd: SheetData): string[] {
  const out: string[] = [];
  for (const t of refTokens(f)) {
    if (t.sheet && t.sheet.toLowerCase() !== sd.name.toLowerCase()) continue;
    const n = (t.r1 - t.r0 + 1) * (t.c1 - t.c0 + 1);
    if (n <= 4096) { for (let r = t.r0; r <= t.r1; r++) for (let c = t.c0; c <= t.c1; c++) out.push(addr(r, c)); }
    else for (const a of Object.keys(sd.cells)) { const p = parseAddr(a); if (p && inR(p[0], p[1], t)) out.push(a); }
  }
  return out;
}

/** Đi tới đặc biệt: danh sách ô (A1) thỏa điều kiện, theo thứ tự hàng */
export function specialCells(kind: GsKind, o: GsOpts, ctx: GsCtx): string[] {
  const { sd, scope } = ctx;
  const out: string[] = [];
  const each = (fn: (r: number, c: number, a: string, cell: Cell | undefined) => boolean) => {
    for (let r = scope.r0; r <= scope.r1 && out.length < CAP; r++) for (let c = scope.c0; c <= scope.c1 && out.length < CAP; c++) { const a = addr(r, c); if (fn(r, c, a, sd.cells[a])) out.push(a); }
  };
  const eachCell = (fn: (r: number, c: number, a: string, cell: Cell) => boolean) => {
    const keys = Object.keys(sd.cells).map((a) => [a, parseAddr(a)] as const).filter(([, p]) => p && inR(p[0], p[1], scope)).sort(([, p], [, q]) => p![0] - q![0] || p![1] - q![1]);
    for (const [a, p] of keys) if (fn(p![0], p![1], a, sd.cells[a])) out.push(a);
  };
  const t = o.types ?? ALL_TYPES;
  switch (kind) {
    case 'notes': eachCell((_r, _c, _a, cell) => !!cell.note || !!cell.cmt); break;
    case 'constants': eachCell((_r, _c, a, cell) => !!cell.v && !cell.v.startsWith('=') && typeOk(ctx.value(a), t)); break;
    case 'formulas': eachCell((_r, _c, a, cell) => cell.v.startsWith('=') && typeOk(ctx.value(a), t)); break;
    case 'blanks': each((_r, _c, _a, cell) => !cell?.v); break;
    case 'visible': {
      // lấy từng dải hàng hiện liên tục × cột hiện – trả về ô góc của mỗi khối để không phải liệt kê hàng triệu ô
      each((r, c) => !ctx.hiddenRow(r) && !ctx.hiddenCol(c));
      break;
    }
    case 'rowdiff': case 'coldiff': {
      const [ar, ac] = ctx.active;
      const show = (a: string) => { const v = ctx.value(a); return typeof v === 'object' ? '#' + v.err : String(v); };
      each((r, c, a) => {
        const ref = kind === 'rowdiff' ? addr(r, ac) : addr(ar, c);
        if (ref === a) return false;
        return show(a) !== show(ref);
      });
      break;
    }
    case 'precedents': {
      const seen = new Set<string>(); let front: string[] = [];
      for (const x of ctx.sel) for (const a of Object.keys(sd.cells)) { const p = parseAddr(a); if (p && inR(p[0], p[1], x) && sd.cells[a].v.startsWith('=')) front.push(a); }
      while (front.length) {
        const nx: string[] = [];
        for (const a of front) for (const ref of refsOf(sd.cells[a]?.v ?? '', sd)) if (!seen.has(ref)) { seen.add(ref); if (o.levels === 'all' && sd.cells[ref]?.v.startsWith('=')) nx.push(ref); }
        front = nx;
      }
      for (const a of [...seen].sort(byAddr)) out.push(a);
      break;
    }
    case 'dependents': {
      // đồ thị ngược: ô → các ô công thức đọc nó
      const rdeps = new Map<string, string[]>();
      for (const a of Object.keys(sd.cells)) { const v = sd.cells[a].v; if (!v.startsWith('=')) continue; for (const ref of refsOf(v, sd)) { let l = rdeps.get(ref); if (!l) rdeps.set(ref, (l = [])); l.push(a); } }
      const seen = new Set<string>(); let front: string[] = [];
      for (const x of ctx.sel) { if ((x.r1 - x.r0 + 1) * (x.c1 - x.c0 + 1) > 100000) { for (const k of rdeps.keys()) { const p = parseAddr(k); if (p && inR(p[0], p[1], x)) front.push(k); } } else for (let r = x.r0; r <= x.r1; r++) for (let c = x.c0; c <= x.c1; c++) front.push(addr(r, c)); }
      while (front.length) {
        const nx: string[] = [];
        for (const a of front) for (const d of rdeps.get(a) ?? []) if (!seen.has(d)) { seen.add(d); if (o.levels === 'all') nx.push(d); }
        front = nx;
      }
      for (const a of [...seen].sort(byAddr)) out.push(a);
      break;
    }
    case 'cf': case 'valid': {
      // Tất cả: mọi ô có quy tắc (trong vùng chọn khi chọn nhiều ô); Giống ô hiện hành: ô có cùng quy tắc với ô hiện hành
      const [ar, ac] = ctx.active;
      const clip = o.same || single(ctx) ? null : scope;
      const groups: Rect[][] = kind === 'cf' ? (sd.cf ?? []).map((x) => [x as Rect, ...(x.more ?? [])]) : (sd.valid ?? []).map((v) => [v as Rect]);
      const mine = groups.map((g) => g.some((x) => inR(ar, ac, x)));
      const mineV = kind === 'valid' ? (sd.valid ?? []).find((v) => inR(ar, ac, v)) : undefined;
      groups.forEach((g, i) => {
        if (o.same && !(kind === 'cf' ? mine[i] : !!mineV && sameValid(sd.valid![i], mineV))) return;
        for (const x0 of g) {
          const x = clip ? { r0: Math.max(x0.r0, clip.r0), r1: Math.min(x0.r1, clip.r1), c0: Math.max(x0.c0, clip.c0), c1: Math.min(x0.c1, clip.c1) } : x0;
          for (let r = x.r0; r <= x.r1 && out.length < CAP; r++) for (let c = x.c0; c <= x.c1 && out.length < CAP; c++) out.push(addr(r, c));
        }
      });
      return dedupe(out);
    }
    default: break;
  }
  return out;
}
const CAP = 200000;
const single = (ctx: GsCtx) => ctx.sel.length === 1 && ctx.sel[0].r0 === ctx.sel[0].r1 && ctx.sel[0].c0 === ctx.sel[0].c1;
const sameValid = (a: object, b: object) => { const strip = (v: object) => JSON.stringify({ ...v, r0: 0, r1: 0, c0: 0, c1: 0 }); return strip(a) === strip(b); };
const byAddr = (a: string, b: string) => { const p = parseAddr(a)!, q = parseAddr(b)!; return p[0] - q[0] || p[1] - q[1]; };
const dedupe = (l: string[]) => [...new Set(l)].sort(byAddr);
