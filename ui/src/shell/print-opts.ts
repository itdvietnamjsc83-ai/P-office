/* =====================================================================
   Tùy chọn in dùng chung (bảng In ở trang Tệp của Writer, Sheet, Slide):
   phạm vi trang, số bản / theo bộ, in một mặt / hai mặt (lật cạnh dài,
   cạnh ngắn, thủ công), nhiều trang trên một tờ.
   In hai mặt: phần mềm tự chèn trang trắng để trang mang số lẻ mở đầu một
   dãy số (trang số 1 sau trang bìa, section bắt đầu lại số trang…) luôn in ở
   MẶT TRƯỚC của tờ mới – như sách đóng quyển.
   ===================================================================== */

export type Duplex = 'one' | 'long' | 'short' | 'manual';
export type PrintRange = 'all' | 'cur' | 'custom' | 'odd' | 'even';
export type PerSheet = 1 | 2 | 4 | 6 | 9 | 16;
export interface PrintOpts {
  copies: number;
  collate: boolean;
  range: PrintRange;
  /** phạm vi tùy chỉnh: "1-3, 5, p2s3, s4" */
  pages: string;
  duplex: Duplex;
  /** hai mặt: trang số lẻ mở đầu dãy số luôn ở mặt trước (tự chèn trang trắng) */
  oddFront: boolean;
  perSheet: PerSheet;
  /** in hai mặt thủ công: lượt mặt sau in ngược thứ tự (tùy cách máy in trả giấy) */
  backReverse: boolean;
  /** bản cài đặt: tên máy in thật đã chọn (không có: hộp thoại in của hệ thống) */
  printer?: string;
  /** Màu in: theo cài đặt của máy in (mặc định), luôn in màu, hoặc in đen trắng (chữ in màu đen như Word với máy in đen trắng) */
  color?: 'auto' | 'color' | 'mono';
  /** kết quả đã tính khi in: có in đen trắng không (theo color + cài đặt máy in đang chọn) */
  mono?: boolean;
}
export const DEFAULT_PRINT_OPTS: PrintOpts = { copies: 1, collate: true, range: 'all', pages: '', duplex: 'one', oddFront: true, perSheet: 1, backReverse: false };

/** Thông tin từng trang để chọn phạm vi và căn mặt trước/sau */
export interface PageMeta {
  /** số trang in trên trang (không có: trang bìa / trang không đánh số) */
  n?: number;
  /** nhãn hiển thị (vd. "ii", "3") */
  label?: string;
  /** số thứ tự section (từ 1, như Word "p2s3") và số thứ tự trang trong section (từ 1) */
  sec?: number;
  secPage?: number;
  /** trang đang có con trỏ */
  cur?: boolean;
}

/** Một mặt giấy: các trang đặt lên (chỉ số trong danh sách trang; -1 = trang trắng) */
export interface Side {
  pages: number[];
  side: 'one' | 'front' | 'back';
  /** tờ thứ mấy (từ 1) */
  sheet: number;
  /** trang trắng do phần mềm chèn: 'align' để trang số lẻ ở mặt trước, 'pad' để bản sau bắt đầu tờ mới */
  blank?: 'align' | 'pad';
}
export interface Arranged {
  sides: Side[];
  /** khổ tờ giấy (mm) – xoay ngang/dọc khi in 2 hoặc 6 trang/tờ */
  wMm: number; hMm: number;
  cols: number; rows: number; scale: number;
  /** số trang trắng đã tự chèn để căn mặt trước (một bản) */
  aligned: number;
  /** số trang được chọn (một bản) */
  count: number;
  error?: string;
}

const tokRe = /^p(\d+)s(\d+)$/i;
/** Chọn các trang theo phạm vi; trả về chỉ số trang hoặc lỗi */
export function selectPages(meta: PageMeta[], o: Pick<PrintOpts, 'range' | 'pages'>): { idx: number[]; error?: string } {
  const all = meta.map((_m, i) => i);
  const parity = (i: number) => (meta[i].n ?? i + 1) % 2;
  switch (o.range) {
    case 'cur': { const c = meta.findIndex((m) => m.cur); return { idx: [c >= 0 ? c : 0].filter((i) => i < meta.length) }; }
    case 'odd': return { idx: all.filter((i) => parity(i) === 1) };
    case 'even': return { idx: all.filter((i) => parity(i) === 0) };
    case 'custom': return parsePages(o.pages, meta);
    default: return { idx: all };
  }
}

/** Phân tích "1-3, 5, p2s3, p1s2-p3s2, s4": số thường = số in trên trang (nếu không trùng), không thì thứ tự trang */
export function parsePages(s: string, meta: PageMeta[]): { idx: number[]; error?: string } {
  const nums = meta.map((m) => m.n).filter((n): n is number => n !== undefined);
  const unique = new Set(nums).size === nums.length;
  const one = (t: string): number | undefined => {
    const m = tokRe.exec(t);
    if (m) { const i = meta.findIndex((x) => x.secPage === +m[1] && x.sec === +m[2]); return i >= 0 ? i : undefined; }
    if (!/^\d+$/.test(t)) return undefined;
    const n = +t;
    if (unique && nums.length) { const i = meta.findIndex((x) => x.n === n); return i >= 0 ? i : undefined; }
    return n >= 1 && n <= meta.length ? n - 1 : undefined;
  };
  const out: number[] = [];
  const toks = s.split(/[,;]/).map((t) => t.trim().replace(/\s+/g, '')).filter(Boolean);
  if (!toks.length) return { idx: [], error: 'Nhập trang cần in, ví dụ 1-3, 5' };
  for (const t of toks) {
    const sm = /^s(\d+)$/i.exec(t);
    if (sm) {
      const ks = meta.map((m, i) => (m.sec === +sm[1] ? i : -1)).filter((i) => i >= 0);
      if (!ks.length) return { idx: [], error: `Không có section ${sm[1]}` };
      out.push(...ks); continue;
    }
    const [a, b, ...rest] = t.split('-');
    if (rest.length) return { idx: [], error: `Không hiểu "${t}"` };
    const ia = one(a), ib = b === undefined ? ia : b === '' ? meta.length - 1 : one(b);
    if (ia === undefined || ib === undefined) return { idx: [], error: `Không có trang "${t}"` };
    for (let i = Math.min(ia, ib); i <= Math.max(ia, ib); i++) out.push(i);
  }
  return { idx: out };
}

/** Lưới trang trên một tờ và khổ tờ */
export function nupGrid(pw: number, ph: number, per: PerSheet): { wMm: number; hMm: number; cols: number; rows: number; scale: number } {
  if (per === 1) return { wMm: pw, hMm: ph, cols: 1, rows: 1, scale: 1 };
  const rot = per === 2 || per === 6; // 2 và 6 trang/tờ: xoay tờ giấy để các trang to nhất
  const wMm = rot ? ph : pw, hMm = rot ? pw : ph;
  const [a, b] = per === 2 ? [2, 1] : per === 4 ? [2, 2] : per === 6 ? [3, 2] : per === 9 ? [3, 3] : [4, 4];
  const fit = (c: number, r: number) => Math.min(wMm / c / pw, hMm / r / ph);
  const [cols, rows] = fit(a, b) >= fit(b, a) ? [a, b] : [b, a];
  return { wMm, hMm, cols, rows, scale: fit(cols, rows) * 0.96 };
}

/** Xếp trang lên các mặt giấy theo tùy chọn in */
export function arrange(meta: PageMeta[], pw: number, ph: number, o: PrintOpts): Arranged {
  const g = nupGrid(pw, ph, o.perSheet);
  const sel = selectPages(meta, o);
  const duplex = o.duplex !== 'one';
  // 1) dãy mặt giấy của một bản (một trang/tờ: chèn trang trắng căn mặt trước)
  type Raw = { pages: number[]; blank?: 'align' | 'pad' };
  const seq: Raw[] = [];
  let aligned = 0;
  if (o.perSheet === 1) {
    let prev: number | undefined;
    sel.idx.forEach((i, k) => {
      const n = meta[i].n;
      const startsRun = k === 0 || n === undefined || prev === undefined || meta[prev].n === undefined || n !== (meta[prev].n as number) + 1;
      if (duplex && o.oddFront && n !== undefined && n % 2 === 1 && seq.length % 2 === 1 && startsRun) { seq.push({ pages: [-1], blank: 'align' }); aligned++; }
      seq.push({ pages: [i] });
      prev = i;
    });
  } else {
    const per = o.perSheet;
    for (let k = 0; k < sel.idx.length; k += per) seq.push({ pages: sel.idx.slice(k, k + per) });
  }
  if (duplex && seq.length % 2 === 1) seq.push({ pages: [-1], blank: 'pad' }); // bản sau bắt đầu ở tờ mới
  // 2) số bản: theo bộ → lặp cả dãy; không theo bộ → lặp từng tờ
  const unit = duplex ? 2 : 1;
  const groups: Raw[][] = [];
  for (let k = 0; k < seq.length; k += unit) groups.push(seq.slice(k, k + unit));
  const copies = Math.max(1, Math.min(999, Math.floor(o.copies) || 1));
  const out: Raw[] = [];
  if (o.collate) for (let c = 0; c < copies; c++) out.push(...seq);
  else groups.forEach((gp) => { for (let c = 0; c < copies; c++) out.push(...gp); });
  const sides: Side[] = out.map((r, k) => ({ ...r, side: duplex ? (k % 2 ? 'back' : 'front') : 'one', sheet: duplex ? Math.floor(k / 2) + 1 : k + 1 }));
  return { sides, ...g, aligned, count: sel.idx.length, error: sel.error };
}

/** In hai mặt thủ công: lượt 1 mặt trước, lượt 2 mặt sau (có thể ngược thứ tự) */
export function manualPasses(a: Arranged, o: PrintOpts): [Side[], Side[]] {
  const fronts = a.sides.filter((s) => s.side === 'front');
  const backs = a.sides.filter((s) => s.side === 'back');
  return [fronts, o.backReverse ? backs.reverse() : backs];
}

/** HTML một mặt giấy: một trang hoặc lưới nhiều trang thu nhỏ */
export function sideHtml(s: Side, pages: string[], a: Pick<Arranged, 'cols' | 'rows' | 'scale' | 'wMm' | 'hMm'>, pw: number, ph: number, sizes?: PageSizes): string {
  if (a.cols * a.rows === 1) return s.pages[0] >= 0 ? pages[s.pages[0]] ?? '' : '';
  const cw = a.wMm / a.cols, rh = a.hMm / a.rows;
  return s.pages.map((i, k) => {
    // trang khác khổ (trang ngang xen trang dọc): thu theo khổ riêng cho vừa ô
    const sz = i >= 0 ? sizes?.[i] : null;
    const qw = sz?.[0] ?? pw, qh = sz?.[1] ?? ph;
    const sc = sz ? Math.min(cw / qw, rh / qh) * 0.96 : a.scale;
    const w = qw * sc, h = qh * sc;
    const x = (k % a.cols) * cw + (cw - w) / 2, y = Math.floor(k / a.cols) * rh + (rh - h) / 2;
    const f = (v: number) => Math.round(v * 100) / 100;
    return `<div class="po-cell" style="position:absolute;left:${f(x)}mm;top:${f(y)}mm;width:${f(qw)}mm;height:${f(qh)}mm;overflow:hidden;background:#fff;transform:scale(${f(sc * 1000) / 1000});transform-origin:0 0;outline:0.3mm solid #d1d5db">${i >= 0 ? pages[i] ?? '' : ''}</div>`;
  }).join('');
}
/** khổ riêng (mm) của từng trang – null: khổ chung của lệnh in */
export type PageSizes = ([number, number] | null | undefined)[];
/** khổ (mm) của từng mặt giấy khi in một trang/tờ: mặt mang khổ của trang in trên đó */
export function sideSizes(sides: Side[], a: Pick<Arranged, 'cols' | 'rows'>, sizes?: PageSizes): PageSizes | undefined {
  if (!sizes?.some(Boolean) || a.cols * a.rows !== 1) return undefined;
  return sides.map((sd) => (sd.pages[0] >= 0 ? sizes[sd.pages[0]] ?? null : null));
}

const KEY = 'poffice.print.opts';
/** Tùy chọn in nhớ giữa các lần (không nhớ số bản và phạm vi trang) */
export function loadPrintOpts(): PrintOpts {
  try {
    const o = JSON.parse(localStorage.getItem(KEY) ?? '{}') as Partial<PrintOpts>;
    return { ...DEFAULT_PRINT_OPTS, duplex: o.duplex ?? 'one', oddFront: o.oddFront ?? true, perSheet: o.perSheet ?? 1, backReverse: !!o.backReverse, collate: o.collate ?? true, color: o.color ?? 'auto' };
  } catch { return { ...DEFAULT_PRINT_OPTS }; }
}
export function savePrintOpts(o: PrintOpts) {
  try { localStorage.setItem(KEY, JSON.stringify({ duplex: o.duplex, oddFront: o.oddFront, perSheet: o.perSheet, backReverse: o.backReverse, collate: o.collate, color: o.color })); } catch { /* bỏ qua */ }
}
