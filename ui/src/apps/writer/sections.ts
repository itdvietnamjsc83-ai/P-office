/* =====================================================================
   Section của thân tài liệu: đầu/chân trang, "Liên kết với trước",
   đánh số trang theo từng section (như Word).

   Quy ước lưu:
   - Section i (trừ section cuối) lưu trên dấu ngắt section KẾT THÚC nó
     (.brk[data-brk^="sec"]): data-sect = sectPr gốc của Word, data-hf =
     SecData (JSON), data-hf0 = chữ ký lúc mở tệp (để giữ nguyên XML gốc
     nếu không đổi).
   - Section cuối dùng trạng thái chung của Writer: hf + setup.diffFirst
     + setup.hfLink + setup.pnLast.
   - Section 0 đánh số theo setup.start / setup.numFmt (ô "Bắt đầu từ" cũ).
   Liên kết theo từng ô (trái/giữa/phải) của đầu trang và chân trang:
   ô liên kết lấy nội dung của section trước (lần ngược tới section có nội
   dung riêng). Sửa ô liên kết = sửa ô nguồn (như Word).
   ===================================================================== */
import type { HF, HFAll, HfDeco, Slots } from './docx-common';
import type { PageSetup, PnPos } from './layout';

export type HfPart = 'hdr' | 'ftr';
export type HfVariant = keyof HFAll;
export type Tri = [boolean, boolean, boolean];
export type SecLink = { hdr: Tri; ftr: Tri };
export type SecPn = { restart: boolean; start: number; fmt: PageSetup['numFmt']; /** kèm số chương: cấp đề mục, dấu phân cách */ chap?: { l: number; s: string } };
export type SecData = { hf: HFAll; link: SecLink; pn: SecPn; first: boolean };

export const VARIANTS: HfVariant[] = ['def', 'first', 'even'];
export const linkAll = (): SecLink => ({ hdr: [true, true, true], ftr: [true, true, true] });
export const linkNone = (): SecLink => ({ hdr: [false, false, false], ftr: [false, false, false] });
export const cloneHF = (h: HFAll): HFAll => JSON.parse(JSON.stringify(h)) as HFAll;
const FMTS = ['1', 'i', 'I', 'a', 'A'];

/** Đọc SecData từ dấu ngắt section (null nếu chưa có/hỏng) */
export function readSecData(el: Element | null): SecData | null {
  const raw = el?.getAttribute('data-hf');
  if (!raw) return null;
  try {
    const d = JSON.parse(raw) as Partial<SecData>;
    if (!d.hf?.def?.hdr || !d.hf.def.ftr) return null;
    const tri = (x: unknown, dv: boolean): Tri => (Array.isArray(x) && x.length === 3 ? (x.map(Boolean) as Tri) : [dv, dv, dv]);
    const fix = (h: HF | undefined): HF => h?.hdr && h.ftr ? { hdr: [...h.hdr] as Slots, ftr: [...h.ftr] as Slots, hs: h.hs ?? 'plain', fs: h.fs ?? 'plain', ...(h.hx ? { hx: h.hx } : {}), ...(h.fx ? { fx: h.fx } : {}) } : { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' };
    return {
      hf: { def: fix(d.hf.def), first: fix(d.hf.first), even: fix(d.hf.even) },
      link: { hdr: tri(d.link?.hdr, true), ftr: tri(d.link?.ftr, true) },
      pn: { restart: !!d.pn?.restart, start: Number.isFinite(d.pn?.start) ? Math.max(0, Math.round(d.pn!.start)) : 1, fmt: FMTS.includes(d.pn?.fmt as string) ? d.pn!.fmt : '1', ...(d.pn?.chap?.l ? { chap: { l: +d.pn.chap.l, s: String(d.pn.chap.s ?? '-') } } : {}) },
      first: !!d.first,
    };
  } catch { return null; }
}
export const writeSecData = (el: Element, d: SecData) => el.setAttribute('data-hf', JSON.stringify(d));

/** Danh sách section: dữ liệu trên các dấu ngắt + section cuối từ trạng thái chung */
export function buildSecs(brk: (SecData | null)[], hf: HFAll, setup: PageSetup): SecData[] {
  const n = brk.length;
  const cont: SecPn = { restart: false, start: 1, fmt: setup.numFmt };
  // dấu ngắt chưa có dữ liệu (tài liệu cũ): theo đầu/chân trang chung, liên kết với trước
  const secs: SecData[] = brk.map((d) => d ?? { hf: cloneHF(hf), link: linkAll(), pn: { ...cont }, first: setup.diffFirst });
  secs.push({ hf, link: n ? setup.hfLink ?? linkAll() : linkNone(), pn: n ? setup.pnLast ?? { ...cont } : { ...cont }, first: setup.diffFirst });
  secs[0] = { ...secs[0], link: linkNone(), pn: { restart: true, start: setup.start, fmt: setup.numFmt, ...(setup.pnChap ? { chap: setup.pnChap } : {}) } };
  return secs;
}

/* Bảng section nguồn tính một lượt cho cả danh sách: tài liệu trộn thư có vài nghìn section liên kết nối nhau, lần ngược từng ô của từng
   trang mất hàng chục giây. Khóa theo mảng secs, dựng lại khi phần tử bị thay */
type SrcTab = { of: SecData[]; src: Record<HfPart, [number, number, number]>[]; sty: Record<HfPart, number>[] };
const SRC = new WeakMap<SecData[], SrcTab>();
function srcTab(secs: SecData[]): SrcTab {
  const c = SRC.get(secs); if (c && c.of.length === secs.length && c.of[0] === secs[0] && c.of[secs.length - 1] === secs[secs.length - 1]) return c;
  const t: SrcTab = { of: secs.slice(), src: [], sty: [] };
  secs.forEach((d, i) => {
    const up = (p: HfPart) => d.link[p].map((l, s) => (i && l ? t.src[i - 1][p][s] : i)) as [number, number, number], st = (p: HfPart) => (i && d.link[p].every(Boolean) ? t.sty[i - 1][p] : i);
    t.src.push({ hdr: up('hdr'), ftr: up('ftr') }); t.sty.push({ hdr: st('hdr'), ftr: st('ftr') });
  });
  SRC.set(secs, t);
  return t;
}
/** Section nguồn của một ô (lần ngược khi ô đang liên kết với trước) */
export const srcOf = (secs: SecData[], i: number, part: HfPart, s: number): number => (secs.length ? srcTab(secs).src[Math.max(0, Math.min(i, secs.length - 1))][part][s] : 0);
/** Section nguồn của kiểu trình bày (đường kẻ/dải màu) của phần: chỉ liên kết khi cả 3 ô đều liên kết */
export const styleSrcOf = (secs: SecData[], i: number, part: HfPart): number => (secs.length ? srcTab(secs).sty[Math.max(0, Math.min(i, secs.length - 1))][part] : 0);
/** Đầu/chân trang hiệu lực của section i (đã giải liên kết) */
export function effHF(secs: SecData[], i: number): HFAll {
  const out = {} as HFAll;
  for (const v of VARIANTS) {
    const slot = (part: HfPart) => [0, 1, 2].map((s) => secs[srcOf(secs, i, part, s)].hf[v][part][s] ?? '') as Slots;
    const a = secs[styleSrcOf(secs, i, 'hdr')].hf[v], b = secs[styleSrcOf(secs, i, 'ftr')].hf[v];
    out[v] = { hdr: slot('hdr'), ftr: slot('ftr'), hs: a.hs, fs: b.fs, ...(a.hx ? { hx: a.hx } : {}), ...(b.fx ? { fx: b.fx } : {}) };
  }
  return out;
}

/** Số trang của từng trang (theo section: tiếp nối hoặc bắt đầu lại) */
export function pageNumbers(pages: { sec: number; first: boolean }[], secs: SecData[]): { n: number; fmt: PageSetup['numFmt']; chap?: SecPn['chap'] }[] {
  let prev = 0;
  return pages.map((p, k) => {
    const sd = secs[Math.min(p.sec, secs.length - 1)] ?? secs[0];
    const n = k === 0 ? sd.pn.start : p.first && (p.sec === 0 || sd.pn.restart) ? sd.pn.start : prev + 1;
    prev = n;
    return { n, fmt: sd.pn.fmt, chap: sd.pn.chap };
  });
}

/** Khóa nội dung một phần (đầu hoặc chân trang) của một loại trang: 3 ô + kiểu trình bày */
export const partKey = (h: HF, part: HfPart) => { const x = part === 'hdr' ? h.hx : h.fx; return JSON.stringify([h[part], part === 'hdr' ? h.hs : h.fs, ...(x ? [x] : [])]); };
/** đặt kiểu trình bày của một phần (kèm dải nền, đường kẻ riêng nếu có) */
export function setHfStyle(h: HF, part: HfPart, st: HF['hs'], x?: HfDeco) {
  if (part === 'hdr') { h.hs = st; if (x) h.hx = x; else delete h.hx; } else { h.fs = st; if (x) h.fx = x; else delete h.fx; }
}
export function secKeys(eff: HFAll, types: string[], pnPos?: PnPos | null): Record<string, string> {
  const k: Record<string, string> = {};
  for (const T of types) {
    const h = T === 'first' ? eff.first : T === 'even' ? eff.even : eff.def;
    // số trang vị trí tùy chỉnh ghi trong phần đầu trang → thuộc khóa của đầu trang
    k[T + '|hdr'] = partKey(h, 'hdr') + (pnPos ? JSON.stringify(pnPos) : '');
    k[T + '|ftr'] = partKey(h, 'ftr');
  }
  return k;
}
/** Đánh số trang ghi ra DOCX: section 0 chỉ ghi "bắt đầu từ" khi khác 1 hoặc có trang bìa đứng trước */
export const secPn = (secs: SecData[], i: number, hasCover: boolean): SecPn => (i === 0 ? { ...secs[0].pn, restart: secs[0].pn.start !== 1 || hasCover } : secs[i].pn);
/** Chữ ký section lúc mở tệp (data-hf0 / hfSig0): khóa từng phần + cờ trang đầu, số trang */
export const secSig = (secs: SecData[], i: number, types: string[], hasCover = false, pnPos?: PnPos | null): string =>
  JSON.stringify({ k: secKeys(effHF(secs, i), types, pnPos), m: JSON.stringify({ f: secs[i].first, p: secPn(secs, i, hasCover) }) });
export function parseSig(s: string | null | undefined): { k: Record<string, string>; m: string } | null {
  if (!s) return null;
  try { const o = JSON.parse(s); return o && typeof o.k === 'object' && typeof o.m === 'string' ? o : null; } catch { return null; }
}

/** Loại đầu/chân trang cần ghi trong DOCX: mặc định; trang đầu nếu có section dùng "Trang đầu khác"; trang chẵn nếu bật chẵn/lẻ */
export const hfTypes = (secs: SecData[], setup: PageSetup): string[] => ['default', ...(secs.some((s) => s.first) ? ['first'] : []), ...(setup.diffOddEven ? ['even'] : [])];
