/* Ngôn ngữ giao diện (Tệp › Tùy chọn). Mã nguồn viết chữ tiếng Việt; khi chọn tiếng Anh, i18n/jsx-runtime.ts dịch mọi chữ và gợi ý ngay lúc
   dựng phần tử giao diện bằng từ điển en.json. Nội dung tài liệu (ô, trang chiếu, văn bản, tên tệp) không dịch: xem CONTENT ở jsx-runtime.ts và
   các tệp ghi "@jsxImportSource react" ở đầu. Chữ đặt thẳng vào DOM hoặc hộp thoại của hệ điều hành thì gọi t().
   Khóa có biến viết {0}, {1}…; scripts/i18n-extract.mjs gom khóa, kiểm thử i18n.test.ts báo chuỗi mới chưa có bản dịch. */
export type Lang = 'vi' | 'en';
const KEY = 'poffice.lang';
const read = (): Lang => { try { return localStorage.getItem(KEY) === 'en' ? 'en' : 'vi'; } catch { return 'vi'; } };
/** ngôn ngữ của lần mở này; đổi ở Tùy chọn thì có hiệu lực từ lần mở sau (như Office), để không phải dựng lại tài liệu đang mở */
let cur: Lang = 'vi';
export const lang = () => cur;
export const savedLang = read;
export const saveLang = (l: Lang) => { try { localStorage.setItem(KEY, l); } catch { /* không lưu được: giữ tiếng Việt */ } };

const VI = /[àáảãạăằắẳẵặâầấẩẫậđèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵ]/i;
/* chữ tiếng Việt không dấu hay gặp trên giao diện, đứng cạnh số hoặc ký hiệu: "Trang 1 / 3", "2 trang", "Sau: 6 pt" */
const PLAIN = /(^|[^\p{L}])([Tt]rang|[Cc]ho|[Ss]au|[Tt]rong|[Kk]hi|[Tt]heo|[Xx]em|[Kk]hung|[Nn]gang|[Tt]hanh|[Cc]hung|[Gg]hi|[Tt]hay)(?![\p{L}])/u;
const needs = (s: string) => VI.test(s) || PLAIN.test(s);
const HOLE = /\{(\d)\}/;
type Pat = { re: RegExp; ids: number[]; out: string; w: number };
type Shape = { lits: (string | null)[]; out: string };
let exact = new Map<string, string>();
let heads = new Map<string, Pat[]>(); // mẫu mở đầu bằng chữ: tra theo 2 ký tự đầu
let loose: Pat[] = []; // mẫu mở đầu bằng biến
let shapes = new Map<string, Shape[]>(); // chữ JSX xen phần tử: tra theo số phần + vị trí + phần chữ đầu tiên
const memo = new Map<string, string>();

/** s: câu và mẫu chuỗi; j: câu có biến chỉ nằm trong thẻ JSX – chỉ khớp theo các phần tử con, không dò trên chuỗi để khỏi dịch nhầm chữ của người dùng */
export type Dict = { s: Record<string, string>; j: Record<string, string> };
const N = '([\\s\\S]*?)', NUM = '(\\W*\\d[\\d.,%\u202f\u00a0]*)';
const letters = (s: string) => s.replace(/\{\d\}/g, '').match(/\p{L}/gu)?.length ?? 0;
export function setDict(d: Dict) {
  exact = new Map(); heads = new Map(); loose = []; shapes = new Map(); memo.clear();
  const all: [string, string, boolean][] = [];
  // look() cắt khoảng trắng hai đầu rồi mới dò, nên mẫu nào có khoảng trắng ở mép ghi thêm bản đã cắt
  for (const [k, v] of Object.entries(d.s)) { all.push([k, v, false]); const a = k.trim(); if (a !== k && !(a in d.s)) all.push([a, v.trim(), false]); }
  for (const [k, v] of Object.entries(d.j)) all.push([k, v, true]);
  for (const [k, v, jsx] of all) {
    if (!HOLE.test(k)) { exact.set(k, v); continue; }
    const seg = k.split(/(\{\d\})/).filter((x) => x !== ''), ids: number[] = [], h = k.slice(0, 2), free = seg[0].startsWith('{') || HOLE.test(k.slice(0, 4));
    // mẫu mở đầu bằng biến mà ít chữ cố định ({0} đầu, {0} trang): biến đầu phải là số, để không nuốt câu khác; trừ mẫu có ngoặc hoặc "của"
    const num = free && letters(k) < 10 && !/\(| của /.test(k);
    const src = seg.map((x) => { const m = /^\{(\d)\}$/.exec(x); if (!m) return x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); ids.push(+m[1]); return num && ids.length === 1 ? NUM : N; }).join('');
    const pat = { re: new RegExp('^' + src + '$'), ids, out: v, w: letters(k) };
    if (jsx) { /* chỉ khớp theo phần tử con */ } else if (free) loose.push(pat); else heads.set(h, [...(heads.get(h) ?? []), pat]);
    const lits = seg.map((x) => (/^\{\d\}$/.test(x) ? null : x)), i = lits.findIndex((x) => x !== null);
    if (i >= 0) { const key = lits.length + '|' + i + '|' + lits[i]; shapes.set(key, [...(shapes.get(key) ?? []), { lits, out: v }]); }
  }
  // mẫu nhiều chữ cố định thử trước để không bị mẫu ngắn hơn nuốt
  loose.sort((a, b) => b.w - a.w); heads.forEach((l) => l.sort((a, b) => b.w - a.w));
}

const fill = (list: Pat[], s: string, deep: number) => {
  for (const p of list) {
    const m = p.re.exec(s); if (!m) continue;
    let ok = true;
    const r = p.out.replace(/(“|")?\{(\d)\}/g, (_, q: string | undefined, n: string) => {
      const v = m[p.ids.indexOf(+n) + 1] ?? ''; if (q) return q + v; // trong ngoặc kép là chữ của người dùng
      const w = look(v, deep + 1); if (p.w < 10 && (VI.test(w) || v.includes(' · '))) ok = false; // mẫu quá ngắn chỉ nhận khi phần còn lại cũng dịch được, tránh câu nửa Anh nửa Việt
      return w;
    });
    if (ok) return r;
  }
  return null;
};
/** câu ghép từ nhiều nhãn: "Dán (Ctrl+V)", "★ Mờ dần", "Kiểu: Đậm; Cỡ 13" – tách ở dấu mạnh trước rồi tới dấu nhẹ, chỉ nhận khi mọi phần đều
    dịch được; phần nằm trong ngoặc kép là chữ của người dùng (tên kiểu, tên trang tính…) nên giữ nguyên */
const SEPS = [/(\s+[—–]\s+)/, /(\s*\n+\s*)/, /(\s+[·|]\s+)/, /(\s*›\s*)/, /(;\s+)/, /(:\s+)/, /(\s*[–—·;:›|★▲▼•/()“”"\n]+\s*|, | - )/];
const parts = (s: string, deep: number) => {
  for (const sep of SEPS) {
    const l = s.split(sep); if (l.length < 3) continue;
    let ok = true;
    for (let i = 0; i < l.length && ok; i += 2) {
      if (!needs(l[i]) || (/[“"]\s*$/.test(l[i - 1] ?? '') && /^\s*[”"]/.test(l[i + 1] ?? ''))) continue;
      const r = look(l[i], deep + 1); if (r === l[i] || needs(r)) ok = false; else l[i] = r;
    }
    if (ok) return l.join('');
  }
  return null;
};
function look(s: string, deep: number): string {
  const hit = exact.get(s); if (hit !== undefined) return hit;
  if (!needs(s)) return s;
  const a = s.trimStart(), b = a.trimEnd();
  if (b.length !== s.length) { const r = look(b, deep); return r === b ? s : s.slice(0, s.length - a.length) + r + a.slice(b.length); }
  if (deep > 3) return s;
  if (s.endsWith(' – tùy chọn')) { const r = look(s.slice(0, -11), deep + 1); if (r !== s.slice(0, -11)) return r + ' – options'; } // nút mũi tên cạnh lệnh
  const sc = /^([\s\S]+?)( \([^()]*\))$/.exec(s), sh = sc && exact.get(sc[1]); if (sc && sh !== undefined && !VI.test(sc[2])) return sh + sc[2]; // gợi ý kèm phím tắt
  return (s.length < 600 ? parts(s, deep) : null) ?? fill(heads.get(s.slice(0, 2)) ?? [], s, deep) ?? fill(loose, s, deep) ?? s;
}
/** chữ này có thể bị dịch không: có dấu tiếng Việt, hoặc trùng một nhãn không dấu (Trang, Trong…) */
export const maybe = (s: string) => needs(s) || exact.has(s);
/** dịch một câu của giao diện; không có bản dịch thì giữ nguyên */
export function t(s: string): string {
  if (cur === 'vi' || !s) return s;
  const c = memo.get(s); if (c !== undefined) return c;
  const r = look(s, 0); if (memo.size > 8000) memo.clear(); memo.set(s, r); return r;
}
/** dịch danh sách phần tử con: chữ xen biến, xen thẻ (Đã chọn {0} ô) dịch cả câu, đổi được thứ tự; còn lại dịch từng chữ */
export function tKids(kids: unknown[]): unknown[] {
  if (cur === 'vi') return kids;
  const one = (x: unknown) => (typeof x === 'string' ? t(x) : Array.isArray(x) && x.some((y) => typeof y === 'string') ? tKids(x) : x);
  for (let i = 0; i < kids.length; i++) {
    const k = kids[i]; if (typeof k !== 'string') continue;
    const sh = shapes.get(kids.length + '|' + i + '|' + k)?.find((c) => c.lits.every((l, n) => l === null || l === kids[n]));
    if (!sh || !kids.some((x, n) => sh.lits[n] === null && x !== null && x !== undefined && x !== false && x !== '')) continue; // biến đều trống: chỉ là một nhãn
    const holes = kids.filter((_, n) => sh.lits[n] === null).map(one);
    return sh.out.split(/(\{\d\})/).filter((x) => x !== '').map((x) => { const m = /^\{(\d)\}$/.exec(x); return m ? holes[+m[1]] : x; });
  }
  let out = kids; // giữ nguyên mảng khi không có gì đổi
  for (let i = 0; i < kids.length; i++) { const v = one(kids[i]); if (v !== kids[i]) { if (out === kids) out = kids.slice(); out[i] = v; } }
  return out;
}
/** giữ thuộc tính lang="vi" của trang: đổi lang làm trình duyệt chọn mẫu chữ, soát lỗi khác đi trong tài liệu */
export async function startLang() {
  if (read() !== 'en') return;
  try { setDict((await import('./en.json')).default as Dict); cur = 'en'; document.documentElement.dataset.lang = 'en'; } catch { /* thiếu từ điển: giữ tiếng Việt */ }
}
/** nhãn tiếng Việt giống nhau nhưng tiếng Anh khác nhau theo chỗ dùng (Sắp xếp: Sort, Arrange) */
export const pick = (vi: string, en: string) => (cur === 'en' ? en : vi);
/** chỉ cho kiểm thử */
export const forceLang = (l: Lang) => { cur = l; memo.clear(); };
