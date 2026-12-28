/* Chuỗi điền khi kéo ô vuông ở góc vùng chọn, như Excel:
   - số: từ hai số trở lên thì nối tiếp theo xu hướng; một số thì chép lại
   - ngày: một ngày thì tăng từng ngày; nhiều ngày thì theo bước ngày, bước tháng hoặc bước năm
   - chữ có số ở cuối hoặc ở đầu (NV001, Quý 1, 1 tháng): tăng số, giữ các số 0 đứng trước
   - thứ trong tuần, tên tháng viết bằng chữ: đi vòng
   - phần còn lại chép lại theo chu kỳ */
import { fromSerial, parseDate, toSerial } from '../formula';

const pad = (n: number, w: number) => String(n).padStart(w, '0');
const LISTS = [
  ['Thứ Hai', 'Thứ Ba', 'Thứ Tư', 'Thứ Năm', 'Thứ Sáu', 'Thứ Bảy', 'Chủ Nhật'],
  ['Tháng Một', 'Tháng Hai', 'Tháng Ba', 'Tháng Tư', 'Tháng Năm', 'Tháng Sáu', 'Tháng Bảy', 'Tháng Tám', 'Tháng Chín', 'Tháng Mười', 'Tháng Mười Một', 'Tháng Mười Hai'],
];
type Item = { k: 'num'; n: number } | { k: 'date'; n: number; txt: boolean } | { k: 'seq'; pre: string; n: number; w: number; suf: string } | { k: 'list'; li: number; n: number } | { k: 'copy' };

function read(v: string, isDate: boolean): Item {
  if (v === '' || v.startsWith('=')) return { k: 'copy' };
  const d = parseDate(v); if (d !== null) return { k: 'date', n: d, txt: true };
  if (/^-?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(v)) return isDate ? { k: 'date', n: Number(v), txt: false } : { k: 'num', n: Number(v) };
  for (let li = 0; li < LISTS.length; li++) { const n = LISTS[li].findIndex((x) => x.toLowerCase() === v.trim().toLowerCase()); if (n >= 0) return { k: 'list', li, n }; }
  let m = /^(.*?)(\d{1,15})$/s.exec(v); if (m) return { k: 'seq', pre: m[1], n: +m[2], w: m[2].length, suf: '' };
  m = /^('?)(\d{1,15})(\s.+)$/s.exec(v); if (m) return { k: 'seq', pre: m[1], n: +m[2], w: m[2].length, suf: m[3] };
  return { k: 'copy' };
}
const sameRun = (a: Item, b: Item) => a.k === b.k && (a.k !== 'seq' || (a.pre === (b as typeof a).pre && a.suf === (b as typeof a).suf)) && (a.k !== 'list' || a.li === (b as typeof a).li);
/** giá trị thứ x (0 là ô đầu nguồn, số âm khi điền ngược lên) của một dãy số theo đường thẳng gần nhất */
function trend(y: number[], x: number): number {
  const n = y.length; if (n === 1) return y[0];
  const mx = (n - 1) / 2, my = y.reduce((s, v) => s + v, 0) / n;
  let a = 0, b = 0; y.forEach((v, i) => { a += (i - mx) * (v - my); b += (i - mx) ** 2; });
  return +(my + (a / b) * (x - mx)).toPrecision(15);
}
const dstr = (n: number) => { const d = fromSerial(n); return `${pad(d.getUTCDate(), 2)}/${pad(d.getUTCMonth() + 1, 2)}/${d.getUTCFullYear()}`; };
function dateAt(y: number[], x: number): number {
  if (y.length === 1) return y[0] + x;
  const D = y.map(fromSerial), mon = D.map((d) => d.getUTCFullYear() * 12 + d.getUTCMonth()), day = D[0].getUTCDate();
  const last = (k: number) => new Date(Date.UTC(Math.floor(k / 12), (k % 12) + 1, 0)).getUTCDate();
  const eom = D.every((d, i) => d.getUTCDate() === last(mon[i])), step = mon[1] - mon[0];
  if (step !== 0 && y.every((v) => Number.isInteger(v)) && (eom || D.every((d) => d.getUTCDate() === day)) && mon.every((v, i) => v === mon[0] + step * i)) {
    const k = mon[0] + step * x; return toSerial(Math.floor(k / 12), (((k % 12) + 12) % 12) + 1, eom ? last(k) : Math.min(day, last(k)));
  }
  return trend(y, x);
}

/** Cách điền (nút Tùy chọn điền): auto = tự đoán; copy = chép lại; series = luôn nối tiếp (một số cũng tăng 1);
    wday, month, year = ngày tăng theo ngày làm việc, tháng, năm */
export type SeriesMode = 'auto' | 'copy' | 'series' | 'wday' | 'month' | 'year';
const addDate = (n: number, k: number, unit: 'wday' | 'month' | 'year'): number => {
  if (unit === 'wday') {
    let v = Math.floor(n); const st = k < 0 ? -1 : 1;
    for (let i = Math.abs(k); i > 0;) { v += st; const d = fromSerial(v).getUTCDay(); if (d !== 0 && d !== 6) i--; }
    return v + (n - Math.floor(n));
  }
  const d = fromSerial(n), m = d.getUTCFullYear() * 12 + d.getUTCMonth() + k * (unit === 'year' ? 12 : 1);
  const last = new Date(Date.UTC(Math.floor(m / 12), (m % 12) + 1, 0)).getUTCDate();
  return toSerial(Math.floor(m / 12), (m % 12) + 1, Math.min(d.getUTCDate(), last)) + (n - Math.floor(n));
};
/** vùng nguồn có gì để nối tiếp: series = có số, ngày, chữ kèm số; dates = có ngày; auto = tự đoán thì ra chuỗi (không phải chép lại) */
export function fillKinds(src: string[], isDate: (i: number) => boolean = () => false): { series: boolean; dates: boolean; auto: boolean } {
  const it = src.map((v, i) => read(v, isDate(i)));
  return { series: it.some((x) => x.k !== 'copy'), dates: it.some((x) => x.k === 'date'), auto: it.some((x, i) => (x.k === 'num' ? it[i - 1]?.k === 'num' || it[i + 1]?.k === 'num' : x.k !== 'copy')) };
}

/** Các giá trị điền tiếp sau vùng nguồn `src`; back: điền ngược (lên trên, sang trái), phần tử đầu là ô sát vùng nguồn */
export function fillSeries(src: string[], n: number, back = false, isDate: (i: number) => boolean = () => false, mode: SeriesMode = 'auto'): string[] {
  const it = src.map((v, i) => read(v, isDate(i))), L = src.length, run: { at: number; len: number }[] = [];
  it.forEach((x, i) => { const p = i ? run[i - 1] : null; if (p && sameRun(it[i - 1], x) && x.k !== 'copy') { p.len++; run.push(p); } else run.push({ at: i, len: 1 }); });
  return Array.from({ length: n }, (_, k) => {
    const pos = back ? -1 - k : L + k, i = ((pos % L) + L) % L, rep = Math.floor(pos / L), x = it[i], q = run[i];
    if (x.k === 'copy' || mode === 'copy') return src[i];
    const at = rep * q.len + (i - q.at), grp = it.slice(q.at, q.at + q.len) as { n: number }[], ys = grp.map((g) => g.n);
    if (x.k === 'num') return ys.length > 1 ? String(trend(ys, at)) : mode === 'auto' ? src[i] : String(+(ys[0] + at).toPrecision(15));
    if (x.k === 'date') {
      const unit = mode === 'wday' || mode === 'month' || mode === 'year' ? mode : null;
      const v = !unit ? dateAt(ys, at) : at < 0 ? addDate(ys[0], at, unit) : addDate(ys[ys.length - 1], at - ys.length + 1, unit);
      return x.txt ? dstr(v) : String(v);
    }
    const v = ys.length === 1 ? ys[0] + at : Math.round(trend(ys, at));
    if (x.k === 'list') { const l = LISTS[x.li]; return l[((v % l.length) + l.length) % l.length]; }
    return x.pre + pad(Math.abs(v), x.w) + x.suf;
  });
}
