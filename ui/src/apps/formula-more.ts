/* =====================================================================
   Hàm bổ sung của Sheet: lượng giác, số học, chẵn lẻ, khấu hao, trả nợ, dòng tiền theo ngày, hồi quy, đổi hệ đếm…
   Nhận các hàm phụ trợ từ formula.ts (ép kiểu, lấy số trong vùng, báo lỗi) để cùng một cách xử lý tham số.
   ===================================================================== */
type Val = string | number | boolean;
type A = any; // eslint-disable-line @typescript-eslint/no-explicit-any
export type FnKit = {
  num: (v: A) => number; nums: (a: A[]) => number[]; str: (v: A) => string; flat: (a: A[]) => A[]; fail: (e: string) => never;
  parseDate: (t: string) => number | null; ymd: (s: number) => readonly [number, number, number]; toSerial: (y: number, m: number, d: number) => number;
};
type Def = [string, 'Tài chính' | 'Logic' | 'Văn bản' | 'Ngày giờ' | 'Tra cứu' | 'Toán' | 'Thống kê' | 'Thông tin', string, string];

export function moreFns(k: FnKit): Record<string, (a: A[]) => Val> {
  const { num, nums, str, fail } = k;
  const ok = (n: number) => (isFinite(n) ? n : fail('#NUM!'));
  const whole = (v: A) => { const n = Math.trunc(num(v)); return n < 0 ? fail('#NUM!') : n; };
  const gcd = (a: number, b: number): number => { while (b) [a, b] = [b, a % b]; return a; };
  const fact = (n: number) => { let r = 1; for (let i = 2; i <= n; i++) r *= i; return ok(r); };
  const comb = (n: number, m: number) => { if (m > n) fail('#NUM!'); let r = 1; const q = Math.min(m, n - m); for (let i = 1; i <= q; i++) r = (r * (n - q + i)) / i; return ok(Math.round(r) === r || r < 1e15 ? Math.round(r) : r); };
  /** cặp số ở cùng vị trí của hai vùng (bỏ ô trống, chữ) */
  const pairs = (x: A, y: A): [number, number][] => { const X = k.flat([x]), Y = k.flat([y]); if (X.length !== Y.length) fail('#N/A'); const o: [number, number][] = []; X.forEach((v, i) => { if (typeof v === 'number' && typeof Y[i] === 'number') o.push([v, Y[i]]); }); if (!o.length) fail('#DIV/0!'); return o; };
  const reg = (y: A, x: A) => { const p = pairs(x, y), n = p.length, mx = p.reduce((s, q) => s + q[0], 0) / n, my = p.reduce((s, q) => s + q[1], 0) / n; let xy = 0, xx = 0, yy = 0; for (const [a, b] of p) { xy += (a - mx) * (b - my); xx += (a - mx) ** 2; yy += (b - my) ** 2; } if (!xx) fail('#DIV/0!'); return { b: xy / xx, a: my - (xy / xx) * mx, r2: yy ? (xy * xy) / (xx * yy) : fail('#DIV/0!') }; };
  const pmt = (r: number, n: number, pv: number, fv = 0, t = 0) => (r === 0 ? -(pv + fv) / n : -(r * (fv + pv * (1 + r) ** n)) / ((1 + r * t) * ((1 + r) ** n - 1)));
  const fvOf = (r: number, n: number, p: number, pv: number, t = 0) => (r === 0 ? -(pv + p * n) : -(pv * (1 + r) ** n + (p * (1 + r * t) * ((1 + r) ** n - 1)) / r));
  const ipmt = (r: number, per: number, n: number, pv: number, fv = 0, t = 0) => {
    if (per < 1 || per > n) fail('#NUM!');
    const p = pmt(r, n, pv, fv, t); let i = fvOf(r, per - 1, p, pv, t) * r;
    if (t) i = per === 1 ? 0 : (fvOf(r, per - 2, p, pv, t) - p) * r;
    return i;
  };
  const cum = (a: A[], princ: boolean) => { const r = num(a[0]), n = num(a[1]), pv = num(a[2]), s = num(a[3]), e = num(a[4]), t = num(a[5]); if (r <= 0 || n <= 0 || pv <= 0 || s < 1 || e < s || e > n) fail('#NUM!'); const p = pmt(r, n, pv, 0, t); let o = 0; for (let i = Math.trunc(s); i <= e; i++) { const x = ipmt(r, i, n, pv, 0, t); o += princ ? p - x : x; } return o; };
  const flows = (v: A, d: A) => { const V = k.flat([v]).map((x) => num(x)), D = k.flat([d]).map((x) => Math.trunc(num(x))); if (V.length !== D.length || !V.length) fail('#NUM!'); return { V, D }; };
  const xnpv = (r: number, V: number[], D: number[]) => V.reduce((s, v, i) => s + v / (1 + r) ** ((D[i] - D[0]) / 365), 0);
  const day = (v: A) => { if (typeof v === 'number') return v; const d = k.parseDate(str(v)); return d ?? num(v); };
  const days360 = (s: number, e: number, eu: boolean) => { let [y1, m1, d1] = k.ymd(s); let [y2, m2, d2] = k.ymd(e); const last = (y: number, m: number, d: number) => k.ymd(k.toSerial(y, m, d) + 1)[2] === 1; if (eu) { d1 = Math.min(d1, 30); d2 = Math.min(d2, 30); } else { if (last(y1, m1, d1)) d1 = 30; if (d2 === 31) { if (d1 < 30) { d2 = 1; m2++; if (m2 > 12) { m2 = 1; y2++; } } else d2 = 30; } } return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1); };
  const base = (v: A, b: number) => { const s = str(v).trim(); if (!s || [...s.toUpperCase()].some((c) => { const n = parseInt(c, 36); return !(n < b); })) fail('#NUM!'); return parseInt(s, b); };
  const pad = (s: string, a: A) => { if (a === undefined || a === '') return s; const n = Math.trunc(num(a)); return n < s.length ? fail('#NUM!') : s.padStart(n, '0'); };
  const even = (n: number) => { const x = Math.ceil(+Math.abs(n).toFixed(9)); return Math.sign(n) * (x % 2 ? x + 1 : x) || 0; };
  const odd = (n: number) => { if (n === 0) return 1; const x = Math.ceil(+Math.abs(n).toFixed(9)); return Math.sign(n) * (x % 2 ? x : x + 1); };
  const anyNums = (a: A[]) => k.flat(a).filter((x) => x !== '').map((x) => (typeof x === 'number' ? x : x === true ? 1 : 0));
  return {
    SIN: (a) => Math.sin(num(a[0])), COS: (a) => Math.cos(num(a[0])), TAN: (a) => Math.tan(num(a[0])),
    ASIN: (a) => ok(Math.asin(num(a[0]))), ACOS: (a) => ok(Math.acos(num(a[0]))), ATAN: (a) => Math.atan(num(a[0])),
    ATAN2: (a) => { const x = num(a[0]), y = num(a[1]); return x || y ? Math.atan2(y, x) : fail('#DIV/0!'); },
    SINH: (a) => ok(Math.sinh(num(a[0]))), COSH: (a) => ok(Math.cosh(num(a[0]))), TANH: (a) => Math.tanh(num(a[0])),
    DEGREES: (a) => (num(a[0]) * 180) / Math.PI, RADIANS: (a) => (num(a[0]) * Math.PI) / 180,
    EVEN: (a) => even(num(a[0])), ODD: (a) => odd(num(a[0])), ISEVEN: (a) => Math.trunc(num(a[0])) % 2 === 0, ISODD: (a) => Math.trunc(num(a[0])) % 2 !== 0,
    GCD: (a) => k.flat(a).filter((x) => x !== '').map(whole).reduce(gcd, 0),
    LCM: (a) => { const n = k.flat(a).filter((x) => x !== '').map(whole); return n.some((x) => !x) ? 0 : ok(n.reduce((x, y) => (x / gcd(x, y)) * y, 1)); },
    FACT: (a) => { const n = whole(a[0]); return n > 170 ? fail('#NUM!') : fact(n); },
    COMBIN: (a) => comb(whole(a[0]), whole(a[1])),
    PERMUT: (a) => { const n = whole(a[0]), m = whole(a[1]); if (m > n) fail('#NUM!'); let r = 1; for (let i = 0; i < m; i++) r *= n - i; return ok(r); },
    QUOTIENT: (a) => { const d = num(a[1]); return d ? Math.trunc(num(a[0]) / d) : fail('#DIV/0!'); },
    SUMSQ: (a) => nums(a).reduce((s, x) => s + x * x, 0),
    'CEILING.MATH': (a) => { const x = num(a[0]), s = Math.abs(a[1] === undefined ? 1 : num(a[1])); if (!s) return 0; const q = +(x / s).toFixed(9); return (x < 0 && num(a[2]) ? Math.floor(q) : Math.ceil(q)) * s || 0; },
    'FLOOR.MATH': (a) => { const x = num(a[0]), s = Math.abs(a[1] === undefined ? 1 : num(a[1])); if (!s) return 0; const q = +(x / s).toFixed(9); return (x < 0 && num(a[2]) ? Math.ceil(q) : Math.floor(q)) * s || 0; },
    ROMAN: (a) => { let n = whole(a[0]), r = ''; if (n > 3999) fail('#VALUE!'); for (const [v, t] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) while (n >= v) { r += t; n -= v; } return r; },
    BASE: (a) => { const b = num(a[1]); if (b < 2 || b > 36) fail('#NUM!'); return whole(a[0]).toString(Math.trunc(b)).toUpperCase().padStart(a[2] === undefined ? 0 : num(a[2]), '0'); },
    DECIMAL: (a) => base(a[0], Math.trunc(num(a[1]))),
    DEC2BIN: (a) => { const n = Math.trunc(num(a[0])); if (n < -512 || n > 511) fail('#NUM!'); return n < 0 ? (n + 1024).toString(2) : pad(n.toString(2), a[1]); },
    BIN2DEC: (a) => { const s = str(a[0]), n = base(s, 2); return s.length === 10 && s[0] === '1' ? n - 1024 : s.length > 10 ? fail('#NUM!') : n; },
    DEC2HEX: (a) => { const n = Math.trunc(num(a[0])); if (Math.abs(n) >= 2 ** 39) fail('#NUM!'); return n < 0 ? (n + 2 ** 40).toString(16).toUpperCase() : pad(n.toString(16).toUpperCase(), a[1]); },
    HEX2DEC: (a) => { const s = str(a[0]), n = base(s, 16); return n >= 2 ** 39 ? n - 2 ** 40 : n; },
    // --- thống kê
    GEOMEAN: (a) => { const n = nums(a); if (!n.length || n.some((x) => x <= 0)) fail('#NUM!'); return Math.exp(n.reduce((s, x) => s + Math.log(x), 0) / n.length); },
    HARMEAN: (a) => { const n = nums(a); if (!n.length || n.some((x) => x <= 0)) fail('#NUM!'); return n.length / n.reduce((s, x) => s + 1 / x, 0); },
    MAXA: (a) => anyNums(a).reduce((x, y) => Math.max(x, y), -Infinity) || 0, MINA: (a) => anyNums(a).reduce((x, y) => Math.min(x, y), Infinity) || 0,
    AVEDEV: (a) => { const n = nums(a); if (!n.length) fail('#NUM!'); const m = n.reduce((s, x) => s + x, 0) / n.length; return n.reduce((s, x) => s + Math.abs(x - m), 0) / n.length; },
    DEVSQ: (a) => { const n = nums(a); if (!n.length) fail('#NUM!'); const m = n.reduce((s, x) => s + x, 0) / n.length; return n.reduce((s, x) => s + (x - m) ** 2, 0); },
    'RANK.AVG': (a) => { const x = num(a[0]), n = nums([a[1]]), up = !!num(a[2]), c = n.filter((v) => v === x).length; if (!c) fail('#N/A'); return n.filter((v) => (up ? v < x : v > x)).length + (c + 1) / 2; },
    PERCENTRANK: (a) => { const n = nums([a[0]]).sort((x, y) => x - y), x = num(a[1]), d = a[2] === undefined ? 3 : num(a[2]); if (!n.length || x < n[0] || x > n[n.length - 1]) fail('#N/A'); const i = n.findIndex((v) => v >= x); const p = n.length === 1 ? 1 : (n[i] === x ? i : i - 1 + (x - n[i - 1]) / (n[i] - n[i - 1])) / (n.length - 1); return Math.floor(+(p * 10 ** d).toFixed(6)) / 10 ** d; },
    'PERCENTILE.EXC': (a) => { const n = nums([a[0]]).sort((x, y) => x - y), h = num(a[1]) * (n.length + 1) - 1; if (!n.length || h < 0 || h > n.length - 1) fail('#NUM!'); const lo = Math.floor(h); return n[lo] + (h - lo) * ((n[lo + 1] ?? n[lo]) - n[lo]); },
    SLOPE: (a) => reg(a[0], a[1]).b, INTERCEPT: (a) => reg(a[0], a[1]).a, RSQ: (a) => reg(a[0], a[1]).r2,
    FORECAST: (a) => { const q = reg(a[1], a[2]); return q.a + q.b * num(a[0]); },
    // --- thông tin, chữ
    N: (a) => { const v = k.flat([a[0]])[0]; return typeof v === 'number' ? v : v === true ? 1 : 0; }, T: (a) => { const v = k.flat([a[0]])[0]; return typeof v === 'string' ? v : ''; },
    ISNONTEXT: (a) => { const v = k.flat([a[0]])[0]; return typeof v !== 'string' || v === ''; },
    UNICHAR: (a) => { const n = num(a[0]); return n > 0 && n < 0x110000 ? String.fromCodePoint(Math.trunc(n)) : fail('#VALUE!'); }, UNICODE: (a) => str(a[0]).codePointAt(0) ?? fail('#VALUE!'),
    HYPERLINK: (a) => (a[1] === undefined ? str(a[0]) : (k.flat([a[1]])[0] as Val)),
    ADDRESS: (a) => { const r = Math.trunc(num(a[0])); let c = Math.trunc(num(a[1])); if (r < 1 || c < 1 || r > 1048576 || c > 16384) fail('#VALUE!'); const t = a[2] === undefined || a[2] === '' ? 1 : num(a[2]); let s: string; if (a[3] === false || a[3] === 0) s = `${t === 1 || t === 2 ? 'R' + r : `R[${r}]`}${t === 1 || t === 3 ? 'C' + c : `C[${c}]`}`; else { let l = ''; for (; c; c = Math.floor((c - 1) / 26)) l = String.fromCharCode(65 + ((c - 1) % 26)) + l; s = `${t === 1 || t === 3 ? '$' : ''}${l}${t === 1 || t === 2 ? '$' : ''}${r}`; } const sh = a[4] === undefined ? '' : str(a[4]); return sh ? `${/^[\p{L}_][\p{L}\d_.]*$/u.test(sh) ? sh : `'${sh.replace(/'/g, "''")}'`}!${s}` : s; },
    // --- ngày giờ
    SECOND: (a) => { const v = day(a[0]); return Math.round((v - Math.floor(v)) * 86400) % 60; },
    DATEVALUE: (a) => { const d = typeof a[0] === 'number' ? null : k.parseDate(str(a[0])); return d === null ? fail('#VALUE!') : Math.floor(d); },
    TIMEVALUE: (a) => { const m = /(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM|SA|CH)?/i.exec(str(a[0])); if (!m) return fail('#VALUE!'); let h = +m[1]; if (/PM|CH/i.test(m[4] ?? '') && h < 12) h += 12; if (/AM|SA/i.test(m[4] ?? '') && h === 12) h = 0; return ((h * 3600 + +m[2] * 60 + +(m[3] ?? 0)) / 86400) % 1; },
    DAYS360: (a) => days360(Math.floor(day(a[0])), Math.floor(day(a[1])), !!a[2] && a[2] !== ''),
    YEARFRAC: (a) => {
      let s = Math.floor(day(a[0])), e = Math.floor(day(a[1])); const b = num(a[2]); if (s > e) [s, e] = [e, s];
      if (b === 0 || b === 4) return days360(s, e, b === 4) / 360; if (b === 2) return (e - s) / 360; if (b === 3) return (e - s) / 365; if (b !== 1) return fail('#NUM!');
      const [y1, m1, d1] = k.ymd(s), [y2, m2, d2] = k.ymd(e), len = (y: number) => k.toSerial(y + 1, 1, 1) - k.toSerial(y, 1, 1);
      if (y1 === y2) return (e - s) / len(y1);
      if (y2 === y1 + 1 && (m2 < m1 || (m2 === m1 && d2 <= d1))) { const leap = (len(y1) === 366 && s <= k.toSerial(y1, 2, 29)) || (len(y2) === 366 && e >= k.toSerial(y2, 2, 29)); return (e - s) / (leap ? 366 : 365); }
      let t = 0; for (let y = y1; y <= y2; y++) t += len(y); return (e - s) / (t / (y2 - y1 + 1));
    },
    ISOWEEKNUM: (a) => { const s = Math.floor(day(a[0])), wd = ((s + 5) % 7 + 7) % 7, th = s - wd + 3, [y] = k.ymd(th); return Math.floor((th - k.toSerial(y, 1, 1)) / 7) + 1; },
    // --- tài chính
    IPMT: (a) => ok(ipmt(num(a[0]), num(a[1]), num(a[2]), num(a[3]), num(a[4]), num(a[5]))),
    PPMT: (a) => ok(pmt(num(a[0]), num(a[2]), num(a[3]), num(a[4]), num(a[5])) - ipmt(num(a[0]), num(a[1]), num(a[2]), num(a[3]), num(a[4]), num(a[5]))),
    CUMIPMT: (a) => cum(a, false), CUMPRINC: (a) => cum(a, true),
    EFFECT: (a) => { const n = Math.trunc(num(a[1])), r = num(a[0]); return r <= 0 || n < 1 ? fail('#NUM!') : (1 + r / n) ** n - 1; },
    NOMINAL: (a) => { const n = Math.trunc(num(a[1])), r = num(a[0]); return r <= 0 || n < 1 ? fail('#NUM!') : n * ((1 + r) ** (1 / n) - 1); },
    SLN: (a) => { const n = num(a[2]); return n ? (num(a[0]) - num(a[1])) / n : fail('#DIV/0!'); },
    SYD: (a) => { const n = num(a[2]), p = num(a[3]); return n <= 0 || p < 1 || p > n ? fail('#NUM!') : ((num(a[0]) - num(a[1])) * (n - p + 1) * 2) / (n * (n + 1)); },
    DB: (a) => { const c = num(a[0]), s = num(a[1]), n = num(a[2]), p = num(a[3]), m = a[4] === undefined ? 12 : num(a[4]); if (c <= 0 || s < 0 || n <= 0 || p < 1 || p > n + (m < 12 ? 1 : 0)) fail('#NUM!'); const r = Math.round((1 - (s / c) ** (1 / n)) * 1000) / 1000; let tot = 0, d = 0; for (let i = 1; i <= p; i++) { d = i === 1 ? (c * r * m) / 12 : i === n + 1 ? ((c - tot) * r * (12 - m)) / 12 : (c - tot) * r; tot += d; } return d; },
    DDB: (a) => { const c = num(a[0]), s = num(a[1]), n = num(a[2]), p = num(a[3]), f = a[4] === undefined ? 2 : num(a[4]); if (c < 0 || s < 0 || n <= 0 || p < 1 || p > n || f <= 0) fail('#NUM!'); let tot = 0, d = 0; for (let i = 1; i <= p; i++) { d = Math.max(0, Math.min((c - tot) * (f / n), c - s - tot)); tot += d; } return d; },
    MIRR: (a) => { const v = nums([a[0]]), f = num(a[1]), r = num(a[2]), n = v.length; let p = 0, q = 0; v.forEach((x, i) => { if (x > 0) p += x * (1 + r) ** (n - 1 - i); else q += x / (1 + f) ** i; }); return p && q ? (-p / q) ** (1 / (n - 1)) - 1 : fail('#DIV/0!'); },
    XNPV: (a) => { const { V, D } = flows(a[1], a[2]); return ok(xnpv(num(a[0]), V, D)); },
    XIRR: (a) => { const { V, D } = flows(a[0], a[1]); if (!V.some((x) => x > 0) || !V.some((x) => x < 0)) fail('#NUM!'); let lo = -0.999999, hi = 10; let fl = xnpv(lo, V, D); while (fl * xnpv(hi, V, D) > 0 && hi < 1e6) hi *= 10; if (fl * xnpv(hi, V, D) > 0) fail('#NUM!'); for (let i = 0; i < 200; i++) { const m = (lo + hi) / 2, x = xnpv(m, V, D); if (fl * x <= 0) hi = m; else { lo = m; fl = x; } } return (lo + hi) / 2; },
  };
}
export const MORE_CATALOG: Def[] = [
  ['IPMT', 'Tài chính', 'IPMT(lãi_suất, kỳ, số_kỳ, hiện_giá, [giá_trị_cuối], [kiểu])', 'Phần lãi phải trả trong một kỳ'], ['PPMT', 'Tài chính', 'PPMT(lãi_suất, kỳ, số_kỳ, hiện_giá, [giá_trị_cuối], [kiểu])', 'Phần gốc phải trả trong một kỳ'],
  ['CUMIPMT', 'Tài chính', 'CUMIPMT(lãi_suất, số_kỳ, hiện_giá, kỳ_đầu, kỳ_cuối, kiểu)', 'Tổng tiền lãi giữa hai kỳ'], ['CUMPRINC', 'Tài chính', 'CUMPRINC(lãi_suất, số_kỳ, hiện_giá, kỳ_đầu, kỳ_cuối, kiểu)', 'Tổng tiền gốc giữa hai kỳ'],
  ['XNPV', 'Tài chính', 'XNPV(lãi_suất, dòng_tiền, ngày)', 'Giá trị hiện tại ròng theo ngày'], ['XIRR', 'Tài chính', 'XIRR(dòng_tiền, ngày, [ước_đoán])', 'Tỷ suất hoàn vốn nội bộ theo ngày'], ['MIRR', 'Tài chính', 'MIRR(dòng_tiền, lãi_vay, lãi_tái_đầu_tư)', 'Tỷ suất hoàn vốn có điều chỉnh'],
  ['SLN', 'Tài chính', 'SLN(nguyên_giá, giá_trị_thanh_lý, số_kỳ)', 'Khấu hao đường thẳng mỗi kỳ'], ['SYD', 'Tài chính', 'SYD(nguyên_giá, giá_trị_thanh_lý, số_kỳ, kỳ)', 'Khấu hao theo tổng số năm'], ['DB', 'Tài chính', 'DB(nguyên_giá, giá_trị_thanh_lý, số_kỳ, kỳ, [tháng])', 'Khấu hao số dư giảm dần'], ['DDB', 'Tài chính', 'DDB(nguyên_giá, giá_trị_thanh_lý, số_kỳ, kỳ, [hệ_số])', 'Khấu hao số dư giảm dần kép'],
  ['EFFECT', 'Tài chính', 'EFFECT(lãi_danh_nghĩa, số_kỳ_mỗi_năm)', 'Lãi suất thực tế mỗi năm'], ['NOMINAL', 'Tài chính', 'NOMINAL(lãi_thực, số_kỳ_mỗi_năm)', 'Lãi suất danh nghĩa mỗi năm'],
  ['T', 'Văn bản', 'T(giá_trị)', 'Trả về chữ, không phải chữ thì để trống'], ['UNICHAR', 'Văn bản', 'UNICHAR(mã)', 'Ký tự theo mã Unicode'], ['UNICODE', 'Văn bản', 'UNICODE(chuỗi)', 'Mã Unicode của ký tự đầu'],
  ['SECOND', 'Ngày giờ', 'SECOND(thời_gian)', 'Giây'], ['DATEVALUE', 'Ngày giờ', 'DATEVALUE(chuỗi_ngày)', 'Đổi chuỗi thành ngày'], ['TIMEVALUE', 'Ngày giờ', 'TIMEVALUE(chuỗi_giờ)', 'Đổi chuỗi thành giờ'], ['DAYS360', 'Ngày giờ', 'DAYS360(từ_ngày, đến_ngày, [kiểu_châu_Âu])', 'Số ngày theo năm 360 ngày'], ['YEARFRAC', 'Ngày giờ', 'YEARFRAC(từ_ngày, đến_ngày, [cơ_sở])', 'Khoảng cách tính theo phần của năm'], ['ISOWEEKNUM', 'Ngày giờ', 'ISOWEEKNUM(ngày)', 'Số tuần theo ISO (tuần bắt đầu thứ Hai)'],
  ['OFFSET', 'Tra cứu', 'OFFSET(ô_gốc, số_hàng, số_cột, [cao], [rộng])', 'Vùng cách ô gốc một số hàng, cột'], ['INDIRECT', 'Tra cứu', 'INDIRECT(chuỗi_địa_chỉ, [kiểu_A1])', 'Ô hoặc vùng theo địa chỉ viết bằng chữ'], ['ADDRESS', 'Tra cứu', 'ADDRESS(hàng, cột, [kiểu], [A1], [trang])', 'Địa chỉ ô viết bằng chữ'], ['HYPERLINK', 'Tra cứu', 'HYPERLINK(địa_chỉ, [tên_hiện])', 'Tạo liên kết'],
  ['EVEN', 'Toán', 'EVEN(số)', 'Làm tròn ra xa số 0 tới số chẵn'], ['ODD', 'Toán', 'ODD(số)', 'Làm tròn ra xa số 0 tới số lẻ'], ['GCD', 'Toán', 'GCD(số1, …)', 'Ước chung lớn nhất'], ['LCM', 'Toán', 'LCM(số1, …)', 'Bội chung nhỏ nhất'], ['FACT', 'Toán', 'FACT(số)', 'Giai thừa'], ['COMBIN', 'Toán', 'COMBIN(n, k)', 'Số tổ hợp chập k của n'], ['PERMUT', 'Toán', 'PERMUT(n, k)', 'Số chỉnh hợp chập k của n'], ['QUOTIENT', 'Toán', 'QUOTIENT(số, số_chia)', 'Phần nguyên của phép chia'], ['SUMSQ', 'Toán', 'SUMSQ(số1, …)', 'Tổng bình phương'],
  ['CEILING.MATH', 'Toán', 'CEILING.MATH(số, [bội_số], [kiểu])', 'Làm tròn lên tới bội số'], ['FLOOR.MATH', 'Toán', 'FLOOR.MATH(số, [bội_số], [kiểu])', 'Làm tròn xuống tới bội số'],
  ['PI', 'Toán', 'PI()', 'Số pi'], ['DEGREES', 'Toán', 'DEGREES(radian)', 'Đổi radian sang độ'], ['RADIANS', 'Toán', 'RADIANS(độ)', 'Đổi độ sang radian'], ['SIN', 'Toán', 'SIN(radian)', 'Sin'], ['COS', 'Toán', 'COS(radian)', 'Cosin'], ['TAN', 'Toán', 'TAN(radian)', 'Tang'], ['ASIN', 'Toán', 'ASIN(số)', 'Arcsin'], ['ACOS', 'Toán', 'ACOS(số)', 'Arccos'], ['ATAN', 'Toán', 'ATAN(số)', 'Arctang'], ['ATAN2', 'Toán', 'ATAN2(x, y)', 'Góc của điểm (x, y)'],
  ['ROMAN', 'Toán', 'ROMAN(số)', 'Đổi sang số La Mã'], ['BASE', 'Toán', 'BASE(số, cơ_số, [độ_dài])', 'Đổi số sang hệ đếm khác'], ['DECIMAL', 'Toán', 'DECIMAL(chuỗi, cơ_số)', 'Đổi từ hệ đếm khác về thập phân'], ['DEC2BIN', 'Toán', 'DEC2BIN(số, [độ_dài])', 'Thập phân sang nhị phân'], ['BIN2DEC', 'Toán', 'BIN2DEC(chuỗi)', 'Nhị phân sang thập phân'], ['DEC2HEX', 'Toán', 'DEC2HEX(số, [độ_dài])', 'Thập phân sang thập lục phân'], ['HEX2DEC', 'Toán', 'HEX2DEC(chuỗi)', 'Thập lục phân sang thập phân'],
  ['GEOMEAN', 'Thống kê', 'GEOMEAN(số1, …)', 'Trung bình nhân'], ['HARMEAN', 'Thống kê', 'HARMEAN(số1, …)', 'Trung bình điều hòa'], ['AVEDEV', 'Thống kê', 'AVEDEV(số1, …)', 'Độ lệch tuyệt đối trung bình'], ['DEVSQ', 'Thống kê', 'DEVSQ(số1, …)', 'Tổng bình phương độ lệch'], ['RANK.AVG', 'Thống kê', 'RANK.AVG(số, vùng, [thứ_tự])', 'Xếp hạng, đồng hạng lấy trung bình'], ['PERCENTRANK', 'Thống kê', 'PERCENTRANK(vùng, số, [chữ_số])', 'Vị trí phần trăm của số trong vùng'], ['PERCENTILE.EXC', 'Thống kê', 'PERCENTILE.EXC(vùng, k)', 'Phân vị k, không gồm 0 và 1'],
  ['SLOPE', 'Thống kê', 'SLOPE(vùng_y, vùng_x)', 'Độ dốc đường hồi quy'], ['INTERCEPT', 'Thống kê', 'INTERCEPT(vùng_y, vùng_x)', 'Tung độ gốc đường hồi quy'], ['RSQ', 'Thống kê', 'RSQ(vùng_y, vùng_x)', 'Hệ số xác định R²'], ['FORECAST', 'Thống kê', 'FORECAST(x, vùng_y, vùng_x)', 'Dự báo theo đường thẳng'], ['MAXA', 'Thống kê', 'MAXA(giá_trị1, …)', 'Lớn nhất, tính cả đúng/sai và chữ'], ['MINA', 'Thống kê', 'MINA(giá_trị1, …)', 'Nhỏ nhất, tính cả đúng/sai và chữ'],
  ['ISEVEN', 'Thông tin', 'ISEVEN(số)', 'Là số chẵn?'], ['ISODD', 'Thông tin', 'ISODD(số)', 'Là số lẻ?'], ['ISNONTEXT', 'Thông tin', 'ISNONTEXT(giá_trị)', 'Không phải chữ?'], ['N', 'Thông tin', 'N(giá_trị)', 'Đổi giá trị thành số'],
];
