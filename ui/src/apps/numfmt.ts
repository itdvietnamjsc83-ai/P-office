/* =====================================================================
   Bộ định dạng số theo mã của Excel (numFmt) – dùng cho ô, hàm TEXT, hộp thoại Định dạng ô.
   Hỗ trợ: 4 phần (dương; âm; không; chữ), màu [Red]/[Đỏ]/[ColorN], điều kiện [>=100],
   ký hiệu tiền [$₫-42A], 0 # ? . , % (chia nghìn bằng dấu phẩy cuối), khoa học E+00,
   phân số # ?/? và mẫu số cố định # ?/16, chữ số rải trong chuỗi (000-00-0000), _x khoảng trắng,
   *x lấp đầy (kế toán), ngày giờ (d m y h s, AM/PM, SA/CH, [h] giờ cộng dồn, ss.00).
   Hiển thị theo kiểu Việt Nam: dấu thập phân "," và phân cách nghìn ".".
   ===================================================================== */

export interface NumFmtOut { text: string; color?: string; /** vị trí chèn ký tự lấp đầy (*x) – phần trước căn trái, phần sau căn phải */ star?: number }

const EPOCH = Date.UTC(1899, 11, 30);
const VI_DOW = ['Chủ nhật', 'Thứ hai', 'Thứ ba', 'Thứ tư', 'Thứ năm', 'Thứ sáu', 'Thứ bảy'];
const VI_DOW_S = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];
const FIG = ' '; // khoảng trắng rộng bằng một chữ số (dấu ? của Excel)

/** màu đặt tên trong mã định dạng (Excel tiếng Anh và tên tiếng Việt P.Office chấp nhận) */
export const NF_COLORS: Record<string, string> = {
  black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#00FF00', blue: '#0000FF', yellow: '#FFFF00', magenta: '#FF00FF', cyan: '#00FFFF',
  'đen': '#000000', 'trắng': '#FFFFFF', 'đỏ': '#FF0000', 'xanh lá': '#00FF00', 'xanh lục': '#00FF00', 'xanh lam': '#0000FF', 'xanh dương': '#0000FF', 'vàng': '#FFFF00', 'tím': '#FF00FF', 'đỏ tươi': '#FF00FF', 'lục lam': '#00FFFF',
};
/** tên màu tiếng Việt → tên Excel (ghi tệp XLSX phải dùng tên tiếng Anh) */
const VI_TO_EN: Record<string, string> = { 'đen': 'Black', 'trắng': 'White', 'đỏ': 'Red', 'xanh lá': 'Green', 'xanh lục': 'Green', 'xanh lam': 'Blue', 'xanh dương': 'Blue', 'vàng': 'Yellow', 'tím': 'Magenta', 'đỏ tươi': 'Magenta', 'lục lam': 'Cyan' };
/** bảng 56 màu [Color1]…[Color56] của Excel */
const PALETTE56 = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];

/** Mã định dạng để ghi XLSX: đổi tên màu tiếng Việt sang tên Excel ([Đỏ] → [Red]) */
export function xlsxNumCode(code: string): string {
  return code.replace(/\[([^\]]+)\]/g, (m, n: string) => { const en = VI_TO_EN[n.toLowerCase()]; return en ? `[${en}]` : m; });
}

interface Sec { body: string; color?: string; cond?: { op: string; v: number } }
/** tách các phần theo ";" (ngoài ngoặc kép, ngoặc vuông, ký tự thoát) và tách màu/điều kiện/ký hiệu tiền */
function parse(code: string): Sec[] {
  const raw: string[] = [];
  let cur = '';
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"') { const j = code.indexOf('"', i + 1); const end = j < 0 ? code.length : j; cur += code.slice(i, end + 1); i = end; continue; }
    if (ch === '\\' || ch === '_' || ch === '*') { cur += ch + (code[i + 1] ?? ''); i++; continue; }
    if (ch === '[') { const j = code.indexOf(']', i); const end = j < 0 ? code.length : j; cur += code.slice(i, end + 1); i = end; continue; }
    if (ch === ';') { raw.push(cur); cur = ''; continue; }
    cur += ch;
  }
  raw.push(cur);
  return raw.map((s) => {
    const sec: Sec = { body: '' };
    let body = '';
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (ch === '"') { const j = s.indexOf('"', i + 1); const end = j < 0 ? s.length : j; body += s.slice(i, end + 1); i = end; continue; }
      if (ch === '\\' || ch === '_' || ch === '*') { body += ch + (s[i + 1] ?? ''); i++; continue; }
      if (ch === '[') {
        const j = s.indexOf(']', i); const end = j < 0 ? s.length : j; const inner = s.slice(i + 1, end); i = end;
        if (/^(h+|m+|s+)$/i.test(inner)) { body += `[${inner}]`; continue; }
        const cur$ = /^\$([^-]*)(?:-[0-9A-Fa-f]+)?$/.exec(inner);
        if (cur$) { if (cur$[1]) body += `"${cur$[1]}"`; continue; }
        const cond = /^(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)$/.exec(inner);
        if (cond) { sec.cond = { op: cond[1], v: +cond[2] }; continue; }
        const lc = inner.toLowerCase();
        if (NF_COLORS[lc]) { sec.color = NF_COLORS[lc]; continue; }
        const cn = /^(?:color|màu)\s*(\d+)$/i.exec(inner);
        if (cn) { const hex = PALETTE56[+cn[1] - 1]; if (hex) sec.color = '#' + hex; continue; }
        continue; // [DBNum1], [$-x-sysdate]… : bỏ qua
      }
      body += ch;
    }
    sec.body = body;
    return sec;
  });
}
const test = (c: { op: string; v: number }, x: number) => (c.op === '<' ? x < c.v : c.op === '<=' ? x <= c.v : c.op === '>' ? x > c.v : c.op === '>=' ? x >= c.v : c.op === '=' ? x === c.v : x !== c.v);
/** bỏ phần trong ngoặc kép và ký tự thoát (để nhận dạng loại mã) */
const bare = (b: string) => b.replace(/"[^"]*"|\\.|_.|\*./g, '');
const isDateBody = (b: string) => { const x = bare(b).replace(/\[(h+|m+|s+)\]/gi, 'h').replace(/(s)\.0+/gi, '$1'); return /[dmyhs]/i.test(x.replace(/general/gi, '')) && !/[#0?]/.test(x) && !/E[+-]/.test(x); };
const isTextSec = (b: string) => /@/.test(bare(b));

const groupVi = (s: string) => s.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
const NF_GEN = new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 10, useGrouping: false });
/** dạng Chung (General): không phân cách nghìn, tối đa 11 chữ số có nghĩa như Excel; số rất lớn/nhỏ dùng dạng khoa học */
export function generalText(x: number): string {
  const ax = Math.abs(x);
  if (ax !== 0 && (ax >= 1e11 || ax < 1e-9)) return x.toExponential(5).replace(/\.?0+e/, 'e').replace('e', 'E').replace(/E([+-])(\d)$/, 'E$10$2').replace('.', ',');
  const p = Number(x.toPrecision(11));
  return NF_GEN.format(p);
}

/** Số không âm → chữ có đúng n chữ số thập phân, làm tròn trên 15 chữ số có nghĩa như Excel (1,005 → 1,01; 0,1 với 20 số lẻ → 0,10000…) */
export function fixDec(x: number, n: number): string {
  const [m, e = '0'] = String(Number(x.toPrecision(15))).split('e');
  const k = Math.min(n, 100, Math.max(0, 15 - Math.max(1, Math.floor(Math.log10(Math.max(x, 1e-300))) + 1)));
  const i = Math.round(Number(`${m}e${+e + k}`));
  if (!Number.isFinite(i) || i >= 1e21) return x.toFixed(Math.min(100, n));
  const s = String(BigInt(i)).padStart(k + 1, '0'), d = k ? s.slice(-k) : '';
  return (k ? s.slice(0, -k) : s) + (n ? '.' + d.padEnd(n, '0') : '');
}
/** Tăng (d = 1) hoặc giảm (d = -1) một chữ số thập phân trong mã định dạng số; mã ngày giờ, văn bản giữ nguyên */
export function stepDecimals(code: string, d: 1 | -1): string {
  return (code.match(/(?:"[^"]*"|\\.|\[[^\]]*\]|[^;])+|;/g) ?? []).map((sec) => {
    if (sec === ';' || isDateCode(sec)) return sec;
    const parts = sec.split(/("[^"]*"|\\.|[_*].|\[[^\]]*\])/), i = parts.findIndex((p, k) => k % 2 === 0 && /[0#?]/.test(p)); if (i < 0) return sec;
    parts[i] = parts[i].replace(/([0#?][0#?,]*)(?:\.([0#?]*))?/, (_, int: string, dec: string | undefined) => {
      const tail = dec === undefined ? /,+$/.exec(int)?.[0] ?? '' : '', body = tail ? int.slice(0, -tail.length) : int, n = d > 0 ? (dec ?? '') + '0' : (dec ?? '').slice(0, -1);
      return body + (n && n.length <= 30 ? '.' + n : n ? '.' + n.slice(0, 30) : '') + tail;
    });
    return parts.join('');
  }).join('');
}

type Tok = { t: 'lit'; s: string } | { t: 'ph'; s: string } | { t: 'exp'; sign: string; s: string } | { t: 'slash' } | { t: 'num'; s: string } | { t: 'star'; c: string } | { t: 'pct' } | { t: 'gen' } | { t: 'at' };
function tokenize(b: string): Tok[] {
  const out: Tok[] = [];
  for (let i = 0; i < b.length; i++) {
    const ch = b[i];
    if (ch === '"') { const j = b.indexOf('"', i + 1); const end = j < 0 ? b.length : j; out.push({ t: 'lit', s: b.slice(i + 1, end) }); i = end; continue; }
    if (ch === '\\') { out.push({ t: 'lit', s: b[i + 1] ?? '' }); i++; continue; }
    if (ch === '_') { out.push({ t: 'lit', s: ' ' }); i++; continue; }
    if (ch === '*') { out.push({ t: 'star', c: b[i + 1] ?? ' ' }); i++; continue; }
    if (ch === '%') { out.push({ t: 'pct' }); continue; }
    if (ch === '@') { out.push({ t: 'at' }); continue; }
    if (/^general/i.test(b.slice(i, i + 7))) { out.push({ t: 'gen' }); i += 6; continue; }
    if ((ch === 'E' || ch === 'e') && (b[i + 1] === '+' || b[i + 1] === '-') && /[0#?]/.test(b[i + 2] ?? '')) {
      let j = i + 2; while (j < b.length && /[0#?]/.test(b[j])) j++;
      out.push({ t: 'exp', sign: b[i + 1], s: b.slice(i + 2, j) }); i = j - 1; continue;
    }
    if (/[0#?.,]/.test(ch)) {
      let j = i; while (j < b.length && /[0#?.,]/.test(b[j])) j++;
      const run = b.slice(i, j);
      if (/[0#?]/.test(run)) { out.push({ t: 'ph', s: run }); i = j - 1; continue; }
      out.push({ t: 'lit', s: run }); i = j - 1; continue;
    }
    if (ch === '/') { out.push({ t: 'slash' }); continue; }
    if (/[1-9]/.test(ch)) { let j = i; while (j < b.length && /\d/.test(b[j])) j++; out.push({ t: 'num', s: b.slice(i, j) }); i = j - 1; continue; }
    out.push({ t: 'lit', s: ch });
  }
  return out;
}
const phCount = (s: string) => (s.match(/[0#?]/g) ?? []).length;
/** điền chữ số vào các chỗ giữ chữ số (từ phải sang trái); chữ số thừa dồn vào chỗ đầu tiên */
function fillInt(digits: string, pats: string[]): string[] {
  const n = phCount(pats.join(''));
  const d = digits === '0' ? '' : digits;
  let k = d.length - 1, seen = 0;
  return pats.map((p) => p).reverse().map((p) => {
    let s = '';
    for (let i = p.length - 1; i >= 0; i--) {
      const c = p[i];
      if (!/[0#?]/.test(c)) continue;
      seen++;
      if (k >= 0) { if (seen === n) { s = d.slice(0, k + 1) + s; k = -1; } else { s = d[k] + s; k--; } }
      else s = (c === '0' ? '0' : c === '?' ? FIG : '') + s;
    }
    return s;
  }).reverse();
}
/** chữ số phần thập phân theo từng chỗ giữ số: số 0 cuối ở chỗ # bỏ đi, ở chỗ ? thành khoảng trắng */
function fillDec(digits: string, pat: string): string[] {
  const ps = pat.replace(/[^0#?]/g, '');
  const arr = ps.split('').map((_, i) => digits[i] ?? '0');
  for (let i = ps.length - 1; i >= 0; i--) {
    if (arr[i] !== '0') break;
    if (ps[i] === '#') arr[i] = '';
    else if (ps[i] === '?') arr[i] = FIG;
    else break;
  }
  return arr;
}
/** phân số gần đúng nhất với mẫu số ≤ maxDen */
function bestFrac(f: number, maxDen: number): [number, number] {
  let bn = Math.round(f), bd = 1, be = Math.abs(f - bn);
  for (let d = 2; d <= maxDen && be > 1e-12; d++) { const n = Math.round(f * d); const e = Math.abs(f - n / d); if (e < be - 1e-12) { be = e; bn = n; bd = d; } }
  return [bn, bd];
}

/** định dạng một phần số (x ≥ 0 trừ khi phần không có dấu) */
function numberSection(x: number, b: string): NumFmtOut {
  const toks = tokenize(b);
  let star: number | undefined;
  const pcts = toks.filter((t) => t.t === 'pct').length;
  if (pcts) x *= 100 ** pcts;
  const out: string[] = [];
  const push = (s: string) => out.push(s);
  const emitStar = () => { star = out.join('').length; };
  const si = toks.findIndex((t) => t.t === 'slash');
  const ei = toks.findIndex((t) => t.t === 'exp');
  // ----- phân số -----
  if (si > 0 && toks[si - 1].t === 'ph' && (toks[si + 1]?.t === 'ph' || toks[si + 1]?.t === 'num')) {
    const numTok = toks[si - 1] as { s: string }, denTok = toks[si + 1] as { t: string; s: string };
    let ii = -1; for (let k = si - 2; k >= 0; k--) { if (toks[k].t === 'ph') { ii = k; break; } if (toks[k].t !== 'lit') break; }
    let whole = ii >= 0 ? Math.floor(x) : 0;
    const f = ii >= 0 ? x - whole : x;
    let n: number, d: number;
    if (denTok.t === 'num') { d = +denTok.s; n = Math.round(f * d); }
    else { [n, d] = bestFrac(f, 10 ** phCount(denTok.s) - 1); }
    if (ii >= 0 && n >= d && d > 0) { whole += Math.floor(n / d); n = n % d; }
    const blankFrac = ii >= 0 && n === 0;
    toks.forEach((t, k) => {
      if (k === ii) { const p = (t as { s: string }).s; push(whole === 0 && !/0/.test(p) && !blankFrac ? (/\?/.test(p) ? FIG.repeat(phCount(p)) : '') : String(whole)); return; }
      if (ii >= 0 && k > ii && k < si - 1) { push(blankFrac ? ' '.repeat((t as { s?: string }).s?.length ?? 1) : (whole === 0 && !/0/.test((toks[ii] as { s: string }).s) ? '' : (t as { s: string }).s ?? '')); return; }
      if (k === si - 1) { const w = phCount(numTok.s); push(blankFrac ? FIG.repeat(w) : String(n).padStart(w, /\?/.test(numTok.s) ? FIG : /0/.test(numTok.s) ? '0' : '')); return; }
      if (k === si) { push(blankFrac ? ' ' : '/'); return; }
      if (k === si + 1) { const w = denTok.t === 'num' ? denTok.s.length : phCount(denTok.s); push(blankFrac ? FIG.repeat(w) : String(d).padEnd(w, denTok.t === 'num' ? '' : /\?/.test(denTok.s) ? FIG : '')); return; }
      emit(t);
    });
    if (ii < 0 && x === 0 && n === 0) return { text: '0', star };
    return { text: out.join(''), star };
  }
  function emit(t: Tok) {
    if (t.t === 'lit') push(t.s); else if (t.t === 'num') push(t.s); else if (t.t === 'pct') push('%'); else if (t.t === 'slash') push('/'); else if (t.t === 'star') emitStar(); else if (t.t === 'gen') push(generalText(x)); else if (t.t === 'at') push('');
  }
  // ----- các chỗ giữ chữ số: phần nguyên / phần thập phân -----
  const phIdx = toks.map((t, k) => (t.t === 'ph' ? k : -1)).filter((k) => k >= 0 && (ei < 0 || k < ei));
  if (!phIdx.length) { toks.forEach((t) => (t.t === 'exp' ? push('') : emit(t))); return { text: out.join(''), star }; }
  // vị trí dấu chấm thập phân
  let dotTok = -1, dotPos = -1;
  for (const k of phIdx) { const p = (toks[k] as { s: string }).s.indexOf('.'); if (p >= 0) { dotTok = k; dotPos = p; break; } }
  const intPats: string[] = [], intIdx: number[] = [];
  let decPat = '';
  const decIdx: number[] = [];
  for (const k of phIdx) {
    const s = (toks[k] as { s: string }).s;
    if (dotTok < 0 || k < dotTok) { intPats.push(s); intIdx.push(k); }
    else if (k === dotTok) { intPats.push(s.slice(0, dotPos)); intIdx.push(k); decPat += s.slice(dotPos + 1); decIdx.push(k); }
    else { decPat += s; decIdx.push(k); }
  }
  // chia nghìn: dấu phẩy cuối cụm chỗ giữ số cuối cùng (#,##0,, = triệu; 0.0,, cũng vậy)
  const lastPh = (toks[phIdx[phIdx.length - 1]] as { s: string }).s;
  const scale = /[0#?.],+$/.test(lastPh) ? /,+$/.exec(lastPh)![0].length : 0;
  const intAll = intPats.join('');
  const grouping = /[0#?],+[0#?]/.test(intAll.replace(/,+$/, ''));
  decPat = decPat.replace(/,/g, '');
  const decN = phCount(decPat);
  if (ei >= 0) {
    // ----- khoa học -----
    const expTok = toks[ei] as { sign: string; s: string };
    const intN = Math.max(1, phCount(intAll));
    let e = 0;
    if (x !== 0) {
      const e10 = Math.floor(Math.log10(Math.abs(x)));
      e = /#/.test(intAll) && intN > 1 ? Math.floor(e10 / intN) * intN : e10 - (intN - 1);
    }
    let m = x / 10 ** e;
    let ms = m.toFixed(decN);
    if (+ms >= 10 ** intN && !(/#/.test(intAll) && intN > 1)) { e += 1; m = x / 10 ** e; ms = m.toFixed(decN); }
    const [ip, dp = ''] = ms.split('.');
    const ints = fillInt(ip, intPats.map((p) => p.replace(/,/g, '')));
    const expStr = String(Math.abs(e)).padStart(phCount(expTok.s.replace(/[#?]/g, '')) || 1, '0');
    toks.forEach((t, k) => {
      const ii = intIdx.indexOf(k);
      if (ii >= 0) { push(ints[ii]); if (k === dotTok) push(',' + fillDec(dp, decPat).join('')); return; }
      if (decIdx.includes(k) && k !== dotTok) return;
      if (k === ei) { push('E' + (e < 0 ? '-' : expTok.sign === '+' ? '+' : '') + expStr); return; }
      emit(t);
    });
    return { text: out.join(''), star };
  }
  // ----- số thường -----
  const y = x / 1000 ** scale;
  const fixed = fixDec(y, decN);
  const [ip, dp = ''] = fixed.split('.');
  let ints: string[];
  if (grouping) {
    const minInt = (intAll.match(/0/g) ?? []).length;
    let s = ip === '0' && minInt === 0 ? '' : ip.padStart(minInt, '0');
    s = groupVi(s);
    if (!s && /\?/.test(intAll)) s = FIG;
    ints = intPats.map((_, i) => (i === 0 ? s : ''));
  } else ints = fillInt(ip, intPats.map((p) => p.replace(/,/g, '')));
  const decChars = fillDec(dp, decPat);
  let used = 0;
  const takeDec = (p: string) => { const n = phCount(p); const r = decChars.slice(used, used + n).join(''); used += n; return r; };
  toks.forEach((t, k) => {
    const ii = intIdx.indexOf(k);
    if (ii >= 0) { push(ints[ii]); if (k === dotTok) push(',' + takeDec((t as { s: string }).s.slice(dotPos + 1))); return; }
    if (decIdx.includes(k)) { push(takeDec((t as { s: string }).s)); return; }
    emit(t);
  });
  return { text: out.join(''), star };
}

/** định dạng ngày giờ theo mã (d m y h s, AM/PM, [h], ss.0) */
export function formatDateCode(v: number, code: string): string {
  if (v < 0) return '#'.repeat(8);
  const day = Math.floor(v);
  // Excel coi năm 1900 là năm nhuận: 60 là 29/02/1900, các số trước đó lệch một ngày so với lịch, 0 là 00/01/1900
  const d = new Date(EPOCH + (day < 60 ? day + 1 : day) * 86400000), odd = day === 60 ? 29 : day === 0 ? 0 : -1;
  const Y = day === 0 ? 1900 : d.getUTCFullYear(), M = day === 0 ? 1 : odd === 29 ? 2 : d.getUTCMonth() + 1, D = odd >= 0 ? odd : d.getUTCDate(), W = (day + 6) % 7;
  const fracDigits = /s+\.(0+)/i.exec(code)?.[1].length ?? 0;
  const unit = 10 ** fracDigits;
  const totalU = Math.round((v - day) * 86400 * unit) + day * 86400 * unit;
  const fr = totalU % unit;
  let secs = Math.floor(totalU / unit);
  const totalSecs = secs;
  secs = secs % 86400;
  const h = Math.floor(secs / 3600), mi = Math.floor(secs / 60) % 60, s = secs % 60;
  const ampm = /AM\/PM|SA\/CH|A\/P/i.test(code);
  const re = /"([^"]*)"|\\(.)|_(.)|\*(.)|(\[h+\]|\[m+\]|\[s+\]|yyyy|yyy|yy|y|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|SA\/CH|A\/P|\.0+)|(.)/gi;
  let m: RegExpExecArray | null;
  const raw: { k?: string; lit?: string }[] = [];
  while ((m = re.exec(code))) {
    if (m[5]) raw.push({ k: m[5] });
    else if (m[3] !== undefined || m[4] !== undefined) raw.push({ lit: m[3] !== undefined ? ' ' : '' });
    else raw.push({ lit: m[1] ?? m[2] ?? m[6] });
  }
  const p2 = (n: number) => String(n).padStart(2, '0');
  const hh = ampm ? ((h + 11) % 12) + 1 : h;
  return raw.map((t, i) => {
    if (!t.k) return t.lit!;
    const k = t.k.toLowerCase();
    const prevK = raw.slice(0, i).reverse().find((x) => x.k && !/^\.0/.test(x.k))?.k?.toLowerCase() ?? '';
    const nextK = raw.slice(i + 1).find((x) => x.k && !/^\.0/.test(x.k))?.k?.toLowerCase() ?? '';
    const isMin = /^\[?h/.test(prevK) || /^\[?s/.test(nextK);
    switch (k) {
      case 'yyyy': case 'yyy': return String(Y);
      case 'yy': case 'y': return p2(Y % 100);
      case 'mmmmm': return 'T';
      case 'mmmm': return 'Tháng ' + M;
      case 'mmm': return 'Thg ' + M;
      case 'mm': return isMin ? p2(mi) : p2(M);
      case 'm': return isMin ? String(mi) : String(M);
      case 'dddd': return VI_DOW[W];
      case 'ddd': return VI_DOW_S[W];
      case 'dd': return p2(D);
      case 'd': return String(D);
      case 'hh': return p2(hh);
      case 'h': return String(hh);
      case 'ss': return p2(s);
      case 's': return String(s);
      case 'am/pm': return h < 12 ? 'AM' : 'PM';
      case 'sa/ch': return h < 12 ? 'SA' : 'CH';
      case 'a/p': return h < 12 ? (t.k[0] === 'a' ? 'a' : 'A') : (t.k[0] === 'a' ? 'p' : 'P');
      default:
        if (k.startsWith('[h')) return String(Math.floor(totalSecs / 3600)).padStart(k.length - 2, '0');
        if (k.startsWith('[m')) return String(Math.floor(totalSecs / 60)).padStart(k.length - 2, '0');
        if (k.startsWith('[s')) return String(totalSecs).padStart(k.length - 2, '0');
        if (k.startsWith('.0')) return ',' + String(fr).padStart(fracDigits, '0').slice(0, k.length - 1);
        return t.k;
    }
  }).join('');
}

/** Định dạng số theo mã Excel, kèm màu của phần được dùng và vị trí lấp đầy */
export function formatNumber(v: number, code: string): NumFmtOut {
  const secs = parse(code || 'General');
  // phần số: 1 phần cho mọi số; 2 phần: ≥0 / <0; 3 phần: dương / âm / không; phần thứ 4 (hoặc phần có @) dành cho chữ
  const num = secs.length >= 4 ? secs.slice(0, 3) : secs.filter((s) => !isTextSec(s.body));
  if (!num.length) return { text: generalText(v) };
  let sec: Sec, x = Math.abs(v), sign = v < 0;
  if (num.some((s) => s.cond)) {
    // điều kiện: phần 1 nếu thỏa đk1, phần 2 nếu thỏa đk2 (mặc định < 0), còn lại phần 3
    const c1 = num[0].cond ?? { op: '>', v: 0 };
    const c2 = num[1]?.cond ?? { op: '<', v: 0 };
    if (test(c1, v)) sec = num[0];
    else if (num[1] && (num.length < 3 && !num[1].cond ? true : test(c2, v))) { sec = num[1]; if (!num[1].cond) sign = false; }
    else sec = num[2] ?? num[1] ?? num[0];
  } else if (num.length > 1 && v < 0) { sec = num[1]; sign = false; }
  else if (num.length > 2 && v === 0) sec = num[2];
  else sec = num[0];
  const body = sec.body;
  if (/^\s*general\s*$/i.test(body) || body === '') return { text: (sign ? '-' : '') + generalText(x), color: sec.color };
  if (isDateBody(body)) return { text: formatDateCode(v < 0 && num.length > 1 ? x : v, body), color: sec.color };
  const r = numberSection(x, body);
  return { text: (sign ? '-' : '') + r.text, color: sec.color, star: r.star === undefined ? undefined : r.star + (sign ? 1 : 0) };
}
/** Định dạng chữ theo mã: phần thứ 4 (hoặc mã một phần có @); mã không có phần chữ → giữ nguyên */
export function formatTextCode(s: string, code: string): NumFmtOut {
  const secs = parse(code);
  const sec = secs.length >= 4 ? secs[3] : secs.find((x) => isTextSec(x.body));
  if (!sec) return { text: s };
  let star: number | undefined;
  const out: string[] = [];
  for (const t of tokenize(sec.body)) {
    if (t.t === 'at') out.push(s);
    else if (t.t === 'star') star = out.join('').length;
    else if (t.t === 'lit' || t.t === 'num' || t.t === 'ph') out.push(t.s);
    else if (t.t === 'pct') out.push('%');
    else if (t.t === 'slash') out.push('/');
    else if (t.t === 'gen') out.push('General');
  }
  return { text: out.join(''), color: sec.color, star };
}
/** mã có phải định dạng ngày/giờ (phần đầu) */
export const isDateCode = (code: string) => { const s = parse(code)[0]; return !!s && isDateBody(s.body); };
