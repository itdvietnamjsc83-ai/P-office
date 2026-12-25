/* Nhập giá trị vào ô như Excel (vùng Việt Nam): dấu thập phân là dấu phẩy, nhóm hàng nghìn là dấu chấm.
   Excel đổi chữ gõ vào thành SỐ và tự gán định dạng tương ứng khi ô đang ở dạng Chung:
     0,25 → 0.25 · 1.234,5 → 1234.5 (#,##0.00) · 25% → 0.25 (0%) · 12,5% → 0.125 (0.00%)
     1.000 ₫ → 1000 (tiền tệ) · $12 → 12 ("$"#,##0) · (100) → -100 · 1,5E+3 → 1500 (0.00E+00)
   Ô đã định dạng phần trăm thì số gõ vào được hiểu là phần trăm (tùy chọn "nhập phần trăm tự động" của Excel):
     10 → 10% (0.1), 0,1 → 10% (0.1).
   Dấu chấm thập phân kiểu cũ (0.25, 1.5, 0.125) vẫn được nhận; dấu chấm trước đúng 3 chữ số là nhóm nghìn (1.250 = 1250). */

import { parseDate } from '../formula';
import { formatDateCode, isDateCode } from '../numfmt';

export interface Entry { v: string; fmt?: string }

const EPOCH = Date.UTC(1899, 11, 30);
/** giờ gõ vào: 13:30 · 7:05:20 · 1:30 CH/PM → phần ngày (0..1) + có giây + có SA/CH */
function readTime(t: string): { f: number; sec: boolean; ap: boolean } | null {
  const m = /^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?\s*(SA|CH|AM|PM|A|P)?$/i.exec(t);
  if (!m) return null;
  let h = +m[1]; const mi = +m[2], se = m[3] ? +m[3] : 0;
  if (mi > 59 || se > 59) return null;
  if (m[4]) { if (h < 1 || h > 12) return null; const pm = /^(CH|PM|P)$/i.test(m[4]); h = (h % 12) + (pm ? 12 : 0); }
  else if (h > 23) return null;
  return { f: (h * 3600 + mi * 60 + se) / 86400, sec: !!m[3], ap: !!m[4] };
}

const isGeneral = (fmt?: string) => !fmt || fmt === 'general';
/** định dạng phần trăm (mã dựng sẵn hoặc mã tùy chỉnh có % ngoài ngoặc kép) */
export const isPercentFmt = (fmt?: string) =>
  !!fmt && (/^percent\d?$/.test(fmt) || (fmt.startsWith('c:') && /%/.test(fmt.slice(2).split(';')[0].replace(/"[^"]*"|\\./g, ''))));

/** số JS ra chuỗi lưu trong ô (bỏ sai số dấu phẩy động của phép chia 100) */
const numStr = (n: number) => String(Number(n.toPrecision(15)));

/** đọc phần số (không dấu, không ký hiệu); trả về số + số chữ số thập phân đã gõ + có nhóm nghìn hay không */
function readBody(s: string, money = false): { n: number; dec: number; grouped: boolean; sci: boolean } | null {
  let m: RegExpExecArray | null;
  // nhóm nghìn bằng dấu chấm như số Việt Nam hiển thị trong ô: 1.250 · 1.234.567 · 1.234,5 (số tiền 0.000 ₫ cũng vậy)
  if ((m = /^(\d{1,3}(?:\.\d{3})+)(?:,(\d*))?$/.exec(s)) && (money || m[2] !== undefined || /^[1-9]/.test(m[1])))
    return { n: Number(m[1].replace(/\./g, '') + '.' + (m[2] || '0')), dec: (m[2] ?? '').length, grouped: true, sci: false };
  // khoa học: 1,5E+3 · 1.5e3 · 2E-4
  if ((m = /^(\d+(?:[.,]\d*)?|[.,]\d+)[eE]([+-]?\d+)$/.exec(s))) {
    const n = Number(m[1].replace(',', '.') + 'e' + m[2]);
    return isFinite(n) ? { n, dec: 2, grouped: false, sci: true } : null;
  }
  // dấu chấm thập phân kiểu cũ: 0.25 · .5 · 1.5 (một dấu chấm, phần sau không đủ đúng 3 chữ số của nhóm nghìn)
  if ((m = /^(\d*)\.(\d+)$/.exec(s)) && (m[1] !== '' || m[2] !== '')) return { n: Number(s), dec: 0, grouped: false, sci: false };
  // số nguyên hoặc thập phân phẩy: 12 · 0,25 · ,5
  if ((m = /^(\d*)(?:,(\d*))?$/.exec(s)) && (m[1] || m[2])) return { n: Number((m[1] || '0') + '.' + (m[2] || '0')), dec: (m[2] ?? '').length, grouped: false, sci: false };
  return null;
}

/** Ô CHỮ của tệp (t="s"/"str"/"inlineStr") mà nội dung trông như số, ngày, TRUE/FALSE hay mã lỗi: phải giữ là chữ (thêm dấu ' ở đầu),
 *  nếu không lúc lưu sẽ bị ghi thành số/ngày (cùng phép thử với lúc ghi ô trong xlsx.ts: Number(), parseDate…). Vd. " 1" có dấu cách
 *  không ngắt ở đầu, "0x1F", ".5", "31/12/2021" gõ dạng chữ. */
export function textLooksTyped(v: string): boolean {
  if (v.trim() === '') return false;
  const n = Number(v);
  if (!isNaN(n) && isFinite(n)) return true;
  if (/^(TRUE|FALSE)$/i.test(v) || /^#(N\/A|VALUE!|REF!|DIV\/0!|NUM!|NAME\?|NULL!)$/.test(v)) return true;
  return parseDate(v) !== null;
}

/** chữ người dùng gõ → giá trị lưu + định dạng ngụ ý (chỉ đặt khi ô đang Chung) */
export function parseEntry(text: string, fmt?: string): Entry {
  // ô dạng Văn bản: số, ngày gõ vào là chữ (giữ số 0 đầu), đánh dấu bằng ' ở đầu
  if ((fmt === 'text' || fmt === 'c:@') && textLooksTyped(text)) return { v: "'" + text };
  if (fmt === 'text' || fmt === 'c:@' || text === '' || text.startsWith('=') || text.startsWith("'") || text.includes('\n')) return { v: text };
  let s = text.trim();
  if (!s) return { v: text };
  // giờ, ngày + giờ như Excel: lưu thành số sê-ri để tính toán được
  const tm = readTime(s);
  if (tm) return { v: numStr(tm.f), ...(isGeneral(fmt) ? { fmt: `c:${tm.ap ? 'h:mm' + (tm.sec ? ':ss' : '') + ' AM/PM' : 'h:mm' + (tm.sec ? ':ss' : '')}` } : {}) };
  const dt = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})\s+(.+)$/.exec(s);
  if (dt) {
    const t2 = readTime(dt[4]), d = +dt[1], mo = +dt[2], y = +dt[3];
    if (t2 && mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
      const day = (Date.UTC(y, mo - 1, d) - EPOCH) / 86400000;
      return { v: numStr(day + t2.f), ...(isGeneral(fmt) ? { fmt: `c:dd/mm/yyyy h:mm${t2.sec ? ':ss' : ''}` } : {}) };
    }
  }
  let neg = false, pct = false, cur: '' | 'vnd' | 'usd' = '';
  if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1).trim(); }
  if (/^[-+]/.test(s)) { if (s[0] === '-') neg = !neg; s = s.slice(1).trim(); }
  if (s.endsWith('%')) { pct = true; s = s.slice(0, -1).trim(); }
  if (/^₫/.test(s)) { cur = 'vnd'; s = s.slice(1).trim(); }
  else if (/(₫|đ|VND)$/i.test(s)) { cur = 'vnd'; s = s.replace(/(₫|đ|VND)$/i, '').trim(); }
  else if (s.startsWith('$')) { cur = 'usd'; s = s.slice(1).trim(); }
  if (!neg && s.startsWith('-') && cur) { neg = true; s = s.slice(1).trim(); }
  if (pct && cur) return { v: text };
  const b = readBody(s, !!cur);
  if (!b) return { v: text };
  let n = neg ? -b.n : b.n;
  if (pct) n = n / 100;
  else if (!cur && isPercentFmt(fmt) && Math.abs(n) >= 1) n = n / 100;
  const v = numStr(n);
  if (!isGeneral(fmt)) return { v };
  const dec = b.dec ? 2 : 0;
  if (pct) return { v, fmt: `percent${b.dec ? 2 : 0}` };
  if (cur === 'vnd') return { v, fmt: `currency${dec}` };
  if (cur === 'usd') return { v, fmt: `c:"$"#,##0${dec ? '.00' : ''}` };
  if (b.sci) return { v, fmt: 'c:0.00E+00' };
  if (b.grouped) return { v, fmt: dec ? 'number2' : 'int' };
  return { v };
}

/** chữ hiện ở thanh công thức/ô đang sửa cho giá trị lưu (như Excel VN): số dùng dấu phẩy thập phân,
    ô phần trăm hiện 25% */
export function editText(v: string, fmt?: string): string {
  // ô dạng Văn bản: dấu ' chỉ là cách lưu, không hiện cho người dùng
  if ((fmt === 'text' || fmt === 'c:@') && v.startsWith("'") && textLooksTyped(v.slice(1))) return v.slice(1);
  if (!v || v.startsWith('=') || !/^-?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(v)) return v;
  const n = Number(v);
  if (!isFinite(n)) return v;
  if (isPercentFmt(fmt)) return numStr(n * 100).replace('.', ',') + '%';
  // ô ngày/giờ: thanh công thức hiện ngày dd/mm/yyyy và giờ h:mm:ss như Excel
  const code = fmt === 'date' ? 'dd/mm/yyyy' : fmt?.startsWith('c:') ? fmt.slice(2) : '';
  if (code && n >= 0 && isDateCode(code)) {
    const day = Math.floor(n), frac = n - day;
    const parts = [day >= 1 || !frac ? formatDateCode(day, 'dd/mm/yyyy') : '', frac > 1e-9 ? formatDateCode(frac, 'h:mm:ss') : ''];
    return parts.filter(Boolean).join(' ');
  }
  return (/e/i.test(v) ? v.toUpperCase() : numStr(n)).replace('.', ',');
}
