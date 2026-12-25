/* Mở tệp CSV thành trang tính và xuất trang tính ra CSV.
   Khi mở: tự dò dấu phân cách; cột có mã bắt đầu bằng số 0 (điện thoại, mã số) giữ dạng Văn bản để không mất số 0;
   ngày dạng năm-tháng-ngày đổi thành ngày của trang tính. */
import { addr } from '../formula';
import { decodeText, parseCsv } from '../writer/mailmerge';
import { textLooksTyped } from './entry';
import { convertPart } from './text-cols-dialog';
import { defaultSetup, type Cell, type SheetData } from './model';
import { textWidth } from './fit';

const ISO = /^\d{4}-\d{1,2}-\d{1,2}$/;
export function csvToSheet(buf: ArrayBuffer, name: string): SheetData {
  const rows = parseCsv(decodeText(buf)), cells: Record<string, Cell> = {}, colW: Record<number, number> = {};
  const n = rows.reduce((m, r) => Math.max(m, r.length), 0);
  for (let c = 0; c < n; c++) {
    // số 0 đầu hoặc dãy số dài hơn 15 chữ số (số tài khoản): cả cột là Văn bản
    const text = rows.some((r) => /^\s*(0\d+|\d{16,})\s*$/.test(r[c] ?? ''));
    let w = 0;
    for (let r = 0; r < rows.length; r++) {
      const x = rows[r][c] ?? ''; if (x === '') continue;
      const e = text && r ? { v: textLooksTyped(x) ? "'" + x : x } : convertPart(x, ISO.test(x.trim()) ? 'ymd' : 'general');
      // ô chữ thường giữ nguyên khoảng trắng đầu, cuối như trong tệp
      const v = !text && e.v === x.trim() && !/^[\d.,+-]/.test(e.v) ? x : e.v, fmt = text && r ? 'text' : (e as { fmt?: string }).fmt;
      cells[addr(r, c)] = { v: v.startsWith('=') ? "'" + v : v, ...(fmt ? { s: { fmt } } : {}) };
      if (r < 200) w = Math.max(w, textWidth(x) + 14);
    }
    if (w > 64) colW[c] = Math.min(320, Math.ceil(w));
  }
  return { name: name.replace(/\.\w+$/, '').replace(/[[\]:*?/\\]/g, ' ').slice(0, 31) || 'Trang 1', cells, colW, setup: defaultSetup() };
}

/** Lưới chữ hiển thị → CSV (UTF-8 có BOM, dấu phẩy) */
export function gridToCsv(rows: string[][]): Uint8Array {
  const q = (s: string) => (/[",;\n\r]|^\s|\s$/.test(s) ? `"${s.replace(/"/g, '""')}"` : s);
  return new TextEncoder().encode('\uFEFF' + rows.map((r) => r.map(q).join(',')).join('\r\n') + '\r\n');
}
