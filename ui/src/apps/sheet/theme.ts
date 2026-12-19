/* Màu chủ đề của sổ (theme1.xml): thứ tự chỉ số như SpreadsheetML – 0 lt1, 1 dk1, 2 lt2, 3 dk2, 4–9 accent1–6, 10 hlink, 11 folHlink.
   Dùng cho màu theo chủ đề trong styles.xml và cho kiểu bảng có sẵn (TableStyleMedium2…). */

/** chủ đề Office mặc định (Excel 2013–2021) – dùng khi tệp không có theme1.xml và cho sổ mới */
export const DEFAULT_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];

/** tint của Excel (−1…1): âm làm tối, dương làm sáng theo độ sáng HSL */
export function applyTint(hex: string, tint: number): string {
  const r = parseInt(hex.slice(0, 2), 16) / 255, g = parseInt(hex.slice(2, 4), 16) / 255, b = parseInt(hex.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b); let h = 0, s = 0; let l = (max + min) / 2;
  if (max !== min) { const d = max - min; s = l > 0.5 ? d / (2 - max - min) : d / (max + min); h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const f = (t: number) => { if (t < 0) t += 1; if (t > 1) t -= 1; if (t < 1 / 6) return p + (q - p) * 6 * t; if (t < 1 / 2) return q; if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6; return p; };
  const to = (x: number) => Math.round(Math.max(0, Math.min(1, x)) * 255).toString(16).padStart(2, '0').toUpperCase();
  return s === 0 ? to(l) + to(l) + to(l) : to(f(h + 1 / 3)) + to(f(h)) + to(f(h - 1 / 3));
}

/** màu chủ đề (chỉ số, tint) → #RRGGBB */
export function themeHex(idx: number, tint = 0, theme?: string[]): string {
  let hex = (theme ?? DEFAULT_THEME)[idx] ?? DEFAULT_THEME[idx] ?? '000000';
  if (tint) hex = applyTint(hex, tint);
  return '#' + hex.toUpperCase();
}

/** theme1.xml tối thiểu cho sổ mới (để Excel/LibreOffice dùng đúng màu chủ đề và phông mà P.Office đã hiển thị) */
export function themeXml(theme: string[] = DEFAULT_THEME, font = 'Calibri'): string {
  const c = (i: number) => `<a:srgbClr val="${theme[i] ?? DEFAULT_THEME[i]}"/>`;
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const ln = (w: number) => `<a:ln w="${w}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`;
  const fontEsc = font.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>`
    + `<a:clrScheme name="Office"><a:dk1>${c(1)}</a:dk1><a:lt1>${c(0)}</a:lt1><a:dk2>${c(3)}</a:dk2><a:lt2>${c(2)}</a:lt2>`
    + `<a:accent1>${c(4)}</a:accent1><a:accent2>${c(5)}</a:accent2><a:accent3>${c(6)}</a:accent3><a:accent4>${c(7)}</a:accent4><a:accent5>${c(8)}</a:accent5><a:accent6>${c(9)}</a:accent6>`
    + `<a:hlink>${c(10)}</a:hlink><a:folHlink>${c(11)}</a:folHlink></a:clrScheme>`
    + `<a:fontScheme name="Office"><a:majorFont><a:latin typeface="${fontEsc}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="${fontEsc}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>`
    + `<a:fmtScheme name="Office"><a:fillStyleLst>${fill}${fill}${fill}</a:fillStyleLst><a:lnStyleLst>${ln(6350)}${ln(12700)}${ln(19050)}</a:lnStyleLst>`
    + `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>`
    + `<a:bgFillStyleLst>${fill}${fill}${fill}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
}
