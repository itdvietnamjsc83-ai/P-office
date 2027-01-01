/* Hai tài liệu Writer cùng hiện trong một trang (Xem song song): kiểu chữ dựng riêng cho từng tài liệu đều viết theo .doc, .ed nên đụng nhau.
   Thêm phạm vi của tài liệu vào từng bộ chọn bằng :where() – độ ưu tiên bằng 0 nên thứ tự thắng thua giữa các luật giữ nguyên. */
export const scopeOf = (docId: number | string) => `:where([data-doc="${docId}"]) `;
/** bỏ phạm vi (bản in dựng ở trang khác, không có khung tài liệu) */
export const unscope = (css: string) => css.replace(/:where\(\[data-doc="[^"\]]*"\]\) /g, '');

/** vị trí ký tự kế tiếp nằm ngoài chuỗi, ngoặc tròn, ngoặc vuông */
function seek(s: string, i: number, stop: string): number {
  let dep = 0, q = '';
  for (; i < s.length; i++) {
    const c = s[i];
    if (c === '\\') { i++; continue; }
    if (q) { if (c === q) q = ''; continue; }
    if (c === '"' || c === "'") { q = c; continue; }
    if (!dep && stop.includes(c)) return i;
    if (c === '(' || c === '[') dep++; else if (c === ')' || c === ']') dep--;
  }
  return -1;
}
function selectors(sel: string, sc: string): string {
  const out: string[] = [];
  for (let i = 0; i <= sel.length;) { const j = seek(sel, i, ','), e = j < 0 ? sel.length : j; const p = sel.slice(i, e).trim(); if (p) out.push(p.startsWith(':root ') ? ':root ' + sc + p.slice(6) : sc + p); i = e + 1; }
  return out.join(',');
}
export function scopeCss(css: string, sc: string): string {
  let out = ''; css = css.replace(/\/\*[\s\S]*?\*\//g, '');
  for (let i = 0; i < css.length;) {
    const o = seek(css, i, '{;'); if (o < 0) break;
    const head = css.slice(i, o).trim();
    if (css[o] === ';') { out += head + ';'; i = o + 1; continue; }
    let dep = 1, k = o + 1; while (dep && (k = seek(css, k, '{}')) >= 0) { dep += css[k] === '{' ? 1 : -1; k++; }
    if (k < 0) k = css.length + 1;
    const body = css.slice(o + 1, k - 1);
    out += head[0] === '@' ? (/^@(media|supports|layer|container)/.test(head) ? `${head}{${scopeCss(body, sc)}}` : `${head}{${body}}`) : `${selectors(head, sc)}{${body}}`;
    i = k;
  }
  return out;
}
