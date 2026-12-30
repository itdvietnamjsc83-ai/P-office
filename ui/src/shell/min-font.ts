/* Trình duyệt không cho chữ nhỏ hơn một cỡ tối thiểu khi trang bị thu bằng CSS zoom (Safari/WKWebView: 9 px, WebView2 và Android: 6 px), còn khung,
   cột, hàng thì vẫn thu đủ → chữ to hơn ô, bị cắt, xuống dòng khác (S80, bản Mac 30/12/2026). Chỗ nào thu nhỏ trang tính thì hỏi tệp này:
   - fsAdjust: hệ số font-size-adjust kéo chữ về đúng cỡ (tính trên cỡ chữ sau khi trình duyệt đã nâng lên tối thiểu);
   - needsTransform: trang có chữ sẽ bị nâng cỡ → thu bằng transform (không bị luật cỡ tối thiểu). */
let min: number | null = null;
/** cỡ chữ tối thiểu (px) trình duyệt đang áp; 0 = không áp */
export function minFontPx(): number {
  if (min !== null) return min;
  if (typeof document === 'undefined' || !document.body) return 0;
  const d = document.createElement('div');
  d.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden;white-space:nowrap;font-family:Arial,sans-serif';
  d.innerHTML = '<span style="font-size:200px">mmmmmmmmmm</span><br><span style="font-size:40px;zoom:.05">mmmmmmmmmm</span>';
  document.body.appendChild(d);
  const [a, b] = Array.from(d.querySelectorAll('span')).map((x) => x.getBoundingClientRect().width); d.remove();
  if (!a) return 0;
  const px = (b / a) * 200; return (min = px > 2.3 ? Math.round(px * 4) / 4 : 0); // 40 px × 0,05 = 2 px nếu không bị nâng
}
const exMemo = new Map<string, number>();
/** chiều cao chữ x so với cỡ chữ của phông thật đang dùng (gốc tính của font-size-adjust) */
function aspect(fam: string, b: boolean, i: boolean): number {
  const k = `${fam}|${b ? 1 : 0}${i ? 1 : 0}`, hit = exMemo.get(k); if (hit !== undefined) return hit;
  const e = document.createElement('div');
  e.style.cssText = `position:absolute;left:0;top:0;visibility:hidden;font-family:${fam};font-size:1000px;font-weight:${b ? 700 : 400};font-style:${i ? 'italic' : 'normal'};width:1ex;height:1px`;
  document.body.appendChild(e); const v = e.getBoundingClientRect().width / 1000; e.remove();
  if (exMemo.size > 400) exMemo.clear(); exMemo.set(k, v); return v;
}
const effMemo = new Map<string, number>();
/** cỡ chữ (px màn hình) trình duyệt thật sự vẽ cho chữ px thu theo k. rel: chữ con cỡ 0.7em (chỉ số trên, dưới) của chữ px.
 *  Mỗi đời WebKit xử lý chữ vốn đã nhỏ hơn mức tối thiểu một kiểu (giữ nguyên cỡ gốc, hoặc thu bình thường) nên vẽ thử rồi chọn trường hợp khớp nhất */
function drawn(px: number, k: number, rel = 1): number {
  const m = minFontPx(), want = px * rel * k; if (!m || want >= m) return want;
  const key = `${px.toFixed(2)}|${k.toFixed(4)}|${rel}`, hit = effMemo.get(key); if (hit !== undefined) return hit;
  const d = document.createElement('div'), t = 'mmmmmmmmmm';
  d.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden;white-space:nowrap;font-family:Arial,sans-serif';
  const span = (z: number, f: number) => `<span style="zoom:${z};font-size:${f}px"><span${rel === 1 ? '' : ` style="font-size:${rel}em"`}>${t}</span></span>`;
  d.innerHTML = `<div><span style="font-size:200px">${t}</span></div><div>${span(k, px)}</div>`;
  document.body.appendChild(d); const w = Array.from(d.children).map((x) => { const q = x.querySelectorAll('span'); return q[q.length - 1].getBoundingClientRect().width; }); d.remove();
  const got = (w[1] / w[0]) * 200, v = [want, m, Math.min(m, px * rel)].reduce((a, b) => (Math.abs(b - got) < Math.abs(a - got) ? b : a));
  if (effMemo.size > 2000) effMemo.clear(); effMemo.set(key, v); return v;
}
/** font-size-adjust cho chữ cỡ pt vẽ ở tỉ lệ k (rel: xem drawn); null = trình duyệt vẽ đúng cỡ */
export function fsAdjust(fam: string, pt: number, b: boolean, i: boolean, k: number, rel = 1): string | null {
  const px = (pt * 96) / 72, want = px * rel * k; if (k >= 1 || want >= 12) return null; // không cần đo khi chữ còn lớn
  const v = drawn(px, k, rel); if (v <= want * 1.02) return null;
  const a = aspect(fam, b, i); return a > 0 ? ((a * want) / v).toFixed(4) : null;
}
/** HTML của trang có chữ bị nâng cỡ khi thu theo tỉ lệ z bằng CSS zoom */
export function needsTransform(html: string, z: number): boolean {
  const m = minFontPx(); if (!m) return false;
  const inner = Math.min(1, ...Array.from(html.matchAll(/zoom:\s*([\d.]+)/g), (x) => +x[1] || 1)), k = z * inner;
  if (k >= 1) return false;
  const low = (px: number) => px > 0 && drawn(px, k) > px * k * 1.02;
  if (low((11 * 96) / 72)) return true;
  for (const f of new Set(Array.from(html.matchAll(/font-size:\s*([\d.]+)(pt|px)/g), (x) => +x[1] * (x[2] === 'pt' ? 96 / 72 : 1)))) if (low(f)) return true;
  return false;
}
