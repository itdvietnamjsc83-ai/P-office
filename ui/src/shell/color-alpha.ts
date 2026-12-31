/* Màu có độ trong suốt dùng chung cho hình của Writer và Slide: #RRGGBB hoặc rgba(…). */
type RGBA = { r: number; g: number; b: number; a: number };
export function parseColor(c: string): RGBA {
  const h = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})?$/i.exec(c.trim());
  if (h) return { r: parseInt(h[1], 16), g: parseInt(h[2], 16), b: parseInt(h[3], 16), a: h[4] ? parseInt(h[4], 16) / 255 : 1 };
  const m = /rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,/\s]+([\d.]+))?\s*\)/.exec(c);
  return m ? { r: +m[1], g: +m[2], b: +m[3], a: m[4] === undefined ? 1 : +m[4] } : { r: 0, g: 0, b: 0, a: 1 };
}
export const hx = (n: number) => Math.round(Math.max(0, Math.min(255, n))).toString(16).padStart(2, '0').toUpperCase();
export const withAlpha = (c: string, a: number) => { const p = parseColor(c); return a >= 0.999 ? `#${hx(p.r)}${hx(p.g)}${hx(p.b)}` : `rgba(${p.r}, ${p.g}, ${p.b}, ${+a.toFixed(3)})`; };
