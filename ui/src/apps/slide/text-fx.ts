/* Hiệu ứng chữ (Chữ nghệ thuật): viền chữ, tô chuyển sắc, tô họa tiết, bóng, phản chiếu. Dùng chung cho Writer, Sheet, Slide;
   đọc và ghi a:rPr (Excel, PowerPoint) và w14:* (Word). Số đo tính bằng pt. */
import { at, atn, kid, kids } from '../writer/docx-common';
export type TextFx = {
  /** màu chữ lúc đặt kiểu: người dùng đổi màu chữ khác thì bỏ phần tô, giữ viền và bóng */ c: string;
  g?: { s: [number, string][]; a: number }; p?: { n: string; f: string; b: string }; ln?: { c: string; w: number }; sh?: { x: number; y: number; b: number; c: string; a: number }; rf?: 1;
};
type ColorOf = (el: Element) => string | undefined;
const r2 = (v: number) => Math.round(v * 100) / 100;
const hex = (c: string) => (/^#[0-9a-f]{6}$/i.test(c) ? c.slice(1).toUpperCase() : '000000');
/** màu có độ trong suốt → màu gốc */
const solid = (c?: string) => { const m = /rgba?\((\d+)[, ]+(\d+)[, ]+(\d+)/.exec(c ?? ''); return m ? '#' + [m[1], m[2], m[3]].map((v) => (+v).toString(16).padStart(2, '0')).join('').toUpperCase() : c ?? '#000000'; };
const rgba = (c: string, a: number) => { const n = parseInt(hex(c), 16); return `rgba(${n >> 16}, ${(n >> 8) & 255}, ${n & 255}, ${r2(a)})`; };
/** góc của nét gạch trong họa tiết (0 = sọc ngang) */
const PAT_ANG: Record<string, number> = { narHorz: 0, dkHorz: 0, ltHorz: 0, horz: 0, dkUpDiag: 45, wdUpDiag: 45, ltUpDiag: 45, upDiag: 45, dkDnDiag: 135, wdDnDiag: 135, ltDnDiag: 135, dnDiag: 135, vert: 90, dkVert: 90, narVert: 90, ltVert: 90 };
const same = (a: string, b?: string) => !b || a.toLowerCase() === b.toLowerCase();
/** kiểu dáng để vẽ; k = px trên 1 pt; color = màu chữ đang dùng */
export function fxCss(fx: TextFx, k: number, color?: string): Record<string, string> {
  const o: Record<string, string> = {}, fill = same(fx.c, color);
  if (fx.ln) { o['-webkit-text-stroke'] = `${r2(fx.ln.w * k * 2)}px ${fx.ln.c}`; o['paint-order'] = 'stroke fill'; }
  const bg = !fill ? '' : fx.g ? `linear-gradient(${r2(fx.g.a + 90)}deg, ${fx.g.s.map(([p, c]) => `${c} ${r2(p * 100)}%`).join(', ')})` : fx.p ? `repeating-linear-gradient(${180 - (PAT_ANG[fx.p.n] ?? 45)}deg, ${fx.p.f} 0px, ${fx.p.f} ${r2(1.1 * k)}px, ${fx.p.b} ${r2(1.1 * k)}px, ${fx.p.b} ${r2(2.2 * k)}px)` : '';
  if (bg) { o['background-image'] = bg; o['-webkit-background-clip'] = 'text'; o['background-clip'] = 'text'; o['-webkit-text-fill-color'] = 'transparent'; }
  if (fx.sh) o.filter = `drop-shadow(${r2(fx.sh.x * k)}px ${r2(fx.sh.y * k)}px ${r2(fx.sh.b * k)}px ${rgba(fx.sh.c, fx.sh.a)})`;
  if (fx.rf) { o.display = 'inline-block'; o['-webkit-box-reflect'] = 'below -0.3em linear-gradient(transparent 45%, rgba(0, 0, 0, 0.35))'; }
  return o;
}
const camel = (k: string) => k.replace(/^-webkit-/, 'Webkit-').replace(/-([a-z])/g, (_, c: string) => c.toUpperCase());
export const fxStyle = (fx: TextFx, k: number, color?: string) => Object.fromEntries(Object.entries(fxCss(fx, k, color)).map(([a, v]) => [camel(a), v]));
/** thuộc tính style kèm hiệu ứng để Writer giữ và ghi lại: --tfx là toàn bộ hiệu ứng, viết thành MỘT từ (x + mã hex): WebKit (bản Mac) ghi lại giá trị theo
    từng mảnh, chèn chú thích vào giữa (0.5 thành 0, chú thích, .5) nên dạng có dấu chấm, phần trăm đọc lại không được */
export const fxDecl = (fx: TextFx, k = 4 / 3) => `--tfx:x${Array.from(encodeURIComponent(JSON.stringify(fx)), (c) => c.charCodeAt(0).toString(16)).join('')};` + Object.entries(fxCss(fx, k)).map(([a, v]) => `${a}:${v}`).join(';');
export function fxOf(v: string | null | undefined): TextFx | undefined { if (!v) return undefined; try { const t = v.trim(), o = JSON.parse(decodeURIComponent(/^x[0-9a-f]+$/.test(t) ? (t.slice(1).match(/../g) ?? []).map((h) => String.fromCharCode(parseInt(h, 16))).join('') : t.replace(/\/\*\*\//g, ''))) as TextFx; return o && typeof o.c === 'string' ? o : undefined; } catch { return undefined; } }

const FX_KEYS = ['-webkit-text-stroke', 'paint-order', 'background-image', '-webkit-background-clip', 'background-clip', '-webkit-text-fill-color', 'filter', '-webkit-box-reflect'];
/** Writer: vừa đổi màu chữ thì vẽ lại chữ nghệ thuật (màu mới thay phần tô chuyển sắc, họa tiết; viền và bóng còn nguyên) */
export function fxRecolor(root: ParentNode | null | undefined): void {
  root?.querySelectorAll<HTMLElement>('[style*="--tfx"]').forEach((e) => {
    const fx = fxOf(e.style.getPropertyValue('--tfx')); if (!fx) return;
    const css = fxCss(fx, 4 / 3, solid(e.style.color || fx.c)), had = e.style.getPropertyValue('background-image') !== ''; if (had === !!css['background-image']) return;
    FX_KEYS.forEach((k) => e.style.removeProperty(k)); Object.entries(css).forEach(([k, v]) => e.style.setProperty(k, v));
  });
}

/* ---------- XML ---------- */
/** phần tử trong a:rPr hoặc w:rPr (w14) → hiệu ứng */
export function readFx(rPr: Element | null | undefined, c: string, color: ColorOf, w14 = false): TextFx | undefined {
  if (!rPr) return undefined; const fx: TextFx = { c }, pick = (n: string) => kid(rPr, n);
  const ln = pick(w14 ? 'textOutline' : 'ln'), lf = kid(ln, 'solidFill'), lc = lf ? color(lf) : undefined; if (ln && lc) fx.ln = { c: lc, w: r2((atn(ln, 'w') ?? 9525) / 12700) };
  const src = w14 ? pick('textFill') : rPr, gf = kid(src, 'gradFill'), pf = kid(src, 'pattFill');
  if (gf) { const s = kids(kid(gf, 'gsLst'), 'gs').flatMap((g): [number, string][] => { const v = color(g); return v ? [[(atn(g, 'pos') ?? 0) / 100000, v]] : []; }).sort((a, b) => a[0] - b[0]); if (s.length > 1) fx.g = { s, a: (atn(kid(gf, 'lin'), 'ang') ?? 5400000) / 60000 }; }
  if (pf) { const f = kid(pf, 'fgClr'), b = kid(pf, 'bgClr'); fx.p = { n: at(pf, 'prst') ?? 'dkUpDiag', f: (f && color(f)) || c, b: (b && color(b)) || '#FFFFFF' }; }
  const sh = w14 ? pick('shadow') : kid(pick('effectLst'), 'outerShdw');
  if (sh) { const d = (atn(sh, 'dist') ?? 0) / 12700, a = ((atn(sh, 'dir') ?? 0) / 60000) * (Math.PI / 180), al = atn(sh.getElementsByTagNameNS('*', 'alpha')[0], 'val') ?? (w14 ? 0 : 100000); fx.sh = { x: r2(d * Math.cos(a)), y: r2(d * Math.sin(a)), b: r2((atn(sh, 'blurRad') ?? 0) / 12700), c: solid(color(sh)), a: w14 ? 1 - al / 100000 : al / 100000 }; }
  if (w14 ? pick('reflection') : kid(pick('effectLst'), 'reflection')) fx.rf = 1;
  return fx.ln || fx.g || fx.p || fx.sh || fx.rf ? fx : undefined;
}
const polar = (x: number, y: number) => ({ d: Math.round(Math.hypot(x, y) * 12700), a: Math.round((((Math.atan2(y, x) * 180) / Math.PI + 360) % 360) * 60000) });
/** phần đứng trước a:latin trong a:rPr: a:ln, tô, a:effectLst */
export function fxDml(fx: TextFx, color: string): string {
  const clr = (c: string, in2 = '') => `<a:srgbClr val="${hex(c)}">${in2}</a:srgbClr>`, fill = same(fx.c, color), q = fx.sh && polar(fx.sh.x, fx.sh.y);
  return (fx.ln ? `<a:ln w="${Math.round(fx.ln.w * 12700)}"><a:solidFill>${clr(fx.ln.c)}</a:solidFill><a:round/></a:ln>` : '')
    + (fill && fx.g ? `<a:gradFill><a:gsLst>${fx.g.s.map(([p, c]) => `<a:gs pos="${Math.round(p * 100000)}">${clr(c)}</a:gs>`).join('')}</a:gsLst><a:lin ang="${Math.round(fx.g.a * 60000)}" scaled="0"/></a:gradFill>` : fill && fx.p ? `<a:pattFill prst="${fx.p.n}"><a:fgClr>${clr(fx.p.f)}</a:fgClr><a:bgClr>${clr(fx.p.b)}</a:bgClr></a:pattFill>` : `<a:solidFill>${clr(color)}</a:solidFill>`)
    + (fx.sh || fx.rf ? `<a:effectLst>${fx.sh && q ? `<a:outerShdw blurRad="${Math.round(fx.sh.b * 12700)}" dist="${q.d}" dir="${q.a}" algn="tl" rotWithShape="0">${clr(fx.sh.c, `<a:alpha val="${Math.round(fx.sh.a * 100000)}"/>`)}</a:outerShdw>` : ''}${fx.rf ? '<a:reflection blurRad="6350" stA="55000" endPos="45500" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>' : ''}</a:effectLst>` : '');
}
/** w14:* đặt cuối w:rPr của Word (thứ tự: shadow, reflection, textOutline, textFill) */
export function fxW14(fx: TextFx, color: string): string {
  const clr = (c: string, in2 = '') => `<w14:srgbClr w14:val="${hex(c)}">${in2}</w14:srgbClr>`, q = fx.sh && polar(fx.sh.x, fx.sh.y), fill = same(fx.c, color);
  const pat = fx.p ? Array.from({ length: 5 }, (_, i): [number, string][] => [[i / 5, fx.p!.f], [(i + 0.5) / 5, fx.p!.f], [(i + 0.501) / 5, fx.p!.b], [(i + 0.999) / 5, fx.p!.b]]).flat() : undefined;
  const g = !fill ? undefined : fx.g ?? (pat && fx.p ? { s: pat.slice(0, 10), a: PAT_ANG[fx.p.n] === 0 ? 90 : 45 } : undefined);
  return (fx.sh && q ? `<w14:shadow w14:blurRad="${Math.round(fx.sh.b * 12700)}" w14:dist="${q.d}" w14:dir="${q.a}" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl">${clr(fx.sh.c, `<w14:alpha w14:val="${Math.round((1 - fx.sh.a) * 100000)}"/>`)}</w14:shadow>` : '')
    + (fx.rf ? '<w14:reflection w14:blurRad="6350" w14:stA="55000" w14:stPos="0" w14:endA="0" w14:endPos="45500" w14:dist="0" w14:dir="5400000" w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/>' : '')
    + (fx.ln ? `<w14:textOutline w14:w="${Math.round(fx.ln.w * 12700)}" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr"><w14:solidFill>${clr(fx.ln.c)}</w14:solidFill><w14:prstDash w14:val="solid"/><w14:round/></w14:textOutline>` : '')
    + (g ? `<w14:textFill><w14:gradFill><w14:gsLst>${g.s.map(([p, c]) => `<w14:gs w14:pos="${Math.round(p * 100000)}">${clr(c)}</w14:gs>`).join('')}</w14:gsLst><w14:lin w14:ang="${Math.round(g.a * 60000)}" w14:scaled="0"/></w14:gradFill></w14:textFill>` : '');
}

/* ---------- 20 kiểu có sẵn ---------- */
const mix = (c: string, to: string, f: number) => { const a = parseInt(hex(c), 16), b = parseInt(hex(to), 16), m = (s: number) => Math.round(((a >> s) & 255) * (1 - f) + ((b >> s) & 255) * f); return '#' + [16, 8, 0].map((s) => m(s).toString(16).padStart(2, '0')).join('').toUpperCase(); };
const W = '#FFFFFF', K = '#000000', DEF = ['#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E'];
export function wordArts(accents?: string[]): { name: string; fx: TextFx }[] {
  const [a1, a2, a3, a4, a5] = accents && accents.length >= 5 ? accents : DEF, soft = (a = 0.4) => ({ x: 1.5, y: 1.5, b: 2, c: K, a }), hard = (c: string) => ({ x: 2, y: 2, b: 0, c, a: 1 }), v = (s: string[], a = 90) => ({ s: s.map((c, i): [number, string] => [i / (s.length - 1), c]), a });
  return [
    { name: 'Đen, có bóng', fx: { c: K, sh: soft() } }, { name: 'Xanh đậm, có bóng', fx: { c: a1, sh: soft() } }, { name: 'Cam nhạt, viền cam', fx: { c: mix(a2, W, 0.6), ln: { c: a2, w: 1 } } }, { name: 'Trắng, viền tím', fx: { c: W, ln: { c: a5, w: 0.75 }, sh: soft(0.2) } }, { name: 'Xanh trời, nổi khối', fx: { c: a4, g: v([mix(a4, W, 0.35), a4, mix(a4, K, 0.35)]), sh: soft(0.35) } },
    { name: 'Xám chuyển sắc', fx: { c: '#7F7F7F', g: v(['#595959', '#A6A6A6', '#D9D9D9']) } }, { name: 'Tím, phản chiếu', fx: { c: a5, g: v([mix(a5, W, 0.3), a5]), rf: 1 } }, { name: 'Xanh nhạt, viền xanh trời', fx: { c: mix(a4, W, 0.6), g: v([mix(a4, W, 0.75), mix(a4, W, 0.4)]), ln: { c: a4, w: 0.75 } } }, { name: 'Trắng, viền xanh đậm, có bóng', fx: { c: W, ln: { c: a1, w: 1 }, sh: { x: 1.5, y: 1.5, b: 1, c: a1, a: 0.5 } } }, { name: 'Xanh lá, nổi khối', fx: { c: a3, g: v([mix(a3, W, 0.2), a3, mix(a3, K, 0.45)]), sh: soft(0.3) } },
    { name: 'Đen, viền trắng, bóng đậm', fx: { c: K, ln: { c: W, w: 0.75 }, sh: hard('#595959') } }, { name: 'Đen, viền trắng, bóng tím', fx: { c: '#262626', ln: { c: W, w: 0.75 }, sh: hard(a5) } }, { name: 'Tím, viền trắng, bóng nhạt', fx: { c: a5, ln: { c: W, w: 0.75 }, sh: hard(mix(a5, W, 0.55)) } }, { name: 'Trắng, viền cam, bóng cam', fx: { c: W, ln: { c: a2, w: 1 }, sh: hard(a2) } }, { name: 'Xám bạc, nổi khối', fx: { c: '#D9D9D9', g: v(['#F2F2F2', '#BFBFBF']), sh: { x: 1.5, y: 1.5, b: 1, c: '#7F7F7F', a: 0.9 } } },
    { name: 'Sọc xám đậm, có bóng', fx: { c: '#404040', p: { n: 'dkUpDiag', f: '#262626', b: '#7F7F7F' }, sh: soft(0.45) } }, { name: 'Sọc ngang xanh lá', fx: { c: a3, p: { n: 'narHorz', f: a3, b: mix(a3, W, 0.7) }, ln: { c: a3, w: 0.75 } } }, { name: 'Sọc xanh đậm, bóng nhạt', fx: { c: a1, p: { n: 'narHorz', f: a1, b: mix(a1, W, 0.55) }, ln: { c: a1, w: 0.5 }, sh: { x: 1.5, y: 1.5, b: 1, c: a4, a: 0.4 } } }, { name: 'Sọc tím nhạt, viền tím', fx: { c: a5, p: { n: 'ltUpDiag', f: mix(a5, W, 0.35), b: W }, ln: { c: a5, w: 0.75 } } }, { name: 'Sọc xanh than, bóng đậm', fx: { c: mix(a1, K, 0.55), p: { n: 'dkUpDiag', f: mix(a1, K, 0.65), b: mix(a1, W, 0.25) }, sh: hard(mix(a1, W, 0.65)) } },
  ];
}
