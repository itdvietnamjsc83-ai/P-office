/* Cắt xén, đường viền, đậm nhạt, đổi ảnh khác cho ảnh trong Writer (duyệt 31/12/2026). Ảnh gốc luôn giữ nguyên: phần cắt chỉ ghi tỉ lệ từng cạnh
   (data-crop = trái,trên,phải,dưới theo %) như a:srcRect của Word, bỏ cắt lúc nào cũng được. Viền ghi ở data-ln, vẽ bằng outline nên không đổi chỗ chữ. */
export type Crop = [number, number, number, number];
export type PicLine = { w: number; c: string; s: 'solid' | 'dashed' | 'dotted' | 'double' };
export type PicFx = { crop: Crop; op: number; ln: PicLine | null };
const r3 = (v: number) => Math.round(v * 1000) / 1000;

export function cropCss([l, t, r, b]: Crop): string {
  if (l + t + r + b <= 0.01 || l + r >= 99 || t + b >= 99) return '';
  // object-view-box (Chromium) cắt đúng mọi trường hợp; object-fit cover + object-position là phương án cho WebKit (đúng khi chỉ cắt một chiều)
  return `object-fit:cover;object-position:${l + r > 0 ? r3((100 * l) / (l + r)) : 50}% ${t + b > 0 ? r3((100 * t) / (t + b)) : 50}%;object-view-box:inset(${r3(t)}% ${r3(r)}% ${r3(b)}% ${r3(l)}%);`;
}
export const lineCss = (n: PicLine | null) => (n ? `outline:${n.s === 'double' ? n.w * 3 : n.w}pt ${n.s} ${n.c};outline-offset:${r3(-(n.s === 'double' ? n.w * 3 : n.w) / 2)}pt;` : '');
/** thuộc tính data-* của ảnh đọc từ tệp */
export const fxAttrs = (f: PicFx) => `${cropCss(f.crop) ? ` data-crop="${f.crop.map(r3).join(',')}"` : ''}${f.ln ? ` data-ln='${JSON.stringify(f.ln)}'` : ''}`;
export const fxCss = (f: PicFx) => cropCss(f.crop) + lineCss(f.ln) + (f.op < 0.999 ? `opacity:${r3(f.op)};` : '');

/** Cắt, viền, đậm nhạt ghi trong XML ảnh (pic:pic) */
export function fxOfXml(xml: string): PicFx {
  const sr = /<a:srcRect\b([^>]*)>/.exec(xml)?.[1] ?? '', at = (s: string, k: string) => +(new RegExp(`\\b${k}="(-?[\\d.]+)"`).exec(s)?.[1] ?? 0);
  const crop = (['l', 't', 'r', 'b'].map((k) => Math.max(0, at(sr, k) / 1000)) as Crop);
  const am = /<a:alphaModFix\b[^>]*\bamt="(\d+)"/.exec(xml);
  const sp = /<pic:spPr\b[^>]*>[\s\S]*?<\/pic:spPr>/.exec(xml)?.[0] ?? '', lx = /<a:ln\b([^>]*)>([\s\S]*?)<\/a:ln>/.exec(sp);
  const col = lx && /<a:solidFill>\s*(?:<a:srgbClr val="([0-9A-Fa-f]{6})"|<a:prstClr val="(black)"|<a:schemeClr val="(tx1|dk1)"\s*\/>)/.exec(lx[2]);
  const d = lx && /<a:prstDash val="(\w+)"/.exec(lx[2])?.[1];
  const ln: PicLine | null = lx && col ? { w: r3((at(lx[1], 'w') || 9525) / 12700), c: '#' + (col[1] ?? '000000').toUpperCase(), s: /cmpd="dbl"/.test(lx[1]) ? 'double' : d && /dot$/i.test(d) && !/dash/i.test(d) ? 'dotted' : d && d !== 'solid' ? 'dashed' : 'solid' } : null;
  if (ln?.s === 'double') ln.w = r3(ln.w / 3);
  return { crop: cropCss(crop) ? crop : [0, 0, 0, 0], op: am ? +am[1] / 100000 : 1, ln };
}
export const cropOf = (img: Element): Crop => { const v = (img.getAttribute('data-crop') ?? '').split(',').map(Number); return v.length === 4 && v.every((x) => x >= 0 && x < 100) ? (v as Crop) : [0, 0, 0, 0]; };
export const picLine = (img: Element): PicLine | null => { try { const v = JSON.parse(img.getAttribute('data-ln') ?? 'null'); return v && v.w > 0 && /^#[0-9a-f]{6}$/i.test(v.c) ? v : null; } catch { return null; } };
export const fxOf = (img: HTMLElement): PicFx => { const o = parseFloat(img.style.opacity); return { crop: cropOf(img), op: o > 0 && o < 0.999 ? o : 1, ln: picLine(img) }; };

const srcRect = (c: Crop) => (cropCss(c) ? `<a:srcRect${(['l', 't', 'r', 'b'] as const).map((k, i) => (c[i] > 0 ? ` ${k}="${Math.round(c[i] * 1000)}"` : '')).join('')}/>` : '');
const lnXml = (n: PicLine) => `<a:ln w="${Math.round((n.s === 'double' ? n.w * 3 : n.w) * 12700)}"${n.s === 'double' ? ' cmpd="dbl"' : ''}><a:solidFill><a:srgbClr val="${n.c.slice(1).toUpperCase()}"/></a:solidFill>${n.s === 'dashed' ? '<a:prstDash val="dash"/>' : n.s === 'dotted' ? '<a:prstDash val="sysDot"/>' : ''}</a:ln>`;
const alpha = (o: number) => `<a:alphaModFix amt="${Math.round(o * 100000)}"/>`;
/** Ghi phần đã đổi vào XML ảnh; phần không đổi giữ nguyên văn của tệp gốc */
export function patchFx(xml: string, f: PicFx): string {
  const o = fxOfXml(xml), k = (x: unknown) => JSON.stringify(x);
  if (k(o.crop.map(r3)) !== k(f.crop.map(r3))) {
    xml = xml.replace(/<a:srcRect\b[^>]*\/>|<a:srcRect\b[^>]*>\s*<\/a:srcRect>/, '');
    xml = xml.replace(/(<a:blip\b[^>]*\/>|<\/a:blip>)/, (m) => m + srcRect(f.crop));
  }
  if (Math.abs(o.op - f.op) > 0.005) {
    xml = xml.replace(/<a:alphaModFix\b[^>]*\/>/, '');
    if (f.op < 0.999) xml = xml.replace(/<a:blip\b([^>]*?)(\/?)>/, (_m, a: string, self: string) => (self ? `<a:blip${a}>${alpha(f.op)}</a:blip>` : `<a:blip${a}>${alpha(f.op)}`));
  }
  if (k(o.ln) !== k(f.ln)) xml = xml.replace(/<pic:spPr\b[^>]*>[\s\S]*?<\/pic:spPr>/, (sp) => {
    const s = sp.replace(/<a:ln\b[^>]*\/>|<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/, ''); if (!f.ln) return s;
    // thứ tự lược đồ: xfrm, hình, nền, viền, hiệu ứng
    const h = /^<pic:spPr\b[^>]*>(?:<a:xfrm\b[\s\S]*?<\/a:xfrm>)?(?:<a:(prstGeom|custGeom)\b[\s\S]*?<\/a:\1>|<a:prstGeom\b[^>]*\/>)?(?:<a:noFill\/>|<a:(solidFill|gradFill|blipFill|pattFill)\b[\s\S]*?<\/a:\2>)?/.exec(s)![0];
    return h + lnXml(f.ln) + s.slice(h.length);
  });
  return xml;
}

const paint = (img: HTMLElement) => {
  const s = img.style; for (const p of ['object-fit', 'object-position', 'object-view-box', 'outline', 'outline-offset']) s.removeProperty(p);
  for (const d of (cropCss(cropOf(img)) + lineCss(picLine(img))).split(';')) { const i = d.indexOf(':'); if (i > 0) s.setProperty(d.slice(0, i), d.slice(i + 1)); }
};
const sizeOf = (img: HTMLElement): [number, number] => [parseFloat(img.style.width) || img.offsetWidth, parseFloat(img.style.height) || img.offsetHeight];
/** Cắt như Word: phần còn lại giữ đúng tỉ lệ phóng, khung ảnh nhỏ đi theo phần đã cắt (bỏ cắt thì khung trở lại) */
export function setCrop(img: HTMLElement, c: Crop) {
  const o = cropOf(img), [w, h] = sizeOf(img), fw = w / (1 - (o[0] + o[2]) / 100), fh = h / (1 - (o[1] + o[3]) / 100);
  if (cropCss(c)) img.dataset.crop = c.map(r3).join(','); else { delete img.dataset.crop; c = [0, 0, 0, 0]; }
  img.style.width = r3(fw * (1 - (c[0] + c[2]) / 100)) + 'px'; img.style.height = r3(fh * (1 - (c[1] + c[3]) / 100)) + 'px'; img.style.maxWidth = 'none'; paint(img);
}
export function setPicLine(img: HTMLElement, d: Partial<PicLine> | null) {
  if (d) img.dataset.ln = JSON.stringify({ ...(picLine(img) ?? { w: 1, c: '#000000', s: 'solid' }), ...d }); else delete img.dataset.ln; paint(img);
}
export function setPicFade(img: HTMLElement, o: number) { if (o < 0.999) img.style.opacity = String(r3(o)); else img.style.removeProperty('opacity'); }
/** Đổi ảnh khác: giữ bề ngang, vị trí, chữ quanh ảnh, viền, đậm nhạt; chiều cao theo tỉ lệ ảnh mới; bỏ phần cắt của ảnh cũ */
export async function swapPic(img: HTMLImageElement, src: string): Promise<boolean> {
  const n = new Image(); n.src = src; try { await n.decode(); } catch { return false; } if (!n.naturalWidth) return false;
  const [w] = sizeOf(img); img.src = src;
  for (const k of ['data-crop', 'data-kobj', 'data-sig', 'data-w', 'data-h', 'data-svg', 'data-dg']) img.removeAttribute(k);
  img.style.width = r3(w) + 'px'; img.style.height = r3((w * n.naturalHeight) / n.naturalWidth) + 'px'; img.style.maxWidth = 'none'; paint(img); return true;
}
