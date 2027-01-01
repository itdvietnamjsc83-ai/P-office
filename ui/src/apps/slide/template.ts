/* Kiểu chữ mẫu của bố cục tạo trong P.Office. Bộ ghi PPTX và khung soạn thảo cùng dùng các hàm này,
   nên trang mới hiện đúng như khi lưu rồi mở lại (cỡ chữ từng cấp, dấu đầu dòng, thụt lề, khoảng cách). */
import { escT, parseXml } from '../writer/docx-common';
import type { Layout, LayoutKind, Master, Ph, Rich, SlideT } from './model';
import { readRich, richPrint, type RichOpts } from './rich';
import { refollow } from './ops';

const NS = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const attr = (s: string) => escT(s).replace(/"/g, '&quot;');
const hex6 = (c: string) => { const m = /^#?([0-9a-f]{6})/i.exec(c.trim()); return m ? m[1].toUpperCase() : '000000'; };
const fmt = (sz: number, color: string, font: string, b = false) => `<a:defRPr sz="${sz}"${b ? ' b="1"' : ''}><a:solidFill><a:srgbClr val="${hex6(color)}"/></a:solidFill><a:latin typeface="${attr(font)}"/></a:defRPr>`;

/** chín cấp của kiểu chữ Slide Master; sz: cỡ cấp một (1/100 pt), mỗi cấp nhỏ đi 2 pt */
export const levelsXml = (sz: number, color: string, font: string, bullets: boolean) => [1, 2, 3, 4, 5, 6, 7, 8, 9].map((l) => `<a:lvl${l}pPr marL="${(l - 1) * 457200 + (bullets ? 228600 : 0)}" indent="${bullets ? -228600 : 0}" algn="l" defTabSz="914400"><a:spcBef><a:spcPts val="${l === 1 ? 1000 : 500}"/></a:spcBef>${bullets ? `<a:buFont typeface="Arial"/><a:buChar char="${l % 2 ? '•' : '–'}"/>` : '<a:buNone/>'}${fmt(levelSize(sz, l), color, font)}</a:lvl${l}pPr>`).join('');
const levelSize = (sz: number, l: number) => Math.max(Math.min(sz, 1200), sz - (Math.min(l, 5) - 1) * 200);
export const titleStyleXml = (sz: number, m: Master) => `<a:lvl1pPr algn="l"><a:buNone/>${fmt(sz, m.titleColor, m.titleFont, true)}</a:lvl1pPr>`;
/** khung chữ không có dấu đầu dòng: phụ đề, mô tả đầu mục phần, chú thích ảnh */
const plainBody = (k: LayoutKind) => k === 'title' || k === 'section' || k === 'picture';
/** a:lstStyle của một chỗ giữ chỗ trong bố cục */
export function phListXml(ph: Ph, kind: LayoutKind, m: Master, pt: (px: number) => number): string {
  const sz = Math.round(pt(ph.size) * 100), al = ph.align === 'center' ? ' algn="ctr"' : '';
  if (ph.type === 'title') return `<a:lvl1pPr${al}><a:buNone/>${fmt(sz, m.titleColor, m.titleFont, true)}</a:lvl1pPr>`;
  const no = plainBody(kind) || ph.type === 'pic';
  return [1, 2, 3, 4, 5, 6, 7, 8, 9].map((l) => `<a:lvl${l}pPr${no ? ` marL="${(l - 1) * 457200}" indent="0"` : ''}${al}>${no ? '<a:buNone/>' : ''}${fmt(levelSize(sz, l), m.textColor, m.bodyFont)}</a:lvl${l}pPr>`).join('');
}
export const phBodyPr = (ph: Ph) => `<a:bodyPr anchor="${ph.type === 'title' ? 'ctr' : 't'}"><a:normAutofit/></a:bodyPr>`;

/** chữ mẫu: đoạn trống cấp 1…9 mang định dạng kế thừa */
export function templateRich(o: RichOpts): Rich {
  const doc = parseXml(`<p:txBody ${NS}><a:bodyPr/><a:lstStyle/>${[0, 1, 2, 3, 4, 5, 6, 7, 8].map((l) => `<a:p><a:pPr${l ? ` lvl="${l}"` : ''}/></a:p>`).join('')}</p:txBody>`);
  const r = readRich(doc.documentElement, o);
  delete r.bRaw; delete r.lRaw;
  return r;
}

const CACHE = new Map<string, Rich>();
function phTemplate(ph: Ph, l: Layout, m: Master, ptPx: number): Rich {
  const key = JSON.stringify([ph.type, ph.size, ph.align, plainBody(l.kind), m.titleColor, m.textColor, m.titleFont, m.bodyFont, ptPx]);
  const hit = CACHE.get(key); if (hit) return hit;
  const pt = (px: number) => px / ptPx; const isT = ph.type === 'title';
  const el = (inner: string) => parseXml(`<p:x ${NS}>${inner}</p:x>`).documentElement;
  const r = templateRich({
    ctx: { theme: { colors: {}, major: m.titleFont, minor: m.bodyFont, fills: [], lines: [], effects: [], bgFills: [] }, scale: ptPx / 12700 },
    chain: [el(isT ? titleStyleXml(3800, m) : levelsXml(2400, m.textColor, m.bodyFont, true)), el(phListXml(ph, l.kind, m, pt))],
    bodies: [el(phBodyPr(ph)).firstElementChild], ptPx,
  });
  if (CACHE.size > 400) CACHE.clear();
  CACHE.set(key, r); return r;
}
const DONE = new WeakMap<Layout, { key: string; l: Layout }>();
/** bố cục tạo trong P.Office → kèm chữ mẫu; bố cục đọc từ tệp đã có sẵn thì giữ nguyên */
export function withTemplates(l: Layout, m: Master, ptPx: number): Layout {
  if (l.phRich && !l.tpl) return l;
  const key = [m.titleColor, m.textColor, m.titleFont, m.bodyFont, ptPx].join('|'); const d = DONE.get(l); if (d?.key === key) return d.l;
  const phRich: NonNullable<Layout['phRich']> = {};
  for (const ph of l.ph) if (ph.type !== 'pic') phRich[ph.type] = phTemplate(ph, l, m, ptPx);
  const n: Layout = { ...l, phRich, tpl: true }; DONE.set(l, { key, l: n }); return n;
}

/** sửa cỡ chữ mẫu của bố cục đọc từ tệp: các cấp đổi theo cùng tỉ lệ */
export function retemplate(was: Layout, now: Layout, ptPx: number): Layout {
  if (!now.phRich || now.tpl) return now;
  let phRich = now.phRich;
  for (const ph of now.ph) {
    if (ph.type === 'pic') continue;
    const o = was.ph.find((x) => x.type === ph.type), r = phRich[ph.type]; if (!o || !r || (o.size === ph.size && o.align === ph.align)) continue;
    const k = ph.size / o.size, z = (v: number) => (k === 1 ? v : Math.round(v * k * 2) / 2);
    phRich = { ...phRich, [ph.type]: { ...r, paras: r.paras.map((p) => ({ ...p, sz: p.lvl === 0 && k !== 1 ? Math.round((ph.size / ptPx) * 10) / 10 : z(p.sz), ...(o.align !== ph.align ? { algn: ph.align === 'center' ? 'ctr' as const : 'l' as const } : {}) })) } };
  }
  return phRich === now.phRich ? now : { ...now, phRich };
}
/** trang chiếu đang dùng bố cục: chữ còn theo mẫu thì đổi theo mẫu mới */
export function followLayouts(slides: SlideT[], a: Layout[], b: Layout[]): SlideT[] {
  const A = new Map(a.map((l) => [l.id, l])), B = new Map(b.map((l) => [l.id, l]));
  return slides.map((s) => {
    const x = A.get(s.layout), y = B.get(s.layout); if (!s.phRich || !x?.phRich || !y?.phRich) return s;
    let phRich = s.phRich, phOrig = s.phOrig;
    for (const k of ['title', 'body', 'body2'] as const) {
      const r = phRich[k], p = x.phRich[k], q = y.phRich[k]; if (!r || !p || !q || p === q || richPrint(p) === richPrint(q) && p.paras.every((v, i) => v.sz === q.paras[i]?.sz)) continue;
      const n = refollow(r, p, q); phRich = { ...phRich, [k]: n };
      // chữ chưa sửa so với tệp: vẫn coi là chưa sửa (kế thừa từ bố cục vừa đổi)
      if (phOrig?.[k] !== undefined && richPrint(r) === phOrig[k]) phOrig = { ...phOrig, [k]: richPrint(n) };
    }
    return phRich === s.phRich ? s : { ...s, phRich, ...(phOrig ? { phOrig } : {}) };
  });
}
