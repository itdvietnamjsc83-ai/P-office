/* SmartArt của tệp Office: tệp có sẵn bản vẽ đã xếp chỗ (dsp:drawing) kèm dữ liệu sơ đồ. Đọc bản vẽ đó thành một nhóm hình để hiện đúng như Office;
   XML gốc của khung SmartArt vẫn giữ, chưa sửa gì thì lưu lại nguyên vẹn. */
import { at, atn, joinPath, kid, parseXml, ser, type Rel } from '../writer/docx-common';

const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram', P = 'http://schemas.openxmlformats.org/presentationml/2006/main', A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export type SmartPart = { part: string; xml: string };
/** mã quan hệ tới dữ liệu sơ đồ trong khung SmartArt (dgm:relIds r:dm) */
export const smartRid = (el: Element) => { const r = el.getElementsByTagNameNS('*', 'relIds')[0]; return r ? at(r, 'dm') : undefined; };
/** mọi bản vẽ SmartArt mà phần host trỏ tới, theo mã quan hệ của phần dữ liệu */
export async function smartParts(host: string, rels: Rel[], text: (p: string) => Promise<string | undefined>): Promise<Map<string, SmartPart>> {
  const out = new Map<string, SmartPart>(), draws = rels.filter((r) => /\/diagramDrawing$/.test(r.type));
  if (!draws.length) return out;
  const datas = rels.filter((r) => /\/diagramData$/.test(r.type)), num = (s: string) => /(\d+)\.xml$/.exec(s)?.[1];
  for (const d of datas) {
    const x = await text(joinPath(host, d.target)); if (!x) continue;
    const id = /<(?:\w+:)?dataModelExt\b[^>]*\brelId="([^"]+)"/.exec(x)?.[1];
    const r = draws.find((q) => q.id === id) ?? draws.find((q) => num(q.target) === num(d.target)) ?? (draws.length === 1 && datas.length === 1 ? draws[0] : undefined); if (!r) continue;
    const part = joinPath(host, r.target), xml = await text(part); if (xml) out.set(d.id, { part, xml });
  }
  return out;
}
const box = (x: Element | null) => { const o = kid(x, 'off'), e = kid(x, 'ext'); return x && o && e ? { x: atn(o, 'x') ?? 0, y: atn(o, 'y') ?? 0, w: atn(e, 'cx') ?? 0, h: atn(e, 'cy') ?? 0, rot: atn(x, 'rot') ?? 0 } : null; };
/** bản vẽ SmartArt → p:grpSp cỡ cx × cy (EMU). Chữ nằm trong hình thì để trong hình, chữ có khung hay góc xoay riêng thì tách thành hộp chữ */
export function smartGroup(xml: string, cx: number, cy: number, name: string): Element | null {
  if (!new RegExp(`xmlns:dsp="${DSP}"`).test(xml) || !(cx > 0) || !(cy > 0)) return null;
  const doc = parseXml(xml.replace(/(<\/?)dsp:/g, '$1p:').replace(`xmlns:dsp="${DSP}"`, `xmlns:p="${P}"`)), tree = kid(doc.documentElement, 'spTree'); if (!tree) return null;
  const E = (ns: string, n: string, at0: Record<string, string | number> = {}) => { const e = doc.createElementNS(ns, n); for (const k in at0) e.setAttribute(k, String(at0[k])); return e; };
  const g = E(P, 'p:grpSp'), nv = E(P, 'p:nvGrpSpPr'), pr = E(P, 'p:grpSpPr'), xf = E(A, 'a:xfrm');
  nv.append(E(P, 'p:cNvPr', { id: 1, name }), E(P, 'p:cNvGrpSpPr'), E(P, 'p:nvPr'));
  xf.append(E(A, 'a:off', { x: 0, y: 0 }), E(A, 'a:ext', { cx, cy }), E(A, 'a:chOff', { x: 0, y: 0 }), E(A, 'a:chExt', { cx, cy })); pr.append(xf); g.append(nv, pr);
  let id = 1;
  const put = (from: Element, to: Element) => {
    for (const k of Array.from(from.children)) {
      if (k.localName === 'grpSp') { const q = k.cloneNode(false) as Element; Array.from(k.children).forEach((z) => { if (/^(nvGrpSpPr|grpSpPr)$/.test(z.localName)) q.append(z.cloneNode(true)); }); if (!kid(kid(q, 'grpSpPr'), 'xfrm')) { put(k, to); continue; } put(k, q); to.append(q); continue; }
      if (!['sp', 'cxnSp', 'pic'].includes(k.localName)) continue;
      const cn = k.getElementsByTagNameNS('*', 'cNvPr')[0]; id++; if (cn) { cn.setAttribute('id', String(id)); if (!at(cn, 'name')) cn.setAttribute('name', `Hình ${id - 1}`); }
      const nvs = kid(k, 'nvSpPr'); if (nvs && !kid(nvs, 'nvPr')) nvs.append(E(P, 'p:nvPr'));
      const tx = kid(k, 'txBody'), tf = kid(k, 'txXfrm'), s = box(kid(kid(k, 'spPr'), 'xfrm')), t = box(tf); tf?.remove(); to.append(k);
      if (!tx || !s || !t) continue;
      if (!(tx.textContent ?? '').trim()) { tx.remove(); continue; }
      const bp = kid(tx, 'bodyPr'), l = t.x - s.x, u = t.y - s.y, r = s.x + s.w - t.x - t.w, b = s.y + s.h - t.y - t.h;
      if (bp && !s.rot && !t.rot && Math.min(l, u, r, b) > -9525) { for (const [a, v, def] of [['lIns', l, 91440], ['tIns', u, 45720], ['rIns', r, 91440], ['bIns', b, 45720]] as const) bp.setAttribute(a, String(Math.max(0, Math.round((atn(bp, a) ?? def) + v)))); continue; }
      const c = k.cloneNode(true) as Element, sp = kid(c, 'spPr')!, cx2 = kid(sp, 'xfrm')!; tx.remove();
      cx2.replaceChildren(E(A, 'a:off', { x: t.x, y: t.y }), E(A, 'a:ext', { cx: t.w, cy: t.h })); for (const a of ['flipH', 'flipV', 'rot']) cx2.removeAttribute(a); if (t.rot) cx2.setAttribute('rot', String(t.rot));
      const ge = E(A, 'a:prstGeom', { prst: 'rect' }); ge.append(E(A, 'a:avLst')); const ln = E(A, 'a:ln'); ln.append(E(A, 'a:noFill')); sp.replaceChildren(cx2, ge, E(A, 'a:noFill'), ln);
      const er = c.getElementsByTagNameNS('*', 'effectRef')[0]; er?.setAttribute('idx', '0'); const c2 = c.getElementsByTagNameNS('*', 'cNvPr')[0]; id++; c2?.setAttribute('id', String(id)); to.append(c);
    }
  };
  put(tree, g);
  // chuỗi XML đọc lại một lần: mỗi hình con tự mang đủ khai báo không gian tên khi tách nhóm
  return g.children.length > 2 ? parseXml(ser(g)).documentElement : null;
}
