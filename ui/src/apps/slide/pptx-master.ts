/* Ghi thay đổi Slide Master vào tệp đã mở: nền, màu, phông (master, chủ đề), bố cục (đổi tên, thêm, nhân bản, xóa,
   dời/thêm/bỏ chỗ giữ chỗ, chân trang, ẩn đồ họa nền), dải màu nhấn và logo. Phần không đổi giữ nguyên XML gốc. */
import { REL, at, joinPath, kid, kids, parseXml, readRels, relsPath, ser, writeRels } from '../writer/docx-common';
import type { Layout, Master, Ph } from './model';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main', P = 'http://schemas.openxmlformats.org/presentationml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:a="${A}" xmlns:p="${P}" xmlns:r="${R}"`;
const hex = (c: string | undefined) => c?.match(/#?([0-9a-f]{6})/i)?.[1].toUpperCase();
const phKind = (t: string): Ph['type'] | null => (t === 'title' || t === 'ctrTitle' ? 'title' : t === 'body' || t === 'subTitle' || t === 'obj' ? 'body' : t === 'pic' ? 'pic' : null);
export const BAR_NAME = 'Dải màu', LOGO_NAME = 'Logo';

export interface MasterSync {
  text: (p: string) => Promise<string | undefined>;
  put: (p: string, xml: string) => void; drop: (p: string) => void; exists: (p: string) => boolean;
  master: Master; masterO: Master; layouts: Layout[]; layoutsO: Layout[];
  layoutParts: Record<string, string>; masterPart: string;
  emu: (px: number, axis: 'x' | 'y' | 'w' | 'h') => number;
  /** XML do bộ ghi sinh: chỗ giữ chỗ, chân trang, dải màu + logo, cả bố cục mới */
  phXml: (ph: Ph, id: number, idx: number, kind: Layout['kind']) => string;
  footXml: (id: number) => string; decorXml: (kind: Layout['kind'], id: number) => string; layoutXml: (l: Layout) => string;
  /** đổi khổ trang: hệ số co giãn (EMU) ngang, dọc của mọi khung; kpx: hệ số dọc tính theo px; kf: hệ số cỡ chữ (pt) */
  kx: number; ky: number; kpx: number; kf: number;
}
const sameJson = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
const layPrint = (l: Layout) => JSON.stringify([l.name, l.ph.map((p) => [p.type, p.x, p.y, p.w, p.h, p.size, p.align]), !!l.hideBg, l.showFooter]);

/** Trả về bảng id bố cục → phần (gồm bố cục mới). */
export async function syncMaster(o: MasterSync): Promise<Record<string, string>> {
  const M = o.master, M0 = o.masterO;
  const parts: Record<string, string> = {};
  const ch = (k: keyof Master) => !sameJson(M[k], M0[k]);
  const same = o.kx === 1 && o.ky === 1;
  /** đổi khổ: cỡ chữ trong kiểu mức đoạn co theo */
  const fontScale = (el: Element | null) => {
    if (el && o.kx !== 1) for (const st of ['titleStyle', 'bodyStyle', 'otherStyle', 'lstStyle'].flatMap((n) => Array.from(el.getElementsByTagNameNS('*', n)))) for (const l of Array.from(st.children)) for (const k of ['marL', 'indent']) { const v = at(l, k); if (v) l.setAttribute(k, String(Math.round(+v * o.kx))); }
    if (el && Math.abs(o.kf - 1) > 0.001) for (const d of Array.from(el.getElementsByTagNameNS(A, 'defRPr'))) { const z = at(d, 'sz'); if (z) d.setAttribute('sz', String(Math.round((+z * o.kf) / 50) * 50)); }
  };
  const styleCh = ch('titleColor') || ch('textColor') || ch('titleFont') || ch('bodyFont');
  const decorCh = ch('showBar') || ch('showLogo') || ch('logo') || ((M.showBar || M.showLogo) && (ch('accent') || ch('titleFont')));
  const frag = (doc: Document, xml: string) => Array.from(parseXml(`<x ${NS}>${xml}</x>`).documentElement.children).map((c) => doc.importNode(c, true));
  const solid = (doc: Document, c: string) => { const f = doc.createElementNS(A, 'a:solidFill'); const v = doc.createElementNS(A, 'a:srgbClr'); v.setAttribute('val', hex(c) ?? '000000'); f.appendChild(v); return f; };
  /** đổi màu/phông trong một khối kiểu mức đoạn; only: chỉ đổi chỗ đang trùng giá trị cũ (bố cục có kiểu riêng thì giữ) */
  const restyle = (st: Element | null, title: boolean, only: boolean) => {
    if (!st) return; const doc = st.ownerDocument;
    const c1 = title ? M.titleColor : M.textColor, c0 = title ? M0.titleColor : M0.textColor, f1 = title ? M.titleFont : M.bodyFont, f0 = title ? M0.titleFont : M0.bodyFont;
    for (const d of Array.from(st.getElementsByTagNameNS(A, 'defRPr'))) {
      const sf = kid(d, 'solidFill'), la = kid(d, 'latin');
      if (c1 !== c0 && (!only || hex(at(kid(sf, 'srgbClr'), 'val')) === hex(c0))) { const n = solid(doc, c1); if (sf) d.replaceChild(n, sf); else d.insertBefore(n, Array.from(d.children).find((x) => x.localName !== 'ln') ?? null); }
      if (f1 !== f0 && (!only || at(la, 'typeface') === f0)) { const n = doc.createElementNS(A, 'a:latin'); n.setAttribute('typeface', f1); if (la) d.replaceChild(n, la); else d.insertBefore(n, Array.from(d.children).find((x) => ['ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'].includes(x.localName)) ?? null); }
    }
  };
  const phsOf = (tree: Element | null) => kids(tree, 'sp').flatMap((sp) => { const ph = sp.getElementsByTagNameNS('*', 'ph')[0]; return ph ? [{ sp, type: at(ph, 'type') ?? 'body', idx: at(ph, 'idx') ?? '' }] : []; });
  const setXfrm = (sp: Element, b: { x: number; y: number; w: number; h: number }) => {
    const doc = sp.ownerDocument; const spPr = kid(sp, 'spPr'); if (!spPr) return;
    kid(spPr, 'xfrm')?.remove();
    const xf = doc.createElementNS(A, 'a:xfrm'), of = doc.createElementNS(A, 'a:off'), ex = doc.createElementNS(A, 'a:ext');
    of.setAttribute('x', String(o.emu(b.x, 'x'))); of.setAttribute('y', String(o.emu(b.y, 'y'))); ex.setAttribute('cx', String(o.emu(b.w, 'w'))); ex.setAttribute('cy', String(o.emu(b.h, 'h')));
    xf.append(of, ex); spPr.insertBefore(xf, spPr.firstChild);
  };
  /** đổi khổ trang: co giãn dọc mọi khung (xfrm cấp ngoài cùng) */
  const stretch = (tree: Element | null) => {
    if (same) return;
    for (const n of Array.from(tree?.children ?? [])) {
      const xf = n.localName === 'nvGrpSpPr' || n.localName === 'grpSpPr' ? null : kid(kid(n, 'spPr') ?? kid(n, 'grpSpPr'), 'xfrm') ?? kid(n, 'xfrm'); if (!xf) continue;
      const f = kid(xf, 'off'), e = kid(xf, 'ext');
      f?.setAttribute('x', String(Math.round(+(at(f, 'x') ?? 0) * o.kx))); e?.setAttribute('cx', String(Math.round(+(at(e, 'cx') ?? 0) * o.kx)));
      f?.setAttribute('y', String(Math.round(+(at(f, 'y') ?? 0) * o.ky))); e?.setAttribute('cy', String(Math.round(+(at(e, 'cy') ?? 0) * o.ky)));
    }
  };
  const maxId = (el: Element) => Math.max(1, ...Array.from(el.getElementsByTagNameNS('*', 'cNvPr')).map((e) => +(at(e, 'id') ?? 0)));

  // ----- master -----
  const mx = await o.text(o.masterPart);
  const mRels = readRels(await o.text(relsPath(o.masterPart)));
  const mPh = (ls: Layout[]) => ls.find((l) => l.kind === 'content')?.ph.filter((p) => p.type === 'title' || p.type === 'body');
  let mdoc: Document | null = mx ? parseXml(mx) : null; if (mdoc?.getElementsByTagName('parsererror').length) mdoc = null;
  const mEl = mdoc?.documentElement ?? null; let mCh = false;
  if (mEl && mdoc) {
    const cSld = kid(mEl, 'cSld'), tree = kid(cSld, 'spTree');
    if (ch('bg') || (M0.bgCss && !M.bgCss)) {
      kid(cSld, 'bg')?.remove(); const bg = mdoc.createElementNS(P, 'p:bg'), pr = mdoc.createElementNS(P, 'p:bgPr');
      pr.append(solid(mdoc, M.bg), mdoc.createElementNS(A, 'a:effectLst')); bg.appendChild(pr); cSld!.insertBefore(bg, cSld!.firstChild); mCh = true;
    }
    if (styleCh) {
      const ts = kid(mEl, 'txStyles'); restyle(kid(ts, 'titleStyle'), true, false); restyle(kid(ts, 'bodyStyle'), false, false);
      for (const p of phsOf(tree)) { const k = phKind(p.type); if (k === 'title' || k === 'body') restyle(kid(kid(p.sp, 'txBody'), 'lstStyle'), k === 'title', true); }
      mCh = true;
    }
    if (!same) { stretch(tree); fontScale(mEl); mCh = true; }
    const now = mPh(o.layouts), was = mPh(o.layoutsO);
    if (now && was && !sameJson(now, was)) for (const t of ['title', 'body'] as const) { const a = now.find((p) => p.type === t), b = was.find((p) => p.type === t); const e = phsOf(tree).find((p) => phKind(p.type) === t); if (a && b && e && !sameJson(a, b)) { setXfrm(e.sp, a); mCh = true; } }
  }
  // chủ đề của tệp do P.Office tạo: đổi cả bảng màu, phông (mọi nơi khác đã ghi màu riêng nên không bị đổi theo)
  const thRel = mRels.find((r) => r.type === REL('theme')); const thPart = thRel ? joinPath(o.masterPart, thRel.target) : undefined;
  if (thPart && (styleCh || ch('bg') || ch('accent'))) {
    const tx = await o.text(thPart);
    if (tx && /<a:theme\b[^>]*\sname="P\.Office"/.test(tx)) {
      const c = (x: string, k: string, v: string | undefined) => (v ? x.replace(new RegExp(`<a:${k}>[\\s\\S]*?</a:${k}>`), `<a:${k}><a:srgbClr val="${v}"/></a:${k}>`) : x);
      const f = (x: string, k: string, v: string) => x.replace(new RegExp(`(<a:${k}>\\s*<a:latin typeface=")[^"]*`), (_m, a: string) => a + v.replace(/[<>&"]/g, ''));
      let y = c(c(c(c(tx, 'dk1', hex(M.textColor)), 'lt1', hex(M.bg)), 'dk2', hex(M.titleColor)), 'accent1', hex(M.accent));
      y = f(f(y, 'majorFont', M.titleFont), 'minorFont', M.bodyFont); o.put(thPart, y);
    }
  }

  // ----- bố cục -----
  const used = new Set(Object.values(o.layoutParts)); let n = 1;
  const fresh = () => { let p = ''; do p = `ppt/slideLayouts/slideLayout${n++}.xml`; while (used.has(p) || o.exists(p)); used.add(p); return p; };
  const news: string[] = [];
  for (const l of o.layouts) {
    let part = o.layoutParts[l.id]; const was = o.layoutsO.find((x) => x.id === l.id);
    if (!part) {
      part = fresh(); news.push(part); parts[l.id] = part;
      // nhân bản một bố cục có sẵn: chép XML gốc để giữ hình trang trí, kiểu chữ
      const srcId = l.from && o.layoutParts[l.from] ? l.from : undefined; const src = srcId ? await o.text(o.layoutParts[srcId]) : undefined;
      if (src) { o.put(relsPath(part), (await o.text(relsPath(o.layoutParts[srcId!]))) ?? ''); o.put(part, patch(src, l, o.layoutsO.find((x) => x.id === srcId) ?? l)); }
      else { o.put(relsPath(part), writeRels([{ id: 'rId1', type: REL('slideMaster'), target: '../slideMasters/' + o.masterPart.replace(/^.*\//, '') }])); o.put(part, o.layoutXml(l)); }
      continue;
    }
    parts[l.id] = part;
    if (!was || (layPrint(l) === layPrint(was) && !decorCh && !styleCh && same && l.bgCss === was.bgCss)) continue;
    const x = await o.text(part); if (x) o.put(part, patch(x, l, was));
  }
  const gone = Object.entries(o.layoutParts).filter(([id]) => !o.layouts.some((l) => l.id === id));
  if (mEl && mdoc && (news.length || gone.length)) {
    const lst = kid(mEl, 'sldLayoutIdLst') ?? mEl.insertBefore(mdoc.createElementNS(P, 'p:sldLayoutIdLst'), kid(mEl, 'hf') ?? kid(mEl, 'txStyles'));
    const rid = (e: Element) => e.getAttributeNS(R, 'id') ?? e.getAttribute('r:id') ?? '';
    for (const [, p] of gone) {
      const i = mRels.findIndex((r) => joinPath(o.masterPart, r.target) === p); if (i < 0) continue;
      kids(lst, 'sldLayoutId').find((e) => rid(e) === mRels[i].id)?.remove(); mRels.splice(i, 1); o.drop(p); o.drop(relsPath(p));
    }
    let id = Math.max(2147483648, ...kids(lst, 'sldLayoutId').map((e) => +(e.getAttribute('id') ?? 0))) + 100, k = mRels.length + 1;
    for (const p of news) {
      let r = ''; do r = 'rId' + k++; while (mRels.some((y) => y.id === r));
      mRels.push({ id: r, type: REL('slideLayout'), target: '../slideLayouts/' + p.replace(/^.*\//, '') });
      const e = mdoc.createElementNS(P, 'p:sldLayoutId'); e.setAttribute('id', String(id++)); e.setAttributeNS(R, 'r:id', r); lst.appendChild(e);
    }
    // thứ tự quan hệ theo thứ tự bố cục đang hiện (bộ đọc lấy theo đó)
    const order = new Map(o.layouts.map((l, i) => [parts[l.id], i]));
    const lay = mRels.filter((r) => r.type === REL('slideLayout')).sort((a, b) => (order.get(joinPath(o.masterPart, a.target)) ?? 99) - (order.get(joinPath(o.masterPart, b.target)) ?? 99));
    o.put(relsPath(o.masterPart), writeRels([...lay, ...mRels.filter((r) => r.type !== REL('slideLayout'))])); mCh = true;
  }
  if (mCh && mEl) o.put(o.masterPart, ser(mEl));
  return parts;

  function patch(xml: string, l: Layout, was: Layout): string {
    const doc = parseXml(xml); const el = doc.documentElement; if (doc.getElementsByTagName('parsererror').length) return xml;
    const cSld = kid(el, 'cSld'), tree = kid(cSld, 'spTree'); if (!cSld || !tree) return xml;
    if (l.name !== was.name || at(cSld, 'name') === undefined) cSld.setAttribute('name', l.name);
    if (!!l.hideBg !== !!was.hideBg) { if (l.hideBg) el.setAttribute('showMasterSp', '0'); else el.removeAttribute('showMasterSp'); }
    stretch(tree); fontScale(tree);
    if (was.bgCss && !l.bgCss) kid(cSld, 'bg')?.remove(); // nền riêng của bố cục đã bỏ: theo Slide Master
    // cặp chỗ giữ chỗ trong XML ↔ mô hình: cùng thứ tự như bộ đọc (tối đa hai khung nội dung)
    let bodies = 0; const els: { sp: Element; type: Ph['type']; title: boolean }[] = [];
    for (const p of phsOf(tree)) { const k = phKind(p.type); if (!k) continue; if (k === 'body' && bodies > 1) continue; els.push({ sp: p.sp, type: k === 'body' ? (bodies++ ? 'body2' : 'body') : k, title: p.type === 'ctrTitle' }); }
    const scaled = (p: Ph) => ({ ...p, y: Math.round(p.y * o.kpx), h: Math.round(p.h * o.kpx) });
    for (const e of els) {
      const now = l.ph.find((p) => p.type === e.type), old = was.ph.find((p) => p.type === e.type);
      if (!now) { e.sp.remove(); continue; }
      if (old && !sameJson([now.x, now.y, now.w, now.h], (({ x, y, w, h }) => [x, y, w, h])(scaled(old)))) setXfrm(e.sp, now);
      if (styleCh && e.type !== 'pic') restyle(kid(kid(e.sp, 'txBody'), 'lstStyle'), e.type === 'title', true);
    }
    const ext = kid(tree, 'extLst'); let id = maxId(tree);
    const idx = () => { const u = new Set(phsOf(tree).map((p) => p.idx)); let i = 13; while (u.has(String(i))) i++; return i; };
    for (const p of l.ph) if (!els.some((e) => e.type === p.type)) for (const f of frag(doc, o.phXml(p, ++id, idx(), l.kind))) tree.insertBefore(f, ext);
    if (l.showFooter !== was.showFooter) {
      const isF = (t: string) => t === 'dt' || t === 'ftr' || t === 'sldNum';
      if (!l.showFooter) phsOf(tree).filter((p) => isF(p.type)).forEach((p) => p.sp.remove());
      else if (!phsOf(tree).some((p) => isF(p.type))) { for (const f of frag(doc, o.footXml(++id))) tree.insertBefore(f, ext); id += 3; }
    }
    if (decorCh || !!l.hideBg !== !!was.hideBg) {
      kids(tree, 'sp').filter((sp) => { const c = sp.getElementsByTagNameNS('*', 'cNvPr')[0]; return [BAR_NAME, LOGO_NAME].includes(at(c, 'name') ?? '') && !sp.getElementsByTagNameNS('*', 'ph')[0]; }).forEach((sp) => sp.remove());
      if (!l.hideBg) { const first = Array.from(tree.children).find((c) => c.localName !== 'nvGrpSpPr' && c.localName !== 'grpSpPr') ?? null; for (const f of frag(doc, o.decorXml(l.kind, id + 1))) tree.insertBefore(f, first); }
    }
    return ser(el);
  }
}
