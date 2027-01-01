/* Ghi định nghĩa kiểu (Style) người dùng tạo/sửa trong P.Office vào word/styles.xml.
   Kiểu đọc từ tệp mà chưa sửa thì giữ nguyên XML gốc; kiểu dựng sẵn đã sửa chỉ vá các thuộc tính người dùng đặt. */
import { frameAttrs } from './frame';
import type { StyleDef, StylePara, StyleFont } from './styles';
import { kindOf } from './styles';
import type { TabStop } from './textfmt';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const STYLE_ORDER = ['name', 'aliases', 'basedOn', 'next', 'link', 'autoRedefine', 'hidden', 'uiPriority', 'semiHidden', 'unhideWhenUsed', 'qFormat', 'locked', 'personal', 'personalCompose', 'personalReply', 'rsid', 'pPr', 'rPr', 'tblPr', 'trPr', 'tcPr', 'tblStylePr'];
const PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];
const RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
/** Tên chuẩn của kiểu dựng sẵn trong Word (khác tên hiển thị) */
const BUILTIN_NAME: Record<string, string> = { Normal: 'Normal', Title: 'Title', Caption: 'caption', Quote: 'Quote', ...Object.fromEntries([1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => ['Heading' + n, 'heading ' + n])) };

const cmTw = (cm: number) => Math.round(cm * 566.929);
const ptTw = (pt: number) => Math.round(pt * 20);
const kidW = (el: Element, ln: string) => Array.from(el.children).find((k) => k.localName === ln) ?? null;

/** Đặt (hoặc bỏ khi make = null) một phần tử con đúng thứ tự lược đồ */
function put(doc: Document, parent: Element, ln: string, order: string[], attrs: Record<string, string> | null, build?: (el: Element) => void): Element | null {
  const old = kidW(parent, ln);
  if (attrs === null) { old?.remove(); return null; }
  const el = doc.createElementNS(W, 'w:' + ln);
  for (const [k, v] of Object.entries(attrs)) el.setAttributeNS(W, 'w:' + k, v);
  build?.(el);
  if (old) { parent.replaceChild(el, old); return el; }
  const idx = order.indexOf(ln);
  const after = Array.from(parent.children).find((k) => { const j = order.indexOf(k.localName); return j > idx; });
  parent.insertBefore(el, after ?? null);
  return el;
}
const ensure = (doc: Document, parent: Element, ln: string, order: string[]) => kidW(parent, ln) ?? put(doc, parent, ln, order, {})!;

const BDR_VAL: Record<string, string> = { solid: 'single', double: 'double', dashed: 'dashed', dotted: 'dotted' };
function patchPPr(doc: Document, st: Element, p: StylePara, full: boolean, numId?: number) {
  const has = full || Object.values(p).some((v) => v !== undefined);
  if (!has) return;
  const pPr = ensure(doc, st, 'pPr', STYLE_ORDER);
  if (p.keepNext !== undefined || full) put(doc, pPr, 'keepNext', PPR_ORDER, p.keepNext ? {} : null);
  if (p.frame !== undefined) put(doc, pPr, 'framePr', PPR_ORDER, p.frame ? frameAttrs(p.frame) : null);
  // đánh số theo kiểu: numPr trỏ tới danh sách một cấp tạo riêng cho kiểu; null = tắt đánh số của kiểu gốc
  if (p.num !== undefined) put(doc, pPr, 'numPr', PPR_ORDER, p.num === null || numId !== undefined ? {} : null, (el) => {
    const id = doc.createElementNS(W, 'w:numId'); id.setAttributeNS(W, 'w:val', String(p.num === null ? 0 : numId));
    if (p.num) { const lv = doc.createElementNS(W, 'w:ilvl'); lv.setAttributeNS(W, 'w:val', String(p.num.lvl ?? 0)); el.appendChild(lv); }
    el.appendChild(id);
  });
  if (p.border !== undefined) put(doc, pPr, 'pBdr', PPR_ORDER, p.border ? {} : null, (el) => {
    const b = p.border!;
    const sides = b.sides === 'box' ? ['top', 'left', 'bottom', 'right'] : b.sides === 'topbottom' ? ['top', 'bottom'] : [b.sides];
    for (const side of sides) {
      const k = doc.createElementNS(W, 'w:' + side);
      k.setAttributeNS(W, 'w:val', BDR_VAL[b.style] ?? 'single'); k.setAttributeNS(W, 'w:sz', String(Math.max(2, Math.round(b.width * 8))));
      k.setAttributeNS(W, 'w:space', side === 'left' || side === 'right' ? '4' : String(b.sp?.[side === 'top' ? 0 : 1] ?? 1)); k.setAttributeNS(W, 'w:color', b.color.replace('#', '').toUpperCase());
      el.appendChild(k);
    }
  });
  if (p.shade !== undefined) put(doc, pPr, 'shd', PPR_ORDER, p.shade ? { val: 'clear', color: 'auto', fill: p.shade.replace('#', '').toUpperCase() } : null);
  if (p.tabs !== undefined || full) {
    const tabs: TabStop[] = p.tabs ?? [];
    put(doc, pPr, 'tabs', PPR_ORDER, tabs.length ? {} : null, (el) => {
      for (const t of tabs) {
        const k = doc.createElementNS(W, 'w:tab');
        k.setAttributeNS(W, 'w:val', t.align);
        if (t.leader !== 'none') k.setAttributeNS(W, 'w:leader', t.leader === 'dots' ? 'dot' : t.leader === 'dash' ? 'hyphen' : 'underscore');
        k.setAttributeNS(W, 'w:pos', String(cmTw(t.pos)));
        el.appendChild(k);
      }
    });
  }
  // giãn cách: vá từng thuộc tính trên phần tử w:spacing có sẵn
  if (p.before !== undefined || p.after !== undefined || p.ls !== undefined || p.exact !== undefined || full) {
    const sp = full ? put(doc, pPr, 'spacing', PPR_ORDER, {})! : ensure(doc, pPr, 'spacing', PPR_ORDER);
    if (p.before !== undefined) sp.setAttributeNS(W, 'w:before', String(ptTw(p.before)));
    if (p.after !== undefined) sp.setAttributeNS(W, 'w:after', String(ptTw(p.after)));
    if (p.exact) { sp.setAttributeNS(W, 'w:line', String(ptTw(p.exact))); sp.setAttributeNS(W, 'w:lineRule', 'exact'); }
    else if (p.ls) { sp.setAttributeNS(W, 'w:line', String(Math.round(p.ls * 240))); sp.setAttributeNS(W, 'w:lineRule', 'auto'); }
    if (!sp.attributes.length) sp.remove();
  }
  if (p.left !== undefined || p.right !== undefined || p.first !== undefined || full) {
    const ind = full ? put(doc, pPr, 'ind', PPR_ORDER, {})! : ensure(doc, pPr, 'ind', PPR_ORDER);
    if (p.left !== undefined) { ind.removeAttributeNS(W, 'start'); ind.setAttributeNS(W, 'w:left', String(cmTw(p.left))); }
    if (p.right !== undefined) { ind.removeAttributeNS(W, 'end'); ind.setAttributeNS(W, 'w:right', String(cmTw(p.right))); }
    if (p.first !== undefined) {
      ind.removeAttributeNS(W, 'firstLine'); ind.removeAttributeNS(W, 'hanging');
      if (p.first < 0) ind.setAttributeNS(W, 'w:hanging', String(cmTw(-p.first))); else ind.setAttributeNS(W, 'w:firstLine', String(cmTw(p.first)));
    }
    if (!ind.attributes.length) ind.remove();
  }
  if (p.align !== undefined || full) put(doc, pPr, 'jc', PPR_ORDER, p.align ? { val: p.align === 'justify' ? 'both' : p.align } : null);
  if (p.outline !== undefined) put(doc, pPr, 'outlineLvl', PPR_ORDER, { val: String(p.outline >= 1 && p.outline <= 9 ? p.outline - 1 : 9) });
  if (!pPr.children.length) pPr.remove();
}
function patchRPr(doc: Document, st: Element, f: StyleFont, full: boolean) {
  const has = full || Object.values(f).some((v) => v !== undefined);
  if (!has) return;
  const rPr = ensure(doc, st, 'rPr', STYLE_ORDER);
  const onoff = (ln: string, v: boolean | undefined) => { if (v !== undefined || full) put(doc, rPr, ln, RPR_ORDER, v === undefined ? null : v ? {} : { val: '0' }); };
  if (f.family !== undefined || full) put(doc, rPr, 'rFonts', RPR_ORDER, f.family ? { ascii: f.family, hAnsi: f.family, cs: f.family, eastAsia: f.family } : null);
  onoff('b', f.bold); onoff('bCs', f.bold);
  onoff('i', f.italic); onoff('iCs', f.italic);
  onoff('caps', f.caps);
  onoff('smallCaps', f.smallCaps);
  onoff('strike', f.strike);
  onoff('shadow', f.shadow);
  if (f.color !== undefined || full) put(doc, rPr, 'color', RPR_ORDER, f.color ? { val: f.color.replace('#', '').toUpperCase() } : null);
  if (f.spacing !== undefined || full) put(doc, rPr, 'spacing', RPR_ORDER, f.spacing ? { val: String(ptTw(f.spacing)) } : null);
  if (f.size !== undefined || full) { const v = f.size ? { val: String(Math.round(f.size * 2)) } : null; put(doc, rPr, 'sz', RPR_ORDER, v); put(doc, rPr, 'szCs', RPR_ORDER, v); }
  if (f.underline !== undefined || full) put(doc, rPr, 'u', RPR_ORDER, f.underline === undefined ? null : { val: f.underline ? 'single' : 'none' });
  if (!rPr.children.length) rPr.remove();
}
/** Ngôn ngữ soát chính tả của kiểu: w:lang hoặc w:noProof */
function patchLang(doc: Document, st: Element, lang: string | undefined) {
  if (lang === undefined) return;
  const rPr = ensure(doc, st, 'rPr', STYLE_ORDER);
  put(doc, rPr, 'noProof', RPR_ORDER, lang === 'none' ? {} : null);
  put(doc, rPr, 'lang', RPR_ORDER, lang === 'none' ? null : { val: lang, eastAsia: 'en-US', bidi: 'ar-SA' });
}

/** Thêm/cập nhật các kiểu đã tạo/sửa (mod) vào styles.xml; trả về XML mới.
    numIds: số danh sách (numbering.xml) đã tạo cho kiểu có đánh số */
export function upsertStyles(xml: string, defs: StyleDef[] | undefined, numIds: Record<string, number> = {}): string {
  const mods = (defs ?? []).filter((s) => s.mod);
  if (!mods.length) return xml;
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const root = doc.documentElement;
  if (!root || root.getElementsByTagName('parsererror').length) return xml;
  const byId = new Map<string, Element>();
  for (const s of Array.from(root.children)) if (s.localName === 'style') byId.set(s.getAttributeNS(W, 'styleId') ?? s.getAttribute('w:styleId') ?? '', s);
  const mk = (id: string, type: string, builtin: boolean) => {
    const st = doc.createElementNS(W, 'w:style');
    st.setAttributeNS(W, 'w:type', type);
    st.setAttributeNS(W, 'w:styleId', id);
    if (!builtin) st.setAttributeNS(W, 'w:customStyle', '1');
    root.appendChild(st);
    byId.set(id, st);
    return st;
  };
  for (const d of mods) {
    const kind = kindOf(d);
    let st = byId.get(d.id);
    const builtin = d.id in BUILTIN_NAME;
    const fresh = !st;
    if (st && (st.getAttributeNS(W, 'type') ?? st.getAttribute('w:type')) !== (kind === 'char' ? 'character' : 'paragraph')) { st.remove(); st = undefined; }
    if (!st) {
      st = doc.createElementNS(W, 'w:style');
      st.setAttributeNS(W, 'w:type', kind === 'char' ? 'character' : 'paragraph');
      st.setAttributeNS(W, 'w:styleId', d.id);
      if (!builtin) st.setAttributeNS(W, 'w:customStyle', '1');
      root.appendChild(st);
      byId.set(d.id, st);
    }
    put(doc, st, 'name', STYLE_ORDER, { val: builtin ? BUILTIN_NAME[d.id] : d.name });
    if (d.id !== 'Normal') put(doc, st, 'basedOn', STYLE_ORDER, d.up ?? d.base ? { val: (d.up ?? d.base)! } : null);
    if (kind !== 'char') put(doc, st, 'next', STYLE_ORDER, { val: d.next ?? d.id });
    put(doc, st, 'link', STYLE_ORDER, kind === 'linked' ? { val: d.id + 'Char' } : null);
    if (d.auto !== undefined && kind !== 'char') put(doc, st, 'autoRedefine', STYLE_ORDER, d.auto ? {} : null);
    if (d.quick !== undefined) put(doc, st, 'qFormat', STYLE_ORDER, d.quick ? {} : null);
    // kiểu người dùng: định nghĩa đầy đủ theo P.Office; kiểu dựng sẵn: chỉ vá phần đã đặt
    const full = !builtin;
    if (full && !fresh) { kidW(st, 'pPr')?.remove(); kidW(st, 'rPr')?.remove(); }
    if (kind !== 'char') patchPPr(doc, st, d.para, false, numIds[d.id]);
    patchRPr(doc, st, d.font, false);
    patchLang(doc, st, d.lang);
    // kiểu liên kết: Word cần thêm kiểu ký tự "<id>Char" để áp cho một phần đoạn
    if (kind === 'linked') {
      const cid = d.id + 'Char';
      byId.get(cid)?.remove();
      const cs = mk(cid, 'character', false);
      put(doc, cs, 'name', STYLE_ORDER, { val: d.name + ' Char' });
      put(doc, cs, 'link', STYLE_ORDER, { val: d.id });
      patchRPr(doc, cs, d.font, false);
    }
  }
  const out = new XMLSerializer().serializeToString(doc);
  return /^<\?xml/.test(out) ? out : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + out;
}
/** Kiểu đoạn (đã bỏ) cần xóa khỏi styles.xml: chỉ kiểu người dùng tạo trong P.Office */
export function removeStyles(xml: string, ids: string[]): string {
  let out = xml;
  for (const id of ids) out = out.replace(new RegExp(`<w:style\\b[^>]*w:styleId="${id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*>[\\s\\S]*?</w:style>`), '');
  return out;
}
