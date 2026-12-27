/* Định dạng chữ trên vùng chọn mà không qua document.execCommand.
   Góp ý 17/12/2026 (W26): chọn cả tài liệu rồi đổi phông mất ~5 giây (Word làm ngay). Đo trên tệp 44 trang:
   execCommand('fontName') của Chromium mất 10–11 s, đổi cỡ chữ 23 s, đậm 1,4 s – thời gian tăng nhanh hơn tuyến tính
   theo số nút. Ở đây duyệt các nút chữ trong vùng chọn một lượt: đặt thuộc tính lên phần tử nội dòng cao nhất nằm trọn
   trong vùng chọn (hoặc bọc nút chữ bằng span), rồi bỏ thuộc tính đó ở các phần tử con để giá trị mới có hiệu lực. */

const INLINE = new Set(['SPAN', 'B', 'STRONG', 'I', 'EM', 'U', 'S', 'STRIKE', 'SUB', 'SUP', 'FONT', 'A', 'MARK', 'INS', 'DEL', 'SMALL', 'BIG', 'CODE', 'Q', 'ABBR', 'CITE', 'DFN', 'KBD', 'SAMP', 'VAR', 'TIME', 'BDI', 'BDO']);
/** đối tượng không đổi định dạng chữ khi bôi đen qua (hình, hộp văn bản, biểu đồ, công thức, đối tượng giữ nguyên) */
const OBJ = '.wsh, .kobj, .chart, .eq, svg, math, .pg-gap';
const STRUCT = new Set(['TABLE', 'TBODY', 'THEAD', 'TFOOT', 'TR', 'COLGROUP', 'UL', 'OL']);
const kebab = (k: string) => (k.includes('-') ? k : k.replace(/[A-Z]/g, (m) => '-' + m.toLowerCase()));
/** thẻ phải gỡ ở phần tử con khi đặt thuộc tính (thẻ tự mang định dạng đó) */
const TAG_OF: Record<string, string> = { 'font-weight': 'b, strong', 'font-style': 'i, em' };
const FONT_ATTR: Record<string, string> = { 'font-family': 'face', color: 'color', 'font-size': 'size' };

/** phần tử soạn thảo (contenteditable=true) gần nhất của một nút */
const hostOf = (n: Node | null): HTMLElement | null => {
  const el = n && (n.nodeType === 1 ? (n as HTMLElement) : n.parentElement);
  return (el?.closest('[contenteditable="true"], [contenteditable=""]') as HTMLElement | null) ?? null;
};

/** Tách nút chữ ở hai đầu vùng chọn để mọi nút chữ giao với vùng chọn đều nằm trọn trong đó */
function splitEdges(r: Range): Range {
  let sc = r.startContainer, so = r.startOffset;
  let ec = r.endContainer, eo = r.endOffset;
  if (ec.nodeType === 3 && eo > 0 && eo < (ec as Text).length) (ec as Text).splitText(eo);
  if (sc.nodeType === 3 && so > 0 && so < (sc as Text).length) {
    const tail = (sc as Text).splitText(so);
    if (ec === sc) { ec = tail; eo -= so; }
    sc = tail; so = 0;
  }
  const out = document.createRange();
  out.setStart(sc, so); out.setEnd(ec, eo);
  return out;
}

/** Các nút chữ nằm trọn trong vùng chọn (bỏ chữ trong đối tượng, ô soạn thảo lồng như hộp văn bản, khoảng trắng giữa hàng/ô bảng) */
export function textNodesIn(r: Range, host: HTMLElement): Text[] {
  const anc = r.commonAncestorContainer;
  const root = anc.nodeType === 3 ? anc.parentNode! : anc;
  const out: Text[] = [];
  if (anc.nodeType === 3) { if (r.toString()) out.push(anc as Text); return out; }
  const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
    acceptNode: (n) => {
      if (n.nodeType === 1) {
        const e = n as Element;
        if (e.matches(OBJ)) return NodeFilter.FILTER_REJECT;
        const ce = e.getAttribute('contenteditable');
        if (ce !== null && ce !== 'false' && e !== host) return NodeFilter.FILTER_REJECT; // ô soạn thảo khác (hộp văn bản)
        if (ce === 'false' && !INLINE.has(e.tagName)) return NodeFilter.FILTER_REJECT; // khối đang khóa; trường (span) vẫn đổi như Word
        return r.intersectsNode(e) ? NodeFilter.FILTER_SKIP : NodeFilter.FILTER_REJECT;
      }
      return NodeFilter.FILTER_ACCEPT;
    },
  });
  for (let n = tw.nextNode(); n; n = tw.nextNode()) {
    const t = n as Text;
    if (!t.length) continue;
    const par = t.parentElement;
    if (!par || STRUCT.has(par.tagName) || (!INLINE.has(par.tagName) && !/\S|\u00a0/.test(t.data) && par.tagName !== 'P' && !/^H\d$/.test(par.tagName))) continue;
    if (!r.isPointInRange(t, 0) || !r.isPointInRange(t, t.length)) continue;
    if (r.startContainer === t && r.startOffset >= t.length) continue;
    if (r.endContainer === t && r.endOffset === 0) continue;
    out.push(t);
  }
  return out;
}

/* Một Range dùng chung: mỗi Range còn sống làm MỌI lần thêm/bớt nút sau đó chậm đi (trình duyệt phải dò từng Range). Đổi phông cả tài liệu
   trước đây tạo khoảng 5.000 Range rồi mới chia trang lại – trên Mac đứng hàng chục giây (góp ý 27/12/2026, W126) */
let probe: Range | undefined;
const covers = (r: Range, el: Element) => {
  const er = (probe ??= document.createRange()); er.selectNodeContents(el);
  return r.compareBoundaryPoints(Range.START_TO_START, er) <= 0 && r.compareBoundaryPoints(Range.END_TO_END, er) >= 0;
};

/** Phần tử nhận định dạng cho từng nút chữ: phần tử nội dòng cao nhất nằm trọn trong vùng chọn, hoặc span bọc nút chữ */
function targetsOf(r: Range, host: HTMLElement, texts: Text[]): HTMLElement[] {
  const seen = new Set<HTMLElement>(); const out: HTMLElement[] = [];
  const ok = new Map<Element, boolean>();
  const can = (el: HTMLElement) => {
    let v = ok.get(el);
    if (v === undefined) { v = el !== host && INLINE.has(el.tagName) && !el.matches(OBJ) && !el.hasAttribute('data-b') && covers(r, el); ok.set(el, v); }
    return v;
  };
  for (const t of texts) {
    let n: Node = t;
    for (let par = n.parentElement; par; par = par.parentElement) {
      if (par.matches('span.jbk')) continue; // khung dàn dòng tạm (layout.ts gỡ và dựng lại): đặt định dạng lên đó thì mất khi chia trang lại
      if (!can(par)) break;
      n = par;
    }
    let el: HTMLElement;
    if (n === t) { el = document.createElement('span'); t.parentNode!.insertBefore(el, t); el.appendChild(t); }
    else el = n as HTMLElement;
    if (!seen.has(el)) { seen.add(el); out.push(el); }
  }
  return out;
}

/** gỡ thẻ, giữ nội dung */
const unwrap = (el: Element) => { const p = el.parentNode; if (!p) return; while (el.firstChild) p.insertBefore(el.firstChild, el); el.remove(); };

export type StyleResult = { targets: HTMLElement[]; range: Range | null };

/**
 * Đặt các thuộc tính CSS (tên camelCase hoặc gạch nối; giá trị '' = bỏ) lên chữ trong vùng chọn.
 * Trả về các phần tử đã đặt và vùng chọn mới bao trọn chữ đó (để chọn lại như trước).
 */
export function styleRange(range: Range, css: Record<string, string | undefined>, cls?: string): StyleResult {
  const host = hostOf(range.commonAncestorContainer) ?? hostOf(range.startContainer);
  if (!host || range.collapsed) return { targets: [], range: null };
  const r = splitEdges(range);
  const texts = textNodesIn(r, host);
  if (!texts.length) return { targets: [], range: null };
  const targets = targetsOf(r, host, texts);
  const props = Object.entries(css).filter(([, v]) => v !== undefined).map(([k, v]) => [kebab(k), v as string] as const);
  for (const el of targets) {
    for (const [k, v] of props) {
      // phần tử con: bỏ thuộc tính để giá trị mới có hiệu lực; gỡ thẻ tự mang định dạng (b/i), thuộc tính của thẻ font
      el.querySelectorAll<HTMLElement>(`[style*="${k}"]`).forEach((d) => { d.style.removeProperty(k); if (!d.getAttribute('style')) d.removeAttribute('style'); });
      if (TAG_OF[k]) el.querySelectorAll(TAG_OF[k]).forEach(unwrap);
      if (FONT_ATTR[k]) el.querySelectorAll(`font[${FONT_ATTR[k]}]`).forEach((f) => f.removeAttribute(FONT_ATTR[k]));
      if (el.tagName === 'FONT' && FONT_ATTR[k]) el.removeAttribute(FONT_ATTR[k]);
      // chữ mang kiểu ký tự (luật CSS theo data-cs) hoặc liên kết (màu mặc định của trình duyệt) không thừa kế từ ngoài → đặt thẳng lên đó
      if (v) el.querySelectorAll<HTMLElement>(k === 'color' ? '[data-cs], a[href]' : '[data-cs]').forEach((d) => { if (!d.closest(OBJ)) d.style.setProperty(k, v); });
      if (v) el.style.setProperty(k, v); else el.style.removeProperty(k);
    }
    if (cls) el.classList.add(cls);
    if (!el.getAttribute('style')) el.removeAttribute('style');
  }
  // span bọc không còn thuộc tính nào → gỡ
  for (const el of targets) if (el.tagName === 'SPAN' && !el.attributes.length) unwrap(el);
  const first = texts[0], last = texts[texts.length - 1];
  const out = document.createRange();
  if (first.isConnected && last.isConnected) { out.setStart(first, 0); out.setEnd(last, last.length); }
  return { targets: targets.filter((t) => t.isConnected), range: first.isConnected ? out : null };
}

/** Mọi chữ trong vùng chọn đang có thuộc tính này (vd. đậm) – để bật/tắt như Word: chưa đủ → bật cho cả vùng, đủ → tắt */
export function allHave(range: Range, test: (cs: CSSStyleDeclaration) => boolean): boolean {
  const host = hostOf(range.commonAncestorContainer) ?? hostOf(range.startContainer);
  if (!host) return false;
  const texts = textNodesIn(range, host).filter((t) => /\S/.test(t.data));
  if (!texts.length) return false;
  const memo = new Map<Element, boolean>();
  return texts.every((t) => { const p = t.parentElement!; let v = memo.get(p); if (v === undefined) { v = test(getComputedStyle(p)); memo.set(p, v); } return v; });
}

const isOnOf = (kind: 'bold' | 'italic') => (kind === 'bold' ? (cs: CSSStyleDeclaration) => parseInt(cs.fontWeight, 10) >= 600 || cs.fontWeight === 'bold' : (cs: CSSStyleDeclaration) => cs.fontStyle === 'italic' || cs.fontStyle === 'oblique');
/** vùng đã đậm / nghiêng hết chưa */
export const rangeIs = (range: Range, kind: 'bold' | 'italic') => allHave(range, isOnOf(kind));
/** Đậm / Nghiêng như Word: chưa đậm hết → đậm cả vùng; đã đậm hết → bỏ đậm; to: ép bật/tắt (nhiều ô bảng cùng lúc) */
export function toggleRange(range: Range, kind: 'bold' | 'italic', to?: boolean): StyleResult {
  const isOn = isOnOf(kind);
  const on = to ?? !allHave(range, isOn);
  const k = kind === 'bold' ? 'font-weight' : 'font-style';
  const res = styleRange(range, { [k]: on ? (kind === 'bold' ? 'bold' : 'italic') : 'normal' });
  if (!on) {
    // bỏ đậm/nghiêng: thẻ b/i được chọn trọn → đổi thành span; chỗ nào phần tử cha vốn đã thường thì không cần ghi "normal"
    // (đọc kiểu tính sẵn sau khi đã sửa xong DOM – một lần tính lại kiểu, không tính lại theo từng phần tử)
    res.targets = res.targets.map((el) => {
      if (!el.matches(TAG_OF[k])) return el;
      const sp = document.createElement('span');
      for (const a of Array.from(el.attributes)) sp.setAttribute(a.name, a.value);
      while (el.firstChild) sp.appendChild(el.firstChild);
      el.replaceWith(sp); return sp;
    });
    res.targets.forEach((el) => el.style.removeProperty(k));
    const need = res.targets.map((el) => (el.parentElement ? isOn(getComputedStyle(el.parentElement)) : false));
    res.targets.forEach((el, i) => { if (need[i]) el.style.setProperty(k, 'normal'); if (!el.getAttribute('style')) el.removeAttribute('style'); });
    for (const el of res.targets) if (el.tagName === 'SPAN' && !el.attributes.length && el.isConnected) unwrap(el);
    res.targets = res.targets.filter((t) => t.isConnected);
  }
  return res;
}
