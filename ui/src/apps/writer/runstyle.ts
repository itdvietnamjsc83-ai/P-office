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

/** Các nút chữ nằm trọn trong vùng chọn; partly: cả nút chỉ được chọn một phần – để XEM vùng đã đậm, đã gạch chân… hết chưa (bỏ chữ trong đối tượng, ô soạn thảo lồng như hộp văn bản, khoảng trắng giữa hàng/ô bảng) */
export function textNodesIn(r: Range, host: HTMLElement, partly = false): Text[] {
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
    if (partly ? r.comparePoint(t, 0) > 0 || r.comparePoint(t, t.length) < 0 : !r.isPointInRange(t, 0) || !r.isPointInRange(t, t.length)) continue;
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

/** Bỏ tô nền ở phần chữ el: màu nền không thừa kế, phần tử bọc ngoài (tô từ trước, kiểu ký tự) còn màu thì bỏ ở el không thấy gì.
 *  Gỡ màu ở các phần tử bọc, chữ còn lại bên trong chúng nhận lại màu đó → chỉ đúng chỗ bôi đen hết màu */
function clearBack(el: HTMLElement, host: HTMLElement) {
  for (let on: HTMLElement = el, a = el.parentElement; a && a !== host && INLINE.has(a.tagName); on = a, a = a.parentElement) {
    const rule = a.hasAttribute('data-cs') || (a.tagName === 'MARK' && !a.classList.contains('cmt')), c = a.style.backgroundColor || (rule ? getComputedStyle(a).backgroundColor : '');
    if (!c || c === 'transparent' || c === 'rgba(0, 0, 0, 0)') continue;
    for (const k of Array.from(a.childNodes)) {
      if (k === on) continue;
      if (k.nodeType === 3) { if ((k as Text).length) { const s = document.createElement('span'); s.style.backgroundColor = c; k.before(s); s.appendChild(k); } }
      else if (k.nodeType === 1 && INLINE.has((k as Element).tagName) && !(k as HTMLElement).style.backgroundColor) (k as HTMLElement).style.backgroundColor = c;
    }
    if (rule) a.style.backgroundColor = 'transparent'; else { a.style.removeProperty('background-color'); if (!a.getAttribute('style')) a.removeAttribute('style'); }
  }
}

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
  if (props.some(([k, v]) => k === 'background-color' && v === 'transparent')) targets.forEach((el) => clearBack(el, host));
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
  const texts = textNodesIn(range, host, true).filter((t) => /\S/.test(t.data));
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

/* ---------- Gạch chân, gạch ngang, chỉ số trên/dưới, Xóa định dạng ----------
   27/12/2026 (W129): chọn cả tài liệu 260 trang rồi Xóa định dạng bằng execCommand mất 5–6 phút, Gạch chân 50 giây. Ở đây tách các thẻ
   nội dòng ở hai đầu vùng chọn trước, sau đó mỗi thẻ hoặc nằm trọn trong vùng chọn hoặc nằm ngoài, chỉ phải duyệt một lượt. */

const fixed = (el: Element) => !INLINE.has(el.tagName) || el.matches(OBJ) || el.hasAttribute('data-b') || el.getAttribute('contenteditable') === 'false' || el.matches('span.jbk, .fnref');
/** Tách các thẻ nội dòng bao quanh nút chữ t ở ngay trước (hoặc ngay sau) nút đó, tới thẻ đoạn */
function splitChain(t: Text, side: 'before' | 'after') {
  const near = (n: Node) => (side === 'before' ? n.previousSibling : n.nextSibling);
  let n: Node = t;
  for (let par = n.parentElement; par && !fixed(par); par = n.parentElement) {
    if (near(n)) {
      const twin = par.cloneNode(false) as HTMLElement; twin.removeAttribute('id');
      while (near(n)) { if (side === 'before') twin.insertBefore(n.previousSibling!, twin.firstChild); else twin.appendChild(n.nextSibling!); }
      if (side === 'before') par.before(twin); else par.after(twin);
    }
    n = par;
  }
}
type Cut = { texts: Text[]; inl: HTMLElement[]; host: HTMLElement };
/** nút chữ trong vùng chọn và mọi thẻ nội dòng nằm trọn trong đó (thẻ ngoài đứng trước thẻ trong) */
function cutOut(range: Range): Cut | null {
  const host = hostOf(range.commonAncestorContainer) ?? hostOf(range.startContainer);
  if (!host || range.collapsed) return null;
  const texts = textNodesIn(splitEdges(range), host).filter((t) => !t.parentElement?.closest('.fnref'));
  if (!texts.length) return null;
  splitChain(texts[0], 'before'); splitChain(texts[texts.length - 1], 'after');
  const seen = new Set<Element>(), inl: HTMLElement[] = [];
  for (const t of texts) {
    const up: HTMLElement[] = [];
    for (let e = t.parentElement; e && e !== host && INLINE.has(e.tagName) && !seen.has(e); e = e.parentElement) { seen.add(e); up.push(e); }
    for (let i = up.length - 1; i >= 0; i--) inl.push(up[i]);
  }
  return { texts, inl, host };
}
const doneCut = (c: Cut, targets: HTMLElement[]): StyleResult => {
  const first = c.texts[0], last = c.texts[c.texts.length - 1];
  if (!first.isConnected || !last.isConnected) return { targets, range: null };
  const out = document.createRange(); out.setStart(first, 0); out.setEnd(last, last.length);
  return { targets, range: out };
};
/** bỏ thẻ định dạng (u, sup…); thẻ còn mang thuộc tính khác thì đổi thành span */
const plainTag = (el: HTMLElement): HTMLElement | null => {
  if (!el.attributes.length) { unwrap(el); return null; }
  const sp = document.createElement('span');
  for (const a of Array.from(el.attributes)) sp.setAttribute(a.name, a.value);
  while (el.firstChild) sp.appendChild(el.firstChild);
  el.replaceWith(sp); return sp;
};
const tidy = (el: HTMLElement) => { if (!el.getAttribute('style')) el.removeAttribute('style'); if (!el.className) el.removeAttribute('class'); if (el.tagName === 'SPAN' && !el.attributes.length && el.isConnected) unwrap(el); };
/** thẻ bọc sát nút chữ: dùng lại span chỉ chứa đúng nút chữ đó, không có thì tạo mới */
const wrapOf = (t: Text): HTMLElement => {
  const par = t.parentElement!;
  if (par.tagName === 'SPAN' && par.childNodes.length === 1 && !fixed(par)) return par;
  const sp = document.createElement('span'); t.before(sp); sp.appendChild(t); return sp;
};

export type DecoKind = 'underline' | 'line-through';
const DECO_TAG: Record<DecoKind, string> = { underline: 'U', 'line-through': 'S,STRIKE' };
/** chữ có gạch chân/gạch ngang hay không, tính cả thẻ bao ngoài tới thẻ đoạn (đường gạch không thừa kế qua kiểu tính sẵn) */
const decoTest = (kind: DecoKind) => {
  const memo = new Map<Element, boolean>();
  const has = (e: Element): boolean => {
    let v = memo.get(e);
    if (v === undefined) { v = getComputedStyle(e).textDecorationLine.includes(kind) || (INLINE.has(e.tagName) && !!e.parentElement && has(e.parentElement)); memo.set(e, v); }
    return v;
  };
  return has;
};
export const rangeHasDeco = (range: Range, kind: DecoKind): boolean => {
  const host = hostOf(range.commonAncestorContainer) ?? hostOf(range.startContainer); if (!host) return false;
  const texts = textNodesIn(range, host, true).filter((t) => /\S/.test(t.data)); if (!texts.length) return false;
  const has = decoTest(kind); return texts.every((t) => has(t.parentElement!));
};
export const rangeAnyDeco = (range: Range, kind: DecoKind): boolean => { const host = hostOf(range.commonAncestorContainer) ?? hostOf(range.startContainer); if (!host) return false; const has = decoTest(kind); return textNodesIn(range, host, true).some((t) => /\S/.test(t.data) && has(t.parentElement!)); };
/** Đường gạch do KIỂU của đoạn (đề mục gạch ngang) vẽ từ thẻ đoạn xuống, chữ bên trong không tự tắt được: tắt ở thẻ đoạn,
 *  chữ ngoài vùng chọn của đoạn đó mang đường gạch riêng để vẫn còn (W166) */
function freeBlockDeco(c: Cut, kind: DecoKind) {
  const inSel = new Set(c.texts), done = new Set<Element>(), other = kind === 'underline' ? 'line-through' : 'underline';
  for (const t of c.texts) for (let e = t.parentElement; e && e !== c.host; e = e.parentElement) {
    if (INLINE.has(e.tagName) || done.has(e)) continue; done.add(e);
    const l = getComputedStyle(e).textDecorationLine; if (!l.includes(kind)) continue;
    const both = l.includes(other), block = e as HTMLElement;
    const w = document.createTreeWalker(block, NodeFilter.SHOW_TEXT), rest: Text[] = [];
    for (let n = w.nextNode() as Text | null; n; n = w.nextNode() as Text | null) if (n.data && !n.parentElement?.closest('.pg-gap, .fnref') && (both || !inSel.has(n))) rest.push(n);
    block.style.textDecorationLine = 'none';
    for (const n of rest) { const own = [inSel.has(n) ? '' : kind, both ? other : ''].filter(Boolean), sp = wrapOf(n), cur = getComputedStyle(sp).textDecorationLine; sp.style.textDecorationLine = ['underline', 'line-through'].filter((k) => own.includes(k as DecoKind) || cur.includes(k)).join(' '); }
  }
}
/** Gạch chân / Gạch ngang như Word: chưa gạch hết → gạch cả vùng; đã gạch hết → bỏ. Mỗi khúc chữ mang đường gạch riêng để đường gạch theo màu, cỡ của khúc đó */
/** Đặt gạch chân / gạch ngang từ hộp Phông chữ: gỡ sạch đường cũ của cả vùng (thẻ, kiểu, đường gạch bọc ngoài) rồi đặt đường mới; loại gạch kia giữ nguyên */
export function setDeco(range: Range, kind: DecoKind, css: Record<string, string> | null, cls?: string): StyleResult {
  let res = toggleDeco(range, kind, false); if (!css) return res;
  if (res.range) res = toggleDeco(res.range, kind, true);
  for (const el of res.targets) { for (const [k, v] of Object.entries(css)) if (v) el.style.setProperty(kebab(k), v); if (cls) el.classList.add(cls); }
  return res;
}
export function toggleDeco(range: Range, kind: DecoKind, to?: boolean): StyleResult {
  const on = to ?? !rangeHasDeco(range, kind);
  const c = cutOut(range); if (!c) return { targets: [], range: null };
  if (!on) freeBlockDeco(c, kind);
  const other = kind === 'underline' ? 'line-through' : 'underline', targets: HTMLElement[] = [];
  if (on) {
    const has = decoTest(kind);
    const need = c.texts.filter((t) => !has(t.parentElement!)), both = decoTest(other), was = need.map((t) => both(t.parentElement!));
    need.forEach((t, i) => { const el = wrapOf(t); el.style.textDecorationLine = was[i] ? 'underline line-through' : kind; targets.push(el); });
    return doneCut(c, targets);
  }
  const left: HTMLElement[] = [];
  for (const el of c.inl) {
    if (el.matches('.fnref')) continue;
    if (kind === 'underline') el.classList.remove('ulw');
    const l = el.style.textDecorationLine;
    if (l.includes(kind)) {
      const keep = l.includes(other);
      el.style.removeProperty('text-decoration'); // gỡ cả kiểu nét, độ dày
      if (keep) el.style.textDecorationLine = other;
    }
    if (DECO_TAG[kind].split(',').includes(el.tagName)) { const p = plainTag(el); if (p) left.push(p); } else left.push(el);
  }
  // đường gạch do kiểu ký tự hoặc liên kết: ghi rõ là không gạch
  const still = left.map((el) => { const l = getComputedStyle(el).textDecorationLine; return l.includes(kind) ? (l.includes(other) ? other : 'none') : ''; });
  left.forEach((el, i) => { if (still[i]) el.style.textDecorationLine = still[i]; tidy(el); if (el.isConnected) targets.push(el); });
  return doneCut(c, targets);
}

/** gỡ chỉ số trên/dưới, chữ nâng/hạ của cả vùng ở đúng thẻ mang nó (thẻ bọc ngoài vẫn đẩy chữ lên dù chữ bên trong đặt lại đường chân) */
export const clearRise = (range: Range): StyleResult => strip(range, (el) => { el.style.removeProperty('vertical-align'); return el.matches('sub, sup'); });
/** gỡ tỉ lệ ngang (chữ kéo giãn) của cả vùng */
export const clearScale = (range: Range): StyleResult => strip(range, (el) => { if (el.style.transform.includes('scaleX')) for (const k of ['transform', 'transform-origin', 'display']) el.style.removeProperty(k); return false; });
/** bỏ thuộc tính Ẩn của cả vùng */
export const clearHidden = (range: Range): StyleResult => strip(range, (el) => { el.classList.remove('hid'); return false; });
function strip(range: Range, fn: (el: HTMLElement) => boolean): StyleResult {
  const c = cutOut(range); if (!c) return { targets: [], range: null };
  for (const el of c.inl) { if (el.matches('.fnref')) continue; if (fn(el)) { const p = plainTag(el); if (p) tidy(p); } else tidy(el); }
  return doneCut(c, []);
}
const isScript = (e: Element, k: 'sub' | 'super') => e.matches(k === 'sub' ? 'sub' : 'sup') || (e as HTMLElement).style.verticalAlign === k;
const scriptTest = (k: 'sub' | 'super') => {
  const has = (e: Element | null): boolean => { for (; e && INLINE.has(e.tagName); e = e.parentElement) { if (isScript(e, k)) return true; if ((e as HTMLElement).style.verticalAlign || e.matches('sub, sup')) return false; } return false; };
  return (t: Text) => has(t.parentElement);
};
export const rangeHasScript = (range: Range, k: 'sub' | 'super'): boolean => {
  const host = hostOf(range.commonAncestorContainer) ?? hostOf(range.startContainer); if (!host) return false;
  const texts = textNodesIn(range, host, true).filter((t) => /\S/.test(t.data)); return !!texts.length && texts.every(scriptTest(k));
};
/** Chỉ số trên/dưới: thẻ sup/sub bọc sát nút chữ (cỡ chỉ số tính theo cỡ của khúc chữ đó, như lúc đọc tệp Word) */
export function toggleScript(range: Range, k: 'sub' | 'super', to?: boolean): StyleResult {
  const on = to ?? !rangeHasScript(range, k);
  const c = cutOut(range); if (!c) return { targets: [], range: null };
  for (const el of c.inl) {
    if (el.matches('.fnref')) continue;
    if (/^(sub|super|baseline)$/.test(el.style.verticalAlign)) el.style.removeProperty('vertical-align');
    if (el.matches('sub, sup')) { const p = plainTag(el); if (p) tidy(p); } else tidy(el);
  }
  const targets: HTMLElement[] = [];
  if (on) for (const t of c.texts) { const el = document.createElement(k === 'sub' ? 'sub' : 'sup'); t.before(el); el.appendChild(t); targets.push(el); }
  return doneCut(c, targets);
}

/** thuộc tính định dạng ký tự mà Xóa định dạng gỡ khỏi chữ */
const CHAR_PROPS = ['font', 'font-family', 'font-size', 'font-weight', 'font-style', 'font-variant', 'font-stretch', 'font-kerning', 'text-decoration', 'color', 'background', 'background-color', 'vertical-align', 'letter-spacing', 'text-transform', 'text-shadow', '-webkit-text-stroke', '-webkit-text-fill-color'];
const FMT_TAG = 'b, strong, i, em, u, s, strike, sub, sup, font, small, big, mark, code, kbd, samp, var, cite, dfn, q';
/** Xóa định dạng ký tự đặt trực tiếp: chữ trở về theo kiểu của đoạn. Liên kết, trường, chữ theo dõi thay đổi giữ nguyên */
export function clearRange(range: Range): StyleResult {
  const c = cutOut(range); if (!c) return { targets: [], range: null };
  // thẻ đoạn cũng mang cỡ, phông (docx-read đặt theo chữ nhỏ nhất của đoạn): đoạn chọn trọn thì gỡ; chọn một phần thì chữ được chọn ghi rõ cỡ, phông của kiểu
  const blocks = new Map<HTMLElement, Text[]>();
  for (const t of c.texts) { let b = t.parentElement; while (b && INLINE.has(b.tagName)) b = b.parentElement; if (b && b !== c.host) { const l = blocks.get(b); if (l) l.push(t); else blocks.set(b, [t]); } }
  for (const el of c.inl) {
    if (el.matches('.fnref, .jbk')) continue;
    el.classList.remove('hid', 'ulw'); delete el.dataset.cs;
    for (const p of CHAR_PROPS) el.style.removeProperty(p);
    if (el.matches(FMT_TAG)) { for (const a of ['face', 'size', 'color']) el.removeAttribute(a); if (!el.getAttribute('style')) el.removeAttribute('style'); if (!el.className) el.removeAttribute('class'); const p = plainTag(el); if (p) tidy(p); } else tidy(el);
  }
  const own = Array.from(blocks).filter(([b]) => !b.matches('td, th') && CHAR_PROPS.some((p) => b.style.getPropertyValue(p)));
  const part: [HTMLElement, Text[], string][] = [];
  for (const [b, ts] of own) {
    const tw = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); let rest = false; const mine = new Set(ts);
    if (b === own[0][0] || b === own[own.length - 1][0]) for (let n = tw.nextNode() as Text | null; n && !rest; n = tw.nextNode() as Text | null) if (/\S/.test(n.data) && !mine.has(n) && !n.parentElement?.closest(OBJ)) rest = true;
    if (rest) part.push([b, ts, b.getAttribute('style') ?? '']);
    for (const p of CHAR_PROPS) if (p !== 'background' && p !== 'background-color' && p !== 'vertical-align') b.style.removeProperty(p);
    if (!b.getAttribute('style')) b.removeAttribute('style');
  }
  const targets: HTMLElement[] = [];
  for (const [b, ts, st] of part) {
    const cs = getComputedStyle(b), want = [cs.fontFamily, cs.fontSize, cs.fontWeight, cs.fontStyle, cs.color];
    b.setAttribute('style', st);
    const now = getComputedStyle(b), diff = ([['font-family', now.fontFamily], ['font-size', now.fontSize], ['font-weight', now.fontWeight], ['font-style', now.fontStyle], ['color', now.color]] as const).map(([k, v], i) => [k, v, want[i]] as const).filter(([, v, w]) => v !== w);
    if (diff.length) for (const t of ts) { const el = wrapOf(t); for (const [k, , w] of diff) el.style.setProperty(k, k === 'font-size' ? Math.round(parseFloat(w) * 7.5) / 10 + 'pt' : w); targets.push(el); }
  }
  return doneCut(c, targets);
}

export type SelState = { b: boolean; i: boolean; u: boolean; s: boolean; sub: boolean; sup: boolean; ul: boolean; ol: boolean; /** '' = trong vùng có nhiều kiểu căn (font, size cũng vậy) */ align: string; font: string; size: string };
/** Trạng thái nút B, I, U, căn lề, danh sách… của vùng chọn trải nhiều khối: nút sáng khi CẢ vùng có định dạng đó. Dừng ngay khi mọi mục đã
    khác nhau nên chọn cả tài liệu cũng chỉ xem vài chục nút; queryCommandState của trình duyệt duyệt cả vùng cho từng nút (260 trang: 1 giây mỗi lệnh) */
export function selState(r: Range, host: HTMLElement, /** cộng thêm vào kết quả của vùng trước (nhiều ô, nhiều vùng bôi đen) */ prev: SelState | null = null): SelState | null {
  const after = (n: Node): Node | null => { for (let x: Node | null = n; x && x !== host; x = x.parentNode) if (x.nextSibling) return x.nextSibling; return null; };
  const sc = r.startContainer, ec = r.endContainer;
  const stop = ec.nodeType === 3 ? (r.endOffset > 0 ? after(ec) : ec) : ec.childNodes[r.endOffset] ?? after(ec);
  const tw = document.createTreeWalker(host, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  let n: Node | null = sc.nodeType === 3 ? sc : sc.childNodes[r.startOffset] ?? after(sc);
  if (!n || !host.contains(n)) return null;
  tw.currentNode = n;
  const memo = new Map<Element, Omit<SelState, 'align'> & { align: string }>();
  const at = (e: Element): SelState => {
    let v = memo.get(e); if (v) return v;
    const cs = getComputedStyle(e), blk = !INLINE.has(e.tagName) || e === host, up = !blk && e.parentElement ? at(e.parentElement) : null;
    const li = blk ? e.closest('ul, ol, .ed') : null, a = cs.textAlign, d = cs.textDecorationLine, va = cs.verticalAlign, w = parseInt(cs.fontWeight, 10);
    v = { b: w >= 600, i: cs.fontStyle !== 'normal', u: d.includes('underline') || !!up?.u, s: d.includes('line-through') || !!up?.s, sub: va === 'sub' || (!!up?.sub && va === 'baseline'), sup: va === 'super' || (!!up?.sup && va === 'baseline'),
      ul: up ? up.ul : li?.tagName === 'UL', ol: up ? up.ol : li?.tagName === 'OL', align: up ? up.align : a === 'start' ? 'left' : a === 'end' ? 'right' : a,
      font: cs.fontFamily.split(',')[0].replace(/["']/g, ''), size: String(Math.round(parseFloat(cs.fontSize) * 1.5) / 2).replace('.', ',') };
    memo.set(e, v); return v;
  };
  let out = prev;
  while (n && n !== stop) {
    if (n.nodeType === 1) { if ((n as Element).matches(OBJ)) { n = after(n); if (n) tw.currentNode = n; continue; } } // bỏ qua cả đối tượng
    else if (/\S/.test((n as Text).data)) {
      const v = at(n.parentElement!);
      if (!out) out = { ...v };
      else { for (const k of ['b', 'i', 'u', 's', 'sub', 'sup', 'ul', 'ol'] as const) if (!v[k]) out[k] = false; for (const k of ['align', 'font', 'size'] as const) if (v[k] !== out[k]) out[k] = ''; }
      if (!(out.b || out.i || out.u || out.s || out.sub || out.sup || out.ul || out.ol || out.align || out.font || out.size)) break;
    }
    n = tw.nextNode();
  }
  return out;
}
