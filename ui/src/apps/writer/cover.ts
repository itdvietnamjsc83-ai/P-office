// Trang bìa ↔ DOCX. Khi lưu, trang bìa là khối "Cover Pages" của Word (w:sdt, docPartGallery) nằm trọn trong section đầu, nên Word nhận ra và
// Chèn › Trang bìa › Xóa của Word dùng được; khi mở lại, khối đó trở về đúng trang bìa của P.Office (căn dọc, khung, sửa riêng).
/** Định dạng của các dòng mẫu và căn giữa mặc định nằm ở CSS (.cv-*, .cover-ed p): ghi thẳng lên đoạn để vào được tệp */
const LINE: Record<string, Record<string, string>> = {
  'cv-agency': { 'font-size': '12pt' },
  'cv-kicker': { 'font-size': '15pt', 'font-weight': '700', 'letter-spacing': '1.5pt' },
  'cv-sub': { 'font-size': '14pt', 'font-style': 'italic' },
  'cv-place': { 'font-style': 'italic' },
};
const parse = (html: string) => new DOMParser().parseFromString(`<!doctype html><body>${html}</body>`, 'text/html').body;
export function coverInline(html: string): string {
  const b = parse(html);
  for (const el of Array.from(b.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li'))) {
    for (const [k, css] of Object.entries(LINE)) if (el.classList.contains(k)) { for (const [p, v] of Object.entries(css)) if (!el.style.getPropertyValue(p)) el.style.setProperty(p, v); el.classList.remove(k); }
    if (!el.style.textAlign && !el.dataset.ps) el.style.textAlign = 'center';
  }
  return b.innerHTML;
}
/** Bọc các đoạn đã dựng thành khối Trang bìa; dấu kết thúc section nằm trong chính đoạn cuối (không thêm dòng trống làm lệch căn giữa dọc) */
export function coverXml(paras: string[], sect: string): string {
  const x = paras.join(''), at = x.lastIndexOf('<w:p>') > x.lastIndexOf('<w:p ') ? x.lastIndexOf('<w:p>') : x.lastIndexOf('<w:p ');
  let body = x + `<w:p><w:pPr>${sect}</w:pPr></w:p>`;
  if (at >= 0 && x.endsWith('</w:p>') && !x.slice(at).includes('</w:tbl>') && !/<w:sectPr|<w:txbxContent/.test(x.slice(at))) {
    const head = x.slice(0, at), p = x.slice(at), open = p.slice(0, p.indexOf('>') + 1), rest = p.slice(open.length);
    if (rest.startsWith('<w:pPr>')) { // lược đồ: w:sectPr đứng sau w:rPr, trước w:pPrChange
      const e = rest.indexOf('</w:pPr>'), ppr = rest.slice(0, e), c = ppr.indexOf('<w:pPrChange');
      body = head + open + (c >= 0 ? ppr.slice(0, c) + sect + ppr.slice(c) : ppr + sect) + rest.slice(e);
    } else body = head + open + `<w:pPr>${sect}</w:pPr>` + rest;
  }
  return `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>${body}</w:sdtContent></w:sdt>`;
}
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const kid = (e: Element | null | undefined, n: string) => Array.from(e?.children ?? []).find((k) => k.localName === n) ?? null;
/** Trang bìa ở đầu thân tài liệu: tách khỏi thân và trả về các khối + sectPr của nó. Khối "Cover Pages" không kết thúc bằng section
    (mẫu của Word, ngắt bằng ngắt trang), khác khổ giấy với phần sau hoặc có ngắt trang bên trong thì để nguyên như nội dung thường. */
export function takeCover(body: Element | null | undefined, legacyRef: (id: string) => boolean): { blocks: Element[]; sect: Element } | null {
  if (!body) return null;
  const first = body.children[0]; if (!first) return null;
  const endSect = (p: Element | undefined) => (p?.localName === 'p' ? kid(kid(p, 'pPr'), 'sectPr') : null);
  let blocks: Element[] = [], sect: Element | null = null, host: Element[] = [];
  const gal = first.localName === 'sdt' ? kid(kid(kid(first, 'sdtPr'), 'docPartObj'), 'docPartGallery') : null;
  if (gal && (gal.getAttributeNS(W, 'val') ?? gal.getAttribute('w:val')) === 'Cover Pages') {
    blocks = Array.from(kid(first, 'sdtContent')?.children ?? []); sect = endSect(blocks[blocks.length - 1]); host = [first];
  } else { // tệp do P.Office các bản trước ghi: section đầu trỏ tới header_cover.xml
    const all = Array.from(body.children), i = all.findIndex((e) => endSect(e)); if (i < 0 || i > 40) return null;
    const s = endSect(all[i])!; const h = kid(s, 'headerReference'), id = h && Array.from(h.attributes).find((a) => a.localName === 'id')?.value;
    if (!id || !legacyRef(id)) return null;
    sect = s; host = all.slice(0, i + 1); blocks = host.slice();
  }
  if (!sect || !blocks.length) return null;
  if (host.some((h) => h.getElementsByTagNameNS(W, 'sectPr').length > 1 || Array.from(h.getElementsByTagNameNS(W, 'br')).some((b) => b.getAttributeNS(W, 'type') === 'page'))) return null;
  const next = Array.from(body.getElementsByTagNameNS(W, 'sectPr')).find((s) => s !== sect); if (!next) return null;
  const geo = (s: Element) => ['pgSz', 'pgMar'].map((n) => Array.from(kid(s, n)?.attributes ?? []).map((a) => a.localName + a.value).sort().join()).join('|');
  if (geo(sect) !== geo(next)) return null;
  // Word: section sau không ghi đầu, chân trang thì dùng của section trước (Liên kết với trước). Trang bìa là section đầu nên phần mặc định
  // (vd. đầu trang mang hình mờ) có thể chỉ ghi ở dấu section của bìa: chuyển sang section kế trước khi bỏ bìa ra, kẻo mất hình mờ, đầu trang (KB-218)
  const refs = (s: Element) => Array.from(s.children).filter((k) => k.localName === 'headerReference' || k.localName === 'footerReference');
  const rid = (k: Element) => Array.from(k.attributes).find((a) => a.localName === 'id')?.value ?? '';
  const kind = (k: Element) => k.localName + ':' + (k.getAttributeNS(W, 'type') ?? k.getAttribute('w:type') ?? 'default');
  const have = new Set(refs(next).map(kind));
  for (const k of refs(sect).reverse()) if (!have.has(kind(k)) && !legacyRef(rid(k))) next.insertBefore(k.cloneNode(true), next.firstChild);
  sect.remove(); host.forEach((h) => h.remove());
  const lastP = blocks[blocks.length - 1];
  if (blocks.length > 1 && lastP.localName === 'p' && !Array.from(lastP.children).some((k) => k.localName !== 'pPr')) blocks.pop(); // đoạn chỉ mang dấu section (bản trước)
  return { blocks, sect };
}
/** HTML đọc từ tệp → nội dung trang bìa: đoạn không ghi căn lề hiện theo mặc định của tệp, không theo căn giữa của trang bìa */
export function coverFromHtml(html: string, align: string): string {
  const b = parse(html);
  for (const el of Array.from(b.querySelectorAll('[data-ox]'))) el.removeAttribute('data-ox');
  for (const el of Array.from(b.querySelectorAll<HTMLElement>('p, h1:not(.title), h2, h3, h4, h5, h6'))) if (!el.style.textAlign && !el.dataset.ps) el.style.textAlign = align;
  return b.innerHTML;
}
