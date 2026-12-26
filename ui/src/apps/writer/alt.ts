/* Tên, ẩn/hiện (wp:docPr name, hidden), văn bản thay thế của ảnh, hình vẽ, biểu đồ (descr) và dấu "hình trang trí" (adec:decorative) như Word.
   Ảnh: thuộc tính alt; hình vẽ, biểu đồ: data-alt; hình trang trí: data-deco="1". */
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/\n/g, '&#10;');
const DECO = 'http://schemas.microsoft.com/office/drawing/2017/decorative';
const DECO_EXT = `<a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="${DECO}" val="1"/></a:ext>`;

export const altOf = (el: Element): string => (el.getAttribute(el.tagName === 'IMG' ? 'alt' : 'data-alt') ?? '');
export function setAlt(el: HTMLElement, v: string, deco = false) {
  const k = el.tagName === 'IMG' ? 'alt' : 'data-alt';
  if (deco) { el.dataset.deco = '1'; el.setAttribute(k, ''); return; }
  delete el.dataset.deco; el.setAttribute(k, v);
}
/** Đọc: gắn văn bản thay thế của w:drawing vào thẻ HTML đầu tiên dựng từ nó */
export function altHtml(drawing: Element, html: string): string {
  const d = drawing.getElementsByTagNameNS('*', 'docPr')[0]; if (!d || !html) return html;
  const v = d.getAttribute('descr') ?? '', dec = d.getElementsByTagNameNS(DECO, 'decorative')[0];
  const deco = !!dec && !/^(0|false)$/.test(dec.getAttribute('val') ?? '1');
  const name = d.getAttribute('name') ?? '', own = name && !(AUTO.exec(name)?.[1] === d.getAttribute('id')), hid = /^(1|true)$/.test(d.getAttribute('hidden') ?? '');
  if (!v && !deco && !own && !hid) return html;
  return html.replace(/<(img|span)\b([^>]*)/, (_t, n: string, at: string) => {
    if (hid) at = (/\sstyle="/.test(at) ? at.replace(/\sstyle="/, ' style="visibility:hidden;') : at.replace(/(\s*\/)?$/, ' style="visibility:hidden"$1'));
    return `<${n}${v || deco ? ` ${n === 'img' ? 'alt' : 'data-alt'}="${esc(v)}"` : ''}${deco ? ' data-deco="1"' : ''}${own && !/\sdata-name=/.test(at) ? ` data-name="${esc(name)}"` : ''}${hid ? ' data-hidden="1"' : ''}${at}`;
  });
}
/** Tên do P.Office tự đặt (kèm chính số hiệu của đối tượng): không coi là tên người dùng đặt trong ngăn Danh sách ảnh, hình */
const AUTO = /^(?:Hình|Hộp văn bản|Nhóm|Biểu đồ) (\d+)$/;
const nameHid = (at: string, el: Element) => {
  const name = el.getAttribute('data-name'), hid = el.getAttribute('data-hidden') === '1', hid0 = /\bhidden="(1|true)"/.test(at);
  if (name && esc(name) !== /\bname="([^"]*)"/.exec(at)?.[1]) at = /\bname="/.test(at) ? at.replace(/\bname="[^"]*"/, () => `name="${esc(name)}"`) : `${at.trimEnd()} name="${esc(name)}"`;
  return hid === hid0 ? at : at.replace(/\s*\bhidden="[^"]*"/, '').trimEnd() + (hid ? ' hidden="1"' : '');
};
/** Ghi: đặt descr / dấu trang trí vào wp:docPr đầu tiên; không đổi gì thì giữ nguyên văn */
export function putAlt(xml: string, el: Element): string {
  const has = el.hasAttribute(el.tagName === 'IMG' ? 'alt' : 'data-alt'), deco = el.getAttribute('data-deco') === '1';
  xml = xml.replace(/<wp:docPr\b([^>]*?)(\/?)>/, (t, at: string, end: string) => { const a = nameHid(at, el); return a === at ? t : `<wp:docPr${a}${end}>`; });
  if (!has && !deco) return xml;
  const v = esc(altOf(el));
  return xml.replace(/<wp:docPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/wp:docPr>)/, (t, at: string, inner = '') => {
    const cur = /\bdescr="([^"]*)"/.exec(at)?.[1] ?? '', curDeco = /decorative\b[^>]*val="(1|true)"/.test(inner);
    if (cur === v && curDeco === deco) return t;
    const a2 = at.replace(/\s*\bdescr="[^"]*"/, '').trimEnd() + (v ? ` descr="${v}"` : '');
    let i2 = inner.replace(/<a:ext\b[^>]*uri="\{C183D7F6[^"]*"[^>]*>[\s\S]*?<\/a:ext>/i, '').replace(/<a:extLst[^>]*>\s*<\/a:extLst>/, '');
    if (deco) i2 = i2.includes('</a:extLst>') ? i2.replace('</a:extLst>', DECO_EXT + '</a:extLst>') : i2 + `<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${DECO_EXT}</a:extLst>`;
    return i2 ? `<wp:docPr${a2}>${i2}</wp:docPr>` : `<wp:docPr${a2}/>`;
  });
}
