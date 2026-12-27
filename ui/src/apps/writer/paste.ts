/* =====================================================================
   Dán nội dung chép từ Word (và trang web) như Word "Giữ định dạng gốc":
   giữ chữ đậm/nghiêng/gạch chân, cỡ chữ, phông, màu, căn lề, thụt dòng, khoảng cách đoạn, giãn dòng, bảng;
   bỏ mã riêng của Word không có nghĩa khi hiển thị (lớp MsoNormal…, thuộc tính mso-…, thẻ o:p / w:… / v:…,
   chú thích điều kiện <!--[if …]-->, thẻ style/meta/script) để tài liệu không mang rác và lưu DOCX sạch.
   Giãn dòng phần trăm của Word (line-height:115%) đổi về bội số theo cách tính của Word (lhCss).
   ===================================================================== */
import { len } from '../../shell/clip-table';
import { lhCss } from './lineh';

/** HTML có phải chép từ Word/Office không (có dấu hiệu riêng của Office) */
export const isOfficeHtml = (html: string) => /urn:schemas-microsoft-com:office|class=["']?Mso|mso-[a-z-]+\s*:|<o:p\b|<w:[a-z]/i.test(html);

const DROP_TAGS = new Set(['STYLE', 'META', 'LINK', 'SCRIPT', 'TITLE', 'XML', 'HEAD', 'NOSCRIPT', 'TEMPLATE']);
/** thuộc tính CSS chỉ Word hiểu, không ảnh hưởng hiển thị */
const DROP_CSS = /^(mso-|tab-stops$|text-autospace$|punctuation-wrap$|layout-grid|page-break-after$|font-variant-ligatures$|font-kerning$|word-spacing$)/i;

function cleanStyle(el: HTMLElement) {
  const raw = el.getAttribute('style');
  if (raw === null) return;
  const keep: string[] = [];
  for (const decl of raw.split(';')) {
    const i = decl.indexOf(':'); if (i < 0) continue;
    const k = decl.slice(0, i).trim().toLowerCase(); let v = decl.slice(i + 1).trim();
    if (!k || !v || DROP_CSS.test(k)) continue;
    if (k === 'line-height') {
      const pct = /^([\d.]+)%$/.exec(v);
      if (pct) v = lhCss(+pct[1] / 100);
      else if (v === 'normal') continue;
    }
    if (k === 'font-family') v = v.replace(/&quot;/g, '"');
    keep.push(`${k}:${v}`);
  }
  if (keep.length) el.setAttribute('style', keep.join(';')); else el.removeAttribute('style');
}

/** Làm sạch HTML dán vào; trả về HTML để chèn tại con trỏ */
export function cleanPastedHtml(html: string): string {
  // chỉ lấy phần đã chép (Word/trình duyệt đánh dấu StartFragment … EndFragment)
  const a = html.indexOf('<!--StartFragment-->'), b = html.indexOf('<!--EndFragment-->');
  const frag = a >= 0 && b > a ? html.slice(a + 20, b) : html;
  const doc = new DOMParser().parseFromString(`<!doctype html><body>${frag}</body>`, 'text/html');
  const body = doc.body;
  // bỏ chú thích (kể cả <!--[if !supportLists]-->) – nội dung hiển thị của danh sách Word nằm ngoài chú thích
  const tw = doc.createTreeWalker(body, NodeFilter.SHOW_COMMENT);
  const cmts: Node[] = []; for (let n = tw.nextNode(); n; n = tw.nextNode()) cmts.push(n);
  cmts.forEach((n) => n.parentNode?.removeChild(n));
  const all = Array.from(body.querySelectorAll<HTMLElement>('*'));
  for (const el of all) {
    if (!el.isConnected) continue;
    const tag = el.tagName;
    if (DROP_TAGS.has(tag)) { el.remove(); continue; }
    if (tag.includes(':')) {
      // o:p chỉ giữ chỗ đoạn trống của Word; các thẻ w:/v:/o: khác: giữ chữ bên trong
      if (tag === 'O:P') { el.remove(); continue; }
      el.replaceWith(...Array.from(el.childNodes));
      continue;
    }
    // lớp của Office và thuộc tính chỉ Word dùng
    const cls = Array.from(el.classList).filter((c) => !/^Mso/i.test(c));
    if (cls.length) el.className = cls.join(' '); else el.removeAttribute('class');
    for (const at of Array.from(el.attributes)) if (/^(lang|xml:lang|v:shapes|o:|w:|x:)/i.test(at.name) || at.name.includes(':')) el.removeAttribute(at.name);
    cleanStyle(el);
    // span không còn gì (không lớp, không kiểu) → bỏ vỏ
    if (tag === 'SPAN' && !el.attributes.length) el.replaceWith(...Array.from(el.childNodes));
  }
  // đoạn trống của Word (chỉ còn &nbsp; hoặc rỗng) → đoạn trống giữ dòng
  body.querySelectorAll('p, h1, h2, h3, h4, h5, h6, li').forEach((p) => { if (!(p.textContent ?? '').replace(/\u00a0/g, '').trim() && !p.querySelector('img, br, table')) p.innerHTML = '<br>'; });
  return body.innerHTML.replace(/\r?\n/g, ' ');
}

const escTx = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
/** chữ thường trên bảng tạm → HTML: một dòng chèn nội dòng, nhiều dòng thành nhiều đoạn */
export function textToHtml(tx: string): string {
  const ls = tx.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n').map(escTx);
  return ls.length < 2 ? ls[0] : ls.map((l) => `<p>${l || '<br>'}</p>`).join('');
}
/** HTML của nguồn khác Office chèn bằng mã riêng (không qua trình duyệt): lấy phần đã chép, bỏ mã chạy được */
/** Bảng dán từ trang chiếu hay trang web rộng hơn vùng chữ: thu các cột theo tỉ lệ cho vừa, không để tràn khỏi trang giấy.
    Trả về null khi không có gì phải sửa */
export function fitPastedTables(html: string, avail: number): string | null {
  if (avail < 40 || !/<table/i.test(html)) return null;
  const doc = new DOMParser().parseFromString(pastedBody(html), 'text/html');
  const wOf = (e: HTMLElement) => { const v = e.style.width || e.getAttribute('width') || ''; return v.includes('%') ? 0 : ((len(v) ?? 0) * 96) / 72; };
  let hit = false;
  doc.querySelectorAll('table').forEach((t) => {
    if (t.parentElement?.closest('table')) return;
    const cols = Array.from(t.querySelectorAll<HTMLElement>(':scope > colgroup > col, :scope > col'));
    const w = Math.max(wOf(t), cols.reduce((n, c) => n + wOf(c) * (+(c.getAttribute('span') ?? 1) || 1), 0));
    if (cellWidths(t, cols)) hit = true;
    if (w <= avail + 1) return;
    hit = true;
    const k = avail / w;
    for (const e of [...cols, ...Array.from(t.rows).flatMap((r) => Array.from(r.cells))]) { const x = wOf(e); if (x) { e.style.width = `${(x * k).toFixed(2)}px`; e.removeAttribute('width'); } }
    t.style.width = `${avail.toFixed(2)}px`; t.removeAttribute('width');
  });
  return hit ? doc.body.innerHTML : null;
}

/** Bề rộng chỉ khai ở <col> thì ghi thêm vào từng ô như tệp Word (Safari 27 tính sai bề rộng <col> của bảng tự co cột, xem colZoomCss) */
function cellWidths(t: HTMLTableElement, cols: HTMLElement[]): boolean {
  if (/fixed/.test(t.style.tableLayout) || !cols.length) return false;
  const ws = cols.flatMap((c) => Array.from({ length: Math.max(1, +(c.getAttribute('span') ?? 1) || 1) }, () => len(c.style.width || c.getAttribute('width') || '') ?? 0));
  if (ws.some((w) => !w)) return false;
  let hit = false; const busy: number[] = []; // busy[cột] = số hàng còn bị ô gộp dọc chiếm
  for (const r of Array.from(t.rows)) {
    let i = 0; const next = busy.map((n) => Math.max(0, (n || 0) - 1));
    for (const c of Array.from(r.cells)) {
      while (busy[i] > 0) i++;
      const w = ws.slice(i, i + c.colSpan);
      if (!c.style.width && !c.getAttribute('width') && w.length === c.colSpan) { c.style.width = `${w.reduce((a, b) => a + b, 0).toFixed(2)}pt`; hit = true; }
      for (let k = 0; k < c.colSpan; k++) next[i + k] = c.rowSpan - 1;
      i += c.colSpan;
    }
    for (let k = 0; k < next.length; k++) busy[k] = next[k] || 0;
  }
  return hit;
}

export function pastedBody(html: string): string {
  const a = html.indexOf('<!--StartFragment-->'), b = html.indexOf('<!--EndFragment-->');
  const body = new DOMParser().parseFromString(`<!doctype html><body>${a >= 0 && b > a ? html.slice(a + 20, b) : html}</body>`, 'text/html').body;
  body.querySelectorAll('script, style, meta, link, title, iframe, object, embed, base, form').forEach((e) => e.remove());
  body.querySelectorAll('*').forEach((e) => {
    for (const x of Array.from(e.attributes)) if (/^on/i.test(x.name) || x.name === 'srcdoc' || (/^(href|src|xlink:href|action|formaction)$/i.test(x.name) && /^\s*(javascript|vbscript|data:text)/i.test(x.value.replace(/[\u0000-\u0020]/g, '')))) e.removeAttribute(x.name);
  });
  return body.innerHTML;
}
