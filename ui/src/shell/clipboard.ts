/* Đọc bộ nhớ tạm của máy cho nút Dán trên thanh lệnh, menu (Ctrl+V không đi đường này). Bản cài đặt macOS: WKWebView không cho trang tự đọc
   nên hỏi vỏ (src-tauri/src/clipboard.rs); nơi khác dùng navigator.clipboard. Lỗi thì ném ra để nơi gọi nhắc nhấn Ctrl+V. */
import { androidBridge, tauri } from './desktop';

export interface ClipData { html: string; text: string; files: File[] }
const pic = (b: Blob, type = b.type) => new File([b], 'Ảnh dán.png', { type });

/** HTML vỏ đọc thẳng từ bộ nhớ tạm chưa được trình duyệt lọc: bỏ mã chạy được trước khi đưa vào tài liệu */
export function safeHtml(html: string): string {
  const d = new DOMParser().parseFromString(html, 'text/html');
  d.querySelectorAll('script, iframe, object, embed, base, form, meta[http-equiv="refresh" i]').forEach((e) => e.remove());
  d.querySelectorAll('*').forEach((e) => { for (const a of Array.from(e.attributes)) if (/^on/i.test(a.name) || (/^(href|src|xlink:href|action|formaction)$/i.test(a.name) && /^\s*(javascript|vbscript|data:text)/i.test(a.value.replace(/[\u0000-\u0020]/g, '')))) e.removeAttribute(a.name); });
  return d.documentElement.outerHTML;
}

export async function readClipboard(): Promise<ClipData> {
  const t = tauri(), out: ClipData = { html: '', text: '', files: [] };
  if (t && /Mac/i.test(navigator.platform)) {
    const r = await t.core.invoke<{ html: string; text: string; png: boolean }>('clipboard_text');
    out.html = r.html && safeHtml(r.html); out.text = r.text;
    if (r.png) out.files.push(pic(new Blob([new Uint8Array(await t.core.invoke<ArrayBuffer | number[]>('clipboard_png'))]), 'image/png'));
    return out;
  }
  const andr = androidBridge();
  if (andr?.readClipboard) { // Android: WebView không cho trang đọc bộ nhớ tạm → hỏi vỏ (MainActivity.kt)
    const j = andr.readClipboard();
    if (!j) return out;
    const r = JSON.parse(j) as { html?: string; text?: string; img?: string; mime?: string };
    out.html = r.html ? safeHtml(r.html) : ''; out.text = r.text ?? '';
    if (r.img) out.files.push(pic(new Blob([Uint8Array.from(atob(r.img), (c) => c.charCodeAt(0))], { type: r.mime }), r.mime));
    return out;
  }
  if (!navigator.clipboard?.read) { out.text = await navigator.clipboard.readText(); return out; }
  for (const it of await navigator.clipboard.read()) {
    if (it.types.includes('text/html')) out.html += await (await it.getType('text/html')).text();
    if (it.types.includes('text/plain')) out.text += await (await it.getType('text/plain')).text();
    const im = it.types.find((x) => x.startsWith('image/')); if (im) out.files.push(pic(await it.getType(im), im));
  }
  return out;
}

/** Vùng ô chép từ Excel kèm công thức (dạng XML Spreadsheet của bộ nhớ tạm); trình duyệt, di động không đọc được: chuỗi rỗng */
export const clipSheetXml = async (): Promise<string> => { const t = tauri(); if (!t || androidBridge()) return ''; try { return await t.core.invoke<string>('clipboard_sheet'); } catch { return ''; } };
