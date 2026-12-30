/* In trên Android: trang in nằm ở một WebView riêng của vỏ, không đọc được ảnh blob: lẫn tệp phông đóng trong ứng dụng.
   Vì vậy tài liệu in phải tự mang ảnh và phông theo, và được chuyển sang vỏ từng phần (một chuỗi vài chục MB qua cầu nối
   làm ứng dụng đứng, loadDataWithBaseURL lại bỏ trắng trang khi nội dung quá lớn). */
import { bytesToB64, inlineBlobs } from './blobs';
import type { PageSizes } from './print-opts';
import { notify } from './ui';

export interface AndroidPrinter {
  /** vỏ cũ: một chuỗi duy nhất */
  print: (html: string, title: string) => void;
  printBegin?: () => void;
  printChunk?: (part: string) => void;
  /** wMm, hMm: khổ giấy chọn sẵn trong hộp in */
  printEnd?: (title: string, wMm: number, hMm: number) => void;
  sharePdf?: (title: string, wMm: number, hMm: number) => void;
}

/** Chia sẻ bản PDF: vỏ dựng PDF từ tài liệu in rồi mở bảng chọn ứng dụng thay cho hộp in */
export const pdfTo = { share: false };

const CHUNK = 512 * 1024;
const tick = () => new Promise<void>((r) => setTimeout(r, 0));
const cache = new Map<string, Promise<string | null>>();
/** tệp phông của ứng dụng → data URL (nhớ lại cho lần in sau); null: không tải được */
const fontData = (url: string) => {
  let p = cache.get(url);
  if (!p) {
    p = fetch(url).then(async (r) => (r.ok ? `data:font/woff2;base64,${bytesToB64(new Uint8Array(await r.arrayBuffer()))}` : null)).catch(() => null);
    cache.set(url, p);
    void p.then((d) => { if (!d) cache.delete(url); });
  }
  return p;
};

/** Thay tệp phông trong các luật @font-face mà tài liệu in dùng tới bằng nội dung phông */
export async function embedFonts(html: string): Promise<string> {
  const rest = html.replace(/@font-face\s*\{[^}]*\}/g, '').toLowerCase();
  const todo: [rule: string, urls: [raw: string, abs: string][]][] = [];
  for (const sh of Array.from(document.styleSheets)) {
    let rules: CSSRuleList; try { rules = sh.cssRules; } catch { continue; }
    for (const r of Array.from(rules)) {
      if (!(r instanceof CSSFontFaceRule)) continue;
      const fam = r.style.getPropertyValue('font-family').replace(/["']/g, '').trim().toLowerCase();
      if (!rest.includes(fam)) continue;
      // địa chỉ trong luật tính theo tệp CSS, không theo trang
      const urls = Array.from(r.cssText.matchAll(/url\("?([^")]+)"?\)/g)).filter((m) => !/^(data|blob):/.test(m[1])).map((m): [string, string] => [m[0], new URL(m[1], sh.href ?? document.baseURI).href]);
      if (urls.length) todo.push([r.cssText, urls]);
    }
  }
  for (const [rule, urls] of todo) {
    let out = rule, full = rule; // full: print.ts đổi đường dẫn phông sang tuyệt đối khi chép kiểu vào bản in
    for (const [raw, abs] of urls) { full = full.replace(raw, () => `url("${abs}")`); const d = await fontData(abs); if (d) out = out.replace(raw, () => `url("${d}")`); }
    if (out !== rule) html = html.replace(html.includes(full) ? full : rule, () => out);
  }
  return html;
}

/** Khổ giấy của đa số trang: khổ chung của tệp là khổ của section cuối, có khi là trang ngang trong khi gần hết tài liệu là trang dọc */
export function mainSize(job: { wMm: number; hMm: number; pages: unknown[]; sizes?: PageSizes }): [number, number] {
  const n = new Map<string, number>(); let best: [number, number] = [job.wMm, job.hMm], top = 0;
  job.pages.forEach((_p, i) => {
    const z = job.sizes?.[i], w = z ? z[0] : job.wMm, h = z ? z[1] : job.hMm, k = `${Math.round(w)}x${Math.round(h)}`, c = (n.get(k) ?? 0) + 1;
    n.set(k, c); if (c > top) { top = c; best = [w, h]; }
  });
  return best;
}

/** Mở hộp in của Android (chọn máy in hoặc “Lưu thành PDF”). Trả về false khi không chuyển được tài liệu sang vỏ. */
export async function androidPrint(b: AndroidPrinter, html: string, job: { title: string; wMm: number; hMm: number; pages: unknown[]; sizes?: PageSizes }): Promise<boolean> {
  const share = pdfTo.share && !!b.sharePdf;
  notify(share ? `Đang dựng PDF ${job.pages.length} trang…` : `Đang chuẩn bị in ${job.pages.length} trang…`);
  await tick();
  (window as unknown as { __poPrintFail?: () => void }).__poPrintFail = () => notify('Chưa mở được hộp in của Android. Bạn thử in ít trang hơn hoặc xuất từng phần.');
  try {
    const doc = await embedFonts(inlineBlobs(html));
    if (!b.printBegin || !b.printChunk || !b.printEnd) { b.print(doc, job.title); return true; }
    b.printBegin();
    for (let i = 0; i < doc.length;) {
      let e = Math.min(doc.length, i + CHUNK);
      // không cắt đôi một ký tự ngoài BMP (biểu tượng cảm xúc)
      if (e < doc.length && (doc.charCodeAt(e - 1) & 0xfc00) === 0xd800) e--;
      b.printChunk(doc.slice(i, e)); i = e;
      await tick();
    }
    if (share) b.sharePdf!(job.title, ...mainSize(job)); else b.printEnd(job.title, ...mainSize(job));
    return true;
  } catch (e) {
    notify(`Chưa in được: ${e instanceof Error ? e.message : String(e)}.`);
    return false;
  }
}
