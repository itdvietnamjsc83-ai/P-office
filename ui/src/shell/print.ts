/* =====================================================================
   In và xuất PDF dùng chung: dựng một tài liệu HTML gồm các trang có kích
   thước giấy thật (mm), kèm toàn bộ CSS của ứng dụng, nạp vào iframe ẩn và
   gọi bộ máy in của trình duyệt/WebView. Bản web: xuất PDF = chọn “Lưu thành
   PDF” trong hộp thoại in. Bản cài đặt: Xuất PDF hỏi nơi lưu rồi vỏ ứng dụng
   dựng PDF thẳng ra tệp; in với máy in đã chọn ở bảng In gửi thẳng tới máy in
   đó (không hộp thoại); lỗi → cửa sổ in ở lại với hộp thoại in của hệ thống.
   Tài liệu in cuối cùng được giữ ở window.__poPrint để kiểm thử tự động
   dựng PDF và đối chiếu số trang/nội dung.
   ===================================================================== */
import { unscope } from './scope-css';
import { androidPrint } from './android-print';
import { inlineBlobs } from './blobs';
import { askChoice, notify } from './ui';
import { androidBridge, baseName, isDesktop, nativePrint, NATIVE_CANCELLED, pickPdfPath, printInWindow } from './desktop';
import { arrange, manualPasses, sideHtml, sideSizes, type PageMeta, type PageSizes, type PrintOpts, type Side } from './print-opts';

export const PX_PER_MM = 96 / 25.4;
export type PrintMode = 'print' | 'pdf';
export interface PrintJob {
  title: string;
  /** khổ trang (mm) */
  wMm: number; hMm: number;
  /** HTML bên trong mỗi trang, theo thứ tự in */
  pages: string[];
  /** CSS bổ sung riêng cho tài liệu in */
  css?: string;
  /** số trang in, section… của từng trang (phạm vi in, căn mặt trước khi in hai mặt) */
  meta?: PageMeta[];
  /** khổ riêng (mm) của từng trang khi tài liệu có trang khác khổ (trang ngang xen trang dọc) – mỗi trang in đúng khổ của nó */
  sizes?: PageSizes;
}
declare global { interface Window { __poPrint?: { html: string; mode: PrintMode; pages: number; title: string; wMm: number; hMm: number; mono?: boolean } } }

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const fmt = (n: number) => String(Math.round(n * 100) / 100);

/** phông kèm theo (Wingdings…): đường dẫn tương đối với tệp .css phải thành tuyệt đối, vì bản in là tài liệu khác */
const absUrls = (css: string, base: string | null) => css.replace(/url\((["']?)(?!data:|["']?data:)([^"')]+)\1\)/g, (_, _q, u: string) => `url("${new URL(u, base ?? document.baseURI).href}")`);

/** CSS đang dùng của ứng dụng (style nội tuyến + liên kết) để tài liệu in giống màn hình */
function appStyles(): string {
  const out: string[] = [];
  for (const sh of Array.from(document.styleSheets)) {
    if (sh.media.mediaText === 'not all' || (sh.ownerNode as Element | null)?.closest?.('.doc-host.vis')) continue; // kiểu của tài liệu ở thẻ khác, đang tắt
    try {
      // chép nguyên các quy tắc (không phụ thuộc CORS/đường dẫn của <link>)
      out.push('<style>' + Array.from(sh.cssRules).map((r) => (r instanceof CSSFontFaceRule ? absUrls(r.cssText, sh.href) : unscope(r.cssText))).join('\n') + '</style>');
    } catch {
      const el = sh.ownerNode as Element | null;
      if (el) out.push(el.outerHTML.replace(/\s+crossorigin(="[^"]*")?/g, ''));
    }
  }
  return out.join('\n');
}

/** màu chữ gần trắng (chữ trắng trên nền sẫm): in đen trắng vẫn giữ trắng, không ép thành đen */
const isLightColor = (c: string) => lumOf(c) > 0.92;
/** độ sáng 0–1 của mã màu; -1 = không có màu/không đọc được */
function lumOf(c: string): number {
  const s = c.trim().toLowerCase();
  if (s === 'white') return 1; if (s === 'black') return 0;
  if (/^rgba\(.*[,/]\s*0(\.0+)?\s*\)$/.test(s)) return -1;
  let r = -1, g = -1, b = -1;
  const h = s.match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/);
  if (h) { const x = h[1].length === 3 ? h[1].split('').map((d) => d + d).join('') : h[1]; r = parseInt(x.slice(0, 2), 16); g = parseInt(x.slice(2, 4), 16); b = parseInt(x.slice(4, 6), 16); }
  const m = s.match(/^rgba?\(\s*([\d.]+)[\s,]+([\d.]+)[\s,]+([\d.]+)/);
  if (m) { r = +m[1]; g = +m[2]; b = +m[3]; }
  if (r < 0) return -1;
  return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255;
}
/** đổi mọi mã màu #hex / rgb() trong một giá trị CSS sang xám cùng độ sáng */
export function greyColors(v: string): string {
  const g = (r: number, gg: number, b: number) => Math.round(0.2126 * r + 0.7152 * gg + 0.0722 * b);
  return v
    .replace(/#([0-9a-f]{6}|[0-9a-f]{3})\b/gi, (_, h: string) => { const x = h.length === 3 ? h.split('').map((d) => d + d).join('') : h; const k = g(parseInt(x.slice(0, 2), 16), parseInt(x.slice(2, 4), 16), parseInt(x.slice(4, 6), 16)).toString(16).padStart(2, '0'); return '#' + k + k + k; })
    .replace(/(rgba?\()\s*([\d.]+)[\s,]+([\d.]+)[\s,]+([\d.]+)/gi, (_, f: string, r: string, gg: string, b: string) => { const k = g(+r, +gg, +b); return `${f}${k}, ${k}, ${k}`; });
}
const isDark = (c: string) => { const l = lumOf(c); return l >= 0 && l < 0.45; };
/** Trang chiếu nền tối chữ trắng → nền trắng chữ đen để đọc được và đỡ tốn mực (chỉ sửa bản dựng để in) */
function invertDark(sl: HTMLElement): boolean {
  const bg = sl.style.backgroundColor || (/#[0-9a-f]{3,6}|rgba?\([^)]*\)/i.exec(sl.style.background)?.[0] ?? '');
  const texts = Array.from(sl.querySelectorAll<HTMLElement>('.sl-ph')).map((e) => (e.querySelector<HTMLElement>('[style*="color"]')?.style.color || e.style.color));
  // nền ảnh: không biết độ sáng, xét theo màu chữ của bài
  const pic = /url\(/.test(sl.style.background + sl.style.backgroundImage);
  // khối trang trí tối phủ gần kín trang (mẫu có nền là hình chữ nhật) cũng là nền
  const px = (v: string) => parseFloat(v) || 0, area = px(sl.style.width) * px(sl.style.height) || 1;
  const cover = Array.from(sl.querySelectorAll<HTMLElement>('.sl-deco')).filter((e) => px(e.style.width) * px(e.style.height) > area * 0.6 && Array.from(e.querySelectorAll('[fill]')).some((x) => isDark(x.getAttribute('fill')!)));
  if (!cover.length && !(pic ? texts.length > 0 && texts.every((c) => c && isLightColor(c)) : isDark(bg))) return false;
  sl.style.background = '#fff'; if (isLightColor(sl.style.color)) sl.style.color = '#000';
  cover.forEach((e) => e.remove());
  const go = (el: Element, dark: boolean) => {
    const st = (el as HTMLElement).style;
    if (el.classList.contains('sl-shape')) dark = Array.from(el.querySelectorAll('svg [fill]')).slice(0, 2).some((x) => isDark(x.getAttribute('fill')!));
    else if (st && (st.backgroundColor || st.background)) { const b = st.backgroundColor || st.background; if (lumOf(b) >= 0) dark = isDark(b); }
    if (!dark) {
      if (st?.color && isLightColor(st.color)) st.color = '#000';
      for (const k of ['stroke', el.localName === 'text' || el.localName === 'tspan' ? 'fill' : 'color']) { const v = el.getAttribute(k); if (v && isLightColor(v)) el.setAttribute(k, '#000'); }
      if (st?.stroke && isLightColor(st.stroke)) st.stroke = '#000';
    }
    for (const c of Array.from(el.children)) go(c, dark);
  };
  for (const c of Array.from(sl.children)) go(c, false);
  return true;
}
/** In đen trắng như Word với máy in đặt in mực đen: chữ mọi màu in đen đậm (không mờ theo màu nhạt trên trang), trừ chữ trắng
    (thường nằm trên nền sẫm) – đánh dấu mono-keep; ảnh/hình chuyển thang xám (CSS .po-mono trong styles.css). */
export function monoPages(pages: string[]): string[] {
  if (typeof document === 'undefined') return pages;
  const t = document.createElement('template');
  return pages.map((h) => {
    if (!/color|border|background|stroke|#[0-9a-f]{3}/i.test(h)) return h;
    t.innerHTML = h;
    let hit = false;
    // viền, nền, màu nhấn ghi trên phần tử → thang xám cùng độ sáng (chữ đã ép đen ở CSS)
    t.content.querySelectorAll<HTMLElement>('[style]').forEach((el) => {
      const s0 = el.getAttribute('style')!, s1 = s0.replace(/(^|;)(\s*(?:border|outline|background|box-shadow|column-rule|--)[\w-]*\s*:)([^;]*)/gi, (_, a: string, p: string, v: string) => a + p + (/url\(/i.test(v) ? v : greyColors(v)));
      if (s1 !== s0) { el.setAttribute('style', s1); hit = true; }
    });
    t.content.querySelectorAll('[bgcolor]').forEach((el) => { el.setAttribute('bgcolor', greyColors(el.getAttribute('bgcolor')!)); hit = true; });
    // hình vẽ, biểu đồ (SVG): đổi thẳng màu sang thang xám và giữ là nét véc-tơ – bộ lọc CSS làm trình in dựng hình thành ảnh nên nét bị mờ, nhòe.
    // Nét vẽ (đường thẳng, mũi tên, viền hình) không sáng thì in đen hẳn: nét mảnh màu xám bị máy in đen trắng rải chấm, trông đứt và mờ
    t.content.querySelectorAll('svg').forEach((sv) => {
      if (sv.parentElement?.closest('svg') || sv.querySelector('image, filter, foreignObject') || sv.getAttribute('filter')) return;
      const line = !!sv.closest('.shape, .sl-shape');
      for (const el of [sv, ...Array.from(sv.querySelectorAll('*'))]) {
        for (const k of ['fill', 'stroke', 'stop-color', 'color'] as const) { const v = el.getAttribute(k); if (v && !/^(none|transparent|currentColor|inherit|url)/i.test(v)) el.setAttribute(k, k === 'stroke' && line && !isLightColor(v) ? '#000000' : greyColors(v)); }
        const st = el.getAttribute('style'); if (st && /(fill|stroke|stop-color|color)\s*:/i.test(st)) el.setAttribute('style', st.replace(/(^|;)(\s*(fill|stroke|stop-color|color)\s*:)([^;]*)/gi, (m, a: string, p: string, k: string, v: string) => (/none|transparent|currentColor|url\(/i.test(v) ? m : a + p + (k.toLowerCase() === 'stroke' && line && !isLightColor(v.trim()) ? '#000000' : greyColors(v)))));
      }
      sv.classList.add('mono-vec'); hit = true;
    });
    // trang chiếu nền tối: in đen trắng thì nền thành trắng, chữ và nét sáng thành đen (chữ nằm trong hình hoặc ô tô tối vẫn giữ trắng)
    t.content.querySelectorAll<HTMLElement>('.slide').forEach((sl) => { if (invertDark(sl)) hit = true; });
    // màu chữ thật của từng phần tử = màu ghi riêng hoặc kế thừa từ cha (trong phạm vi trang)
    const walk = (el: Element, light: boolean) => {
      const own = (el as HTMLElement).style?.color || el.getAttribute('color') || '';
      const l = own ? isLightColor(own) : light;
      if (l) { el.classList.add('mono-keep'); hit = true; }
      for (const c of Array.from(el.children)) walk(c, l);
    };
    for (const c of Array.from(t.content.children)) walk(c, false);
    return hit ? t.innerHTML : h;
  });
}

/** Dựng HTML hoàn chỉnh của tài liệu in */
export function printDocument(job: PrintJob, mono = false): string {
  const w = fmt(job.wMm), h = fmt(job.hMm);
  const base = typeof location !== 'undefined' ? `<base href="${esc(location.href.split('#')[0])}">` : '';
  const css = `
@page { size: ${w}mm ${h}mm; margin: 0; }
html, body { margin: 0; padding: 0; background: #fff; }
body { width: ${w}mm; }
.po-page { width: ${w}mm; height: ${h}mm; overflow: hidden; position: relative; background: #fff; box-sizing: border-box; page-break-after: always; break-after: page; page-break-inside: avoid; }
.po-page:last-child { page-break-after: auto; break-after: auto; }
/* bản sao cả thân tài liệu dịch lên theo trang: WebKit vẫn chia trang phần tràn (khoảng đẩy sang trang bị cắt, chữ lệch lên) → inline-block là khối nguyên, không bị chia */
.po-shift { display: inline-block; width: 100%; vertical-align: top; }
/* WebKit (macOS, Linux) làm tròn mm → px khi in: trang cao đúng bằng khổ giấy bị tràn vài phần mười điểm ảnh sinh ra trang trắng → bớt 1 mm ở mép dưới (vùng lề, không có nội dung) */
@media print { .po-page { height: calc(${h}mm - 1mm); } }
@media screen { body { background: #e5e7eb; width: auto; padding: 16px 0; } .po-page { margin: 0 auto 16px; box-shadow: 0 1px 6px rgba(0,0,0,.25); } }
${job.css ?? ''}`;
  if (mono) job = { ...job, pages: monoPages(job.pages) };
  // trang khác khổ: trang có tên (@page sz-…) – trình in đổi khổ/hướng giấy theo từng trang như Word
  const szCls = (i: number) => { const z = job.sizes?.[i]; return z && (Math.abs(z[0] - job.wMm) > 0.1 || Math.abs(z[1] - job.hMm) > 0.1) ? `sz-${Math.round(z[0] * 10)}x${Math.round(z[1] * 10)}` : ''; };
  const named = new Map<string, [number, number]>();
  job.pages.forEach((_p, i) => { const c = szCls(i); if (c) named.set(c, job.sizes![i]!); });
  // có trang khác khổ: thân tài liệu không ghim bề rộng, nếu không trang ngang đứng đầu làm trình in tưởng trang dọc bị tràn và thu nhỏ CẢ bản in còn 70 %
  const szCss = (named.size ? '@media print { body { width: auto; } }\n' : '') + Array.from(named).map(([c, [zw, zh]]) => `@page ${c} { size: ${fmt(zw)}mm ${fmt(zh)}mm; margin: 0; }\n.po-page.${c} { page: ${c}; width: ${fmt(zw)}mm; height: ${fmt(zh)}mm; }\n@media print { .po-page.${c} { height: calc(${fmt(zh)}mm - 1mm); } }`).join('\n');
  return `<!DOCTYPE html>\n<html lang="vi" data-theme="light" class="po-print${mono ? ' po-mono' : ''}"><head><meta charset="utf-8"><title>${esc(job.title)}</title>${base}\n${appStyles()}\n<style>${css}\n${szCss}</style></head><body>${job.pages.map((p, i) => `<div class="po-page${szCls(i) ? ' ' + szCls(i) : ''}">${p}</div>`).join('\n')}</body></html>`;
}

const settle = async (doc: Document) => {
  try { await (doc as Document & { fonts?: { ready: Promise<unknown> } }).fonts?.ready; } catch { /* bỏ qua */ }
  const imgs = Array.from(doc.images).filter((i) => !i.complete);
  await Promise.all(imgs.map((i) => new Promise<void>((r) => { i.onload = i.onerror = () => r(); })));
  await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
};

let current: HTMLIFrameElement | null = null;
/** Dựng tài liệu in theo tùy chọn (phạm vi, hai mặt, nhiều trang/tờ, số bản) */
export function arrangeJob(job: PrintJob, o: PrintOpts) {
  const a = arrange(job.meta ?? Array.from({ length: job.pages.length }, (_p, i) => ({ n: i + 1 })), job.wMm, job.hMm, o);
  const mk = (sides: Side[]): PrintJob => ({ ...job, wMm: a.wMm, hMm: a.hMm, pages: sides.map((sd) => sideHtml(sd, job.pages, a, job.wMm, job.hMm, job.sizes)), sizes: sideSizes(sides, a, job.sizes) });
  return { a, mk };
}
/** Dựng trước nội dung các trang sẽ in, nhường luồng sau mỗi nhịp để cửa sổ không đứng khi tài liệu dài */
async function prepare(job: PrintJob, list: number[]) {
  let t = performance.now(), told = 0;
  for (let i = 0; i < list.length; i++) {
    void job.pages[list[i]];
    if (performance.now() - t < 40) continue;
    if (performance.now() - told > 1500) { told = performance.now(); notify(`Đang chuẩn bị trang ${i + 1}/${list.length}…`); }
    await new Promise((r) => setTimeout(r, 0)); t = performance.now();
  }
}
/** In / xuất PDF theo tùy chọn của bảng In. In hai mặt thủ công: hai lượt (mặt trước, rồi mặt sau sau khi lật giấy). */
export async function runPrint(job: PrintJob, mode: PrintMode, o?: PrintOpts): Promise<number> {
  if (!o) { await prepare(job, Array.from({ length: job.pages.length }, (_x, i) => i)); return printNow(job, mode); }
  // PDF là một tệp: số bản in chỉ áp dụng khi in ra giấy
  if (mode === 'pdf') o = { ...o, copies: 1 };
  const { a, mk } = arrangeJob(job, o);
  if (a.error) { notify(a.error); return 0; }
  if (!a.count) { notify('Không có trang nào trong phạm vi đã chọn.'); return 0; }
  await prepare(job, Array.from(new Set(a.sides.flatMap((s) => s.pages))).filter((i) => i >= 0));
  const note = a.aligned ? ` Đã tự chèn ${a.aligned} trang trắng để trang số 1 in ở mặt trước.` : '';
  const direct = isDesktop() && !!o.printer;
  if (o.duplex === 'manual' && mode === 'print') {
    const [fronts, backs] = manualPasses(a, o);
    notify(`In hai mặt thủ công – lượt 1/2: in ${fronts.length} mặt trước.${note}`);
    if (!(await printNow(mk(fronts), 'print', { printer: o.printer, mono: o.mono }))) return 0;
    if (!backs.some((b) => b.pages.some((i) => i >= 0))) return fronts.length;
    const go = await askChoice(
      `Lượt 1 đã gửi tới máy in (${fronts.length} tờ). Chờ in xong, lấy cả xấp giấy, lật mặt (giữ nguyên thứ tự, lật theo cạnh ${o.perSheet === 2 || o.perSheet === 6 ? 'ngắn' : 'dài'}) rồi đặt lại vào khay. Bấm "In mặt sau" để in ${backs.length} mặt còn lại.`,
      [{ id: 'ok', label: 'In mặt sau', primary: true }, { id: 'cancel', label: 'Hủy' }], 'In hai mặt thủ công');
    if (go !== 'ok') return fronts.length;
    await printNow(mk(backs), 'print', { printer: o.printer, mono: o.mono });
    return fronts.length + backs.length;
  }
  const duplex = o.duplex === 'long' || o.duplex === 'short' ? o.duplex : 'one';
  if (duplex !== 'one' && mode === 'print' && !direct) notify(`Trong hộp thoại in, bật “In hai mặt” – lật theo cạnh ${duplex === 'long' ? 'dài' : 'ngắn'}.${note}`);
  else if (duplex !== 'one' && mode === 'print' && note) notify(note.trim());
  else if (o.duplex !== 'one' && mode === 'pdf' && a.aligned) notify(`PDF đã gồm trang trắng tự chèn để in hai mặt.${note}`);
  return printNow(mk(a.sides), mode, { printer: o.printer, duplex, mono: o.mono });
}
/** Nơi gửi: máy in đã chọn ở bảng In (bản cài đặt), chế độ hai mặt và in đen trắng */
interface Dest { printer?: string; duplex?: 'one' | 'long' | 'short'; mono?: boolean }

/** Bản cài đặt: Xuất PDF (hỏi nơi lưu) hoặc in thẳng tới máy in đã chọn, không mở hộp thoại in. */
async function printNative(job: PrintJob, html: string, mode: PrintMode, d: Dest): Promise<number> {
  let path: string | undefined;
  if (mode === 'pdf') {
    const p = await pickPdfPath(job.title);
    if (!p) return 0;
    path = p;
  }
  notify(mode === 'pdf' ? `Đang xuất PDF (${job.pages.length} trang)…` : `Đang gửi ${job.pages.length} trang tới máy in ${d.printer}…`);
  try {
    const r = await nativePrint(html, { mode, path, printer: mode === 'print' ? d.printer : undefined, duplex: d.duplex ?? 'one', wMm: job.wMm, hMm: job.hMm, title: job.title, mono: !!d.mono });
    notify(mode === 'pdf' ? `Đã lưu PDF: ${baseName(r)}` : `${r} (${job.pages.length} trang).`);
    return job.pages.length;
  } catch (e) {
    const m = e instanceof Error ? e.message : String(e);
    if (m.includes(NATIVE_CANCELLED)) { notify(mode === 'pdf' ? 'Đã hủy xuất PDF.' : 'Đã hủy lệnh in.'); return 0; }
    notify(`${mode === 'pdf' ? 'Chưa xuất được PDF' : 'Chưa in trực tiếp được'}: ${m}. Cửa sổ in vẫn mở – bấm “In…” để dùng hộp thoại in của hệ điều hành.`);
    return 0;
  }
}

/** In / xuất PDF một tài liệu đã sắp trang. Trả về số trang (0: hủy hoặc lỗi). */
async function printNow(job: PrintJob, mode: PrintMode, d: Dest = {}): Promise<number> {
  // cửa sổ in của vỏ (và bộ kiểm thử) là trang khác, không đọc được ảnh đang giữ dạng blob:
  const html0 = printDocument(job, !!d.mono), html = isDesktop() || navigator.webdriver ? inlineBlobs(html0) : html0;
  window.__poPrint = { html, mode, pages: job.pages.length, title: job.title, wMm: job.wMm, hMm: job.hMm, mono: !!d.mono };
  if (!job.pages.length) { notify('Không có trang nào để in.'); return 0; }
  if (isDesktop()) {
    // Xuất PDF / máy in đã chọn: vỏ ứng dụng dựng thẳng, không hộp thoại
    if (mode === 'pdf' || d.printer) return printNative(job, html, mode, d);
    // Máy in hệ thống: WebView của macOS không in được từ khung ẩn → in trong cửa sổ in riêng của vỏ ứng dụng
    await printInWindow(html, job.title, true);
    return job.pages.length;
  }
  // Android: hộp in của hệ điều hành (chọn máy in hoặc “Lưu thành PDF”) – WebView Android không có window.print()
  const and = androidBridge();
  if (and) return (await androidPrint(and, html, job)) ? job.pages.length : 0;
  if (current) { current.remove(); current = null; }
  const f = document.createElement('iframe');
  f.setAttribute('aria-hidden', 'true'); f.title = 'In: ' + job.title;
  f.style.cssText = `position:fixed;left:-20000px;top:0;width:${fmt(job.wMm)}mm;height:${fmt(job.hMm)}mm;border:0;opacity:0;pointer-events:none`;
  document.body.appendChild(f); current = f;
  await new Promise<void>((res) => { f.onload = () => res(); f.srcdoc = html; });
  const win = f.contentWindow!;
  await settle(win.document);
  const cleanup = () => { setTimeout(() => { if (current === f) { f.remove(); current = null; } }, 500); };
  win.addEventListener('afterprint', cleanup, { once: true });
  setTimeout(cleanup, 120000);
  if (mode === 'pdf') notify('Trong hộp thoại in, chọn máy in “Lưu thành PDF” (Save as PDF) rồi bấm Lưu.');
  // Trong kiểm thử tự động (webdriver) không mở hộp thoại in – bộ kiểm thử tự dựng PDF từ window.__poPrint
  if (!navigator.webdriver) { try { win.focus(); win.print(); } catch { window.print(); } }
  return job.pages.length;
}

/** Mở tài liệu in ở cửa sổ mới để xem toàn trang (hữu ích khi không in ngay) */
export function openPrintWindow(job: PrintJob) {
  const html = printDocument(job);
  if (isDesktop()) { void printInWindow(html, job.title, false); return; }
  const w = window.open('', '_blank');
  if (!w) { notify('Trình duyệt chặn cửa sổ bật lên.'); return; }
  w.document.open(); w.document.write(html); w.document.close();
}

/** Thay mã đầu trang/chân trang kiểu Excel/Word: &[Page] &[Pages] &[Tab] &[Date] &[Time] &[File] và &P &N &A &D &T &F */
export function expandHfCodes(s: string, v: { page: number; pages: number; tab?: string; file?: string }): string {
  const d = new Date();
  const date = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
  const time = `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  return s.replace(/&&/g, '\u0001')
    .replace(/&\[Page\]/gi, String(v.page)).replace(/&\[Pages\]/gi, String(v.pages)).replace(/&\[Tab\]/gi, v.tab ?? '')
    .replace(/&\[Date\]/gi, date).replace(/&\[Time\]/gi, time).replace(/&\[File\]/gi, v.file ?? '').replace(/&\[Path\]/gi, v.file ?? '').replace(/&\[(Ảnh|Picture)\]/gi, '')
    .replace(/&P/g, String(v.page)).replace(/&N/g, String(v.pages)).replace(/&A/g, v.tab ?? '').replace(/&D/g, date).replace(/&T/g, time).replace(/&F/g, v.file ?? '').replace(/&Z/g, '')
    .replace(/&"[^"]*"/g, '').replace(/&K(?:[0-9A-Fa-f]{6}|\d\d[+-]\d{3})/g, '').replace(/&\d+/g, '').replace(/&[BIUSEXYOHG]/g, '').replace(/\u0001/g, '&');
}
/** Đầu/chân trang → HTML giữ định dạng như Excel: &"Phông,Bold Italic" &12 (cỡ) &KFF0000 (màu) &B &I &U &E &S &X &Y
   và các trường &[Page] &[Pages] &[Tab] &[Date] &[Time] &[File] (&P &N &A &D &T &F &Z); &&  → &. scale: co cỡ chữ theo tỉ lệ in. */
export function hfHtml(s: string, v: { page: number; pages: number; tab?: string; file?: string; scale?: number; /** HTML thay cho mã &[Ảnh]; trên trang thì ảnh vẽ ở lớp riêng */ pic?: string }): string {
  const d = new Date();
  const date = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
  const time = `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  const field: Record<string, string> = { page: String(v.page), pages: String(v.pages), tab: v.tab ?? '', date, time, file: v.file ?? '', path: v.file ?? '', P: String(v.page), N: String(v.pages), A: v.tab ?? '', D: date, T: time, F: v.file ?? '', Z: '' };
  const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const k = { b: false, i: false, u: false, e: false, s: false, x: false, y: false, font: '', size: 0, color: '' };
  let out = '', buf = '';
  const flush = () => {
    if (!buf) return;
    const deco = [k.u || k.e ? 'underline' : '', k.s ? 'line-through' : ''].filter(Boolean).join(' ');
    const css = [k.b ? 'font-weight:bold' : '', k.i ? 'font-style:italic' : '', deco ? `text-decoration:${deco}` : '', k.e ? 'text-decoration-style:double' : '',
      k.font ? `font-family:'${k.font.replace(/'/g, '')}'` : '', k.size ? `font-size:${(k.size * (v.scale ?? 1)).toFixed(1)}pt` : '', k.color ? `color:${k.color}` : '',
      k.x ? 'vertical-align:super;font-size:smaller' : '', k.y ? 'vertical-align:sub;font-size:smaller' : ''].filter(Boolean).join(';');
    out += css ? `<span style="${css}">${esc(buf)}</span>` : esc(buf);
    buf = '';
  };
  const re = /&&|&\[([^\]]+)\]|&"([^"]*)"|&(\d+)|&K([0-9A-Fa-f]{6}|\d\d[+-]\d{3})|&([A-Za-z])|[^&]+|&/g;
  for (let m: RegExpExecArray | null; (m = re.exec(s)); ) {
    const t = m[0];
    if (t === '&&') buf += '&';
    else if (m[1] !== undefined && /^(ảnh|picture)$/i.test(m[1])) { flush(); out += v.pic ?? '<span class="hf-g"></span>'; }
    else if (m[1] !== undefined) buf += field[m[1].toLowerCase()] ?? t;
    else if (m[2] !== undefined) {
      flush();
      const [name, style = ''] = m[2].split(',');
      if (name && name !== '-') k.font = name;
      if (/regular|normal/i.test(style)) { k.b = false; k.i = false; }
      if (/bold/i.test(style)) k.b = true;
      if (/italic|oblique/i.test(style)) k.i = true;
    } else if (m[3] !== undefined) { flush(); k.size = +m[3]; }
    else if (m[4] !== undefined) { flush(); k.color = /^[0-9A-Fa-f]{6}$/.test(m[4]) ? `#${m[4]}` : ''; }
    else if (m[5] !== undefined) {
      const c = m[5];
      if ('PNADTFZ'.includes(c)) buf += field[c];
      else if ('BIUESXY'.includes(c)) { flush(); const key = c.toLowerCase() as 'b' | 'i' | 'u' | 'e' | 's' | 'x' | 'y'; k[key] = !k[key]; if (c === 'X' && k.x) k.y = false; if (c === 'Y' && k.y) k.x = false; }
      else if (c === 'G') { flush(); out += v.pic ?? '<span class="hf-g"></span>'; }
      else if ('OH'.includes(c)) { /* viền chữ, bóng: bỏ qua */ }
      else buf += t;
    } else buf += t;
  }
  flush();
  return out;
}
/** Tách chuỗi đầu/chân trang theo &L &C &R; không có mã → đặt giữa */
export function splitHf(s: string): [string, string, string] {
  if (!/&[LCR]/.test(s)) return ['', s, ''];
  const out: [string, string, string] = ['', '', ''];
  const parts = s.split(/(&[LCR])/);
  let k = 1;
  for (const p of parts) { if (p === '&L') k = 0; else if (p === '&C') k = 1; else if (p === '&R') k = 2; else out[k] += p; }
  return out;
}
