/* =====================================================================
   Chế độ dán: giữ kiểu gốc (chữ dán nhìn như ở tài liệu nguồn) / theo kiểu đích (bỏ phông, cỡ, màu, giãn cách riêng;
   giữ đậm, nghiêng, gạch chân, danh sách, bảng, hình) / chỉ chữ
   ===================================================================== */
import { BASE_LOOK, allStyles, effective, fontDecl, mergeDef, paraDecl, styleOfEl, type StyleDef, type StyleFont, type StylePara } from './styles';

export type PasteMode = 'keep' | 'dest' | 'text';
export const PASTE_MODES: { id: PasteMode; label: string }[] = [
  { id: 'keep', label: 'Giữ kiểu gốc' }, { id: 'dest', label: 'Theo kiểu của tài liệu này' }, { id: 'text', label: 'Chỉ dán chữ' },
];
/** Phông và đoạn mặc định của tài liệu (phần nằm ngoài kiểu) */
export type DocBase = { font: StyleFont; para: StylePara; accent: string };
export type Look = { font: StyleFont; para: StylePara };
const PARA = 'p, h1, h2, h3, h4, h5, h6, li';
/** hình, biểu đồ, công thức… là một khối riêng: không đụng định dạng bên trong */
const OBJ = '[contenteditable="false"], [data-kobj], svg, math, img';

const lookOf = (id: string, all: StyleDef[], base: DocBase): Look => {
  const e = effective(id, all) ?? effective('Normal', all), font = mergeDef(base.font, e?.font ?? {}), own = all.find((x) => x.id === id);
  if (!own?.builtin || id === 'Normal') return { font, para: mergeDef(base.para, e?.para ?? {}) };
  // đề mục, chú thích dựng sẵn: có cỡ, màu, giãn cách riêng, không theo Normal
  const look = mergeDef(base.font, mergeDef(BASE_LOOK[id] ?? {}, own.font));
  if (!own.font.color) look.color = /^(Heading1|Title)$/.test(id) ? base.accent : '#000000';
  return { font: look, para: { ...own.para } };
};
/** Dáng của mọi kiểu đang dùng trong phần chép – kèm theo bản chép để dán sang tài liệu khác vẫn giữ được */
export function looksOf(html: string, all: StyleDef[], base: DocBase): Record<string, Look> {
  const t = document.createElement('template'), o: Record<string, Look> = {}; t.innerHTML = html;
  t.content.querySelectorAll<HTMLElement>(PARA).forEach((e) => { const id = styleOfEl(e); o[id] ??= lookOf(id, all, base); });
  return o;
}
const FONT_KEYS = /^(font|color|text-(decoration|transform|shadow)|letter-spacing)/;
/** Giữ kiểu gốc khi dán sang tài liệu khác: kiểu cùng tên mà khác dáng thì ghi phần khác thẳng vào đoạn.
    join: đoạn đầu nối vào đoạn đang có chữ → định dạng chữ phải nằm ở chính phần chữ dán */
export function keepLooks(html: string, src: Record<string, Look>, user: StyleDef[], base: DocBase, join = false): string {
  const t = document.createElement('template'), all = allStyles(user); t.innerHTML = html;
  t.content.querySelectorAll<HTMLElement>(PARA).forEach((e) => {
    const id = styleOfEl(e), s = src[id]; if (!s || e.closest(OBJ)) return;
    const d = lookOf(id, all, base), was = new Set([...fontDecl(d.font), ...paraDecl(d.para)]), li = e.tagName === 'LI', cell = !!e.closest('td, th');
    for (const x of [...fontDecl(s.font), ...paraDecl(s.para)]) {
      const i = x.indexOf(':'), k = x.slice(0, i);
      // mục danh sách: thụt lề theo danh sách; ô bảng: giãn cách theo ô
      if (was.has(x) || e.style.getPropertyValue(k) || ((li || cell) && !FONT_KEYS.test(k) && k !== 'line-height') || /^(border|padding|background)/.test(k)) continue;
      e.style.setProperty(k, x.slice(i + 1));
    }
  });
  const b = join ? t.content.firstElementChild as HTMLElement | null : null;
  if (b?.matches(PARA) && b.tagName !== 'LI') {
    const sp = document.createElement('span'), s = src[styleOfEl(b)], css = [...(s ? fontDecl(s.font) : []), ...Array.from(b.style).filter((k) => FONT_KEYS.test(k)).map((k) => `${k}:${b.style.getPropertyValue(k)}`)];
    if (css.length) { sp.setAttribute('style', css.join(';')); while (b.firstChild) sp.appendChild(b.firstChild); b.appendChild(sp); }
  }
  return t.innerHTML;
}
const DROP = /^(font($|-family|-size|-stretch|-variant|-kerning)|color$|background|line-height|letter-spacing|text-(align|indent|transform|shadow)|margin|padding|border|white-space|orphans|widows|word-spacing|text-decoration-(color|style|thickness))/;
/** Theo kiểu đích: bỏ định dạng riêng, giữ nhấn mạnh (đậm, nghiêng, gạch), danh sách, bảng, hình */
export function destHtml(html: string, has: (style: string) => boolean): string {
  const t = document.createElement('template'); t.innerHTML = html;
  for (const e of Array.from(t.content.querySelectorAll<HTMLElement>('*'))) {
    if (e.closest(OBJ)) continue;
    if (e.tagName === 'FONT') { e.replaceWith(...Array.from(e.childNodes)); continue; }
    const box = /^(TABLE|TBODY|THEAD|TR|TD|TH|COL|COLGROUP)$/.test(e.tagName);
    for (const k of Array.from(e.style)) if (DROP.test(k) && !(box && /^(border|background|padding|margin)/.test(k))) e.style.removeProperty(k);
    if (!e.getAttribute('style')) e.removeAttribute('style');
    if (e.dataset.ps && !has(e.dataset.ps)) e.removeAttribute('data-ps');
    for (const a of ['data-cs', 'data-tabs', 'data-lt', 'data-lh', 'align', 'bgcolor', 'color', 'face']) if (!(box && a === 'bgcolor')) e.removeAttribute(a);
    if (e.tagName === 'SPAN' && !e.attributes.length) e.replaceWith(...Array.from(e.childNodes));
  }
  return t.innerHTML;
}
/** Chỉ chữ: nhiều dòng thì mỗi dòng một đoạn cùng dáng với đoạn đang đứng */
export function textLines(html: string, at: HTMLElement | null): string {
  if (!at || at.tagName !== 'P' || !/^<p>/.test(html)) return html;
  const a = (['style', 'data-ps'] as const).map((k) => { const v = at.getAttribute(k); return v && !at.dataset.push ? ` ${k}="${v.replace(/&/g, '&amp;').replace(/"/g, '&quot;')}"` : ''; }).join('');
  return a ? html.replace(/<p>/g, `<p${a}>`) : html;
}
