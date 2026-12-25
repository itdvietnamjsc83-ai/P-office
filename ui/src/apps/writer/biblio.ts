/* L8 (P2): Trích dẫn và Tài liệu tham khảo như Word (Tham chiếu › Trích dẫn và Thư mục).
   Nguồn (b:Source trong customXml như Word), kiểu trích dẫn APA/Chicago/Harvard/IEEE/ISO 690/MLA,
   chữ trích dẫn trong bài (trường CITATION) và danh mục tài liệu (trường BIBLIOGRAPHY). */

export type BibType = 'Book' | 'JournalArticle' | 'Report' | 'ConferenceProceedings' | 'InternetSite' | 'Misc';
export interface BibPerson { last: string; first: string }
export interface BibSource {
  tag: string;
  type: BibType;
  guid?: string;
  authors: BibPerson[];
  corporate?: string;
  title: string;
  year?: string;
  city?: string;
  publisher?: string;
  journal?: string;
  volume?: string;
  issue?: string;
  pages?: string;
  conf?: string;
  site?: string;
  url?: string;
  month?: string;
  day?: string;
  yearAcc?: string;
  monthAcc?: string;
  dayAcc?: string;
  edition?: string;
  /** XML gốc các trường P.Office chưa sửa (giữ khi ghi lại) */
  extra?: string;
  /** vai trò khác trong b:Author (Biên tập viên, Dịch giả…) – XML gốc */
  auOther?: string;
  /** kiểu nguồn gốc của Word chưa hỗ trợ (hiển thị như Khác, ghi lại kiểu gốc) */
  origType?: string;
}
export type BibField = Exclude<keyof BibSource, 'tag' | 'type' | 'guid' | 'authors' | 'corporate' | 'extra' | 'auOther' | 'origType'>;

export const BIB_TYPES: { id: BibType; label: string; fields: BibField[] }[] = [
  { id: 'Book', label: 'Sách', fields: ['title', 'year', 'city', 'publisher', 'edition'] },
  { id: 'JournalArticle', label: 'Bài báo tạp chí', fields: ['title', 'journal', 'year', 'volume', 'issue', 'pages'] },
  { id: 'Report', label: 'Báo cáo', fields: ['title', 'year', 'publisher', 'city'] },
  { id: 'ConferenceProceedings', label: 'Kỷ yếu hội thảo', fields: ['title', 'conf', 'year', 'pages', 'city', 'publisher'] },
  { id: 'InternetSite', label: 'Trang web', fields: ['title', 'site', 'year', 'month', 'day', 'yearAcc', 'monthAcc', 'dayAcc', 'url'] },
  { id: 'Misc', label: 'Khác', fields: ['title', 'year', 'city', 'publisher'] },
];
export const FIELD_LABEL: Record<BibField, string> = {
  title: 'Tiêu đề', year: 'Năm', city: 'Thành phố', publisher: 'Nhà xuất bản', journal: 'Tên tạp chí', volume: 'Tập', issue: 'Số',
  pages: 'Trang', conf: 'Tên hội thảo / kỷ yếu', site: 'Tên trang web', url: 'Địa chỉ URL', month: 'Tháng', day: 'Ngày',
  yearAcc: 'Năm truy cập', monthAcc: 'Tháng truy cập', dayAcc: 'Ngày truy cập', edition: 'Lần xuất bản',
};

export type BibStyle = 'APA' | 'Chicago' | 'Harvard' | 'IEEE' | 'ISO690Nmerical' | 'MLA';
export const BIB_STYLES: { id: BibStyle; label: string; xsl: string; ver: string }[] = [
  { id: 'APA', label: 'APA', xsl: '\\APASixthEditionOfficeOnline.xsl', ver: '6' },
  { id: 'Chicago', label: 'Chicago', xsl: '\\CHICAGO.XSL', ver: '16' },
  { id: 'Harvard', label: 'Harvard – Anglia', xsl: '\\HarvardAnglia2008OfficeOnline.xsl', ver: '2008' },
  { id: 'IEEE', label: 'IEEE', xsl: '\\IEEE2006OfficeOnline.xsl', ver: '2006' },
  { id: 'ISO690Nmerical', label: 'ISO 690 – Số thứ tự', xsl: '\\ISO690Nmerical.XSL', ver: '1987' },
  { id: 'MLA', label: 'MLA', xsl: '\\MLASeventhEditionOfficeOnline.xsl', ver: '7' },
];
export const isNumbered = (s: BibStyle) => s === 'IEEE' || s === 'ISO690Nmerical';
export const styleFromXml = (selected: string | null, name: string | null): BibStyle => {
  const n = (name ?? '').toUpperCase(); const sel = (selected ?? '').toUpperCase();
  for (const s of BIB_STYLES) if (n === s.id.toUpperCase() || sel.endsWith(s.xsl.toUpperCase())) return s.id;
  if (/ISO/.test(n + sel)) return 'ISO690Nmerical';
  if (/HARVARD/.test(n + sel)) return 'Harvard';
  if (/MLA/.test(n + sel)) return 'MLA';
  if (/CHICAGO/.test(n + sel)) return 'Chicago';
  if (/IEEE/.test(n + sel)) return 'IEEE';
  return 'APA';
};

/* ---------- tiện ích ---------- */
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const stripVN = (s: string) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D');
/** "Nguyễn, Văn A; Trần, Thị B" ↔ danh sách tác giả (không có dấu phẩy: giữ cả họ tên như một tên – hợp tên Việt) */
export const parseAuthors = (s: string): BibPerson[] => s.split(';').map((x) => x.trim()).filter(Boolean).map((x) => { const i = x.indexOf(','); return i < 0 ? { last: x, first: '' } : { last: x.slice(0, i).trim(), first: x.slice(i + 1).trim() }; });
export const authorsText = (a: BibPerson[]) => a.map((p) => (p.first ? `${p.last}, ${p.first}` : p.last)).join('; ');
/** thẻ nguồn như Word: 3 chữ đầu của họ + 2 số cuối của năm (Ngu20), không trùng */
export function makeTag(s: Partial<BibSource>, used: Set<string>): string {
  const who = s.authors?.[0]?.last || s.corporate || s.title || 'Nguon';
  const base = (stripVN(who).replace(/[^A-Za-z0-9]/g, '').slice(0, 3) || 'Ngu') + (s.year ? s.year.replace(/\D/g, '').slice(-2) : '');
  let t = base, k = 1;
  while (used.has(t)) t = base + ++k;
  return t;
}
export const newGuid = () => '{' + 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (ch) => { const r = (Math.random() * 16) | 0; return (ch === 'x' ? r : (r & 3) | 8).toString(16); }).toUpperCase() + '}';
export const isPlaceholder = (s: BibSource) => !s.authors.length && !s.corporate && !s.title;
const initials = (first: string) => first.split(/[\s-]+/).filter(Boolean).map((w) => w[0].toUpperCase() + '.').join(' ');
/** dòng hiển thị trong danh sách nguồn (như Quản lý nguồn của Word) */
export const sourceLabel = (s: BibSource) => isPlaceholder(s) ? `${s.tag} (chỗ giữ chỗ)` : `${s.corporate || authorsText(s.authors) || '(không tác giả)'}; ${s.title || '(không tiêu đề)'}${s.year ? ` (${s.year})` : ''}`;

/* ---------- tên tác giả theo kiểu ---------- */
function joinList(xs: string[], and: string, serial = true): string {
  if (xs.length <= 1) return xs.join('');
  if (xs.length === 2) return `${xs[0]}${and}${xs[1]}`;
  return xs.slice(0, -1).join(', ') + (serial ? ',' : '') + and + xs[xs.length - 1];
}
function authorsFull(s: BibSource, st: BibStyle): string {
  if (s.corporate) return st === 'ISO690Nmerical' ? s.corporate.toUpperCase() : s.corporate;
  const a = s.authors;
  if (!a.length) return '';
  switch (st) {
    case 'APA': return joinList(a.map((p) => (p.first ? `${p.last}, ${initials(p.first)}` : p.last)), ', & ', false).replace(/,? & /, a.length > 1 ? ', & ' : ' & ');
    case 'Harvard': return joinList(a.map((p) => (p.first ? `${p.last}, ${initials(p.first)}` : p.last)), ' & ', false);
    case 'MLA': case 'Chicago': return joinList(a.map((p, i) => (!p.first ? p.last : i === 0 ? `${p.last}, ${p.first}` : `${p.first} ${p.last}`)), ' và ', a.length > 2);
    case 'IEEE': return joinList(a.map((p) => (p.first ? `${initials(p.first)} ${p.last}` : p.last)), ' và ', a.length > 2);
    case 'ISO690Nmerical': return a.map((p) => (p.first ? `${p.last.toUpperCase()}, ${p.first}` : p.last.toUpperCase())).join(', ');
  }
}
/** tên rút gọn trong trích dẫn (Nguyễn; Nguyễn & Trần; Nguyễn et al.) */
function authorsShort(s: BibSource, st: BibStyle): string {
  if (s.corporate) return s.corporate;
  const a = s.authors.map((p) => p.last);
  if (!a.length) return s.title;
  if (a.length === 1) return a[0];
  if (a.length === 2) return st === 'APA' || st === 'Harvard' ? `${a[0]} & ${a[1]}` : `${a[0]} và ${a[1]}`;
  return st === 'MLA' ? `${a[0]} và c.s.` : `${a[0]} et al.`;
}
const accessed = (s: BibSource) => [s.dayAcc, s.monthAcc, s.yearAcc].filter(Boolean).join('/');
const dot = (x: string) => (x && !/[.!?]$/.test(x) ? x + '.' : x);
const J = (...parts: (string | false | undefined)[]) => parts.filter(Boolean).join(' ');
const I = (s?: string) => (s ? `<i>${esc(s)}</i>` : '');
const E = (s?: string) => esc(s ?? '');

/** một mục trong danh mục tài liệu tham khảo (HTML: tiêu đề nghiêng theo kiểu) */
export function entryHtml(s: BibSource, st: BibStyle, n = 0): string {
  if (isPlaceholder(s)) return `${isNumbered(st) ? `[${n}] ` : ''}${E(s.tag)}`;
  const au = E(authorsFull(s, st));
  const y = s.year || 'k.n.';
  const place = J(s.city ? E(s.city) + (s.publisher ? ':' : '') : '', E(s.publisher));
  const web = s.type === 'InternetSite';
  const t = s.type;
  let body = '';
  switch (st) {
    case 'APA': {
      const date = web && s.month ? `${y}, ${E(s.month)}${s.day ? ' ' + E(s.day) : ''}` : E(y);
      if (t === 'JournalArticle') body = J(au, `(${date}).`, dot(E(s.title)), `${I(s.journal)}${s.volume ? `, ${I(s.volume)}` : ''}${s.issue ? `(${E(s.issue)})` : ''}${s.pages ? `, ${E(s.pages)}` : ''}.`);
      else if (t === 'ConferenceProceedings') body = J(au, `(${date}).`, dot(E(s.title)), s.conf ? `${I(s.conf)}${s.pages ? ` (tr. ${E(s.pages)})` : ''}.` : '', place && dot(place));
      else if (web) body = J(au, `(${date}).`, s.title && `${I(s.title)}.`, s.site && dot(E(s.site)), s.url && `Truy xuất${accessed(s) ? ` ngày ${E(accessed(s))}` : ''} từ ${E(s.url)}`);
      else body = J(au, `(${date}).`, s.title && `${I(s.title)}${s.edition ? ` (xuất bản lần ${E(s.edition)})` : ''}.`, place && dot(place));
      if (!au) body = body.replace(/^\(/, `${I(s.title)} (`).replace(`(${date}). ${I(s.title)}.`, `(${date}).`);
      break;
    }
    case 'Harvard': {
      if (t === 'JournalArticle') body = J(`${au},`, `${E(y)}.`, dot(E(s.title)), `${I(s.journal)}${s.volume ? `, ${E(s.volume)}` : ''}${s.issue ? `(${E(s.issue)})` : ''}${s.pages ? `, tr. ${E(s.pages)}` : ''}.`);
      else if (web) body = J(`${au},`, `${E(y)}.`, s.title && `${I(s.title)}.`, '[Trực tuyến]', s.url && `Có tại: ${E(s.url)}`, accessed(s) && `[Truy cập ${E(accessed(s))}].`);
      else body = J(`${au},`, `${E(y)}.`, s.title && `${I(s.title)}.`, s.conf && `${I(s.conf)}.`, place && dot(place));
      break;
    }
    case 'Chicago': {
      if (t === 'JournalArticle') body = J(dot(au), `${E(y)}.`, `"${dot(E(s.title))}"`, `${I(s.journal)}${s.volume ? ` ${E(s.volume)}` : ''}${s.issue ? ` (${E(s.issue)})` : ''}${s.pages ? `: ${E(s.pages)}` : ''}.`);
      else if (web) body = J(dot(au), `${E(y)}.`, `"${dot(E(s.title))}"`, s.site && dot(E(s.site)), s.url && dot(E(s.url)));
      else body = J(dot(au), `${E(y)}.`, s.title && `${I(s.title)}.`, s.conf && `${I(s.conf)}.`, place && dot(place));
      break;
    }
    case 'MLA': {
      if (t === 'JournalArticle') body = J(dot(au), `"${dot(E(s.title))}"`, `${I(s.journal)}${s.volume ? ` ${E(s.volume)}${s.issue ? '.' + E(s.issue) : ''}` : ''} (${E(y)})${s.pages ? `: ${E(s.pages)}` : ''}.`);
      else if (web) body = J(dot(au), s.title && `${I(s.title)}.`, `${E(y)}.`, s.site && dot(E(s.site)), accessed(s) && `Truy cập ${E(accessed(s))}.`, s.url && `&lt;${E(s.url)}&gt;.`);
      else body = J(dot(au), s.title && `${I(s.title)}.`, s.conf && `${I(s.conf)}.`, `${place ? place + ', ' : ''}${E(y)}.`);
      break;
    }
    case 'IEEE': {
      const pre = `[${n}]`;
      if (t === 'JournalArticle') body = J(pre, `${au},`, `"${E(s.title)},"`, `${I(s.journal)}${s.volume ? `, vol. ${E(s.volume)}` : ''}${s.issue ? `, no. ${E(s.issue)}` : ''}${s.pages ? `, tr. ${E(s.pages)}` : ''}, ${E(y)}.`);
      else if (t === 'ConferenceProceedings') body = J(pre, `${au},`, `"${E(s.title)},"`, s.conf && `trong ${I(s.conf)},`, s.city && `${E(s.city)},`, `${E(y)}${s.pages ? `, tr. ${E(s.pages)}` : ''}.`);
      else if (web) body = J(pre, `${au},`, `"${E(s.title)},"`, `${E(y)}.`, '[Trực tuyến].', s.url && `Địa chỉ: ${E(s.url)}.`, accessed(s) && `[Truy cập ${E(accessed(s))}].`);
      else body = J(pre, `${au},`, `${I(s.title)},`, `${place ? place + ', ' : ''}${E(y)}.`);
      break;
    }
    case 'ISO690Nmerical': {
      const pre = `${n}.`;
      if (t === 'JournalArticle') body = J(pre, dot(au), dot(E(s.title)), `${I(s.journal)}.`, `${E(y)}${s.volume ? `, Tập ${E(s.volume)}` : ''}${s.issue ? `, ${E(s.issue)}` : ''}${s.pages ? `, tr. ${E(s.pages)}` : ''}.`);
      else if (web) body = J(pre, dot(au), s.title && `${I(s.title)}.`, '[Trực tuyến]', `${E(y)}.`, accessed(s) && `[Ngày truy cập: ${E(accessed(s))}.]`, s.url && `${E(s.url)}.`);
      else body = J(pre, dot(au), s.title && `${I(s.title)}.`, `${s.city ? E(s.city) + ' : ' : ''}${s.publisher ? E(s.publisher) + ', ' : ''}${E(y)}.`);
      break;
    }
  }
  return body.replace(/\s+/g, ' ').replace(/ ,/g, ',').replace(/k\.n\.\./g, 'k.n.').trim();
}

/* ---------- trích dẫn trong bài ---------- */
export interface CiteRef { tags: string[]; pages?: string; noAuthor?: boolean; noYear?: boolean; noTitle?: boolean }
/** trường CITATION ↔ tham số (thẻ chính, \m thẻ thêm, \p trang, \n bỏ tác giả, \y bỏ năm, \t bỏ tiêu đề, \l mã ngôn ngữ) */
export function parseCite(instr: string): CiteRef {
  const m = /^\s*CITATION\s+(\S+)/i.exec(instr);
  const tags = [m?.[1] ?? '', ...Array.from(instr.matchAll(/\\m\s+(\S+)/g)).map((x) => x[1])].filter(Boolean);
  const pg = /\\p\s+(?:"([^"]*)"|(\S+))/.exec(instr);
  return { tags, ...(pg ? { pages: pg[1] ?? pg[2] } : {}), ...(/\\n\b/.test(instr) ? { noAuthor: true } : {}), ...(/\\y\b/.test(instr) ? { noYear: true } : {}), ...(/\\t\b/.test(instr) ? { noTitle: true } : {}) };
}
export function citeInstr(r: CiteRef): string {
  const pg = r.pages ? ` \\p ${/\s/.test(r.pages) ? `"${r.pages}"` : r.pages}` : '';
  return `CITATION ${r.tags[0]} \\l 1066${pg}${r.noAuthor ? ' \\n' : ''}${r.noYear ? ' \\y' : ''}${r.noTitle ? ' \\t' : ''}${r.tags.slice(1).map((t) => ` \\m ${t}`).join('')}`;
}
/** chữ hiển thị của trích dẫn theo kiểu; order = số thứ tự (IEEE/ISO số) */
export function citeText(r: CiteRef, src: Map<string, BibSource>, st: BibStyle, order: Map<string, number>): string {
  const parts = r.tags.map((tag, i) => {
    const s = src.get(tag);
    const last = i === r.tags.length - 1;
    const pg = last ? r.pages : undefined;
    if (isNumbered(st)) return String(order.get(tag) ?? '?') + (pg ? `, tr. ${pg}` : '');
    if (!s || isPlaceholder(s)) return tag;
    const au = r.noAuthor ? '' : authorsShort(s, st);
    const y = r.noYear ? '' : s.year || 'k.n.';
    switch (st) {
      case 'MLA': return J(au, pg ?? '') || y;
      case 'Chicago': return [J(au, y), pg].filter(Boolean).join(', ');
      default: return [au, y, pg ? `tr. ${pg}` : ''].filter(Boolean).join(', ');
    }
  });
  if (st === 'IEEE') return parts.map((p) => `[${p}]`).join(', ');
  return `(${parts.join('; ')})`;
}
/** số thứ tự nguồn theo lần trích dẫn đầu tiên (IEEE/ISO số); nguồn chưa trích nối sau */
export function citeOrder(citedTags: string[], sources: BibSource[]): Map<string, number> {
  const ord = new Map<string, number>();
  for (const t of citedTags) if (!ord.has(t)) ord.set(t, ord.size + 1);
  for (const s of sources) if (!ord.has(s.tag)) ord.set(s.tag, ord.size + 1);
  return ord;
}
/** danh mục: mọi nguồn trong Danh sách hiện tại (như Word); kiểu tác giả-năm xếp theo ABC tác giả/tiêu đề, kiểu số theo số thứ tự */
export function bibEntries(sources: BibSource[], st: BibStyle, order: Map<string, number>): string[] {
  const list = sources.filter((s) => !isPlaceholder(s));
  const key = (s: BibSource) => (s.corporate || s.authors.map((p) => p.last + ' ' + p.first).join(' ') || s.title).toLocaleLowerCase('vi');
  if (isNumbered(st)) list.sort((a, b) => (order.get(a.tag) ?? 0) - (order.get(b.tag) ?? 0));
  else list.sort((a, b) => key(a).localeCompare(key(b), 'vi') || (a.year ?? '').localeCompare(b.year ?? ''));
  return list.map((s) => entryHtml(s, st, order.get(s.tag) ?? 0));
}
/** dấu vân tay nội dung danh mục (đổi → ghi lại khối mới; không đổi → giữ XML gốc của Word) */
export const bibSig = (html: string) => { let h = 0; const t = html.replace(/<[^>]+>/g, '|'); for (let i = 0; i < t.length; i++) h = (h * 31 + t.charCodeAt(i)) | 0; return String(h >>> 0); };
export const BIB_TITLES = ['Tài liệu tham khảo', 'Thư mục', 'Tài liệu được trích dẫn'];
export function biblioHtml(title: string, entries: string[], st: BibStyle): string {
  const body = entries.length ? entries.map((e) => `<p class="biblio-e${isNumbered(st) ? ' num' : ''}">${e}</p>`).join('') : '<p class="biblio-e empty">Không có nguồn nào trong tài liệu hiện tại.</p>';
  return `${title ? `<p class="biblio-h">${esc(title)}</p>` : ''}${body}`;
}

/* ---------- b:Sources (customXml của Word) ---------- */
export const BIB_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography';
const FIELD_XML: [BibField, string][] = [
  ['title', 'Title'], ['year', 'Year'], ['city', 'City'], ['publisher', 'Publisher'], ['journal', 'JournalName'], ['volume', 'Volume'], ['issue', 'Issue'],
  ['pages', 'Pages'], ['conf', 'ConferenceName'], ['site', 'InternetSiteTitle'], ['url', 'URL'], ['month', 'Month'], ['day', 'Day'],
  ['yearAcc', 'YearAccessed'], ['monthAcc', 'MonthAccessed'], ['dayAcc', 'DayAccessed'], ['edition', 'Edition'],
];
const KNOWN = new Set(['Tag', 'SourceType', 'Guid', 'Author', 'RefOrder', 'LCID', ...FIELD_XML.map(([, x]) => x)]);
const TYPES = new Set<BibType>(BIB_TYPES.map((t) => t.id));
export function readSources(xml: string): { style: BibStyle; sources: BibSource[] } | null {
  const d = new DOMParser().parseFromString(xml, 'application/xml');
  const root = d.documentElement;
  if (!root || root.localName !== 'Sources') return null;
  const kids = (e: Element, n: string) => Array.from(e.children).filter((k) => k.localName === n);
  const kid = (e: Element | undefined, n: string) => (e ? kids(e, n)[0] : undefined);
  const xs = new XMLSerializer();
  // khai báo lại không gian tên b: trên từng phần tử con là thừa (gốc b:Sources đã khai báo)
  const ser = { serializeToString: (n: Node) => xs.serializeToString(n).replace(/ xmlns:b="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/bibliography"/g, '') };
  const sources: BibSource[] = [];
  for (const s of kids(root, 'Source')) {
    const txt = (n: string) => kid(s, n)?.textContent?.trim() || undefined;
    const typ = (txt('SourceType') ?? 'Misc') as BibType;
    const au = kid(kid(s, 'Author'), 'Author');
    const persons = au ? Array.from(au.getElementsByTagNameNS('*', 'Person')).map((p) => ({ last: kid(p, 'Last')?.textContent?.trim() ?? '', first: [kid(p, 'First')?.textContent?.trim(), kid(p, 'Middle')?.textContent?.trim()].filter(Boolean).join(' ') })) : [];
    const corp = au ? kid(au, 'Corporate')?.textContent?.trim() : undefined;
    const src: BibSource = { tag: txt('Tag') ?? '', type: TYPES.has(typ) ? typ : 'Misc', authors: persons, title: txt('Title') ?? '' };
    if (txt('Guid')) src.guid = txt('Guid');
    if (corp) src.corporate = corp;
    for (const [f, x] of FIELD_XML) if (f !== 'title') { const v = txt(x); if (v) (src as unknown as Record<string, string>)[f] = v; }
    // trường khác (ISBN, kiểu nguồn chưa hỗ trợ…) và vai trò khác (Biên tập viên…) giữ nguyên
    const extra = Array.from(s.children).filter((k) => !KNOWN.has(k.localName)).map((k) => ser.serializeToString(k)).join('');
    const outer = kid(s, 'Author');
    const other = outer ? Array.from(outer.children).filter((k) => k.localName !== 'Author').map((k) => ser.serializeToString(k)).join('') : '';
    if (extra) src.extra = extra;
    if (other) src.auOther = other;
    if (!TYPES.has(typ)) src.origType = typ;
    if (src.tag) sources.push(src);
  }
  return { style: styleFromXml(root.getAttribute('SelectedStyle'), root.getAttribute('StyleName')), sources };
}
const X = (s: string) => esc(s);
export function sourcesXml(sources: BibSource[], st: BibStyle): string {
  const sty = BIB_STYLES.find((s) => s.id === st)!;
  const body = sources.map((s, i) => {
    const type = s.origType && s.type === 'Misc' ? s.origType : s.type;
    const main = s.corporate ? `<b:Author><b:Corporate>${X(s.corporate)}</b:Corporate></b:Author>` : s.authors.length ? `<b:Author><b:NameList>${s.authors.map((p) => `<b:Person><b:Last>${X(p.last)}</b:Last>${p.first ? `<b:First>${X(p.first)}</b:First>` : ''}</b:Person>`).join('')}</b:NameList></b:Author>` : '';
    const auXml = main || s.auOther ? `<b:Author>${main}${s.auOther ?? ''}</b:Author>` : '';
    const extra = s.extra ?? '';
    const fields = FIELD_XML.map(([f, x]) => { const v = (s as unknown as Record<string, string | undefined>)[f]; return v ? `<b:${x}>${X(v)}</b:${x}>` : ''; }).join('');
    return `<b:Source><b:Tag>${X(s.tag)}</b:Tag><b:SourceType>${X(type)}</b:SourceType><b:Guid>${X(s.guid ?? newGuid())}</b:Guid>${auXml}${fields}${extra}<b:RefOrder>${i + 1}</b:RefOrder></b:Source>`;
  }).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<b:Sources SelectedStyle="${X(sty.xsl)}" StyleName="${X(sty.id === 'ISO690Nmerical' ? 'ISO 690 - Numerical Reference' : sty.id)}" Version="${sty.ver}" xmlns:b="${BIB_NS}" xmlns="${BIB_NS}">${body}</b:Sources>`;
}

/* ---------- Danh sách chính (Master List) – dùng lại nguồn giữa các tài liệu như Word ---------- */
const MASTER_KEY = 'poffice.bib.master';
export const loadMaster = (): BibSource[] => { try { const v = JSON.parse(localStorage.getItem(MASTER_KEY) ?? '[]'); return Array.isArray(v) ? v : []; } catch { return []; } };
export const saveMaster = (v: BibSource[]) => { try { localStorage.setItem(MASTER_KEY, JSON.stringify(v)); } catch { /* bỏ qua */ } };
