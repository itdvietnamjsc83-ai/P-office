/* =====================================================================
   Thuộc tính tệp (Tệp › Thông tin) dùng chung cho DOCX, XLSX, PPTX:
   docProps/core.xml (tiêu đề, chủ đề, tác giả, thẻ, thể loại, ghi chú,
   người sửa cuối, ngày tạo/sửa) và docProps/app.xml (công ty, quản lý).
   Đọc khi mở tệp; ghi đè vào gói sau khi bộ ghi của ứng dụng dựng xong.
   ===================================================================== */
import { progZip } from './save-progress';
import { readZip } from './blobs';
import { useCallback, useState, useRef } from 'react';
import JSZip from 'jszip';
import { noDirs } from './zip-clean';

export interface DocProps {
  title: string; subject: string; creator: string; keywords: string; category: string; description: string;
  lastModifiedBy: string; created: string; modified: string; lastPrinted: string; company: string; manager: string;
}
export const EMPTY_PROPS: DocProps = { title: '', subject: '', creator: '', keywords: '', category: '', description: '', lastModifiedBy: '', created: '', modified: '', lastPrinted: '', company: '', manager: '' };

/** Tên người dùng ghi vào Tác giả/Người sửa cuối (Tệp › Tùy chọn có thể đổi) */
export const userName = () => { try { return localStorage.getItem('poffice.userName') || 'Người dùng P.Office'; } catch { return 'Người dùng P.Office'; } };
export const setUserName = (n: string) => { try { localStorage.setItem('poffice.userName', n); } catch { /* bỏ qua */ } };

const CORE: [keyof DocProps, string][] = [
  ['title', 'dc:title'], ['subject', 'dc:subject'], ['creator', 'dc:creator'], ['keywords', 'cp:keywords'], ['category', 'cp:category'],
  ['description', 'dc:description'], ['lastModifiedBy', 'cp:lastModifiedBy'], ['lastPrinted', 'cp:lastPrinted'], ['created', 'dcterms:created'], ['modified', 'dcterms:modified'],
];
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const tagText = (xml: string, tag: string) => {
  const m = xml.match(new RegExp(`<${tag}(?:\\s[^>]*)?>([\\s\\S]*?)</${tag}>`));
  return m ? m[1].replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&') : '';
};

export async function readDocProps(data: ArrayBuffer | Uint8Array): Promise<DocProps> {
  const p: DocProps = { ...EMPTY_PROPS };
  try {
    const zip = await readZip(data);
    const core = (await zip.file('docProps/core.xml')?.async('string')) ?? '';
    const app = (await zip.file('docProps/app.xml')?.async('string')) ?? '';
    for (const [k, tag] of CORE) p[k] = tagText(core, tag).trim();
    p.company = tagText(app, 'Company').trim();
    p.manager = tagText(app, 'Manager').trim();
  } catch { /* tệp không phải gói OOXML – để trống */ }
  return p;
}

/** Bỏ một phần khỏi gói: tệp, quan hệ trỏ tới nó và khai báo kiểu nội dung */
async function dropPart(zip: JSZip, path: string) {
  if (!zip.file(path)) return;
  zip.remove(path);
  const name = path.replace(/^.*\//, '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const relRe = new RegExp(`<Relationship\\b[^>]*Target="[^"]*\\b${name}"[^>]*?/>`, 'g');
  for (const r of Object.keys(zip.files).filter((x) => x.endsWith('.rels'))) {
    const x = await zip.file(r)!.async('string'), y = x.replace(relRe, '');
    if (y !== x) zip.file(r, y);
  }
  const ct = await zip.file('[Content_Types].xml')?.async('string');
  if (ct) zip.file('[Content_Types].xml', ct.replace(new RegExp(`<Override\\b[^>]*PartName="/${path.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*?/>`), ''));
}
/** Danh sách người viết, thuộc tính tùy chỉnh còn sót tên người: bỏ khi không còn nhận xét nào dùng tới */
async function dropPersonalParts(zip: JSZip) {
  const names = Object.keys(zip.files), has = (re: RegExp) => names.some((n) => re.test(n));
  if (!has(/^word\/comments\.xml$/)) for (const n of names.filter((x) => /^word\/(comments\w+|people)\.xml$/.test(x))) await dropPart(zip, n);
  if (!has(/^ppt\/comments\//)) for (const n of names.filter((x) => /^ppt\/(commentAuthors|authors)\.xml$/.test(x))) await dropPart(zip, n);
  if (!has(/^xl\/threadedComments\//)) for (const n of names.filter((x) => /^xl\/persons\//.test(x) && !zip.files[x].dir)) await dropPart(zip, n);
  await dropPart(zip, 'docProps/custom.xml');
}

/** Ghi thuộc tính vào gói đã dựng (giữ nguyên mọi phần khác) */
export async function writeDocProps(bytes: Uint8Array, p: DocProps, anon = false): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  if (anon) await dropPersonalParts(zip);
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const dt = (k: 'created' | 'modified', v: string) => `<dcterms:${k} xsi:type="dcterms:W3CDTF">${esc(v)}</dcterms:${k}>`;
  const body = [
    p.title && `<dc:title>${esc(p.title)}</dc:title>`,
    p.subject && `<dc:subject>${esc(p.subject)}</dc:subject>`,
    p.creator && `<dc:creator>${esc(p.creator)}</dc:creator>`,
    p.keywords && `<cp:keywords>${esc(p.keywords)}</cp:keywords>`,
    p.description && `<dc:description>${esc(p.description)}</dc:description>`,
    p.lastModifiedBy && `<cp:lastModifiedBy>${esc(p.lastModifiedBy)}</cp:lastModifiedBy>`,
    p.lastPrinted && `<cp:lastPrinted>${esc(p.lastPrinted)}</cp:lastPrinted>`,
    dt('created', p.created || now),
    dt('modified', p.modified || now),
    p.category && `<cp:category>${esc(p.category)}</cp:category>`,
  ].filter(Boolean).join('');
  zip.file('docProps/core.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${body}</cp:coreProperties>`);
  let app = (await zip.file('docProps/app.xml')?.async('string')) ?? '';
  if (app) {
    for (const [tag, v] of [['Manager', p.manager], ['Company', p.company]] as const) {
      const re = new RegExp(`<${tag}(?:\\s[^>]*)?>[\\s\\S]*?</${tag}>|<${tag}\\s*/>`);
      if (re.test(app)) app = app.replace(re, v ? `<${tag}>${esc(v)}</${tag}>` : '');
      else if (v) app = app.replace(/<\/Properties>\s*$/, `<${tag}>${esc(v)}</${tag}></Properties>`);
    }
    zip.file('docProps/app.xml', app);
  }
  return noDirs(zip).generateAsync({ type: 'uint8array', compression: 'DEFLATE' }, progZip());
}

/** Xóa thông tin cá nhân (Kiểm tra tài liệu): tác giả, người sửa cuối, công ty, quản lý */
export const stripPersonal = (p: DocProps): DocProps => ({ ...p, creator: '', lastModifiedBy: '', company: '', manager: '' });

/** Trạng thái thuộc tính tệp của một tài liệu đang mở */
export function useDocProps(initialTitle = '') {
  const [props, setProps] = useState<DocProps>(() => ({ ...EMPTY_PROPS, title: initialTitle, creator: userName(), created: new Date().toISOString().replace(/\.\d+Z$/, 'Z') }));
  const [size, setSize] = useState<number | undefined>(undefined);
  /** đã chạy Kiểm tra tài liệu › xóa thông tin cá nhân: những lần lưu sau trong phiên này không ghi lại tên người dùng */
  const anon = useRef(false);
  const strip = useCallback(() => { anon.current = true; setProps(stripPersonal); }, []);
  const load = useCallback(async (data: ArrayBuffer | Uint8Array) => {
    const p = await readDocProps(data);
    setProps(p); anon.current = false;
    setSize(data.byteLength);
    return p;
  }, []);
  /** gọi ngay sau khi bộ ghi dựng xong tệp: cập nhật người sửa cuối, ngày sửa rồi ghi vào gói */
  const apply = useCallback(async (bytes: Uint8Array, extra?: Partial<DocProps>) => {
    const p: DocProps = { ...props, ...extra, lastModifiedBy: anon.current ? '' : userName(), modified: new Date().toISOString().replace(/\.\d+Z$/, 'Z') };
    if (!p.creator && !anon.current) p.creator = userName();
    const out = await writeDocProps(bytes, p, anon.current);
    setProps(p); setSize(out.byteLength);
    return out;
  }, [props]);
  return { props, setProps, size, load, apply, strip };
}
export type DocPropsState = ReturnType<typeof useDocProps>;


export const fmtDate = (iso: string) => {
  if (!iso) return '—';
  const d = new Date(iso);
  if (isNaN(+d)) return iso;
  return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
};
export const fmtSize = (n?: number) => (n === undefined ? 'Chưa lưu' : n < 1024 ? `${n} byte` : n < 1048576 ? `${(n / 1024).toFixed(1).replace('.', ',')} KB` : `${(n / 1048576).toFixed(2).replace('.', ',')} MB`);
