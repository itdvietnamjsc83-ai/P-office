/* Lớp tệp dùng chung: mở / lưu / lưu thành.
   - Ứng dụng máy tính (Tauri, bật withGlobalTauri): hộp thoại hệ điều hành + đọc/ghi tệp theo đường dẫn.
   - Trình duyệt Chromium: File System Access API (giữ handle để Lưu ghi đè đúng tệp).
   - Trình duyệt khác: <input type=file> để mở và tải xuống để lưu. */

export interface FileRef {
  /** tên tệp hiển thị (có đuôi) */
  name: string;
  /** đường dẫn thật (Tauri) */
  path?: string;
  /** handle của File System Access API (trình duyệt) */
  handle?: FileSystemFileHandle;
}
export interface OpenedFile extends FileRef {
  data: ArrayBuffer;
  /** tài liệu mới do một lệnh tạo ra (vd. kết quả trộn thư): chưa có trên máy – không ghi Gần đây, Lưu sẽ hỏi chỗ lưu */
  fresh?: boolean;
  /** việc làm ngay sau khi mở (vd. Trộn vào máy in → mở trang In) */
  then?: 'print';
  /** tệp có mật khẩu đã được mở khóa trước khi mở tab (Hủy thì không có tab trống) */
  unlocked?: { prot: import('./fileprot').FileProt; readOnly: boolean };
}
export interface FileType { desc: string; ext: string[]; mime: string }

export const FT = {
  docx: { desc: 'Tài liệu Word', ext: ['docx', 'docm', 'doc'], mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  xlsx: { desc: 'Bảng tính Excel', ext: ['xlsx', 'xlsm', 'xls'], mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  pptx: { desc: 'Bản trình chiếu PowerPoint', ext: ['pptx', 'pptm', 'ppt'], mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' },
  csv: { desc: 'Tệp CSV', ext: ['csv'], mime: 'text/csv' },
  pdf: { desc: 'Tệp PDF', ext: ['pdf'], mime: 'application/pdf' },
  txt: { desc: 'Văn bản thuần', ext: ['txt'], mime: 'text/plain' },
} satisfies Record<string, FileType>;
/** Mọi loại tệp mở được từ nút Mở */
export const OPEN_TYPES: FileType[] = [{ desc: 'Tài liệu mở được', ext: [...FT.docx.ext, ...FT.xlsx.ext, ...FT.pptx.ext, 'csv', 'txt'], mime: 'application/octet-stream' }, FT.docx, FT.xlsx, FT.pptx, FT.csv, FT.txt];

import { progAside, progStep } from './save-progress';
import { t as t18 } from '../i18n/core';
import { lockedNow } from './license';
import { tauri, isDesktop, isMobileApp, androidBridge, pickAndroid, baseName, docName, readPath, writePath } from './desktop';
import { noDirs } from './zip-clean';
export { isDesktop };

type Picker = { showOpenFilePicker?: (o: unknown) => Promise<FileSystemFileHandle[]>; showSaveFilePicker?: (o: unknown) => Promise<FileSystemFileHandle> };
/* Trong kiểm thử tự động (webdriver) dùng <input type=file> để công cụ kiểm thử can thiệp được */
const pickerApi = () => (navigator.webdriver ? {} : (window as unknown as Picker));
const pickerTypes = (types: FileType[]) => types.map((t) => ({ description: t.desc, accept: { [t.mime]: t.ext.map((e) => '.' + e) } }));

/* ---------- hai nơi cùng sửa một tệp ----------
   Nhớ dấu vân tay của tệp trên máy ở lần đọc/ghi gần nhất. Trước khi ghi đè, đọc lại tệp: khác dấu đã nhớ nghĩa là cửa sổ khác,
   người khác hoặc phần mềm khác vừa lưu → hỏi, không âm thầm ghi đè. */
const seenPath = new Map<string, string>();
const seenHandle = new WeakMap<object, string>();
function print(data: ArrayBuffer | Uint8Array): string {
  const u = data instanceof Uint8Array ? data : new Uint8Array(data); let a = 0x811c9dc5, b = 0;
  for (let i = 0; i < u.length; i++) { a = Math.imul(a ^ u[i], 0x01000193); b = (b + u[i] * ((i & 0xffff) + 1)) | 0; }
  return `${u.length}.${a >>> 0}.${b >>> 0}`;
}
/** ghi nhớ nội dung tệp vừa đọc (tab chuyển từ cửa sổ khác cũng gọi để biết mốc hiện tại trên máy) */
export async function noteDisk(path: string) { try { seenPath.set(path, print(await readPath(path))); } catch { /* tệp chưa có hoặc đã dời */ } }
/** tệp trên máy đã khác lần đọc/ghi gần nhất của tài liệu này */
async function changedOutside(ref: FileRef): Promise<boolean> {
  try {
    if (ref.path) { const was = seenPath.get(ref.path); return !!was && print(await readPath(ref.path)) !== was; }
    if (ref.handle) { const was = seenHandle.get(ref.handle); return !!was && print(await (await ref.handle.getFile()).arrayBuffer()) !== was; }
  } catch { /* tệp đã bị xóa hoặc dời: ghi như tệp mới */ }
  return false;
}

/** Mở một tệp: trả về tên, dữ liệu và tham chiếu để lưu lại đúng chỗ. null nếu người dùng hủy. */
export const openFile = async (types: FileType[], defaultPath?: string): Promise<OpenedFile | null> => (await pickFiles(types, defaultPath, false))[0] ?? null;
/** Lệnh Mở: chọn được nhiều tệp một lần (Ctrl, Shift hoặc Ctrl+A trong hộp chọn tệp) */
export const openFiles = (types: FileType[], defaultPath?: string): Promise<OpenedFile[]> => pickFiles(types, defaultPath, true);
/** Đọc các tệp đã chọn: một tệp không đọc được thì báo tên, các tệp còn lại vẫn mở */
async function readEach<T>(list: T[], read: (x: T) => Promise<OpenedFile>, name: (x: T) => string): Promise<OpenedFile[]> {
  const out: OpenedFile[] = [];
  for (const x of list) try { out.push(await read(x)); } catch (e) { if (list.length < 2) throw e; (await import('./ui')).notify(`Không đọc được ${name(x)}: ${String((e as Error)?.message ?? e)}`); }
  return out;
}
async function pickFiles(types: FileType[], defaultPath: string | undefined, multiple: boolean): Promise<OpenedFile[]> {
  const t = tauri();
  if (t) {
    if (!isMobileApp()) {
      const p = await t.dialog.open({ multiple, defaultPath, filters: types.map((x) => ({ name: t18(x.desc), extensions: x.ext })) });
      return readEach(!p ? [] : Array.isArray(p) ? p : [p], openPath, baseName);
    }
    // di động: hộp chọn tệp của hệ thống chọn từng tệp; hủy chọn là một lỗi của plugin; đọc tệp hỏng phải báo, không im lặng
    const ask = () => t.dialog.open({ multiple: false, defaultPath, filters: types.map((x) => ({ name: t18(x.desc), extensions: x.ext })) });
    try {
      const a = await pickAndroid(), p = a === undefined ? await ask().catch((e: unknown) => { if (/cancel/i.test(String((e as Error)?.message ?? e))) return null; throw e; }) : a;
      return !p || Array.isArray(p) ? [] : [await openPath(p)];
    } catch (e) { (await import('./ui')).notify(`Không mở được tệp: ${(e as Error)?.message ?? String(e)}`); return []; }
  }
  const api = pickerApi();
  if (api.showOpenFilePicker) {
    try {
      const hs = await api.showOpenFilePicker({ multiple, types: pickerTypes(types) });
      return await readEach(hs, async (h) => { const f = await h.getFile(), data = await f.arrayBuffer(); seenHandle.set(h, print(data)); return { name: f.name, handle: h, data }; }, (h) => h.name);
    } catch (e) {
      if ((e as DOMException).name === 'AbortError') return [];
      // rơi xuống cách cũ (ví dụ trong iframe không được phép)
    }
  }
  return new Promise((res) => {
    const inp = document.createElement('input');
    inp.type = 'file'; inp.multiple = multiple;
    inp.accept = types.flatMap((x) => x.ext.map((e) => '.' + e)).join(',');
    inp.style.display = 'none';
    document.body.appendChild(inp);
    let done = false;
    inp.onchange = async () => { done = true; const fs = Array.from(inp.files ?? []); inp.remove(); res(await readEach(fs, fromDropped, (f) => f.name)); };
    window.addEventListener('focus', () => setTimeout(() => { if (!done) { inp.remove(); res([]); } }, 800), { once: true });
    inp.click();
  });
}

/** Đọc một File (kéo thả) thành OpenedFile */
export const fromDropped = async (f: File): Promise<OpenedFile> => ({ name: f.name, data: await f.arrayBuffer() });

/** Bản cài đặt: mở tệp theo đường dẫn (bấm đúp tệp, kéo thả từ hệ điều hành, Gần đây) */
// tên tệp: di động lấy từ content:// (docName), máy tính = tên trong đường dẫn
export const openPath = async (path: string): Promise<OpenedFile> => { const data = await readPath(path); seenPath.set(path, print(data)); return { name: docName(path, data), path, data }; };

/* ---------- macro (VBA) ----------
   Gói có macro phải mang đuôi .docm/.xlsm/.pptm, gói không có macro phải mang .docx/.xlsx/.pptx: đuôi và nội dung không khớp thì
   Word/Excel/PowerPoint báo tệp hỏng. Lưu macro ra tệp thường = bỏ macro (báo cho người dùng); P.Office giữ nguyên macro, không chạy. */
const hasMacro = (u: Uint8Array) => { // tên phần nằm ở mục lục cuối gói zip, không cần giải nén
  const w = [118, 98, 97, 80, 114, 111, 106, 101, 99, 116, 46, 98, 105, 110]; // vbaProject.bin
  for (let i = u.length - w.length, end = Math.max(0, u.length - 4_000_000); i >= end; i--) if (u[i] === 118 && w.every((c, k) => u[i + k] === c)) return true;
  return false;
};
const MACRO_CT: [string, string][] = [
  ['application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', 'application/vnd.ms-word.document.macroEnabled.main+xml'],
  ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'],
  ['application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml', 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml'],
];
export async function matchMacro(data: Uint8Array, name: string): Promise<{ data: Uint8Array; dropped: boolean }> {
  const m = /\.(doc|xls|ppt)([xm])$/i.exec(name); if (!m) return { data, dropped: false };
  const macro = hasMacro(data), want = m[2].toLowerCase() === 'm'; if (!macro && !want) return { data, dropped: false };
  const JSZip = (await import('jszip')).default, zip = await JSZip.loadAsync(data).catch(() => null), ct = await zip?.file('[Content_Types].xml')?.async('string');
  if (!zip || !ct) return { data, dropped: false }; // tệp đã mã hóa: giữ nguyên
  let x = ct;
  for (const [plain, mac] of MACRO_CT) x = want ? x.replace(plain, mac) : x.replace(mac, plain);
  if (!want) {
    for (const n of Object.keys(zip.files)) if (/(^|\/)(vbaProject\w*\.bin|vbaData\.xml|vbaProject\.bin\.rels)$/i.test(n)) zip.remove(n);
    x = x.replace(/<Override\b[^>]*PartName="[^"]*vba(?:Project|Data)[^"]*"[^>]*\/>/gi, '').replace(/<Default\b[^>]*ContentType="application\/vnd\.ms-office\.vbaProject"[^>]*\/>/gi, '');
    for (const n of Object.keys(zip.files).filter((k) => k.endsWith('.rels'))) { const r = await zip.file(n)!.async('string'), y = r.replace(/<Relationship\b[^>]*vba(?:Project|Data)[^>]*\/>/gi, ''); if (y !== r) zip.file(n, y); }
  }
  else if (macro && !/ContentType="application\/vnd\.ms-office\.vbaProject"/.test(x)) {
    const part = Object.keys(zip.files).find((n) => /(^|\/)vbaProject\.bin$/i.test(n)); if (part) x = x.replace('</Types>', `<Override PartName="/${part}" ContentType="application/vnd.ms-office.vbaProject"/></Types>`);
  }
  if (want && x === ct) return { data, dropped: false };
  zip.file('[Content_Types].xml', x);
  return { data: await noDirs(zip).generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), dropped: !want };
}

/** Lưu dữ liệu. Nếu có tham chiếu (handle/path) và không ép hộp thoại thì ghi đè; ngược lại hỏi nơi lưu.
    Trả về tham chiếu mới (để lần sau Lưu ghi đè) hoặc null nếu hủy. */
export async function saveFile(data: Uint8Array, suggested: string, types: FileType[], ref?: FileRef, forceDialog = false): Promise<FileRef | null> {
  if (lockedNow()) return null; // chế độ xem: không ghi tệp (phần lõi cũng từ chối)
  if (ref && !forceDialog && (ref.path || ref.handle) && (await changedOutside(ref))) {
    const { askChoice } = await import('./ui');
    const r = await progAside(() => askChoice(`Tệp “${ref.name}” trên máy đã được cửa sổ khác hoặc người khác lưu lại sau khi bạn mở. Nếu ghi đè, các thay đổi đó sẽ mất.`,
      [{ id: 'as', label: 'Lưu thành tệp mới…', primary: true }, { id: 'over', label: 'Ghi đè' }, { id: 'cancel', label: 'Hủy' }]));
    if (r === 'cancel') return null;
    if (r === 'as') { forceDialog = true; suggested = suggested.replace(/(\.[^.]+)$/, ' (bản của tôi)$1'); }
  }
  // hộp thoại Lưu chỉ gợi ý đuôi ghi được (không có .doc/.xls/.ppt đời cũ); tệp có macro gợi ý sẵn đuôi macro
  const macro = hasMacro(data); if (macro) suggested = suggested.replace(/\.(doc|xls|ppt)x$/i, '.$1m');
  const saveTypes = types.map((x) => { const ext = x.ext.filter((e) => !/^(doc|xls|ppt)$/.test(e) && (macro || !/^(doc|xls|ppt)m$/.test(e))); return { ...x, ext: macro ? ext.sort((a, b) => +b.endsWith('m') - +a.endsWith('m')) : ext }; });
  const fit = async (name: string) => { const r = await matchMacro(data, name); if (r.dropped) (await import('./ui')).notify('Tệp lưu ở định dạng không có macro: phần macro không được ghi. Muốn giữ macro, chọn đuôi .docm, .xlsm hoặc .pptm.'); data = r.data; };
  const t = tauri();
  if (t) {
    let p = !forceDialog ? ref?.path : undefined;
    if (!p) {
      const r = await progAside(() => t.dialog.save({ defaultPath: suggested, filters: saveTypes.map((x) => ({ name: t18(x.desc), extensions: x.ext })) }).catch((e: unknown) => { if (isMobileApp() && /cancel/i.test(String((e as Error)?.message ?? e))) return null; throw e; }));
      if (!r) return null;
      p = r; androidBridge()?.keepAccess?.(p);
    }
    await fit(baseName(p)); await progStep(0.3);
    try { await writePath(p, data); } catch (e) {
      // tệp mở từ Zalo, thư… chỉ cho đọc: hỏi chỗ lưu mới thay vì báo lỗi rồi thôi
      if (!isMobileApp() || forceDialog || p !== ref?.path) throw e;
      (await import('./ui')).notify('Không ghi được vào tệp gốc, hãy chọn chỗ lưu mới.'); return saveFile(data, suggested, types, ref, true);
    }
    seenPath.set(p, print(data));
    return { name: baseName(p), path: p };
  }
  const api = pickerApi();
  let h = !forceDialog ? ref?.handle : undefined;
  if (!h && api.showSaveFilePicker) {
    try {
      h = await progAside(() => api.showSaveFilePicker!({ suggestedName: suggested, types: pickerTypes(saveTypes) }));
    } catch (e) {
      if ((e as DOMException).name === 'AbortError') return null;
      h = undefined;
    }
  }
  if (h) {
    await fit(h.name); await progStep(0.3); const w = await h.createWritable();
    await w.write(data as unknown as BufferSource);
    await w.close(); seenHandle.set(h, print(data));
    return { name: h.name, handle: h };
  }
  // dự phòng: tải xuống
  await fit(suggested);
  const blob = new Blob([data as unknown as BlobPart], { type: types[0]?.mime ?? 'application/octet-stream' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = suggested; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
  return { name: suggested };
}

/** Đổi đuôi tệp */
export const withExt = (name: string, ext: string) => name.replace(/\.[^.]+$/, '') + '.' + ext;
export const extOf = (name: string) => (name.split('.').pop() ?? '').toLowerCase();
