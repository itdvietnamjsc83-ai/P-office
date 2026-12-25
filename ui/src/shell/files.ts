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
  docx: { desc: 'Tài liệu Word', ext: ['docx', 'doc'], mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  xlsx: { desc: 'Bảng tính Excel', ext: ['xlsx', 'xlsm', 'xls'], mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  pptx: { desc: 'Bản trình chiếu PowerPoint', ext: ['pptx', 'ppt'], mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' },
  csv: { desc: 'Tệp CSV', ext: ['csv'], mime: 'text/csv' },
  pdf: { desc: 'Tệp PDF', ext: ['pdf'], mime: 'application/pdf' },
  txt: { desc: 'Văn bản thuần', ext: ['txt'], mime: 'text/plain' },
} satisfies Record<string, FileType>;
/** Mọi loại tệp mở được từ nút Mở */
export const OPEN_TYPES: FileType[] = [{ desc: 'Tài liệu mở được', ext: [...FT.docx.ext, ...FT.xlsx.ext, ...FT.pptx.ext, 'csv', 'txt'], mime: 'application/octet-stream' }, FT.docx, FT.xlsx, FT.pptx, FT.csv, FT.txt];

import { tauri, isDesktop, baseName, docName, readPath, writePath } from './desktop';
export { isDesktop };

type Picker = { showOpenFilePicker?: (o: unknown) => Promise<FileSystemFileHandle[]>; showSaveFilePicker?: (o: unknown) => Promise<FileSystemFileHandle> };
/* Trong kiểm thử tự động (webdriver) dùng <input type=file> để công cụ kiểm thử can thiệp được */
const pickerApi = () => (navigator.webdriver ? {} : (window as unknown as Picker));
const pickerTypes = (types: FileType[]) => types.map((t) => ({ description: t.desc, accept: { [t.mime]: t.ext.map((e) => '.' + e) } }));

/** Mở một tệp: trả về tên, dữ liệu và tham chiếu để lưu lại đúng chỗ. null nếu người dùng hủy. */
export async function openFile(types: FileType[], defaultPath?: string): Promise<OpenedFile | null> {
  const t = tauri();
  if (t) {
    const p = await t.dialog.open({ multiple: false, defaultPath, filters: types.map((x) => ({ name: x.desc, extensions: x.ext })) });
    if (!p || Array.isArray(p)) return null;
    const data = await readPath(p);
    return { name: docName(p, data), path: p, data };
  }
  const api = pickerApi();
  if (api.showOpenFilePicker) {
    try {
      const [h] = await api.showOpenFilePicker({ multiple: false, types: pickerTypes(types) });
      const f = await h.getFile();
      return { name: f.name, handle: h, data: await f.arrayBuffer() };
    } catch (e) {
      if ((e as DOMException).name === 'AbortError') return null;
      // rơi xuống cách cũ (ví dụ trong iframe không được phép)
    }
  }
  return new Promise((res) => {
    const inp = document.createElement('input');
    inp.type = 'file';
    inp.accept = types.flatMap((x) => x.ext.map((e) => '.' + e)).join(',');
    inp.style.display = 'none';
    document.body.appendChild(inp);
    let done = false;
    inp.onchange = async () => { done = true; const f = inp.files?.[0]; inp.remove(); res(f ? { name: f.name, data: await f.arrayBuffer() } : null); };
    window.addEventListener('focus', () => setTimeout(() => { if (!done) { inp.remove(); res(null); } }, 800), { once: true });
    inp.click();
  });
}

/** Đọc một File (kéo thả) thành OpenedFile */
export const fromDropped = async (f: File): Promise<OpenedFile> => ({ name: f.name, data: await f.arrayBuffer() });

/** Bản cài đặt: mở tệp theo đường dẫn (bấm đúp tệp, kéo thả từ hệ điều hành, Gần đây) */
export const openPath = async (path: string): Promise<OpenedFile> => { const data = await readPath(path); return { name: docName(path, data), path, data }; };

/** Lưu dữ liệu. Nếu có tham chiếu (handle/path) và không ép hộp thoại thì ghi đè; ngược lại hỏi nơi lưu.
    Trả về tham chiếu mới (để lần sau Lưu ghi đè) hoặc null nếu hủy. */
export async function saveFile(data: Uint8Array, suggested: string, types: FileType[], ref?: FileRef, forceDialog = false): Promise<FileRef | null> {
  const t = tauri();
  if (t) {
    let p = !forceDialog ? ref?.path : undefined;
    if (!p) {
      const r = await t.dialog.save({ defaultPath: suggested, filters: types.map((x) => ({ name: x.desc, extensions: x.ext })) });
      if (!r) return null;
      p = r;
    }
    await writePath(p, data);
    return { name: baseName(p), path: p };
  }
  const api = pickerApi();
  let h = !forceDialog ? ref?.handle : undefined;
  if (!h && api.showSaveFilePicker) {
    try {
      h = await api.showSaveFilePicker({ suggestedName: suggested, types: pickerTypes(types) });
    } catch (e) {
      if ((e as DOMException).name === 'AbortError') return null;
      h = undefined;
    }
  }
  if (h) {
    const w = await h.createWritable();
    await w.write(data as unknown as BufferSource);
    await w.close();
    return { name: h.name, handle: h };
  }
  // dự phòng: tải xuống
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
