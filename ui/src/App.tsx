import { raw } from './i18n/raw';
import { AboutHost, showAbout } from './shell/DevInfo';
import { GuideHost, showGuide, showKeys } from './shell/Guide';
import { needLicense, openActivation, viewOnly } from './shell/license';
import { LicenseHost } from './shell/LicenseUi';
import { useEffect, useRef, useState } from 'react';
import Center from './apps/Center';
import { templateById } from './apps/writer/templates';
import { liveDoc, purgeOld, putHandoff, startHeartbeat, takeHandoff, removeSnapshot } from './shell/recovery';
import { dropTab } from './shell/tab-move';
import Writer from './apps/Writer';
import Sheet from './apps/Sheet';
import Slide from './apps/Slide';
import { ChoiceHost, ToastHost, askChoice } from './shell/ui';
import { useFormFactor } from './shell/formfactor';
import { FieldMenu } from './shell/FieldMenu';
import { PasswordHost, unlockFile } from './shell/FileProtUi';
import { isCfb } from './apps/ooxml/cfb';
import { DocTabs, type DocApp, type OpenDoc } from './shell/DocTabs';
import { dropFormulaCache } from './apps/formula';
import { KeepSel } from './shell/keep-sel';
import { ActiveDocCtx, OpenedDocCtx, OpenCtx, ScopeCtx, ShownDocCtx, getWinMode } from './shell/docs';
import { noReload } from './shell/no-reload';
import { scopeOf } from './shell/scope-css';
import { twinHolds, twinStay } from './shell/twin';
import { SbsCtx, SbsFrame, useSideBySide } from './shell/side-by-side';
import { fromDropped, noteDisk, openFile, openFiles, openPath, OPEN_TYPES, type OpenedFile } from './shell/files';
import { askConfirm, baseName, closeWindow, isDesktop, isMobileApp, onCloseRequested, onFileDrop, openAppWindow, sendShortcut, setMenuHandler, setOpenPathsHandler, setWindowTitle, takePendingFiles, toggleFullscreen, stepUiScale } from './shell/desktop';
import { appOfName, isSampleName, type Recent } from './shell/recent';
import { notify } from './shell/ui';
import { APPS } from './shell/types';

const EXT: Record<DocApp, string> = { writer: '.docx', sheet: '.xlsx', slide: '.pptx' };
const DEMO: Record<DocApp, string> = { writer: 'Ke_hoach_2026.docx', sheet: 'Du_toan_2026.xlsx', slide: 'Bao_cao_tong_ket.pptx' };
/** tên tài liệu mới (trang trắng) như Word: Tai_lieu_1.docx, Bang_tinh_1.xlsx, Trinh_chieu_1.pptx */
const BLANK: Record<DocApp, string> = { writer: 'Tai_lieu', sheet: 'Bang_tinh', slide: 'Trinh_chieu' };
const isApp = (h: string): h is DocApp => ['writer', 'sheet', 'slide'].includes(h);
let seq = 1;
const newId = () => Date.now() * 10 + (seq++ % 10);

/** Đọc #app, #app:Ten_tep hoặc #app:Ten_tep;h=<mã> để mở ngay (dùng khi tách tệp ra cửa sổ riêng).
    Có mã chuyển giao: nội dung tài liệu (kể cả thay đổi chưa lưu) nằm trong IndexedDB, nạp sau khi khởi động. */
function fromHash(): { docs: OpenDoc[]; active: number | 'center'; handoff?: { token: string; app: DocApp; name: string }; path?: string } {
  const [h, rest] = location.hash.slice(1).split(/:(.*)/s);
  if (!isApp(h)) return { docs: [], active: 'center' };
  const [nm, ...flags] = (rest ?? '').split(';');
  // cửa sổ mở riêng cho một tệp trên đĩa (Finder, Mở…, Gần đây khi "Mỗi tệp một cửa sổ"): #app:Ten;p=<đường dẫn>
  const path = flags.find((f) => f.startsWith('p='))?.slice(2);
  if (path) return { docs: [], active: 'center', path: decodeURIComponent(path) };
  const handoff = flags.find((f) => f.startsWith('h='))?.slice(2);
  if (handoff) return { docs: [], active: 'center', handoff: { token: handoff, app: h, name: decodeURIComponent(nm || '') } };
  const name = nm ? decodeURIComponent(nm) : DEMO[h];
  const d = { id: newId(), app: h, name, sample: isSampleName(name) };
  return { docs: [d], active: d.id };
}
const urlFor = (d: OpenDoc) => `${location.pathname}${location.search}#${d.app}:${encodeURIComponent(d.name)}`;

export default function App() {
  // kiểu màn hình (điện thoại / máy tính bảng, màn ngoài / màn trong máy gập) – đặt html[data-ff] cho cả Center
  useFormFactor();
  const [init] = useState(fromHash);
  const [docs, setDocs] = useState<OpenDoc[]>(init.docs);
  const [active, setActive] = useState<number | 'center'>(init.active);
  const [theme, setTheme] = useState<'light' | 'dark'>(() => { try { return (localStorage.getItem('po-theme') as 'light' | 'dark') || 'light'; } catch { return 'light'; } });
  useEffect(() => { startHeartbeat(); void purgeOld(); }, []);
  useEffect(() => {
    document.documentElement.dataset.theme = theme;
    try { localStorage.setItem('po-theme', theme); } catch { /* bỏ qua */ }
  }, [theme]);
  const cur = docs.find((d) => d.id === active);
  useEffect(() => {
    location.hash = cur ? cur.app : 'center';
    setWindowTitle(cur ? `${cur.name} – ${APPS[cur.app].name}` : 'P.Office Center');
  }, [cur]);

  const nextName = (app: DocApp, baseName?: string) => {
    const base = baseName ? baseName.replace(/\.[^.]+$/, '') : BLANK[app];
    let n = 1; while (docs.some((d) => d.name === `${base}_${n}${EXT[app]}`)) n++;
    return `${base}_${n}${EXT[app]}`;
  };
  const openInWindow = (d: OpenDoc) => openAppWindow(urlFor(d), `${d.name} – ${APPS[d.app].name}`);
  const openDoc = (app: DocApp, name?: string, file?: OpenedFile, template?: string) => {
    const existing = name && !file && docs.find((d) => d.app === app && d.name === name);
    // tệp trên đĩa khi đã có tài liệu đang mở và chọn "Mỗi tệp một cửa sổ": mở cửa sổ riêng như Word (không đè lên cửa sổ đang soạn)
    if (file?.path && getWinMode() === 'windows' && docs.length > 0) {
      const same = docs.find((d) => d.file?.path === file.path); if (same) { setActive(same.id); return; }
      openAppWindow(`${location.pathname}${location.search}#${app}:${encodeURIComponent(file.name)};p=${encodeURIComponent(file.path)}`, `${file.name} – ${APPS[app].name}`);
      return;
    }
    if (existing) { setActive(existing.id); return; }
    // chế độ xem: không tạo tệp mới, chỉ mở tệp có sẵn và tài liệu mẫu
    if (!file && !(name && isSampleName(name)) && needLicense()) return;
    const tpl = template ? templateById(template) : undefined;
    const d: OpenDoc = { id: newId(), app, name: name ?? (tpl ? nextName(app, tpl.file) : nextName(app)), file, template, sample: !file && !template && !!name && isSampleName(name) };
    if (getWinMode() === 'windows' && docs.length > 0 && !file) { openInWindow(d); return; }
    setDocs((x) => [...x, d]);
    setActive(d.id);
  };
  /** Mở tệp thật: chọn ứng dụng theo đuôi tệp, mỗi tệp một tab */
  const openExternal = async (f: OpenedFile | OpenedFile[]) => {
    if (Array.isArray(f)) { for (const x of f) await openExternal(x); return; } // lần lượt: tệp có mật khẩu thì hỏi xong mới tới tệp sau
    const app = appOfName(f.name);
    if (!app) { notify(`Chưa hỗ trợ định dạng của ${f.name}`); return; }
    if (isMobileApp()) { notify(`Đang mở ${f.name}…`); await new Promise((r) => setTimeout(r, 60)); } // tệp lớn trên điện thoại mất vài giây: báo ngay, kẻo tưởng bị treo
    // tệp có mật khẩu (mở, sửa, khuyên chỉ đọc): hỏi TRƯỚC khi mở tab – bấm Hủy thì không mở gì, như Office
    // (chế độ mỗi tệp một cửa sổ: cửa sổ mới tự đọc tệp và hỏi)
    if (!f.unlocked && !(f.path && getWinMode() === 'windows' && docs.length > 0)) {
      try {
        const r = await unlockFile(f, app);
        if (!r) return;
        f = { ...r.file, unlocked: { prot: r.prot, readOnly: r.readOnly } };
      } catch (e) {
        if (isCfb(new Uint8Array(f.data, 0, Math.min(8, f.data.byteLength)))) { notify(`Không mở được ${f.name}: ${(e as Error).message}`); return; }
      }
    }
    openDoc(app, f.name, f);
  };
  // gõ xong công thức lấy ô ở tab khác: quay về tab đang gõ (sheet/ext-links.ts)
  useEffect(() => { const f = (e: Event) => { const id = (e as CustomEvent<number>).detail; if (docs.some((d) => d.id === id)) setActive(id); }; window.addEventListener('po-show-doc', f); return () => window.removeEventListener('po-show-doc', f); }, [docs]);
  const openAny = async () => openExternal(await openFiles(OPEN_TYPES));
  const openRecent = async (r: Recent) => {
    const open = docs.find((d) => d.name === r.name && d.app === r.app); if (open) { setActive(open.id); return; }
    if (r.path === 'Tài liệu mẫu') { openDoc(r.app, r.name); return; }
    if ((isDesktop() && /^(\/|[A-Za-z]:[\\/]|\\\\)/.test(r.path)) || (isMobileApp() && /^(content:|file:|\/)/.test(r.path))) {
      try { openExternal(await openPath(r.path)); return; } catch { notify(isMobileApp() ? `Android không còn cho P.Office đọc ${r.name} (tệp đã dời, đã xóa hoặc do ứng dụng khác gửi). Chọn lại tệp.` : `Không tìm thấy ${r.path} – tệp có thể đã bị đổi tên hoặc xóa. Chọn lại tệp.`); }
    } else
    notify(`Chọn lại tệp ${r.name} trong hộp thoại mở (trình duyệt không lưu đường dẫn tệp).`);
    const f = await openFile(OPEN_TYPES); if (f) openExternal(f);
  };
  const setDirty = (id: number, dirty: boolean) => setDocs((x) => x.map((d) => (d.id === id && !!d.dirty !== dirty ? { ...d, dirty } : d)));
  const renameDoc = (id: number, name: string) => setDocs((x) => x.map((d) => (d.id === id && d.name !== name ? { ...d, name } : d)));
  // kéo thả tệp vào cửa sổ
  useEffect(() => {
    const over = (e: DragEvent) => { if (e.dataTransfer?.types.includes('Files')) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; } };
    const drop = async (e: DragEvent) => { const fs = Array.from(e.dataTransfer?.files ?? []); if (!fs.length) return; e.preventDefault(); for (const f of fs) await openExternal(await fromDropped(f)); };
    window.addEventListener('dragover', over); window.addEventListener('drop', drop);
    // bản cài đặt: kéo thả từ hệ điều hành có đường dẫn thật → Lưu ghi đè đúng tệp
    const off = onFileDrop((paths) => { void openPaths(paths); });
    return () => { window.removeEventListener('dragover', over); window.removeEventListener('drop', drop); off(); };
  });
  /** Mở các tệp theo đường dẫn (bản cài đặt): kéo thả, bấm đúp tệp trong Finder/Explorer */
  const openPaths = async (paths: string[]) => {
    for (const p of paths) {
      // Android: content://… có khi không có đuôi tệp – nhận loại theo nội dung khi đọc (docName)
      if (!/^content:/.test(p) && !appOfName(p)) { notify(`Chưa hỗ trợ định dạng của ${p}`); continue; }
      try { await openExternal(await openPath(p)); } catch (e) { notify(`Không mở được ${isMobileApp() ? baseName(p) : p}: ${(e as Error)?.message ?? String(e)}`); }
    }
  };
  // vỏ ứng dụng máy tính: menu, tệp do hệ điều hành gửi tới, hỏi khi đóng cửa sổ
  useEffect(() => {
    setOpenPathsHandler((p) => void openPaths(p));
    setMenuHandler((id) => {
      const app = /^new-(writer|sheet|slide)$/.exec(id)?.[1] as DocApp | undefined;
      if (app) openDoc(app);
      else if (id === 'open') void openAny();
      else if (id === 'center') setActive('center');
      else if (id === 'save') sendShortcut('s');
      else if (id === 'save-as') sendShortcut('S', { shift: true });
      else if (id === 'print') sendShortcut('p');
      else if (id === 'zoom-in') window.dispatchEvent(new CustomEvent('po-zoom', { detail: 10 }));
      else if (id === 'zoom-out') window.dispatchEvent(new CustomEvent('po-zoom', { detail: -10 }));
      else if (id === 'zoom-reset') window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' }));
      else if (id === 'ui-zoom-in') stepUiScale(1);
      else if (id === 'ui-zoom-out') stepUiScale(-1);
      else if (id === 'ui-zoom-reset') stepUiScale(0);
      else if (id === 'fullscreen') void toggleFullscreen();
      else if (id === 'about') showAbout();
      else if (id === 'help') showGuide();
      else if (id === 'keys') showKeys();
    });
    return () => { setMenuHandler(undefined); setOpenPathsHandler(undefined); };
  });
  const docsRef = useRef(docs);
  docsRef.current = docs;
  // tệp đã đóng thì bỏ nội dung gốc ngay: nút bấm của lần vẽ trước (danh sách Gần đây…) còn trỏ tới danh sách tab cũ, giữ cả tệp trong bộ nhớ
  const opened = useRef(new Map<number, OpenedFile>());
  useEffect(() => {
    const had = opened.current, now = new Map<number, OpenedFile>(); for (const d of docs) if (d.file) now.set(d.id, d.file);
    opened.current = now;
    const gone = [...had].filter(([id]) => !now.has(id)).map(([, f]) => f);
    const noSheet = !docs.some((d) => d.app === 'sheet');
    if (gone.length) setTimeout(() => { for (const f of gone) if (!docsRef.current.some((d) => d.file === f)) f.data = new ArrayBuffer(0); if (noSheet && !docsRef.current.some((d) => d.app === 'sheet')) dropFormulaCache(); }, 1500);
  }, [docs]);
  const activeRef = useRef(active);
  activeRef.current = active;
  /** Lưu một tài liệu: chuyển tới tab đó, gửi lệnh Lưu (Ctrl+S) rồi chờ đến khi hết dấu "chưa lưu" (tối đa 3 phút – người dùng có thể đang chọn nơi lưu) */
  const saveDoc = async (id: number) => {
    setActive(id);
    await new Promise((r) => setTimeout(r, 80));
    sendShortcut('s');
    for (let i = 0; i < 1800; i++) {
      await new Promise((r) => setTimeout(r, 100));
      const d = docsRef.current.find((x) => x.id === id);
      if (!d || !d.dirty) return true;
    }
    return false;
  };
  /** Hỏi trước khi đóng các tệp chưa lưu (như Word): Lưu / Không lưu / Hủy. Trả về true nếu được phép đóng. */
  const confirmClose = async (ids: number[]) => {
    const dirty: OpenDoc[] = [];
    // chữ, ô đang gõ dở phải được tính là thay đổi: báo từng tài liệu nhận vào rồi mới xét
    window.dispatchEvent(new CustomEvent('po-commit-typing', { detail: ids })); await new Promise((r) => setTimeout(r, 30));
    // cửa sổ khác còn mở cùng tài liệu này (Xem › Cửa sổ mới) thì phần chưa lưu vẫn còn ở đó, không hỏi
    for (const d of docsRef.current.filter((d) => ids.includes(d.id) && d.dirty)) if (!(await twinHolds(d.id))) dirty.push(d);
    if (!dirty.length) return true;
    const one = dirty.length === 1;
    // chế độ xem (vd. mở bản phục hồi): không lưu được, chỉ hỏi có đóng hay không
    if (viewOnly()) {
      const r = await askChoice('Có thay đổi chưa lưu. Cần mã kích hoạt để lưu.', [{ id: 'key', label: 'Nhập mã kích hoạt', primary: true }, { id: 'discard', label: 'Đóng, không lưu' }, { id: 'cancel', label: 'Hủy' }], 'Đóng tệp');
      if (r === 'key') openActivation();
      if (r !== 'discard') twinStay(ids);
      return r === 'discard';
    }
    const ans = await askChoice(
      one ? <>Bạn có muốn lưu các thay đổi của <b>“{dirty[0].name}”</b> không?</> : <>Các tệp sau có thay đổi chưa lưu:<ul>{dirty.map((d) => <li key={d.id}>{raw(d.name)}</li>)}</ul>Bạn có muốn lưu không?</>,
      [{ id: 'save', label: one ? 'Lưu' : 'Lưu tất cả', primary: true }, { id: 'discard', label: 'Không lưu' }, { id: 'cancel', label: 'Hủy' }],
      'Đóng tệp',
    );
    if (ans === 'cancel') { twinStay(ids); return false; }
    if (ans === 'discard') return true;
    for (const d of dirty) if (!(await saveDoc(d.id))) { notify(`“${d.name}” chưa được lưu – chưa đóng.`); twinStay(ids); return false; }
    return true;
  };
  const confirmRef = useRef(confirmClose);
  confirmRef.current = confirmClose;
  useEffect(() => onCloseRequested(() => confirmRef.current(docsRef.current.map((d) => d.id))), []);
  useEffect(() => { void takePendingFiles().then((p) => { if (p.length) void openPaths(p); }); }, []);
  useEffect(() => { if (init.path) void openPaths([init.path]); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => (isDesktop() ? noReload(window) : undefined), []);
  // nhắc khi đóng thẻ trình duyệt còn tệp chưa lưu (chỉ bản web: ở bản cài đặt, beforeunload làm WebView không đóng được cửa sổ)
  useEffect(() => {
    if (isDesktop()) return;
    const bu = (e: BeforeUnloadEvent) => { if (docs.some((d) => d.dirty)) { e.preventDefault(); e.returnValue = ''; } };
    window.addEventListener('beforeunload', bu); return () => window.removeEventListener('beforeunload', bu);
  }, [docs]);
  const closeDoc = async (id: number) => {
    if (!(await confirmClose([id]))) return;
    setDocs((x) => {
      const i = x.findIndex((d) => d.id === id);
      const rest = x.filter((d) => d.id !== id);
      if (active === id) setActive(rest.length ? rest[Math.min(i, rest.length - 1)].id : 'center');
      return rest;
    });
  };
  const closeOthers = async (id: number) => { if (!(await confirmClose(docs.filter((d) => d.id !== id).map((d) => d.id)))) return; setDocs((x) => x.filter((d) => d.id === id)); setActive(id); };
  const closeAll = async () => { if (!(await confirmClose(docs.map((d) => d.id)))) return; setDocs([]); setActive('center'); };
  /** Ghi nội dung hiện tại của một tab (kể cả thay đổi chưa lưu) để cửa sổ khác nhận; trả về mã, null khi không ghi được (đã báo) */
  const packDoc = async (d: OpenDoc): Promise<string | null> => {
    const live = liveDoc(d.id); let token: string | null = null;
    window.dispatchEvent(new CustomEvent('po-commit-typing', { detail: [d.id] })); await new Promise((r) => setTimeout(r, 30));
    try { if (live) token = await putHandoff({ app: d.app, name: d.name, bytes: await live.getBytes(), path: live.path ?? d.file?.path, dirty: !!d.dirty }); }
    catch (e) { notify(`Không chuyển được nội dung “${d.name}” sang cửa sổ khác: ${String(e)}`); return null; }
    if (!token) notify('Không chuyển được tài liệu sang cửa sổ khác (bộ nhớ tạm của trình duyệt bị chặn).');
    return token;
  };
  /** Bỏ tab đã chuyển sang cửa sổ khác – không hỏi lưu */
  const dropDoc = (id: number) => {
    void removeSnapshot(id);
    setDocs((x) => {
      const i = x.findIndex((y) => y.id === id);
      const rest = x.filter((y) => y.id !== id);
      if (activeRef.current === id) setActive(rest.length ? rest[Math.min(i, rest.length - 1)].id : 'center');
      return rest;
    });
  };
  /** Kéo tab thả vào thanh tab của cửa sổ khác. Chuyển hết tab thì cửa sổ này đóng lại */
  const moveOut = async (id: number, at: { x: number; y: number }) => {
    const d = docsRef.current.find((x) => x.id === id); if (!d) return;
    const r = await dropTab(at, () => packDoc(docsRef.current.find((x) => x.id === id) ?? d));
    if (r === 'fail') { notify(`Chưa chuyển được “${d.name}”. Tệp vẫn ở cửa sổ này.`); return; }
    if (r !== 'ok') return;
    const left = docsRef.current.some((x) => x.id !== id);
    dropDoc(id);
    if (!left) closeWindow();
  };
  /** Tách tab ra cửa sổ riêng: chuyển NỘI DUNG HIỆN TẠI (kể cả thay đổi chưa lưu, đường dẫn tệp) sang cửa sổ mới rồi đóng tab ở đây – không hỏi lưu */
  const detach = async (id: number) => {
    const d = docs.find((x) => x.id === id); if (!d) return;
    let token: string | null = null;
    if (liveDoc(id) && !(token = await packDoc(d))) return;
    if (!openAppWindow(urlFor(d) + (token ? ';h=' + token : ''), `${d.name} – ${APPS[d.app].name}`)) { notify('Trình duyệt chặn cửa sổ bật lên.'); return; }
    dropDoc(id);
  };
  /** Mở tài liệu cửa sổ khác chuyển tới (at: vị trí trên thanh tab) */
  const takeDoc = async (token: string, at?: number) => (await takeDocId(token, at)) !== null;
  const takeDocId = async (token: string, at?: number): Promise<number | null> => {
    const hd = await takeHandoff(token); if (!hd) return null;
    const data = hd.bytes.buffer.slice(hd.bytes.byteOffset, hd.bytes.byteOffset + hd.bytes.byteLength) as ArrayBuffer;
    const d: OpenDoc = { id: newId(), app: hd.app, name: hd.name, file: { name: hd.name, data, path: hd.path }, startDirty: hd.dirty };
    if (hd.path) void noteDisk(hd.path);
    setDocs((x) => { const y = [...x]; y.splice(at ?? y.length, 0, d); return y; });
    setActive(d.id);
    return d.id;
  };
  // cửa sổ mở bằng mã chuyển giao: nạp nội dung tài liệu
  useEffect(() => {
    if (!init.handoff) return;
    const ho = init.handoff;
    void takeDoc(ho.token).then((ok) => {
      if (ok) return;
      notify(`Không còn nội dung chuyển giao của “${ho.name}”. Mở lại tệp từ máy nếu cần.`);
      if (ho.name) openDoc(ho.app, ho.name);
    });
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const reorder = (from: number, to: number) => setDocs((x) => { const y = [...x]; const [m] = y.splice(from, 1); y.splice(to, 0, m); return y; });

  // Ctrl+Tab / Ctrl+Shift+Tab chuyển tab tệp; Ctrl+W, Ctrl+F4 đóng tab hiện hành
  useEffect(() => {
    const k = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      if (e.key === 'Tab' && docs.length) {
        e.preventDefault();
        const order: (number | 'center')[] = ['center', ...docs.map((d) => d.id)];
        const i = order.indexOf(active);
        setActive(order[(i + (e.shiftKey ? -1 : 1) + order.length) % order.length]);
      } else if (((e.code === 'KeyW' || e.key === 'w' || e.key === 'W') || e.key === 'F4') && !e.shiftKey && !e.altKey && typeof active === 'number' && !document.querySelector('.dlg, .pop-menu')) { e.preventDefault(); closeDoc(active); } // Ctrl+W / Ctrl+F4 (Ctrl+Shift+W là gạch chân theo từ của Word)
    };
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  });

  /* chuyển thẻ: con trỏ, vùng chọn trở lại đúng chỗ đang làm của tệp đó (như chuyển cửa sổ Word/Excel) – phím tắt, gõ chữ dùng được ngay */
  const place = useRef(new Map<string, { el: HTMLElement; range?: Range }>());
  // tệp đã đóng thì bỏ chỗ nhớ con trỏ, nếu không cả tài liệu vẫn nằm trong bộ nhớ
  useEffect(() => { for (const k of place.current.keys()) if (k !== 'center' && !docs.some((d) => String(d.id) === k)) place.current.delete(k); }, [docs]);
  useEffect(() => {
    const keep = (e: FocusEvent) => {
      const el = e.target as HTMLElement, host = el.closest?.<HTMLElement>('.doc-host'); if (!host || !el.closest('.work-center')) return;
      const sl = window.getSelection(), r = el.isContentEditable && sl?.rangeCount && el.contains(sl.anchorNode) ? sl.getRangeAt(0).cloneRange() : undefined;
      place.current.set(host.dataset.doc!, { el, range: r });
    };
    document.addEventListener('focusin', keep); document.addEventListener('focusout', keep);
    return () => { document.removeEventListener('focusin', keep); document.removeEventListener('focusout', keep); };
  }, []);
  useEffect(() => {
    if (active === 'center') return;
    let n = 0, id = 0;
    const go = () => {
      const now = document.activeElement; if (now && now !== document.body && !now.closest('.doc-tabs, .center')) return;
      const host = document.querySelector<HTMLElement>(`.doc-host[data-doc="${active}"]`), p = place.current.get(String(active));
      const el = p?.el.isConnected ? p.el : host?.querySelector<HTMLElement>('.sheet-scroll:not(.idle) .grid[tabindex="0"]');
      // sổ vừa mở (tệp, tab, cửa sổ mới) chưa dựng xong lưới: chờ, để phím mũi tên, Ctrl+V dùng được ngay không phải bấm vào ô trước
      if (!el && isSheet && n++ < 100) { id = window.setTimeout(go, 100); return; }
      if (!el) { (now as HTMLElement | null)?.blur?.(); return; }
      el.focus({ preventScroll: true });
      if (p?.range && el.isContentEditable && el.contains(p.range.startContainer)) { const sl = window.getSelection()!; sl.removeAllRanges(); sl.addRange(p.range); }
    };
    const isSheet = docsRef.current.find((d) => d.id === active)?.app === 'sheet'; id = window.setTimeout(go, 16);
    return () => clearTimeout(id);
  }, [active]);
  /* Xem song song: tab trong cửa sổ này hoặc các cửa sổ khác */
  const sbs = useSideBySide({
    docs, active, setActive, take: (t) => takeDocId(t),
    pack: async (id) => { const d = docsRef.current.find((x) => x.id === id); return d ? packDoc(d) : null; },
    drop: (id) => { const left = docsRef.current.some((x) => x.id !== id); dropDoc(id); if (!left) closeWindow(); },
    openOther: async () => {
      const was = activeRef.current, fs = await openFiles(OPEN_TYPES); if (!fs.length) return null;
      await openExternal(fs);
      for (let i = 0; i < 20 && activeRef.current === was; i++) await new Promise((r) => setTimeout(r, 50));
      const now = activeRef.current; return typeof now === 'number' && now !== was ? now : null;
    },
  });
  const pair = sbs.pair, twoWriters = !!pair && [pair.l, pair.r].every((i) => docs.find((d) => d.id === i)?.app === 'writer');
  const common = { theme, setTheme, onHome: () => setActive('center') };
  const host = (id: number | 'center', node: React.ReactNode) => {
    const act = active === id, side = !pair ? '' : pair.l === id ? ' sbs-l' : pair.r === id ? ' sbs-r' : '', vis = !act && !!side;
    return (
      <div key={String(id)} className={'doc-host' + (act ? ' act' : '') + (vis ? ' vis' : '') + side} data-doc={String(id)} hidden={!act && !vis} {...({ inert: act || vis ? undefined : '' } as object)}
        onPointerDownCapture={vis ? () => setActive(id) : undefined} onKeyDownCapture={vis ? () => setActive(id) : undefined}>
        <ActiveDocCtx.Provider value={act}><ShownDocCtx.Provider value={act || vis}><ScopeCtx.Provider value={side && twoWriters ? scopeOf(id) : ''}><KeepSel />{node}</ScopeCtx.Provider></ShownDocCtx.Provider></ActiveDocCtx.Provider>
      </div>
    );
  };
  const openApi = { openRecent: (r: Recent) => void openRecent(r), openIn: (dir?: string) => void (async () => openExternal(await openFiles(OPEN_TYPES, dir)))() };
  return (
    <OpenCtx.Provider value={openApi}>
    <SbsCtx.Provider value={sbs.api}>
    <div className={'frame' + (pair ? ' sbs-on ' + sbs.api.dir : '')} style={pair ? { '--sbs-p': sbs.ratio / 100 } as React.CSSProperties : undefined}>
      <DocTabs docs={docs} active={active} setActive={setActive} openDoc={openDoc} openAny={() => void openAny()} closeDoc={closeDoc} closeOthers={closeOthers} closeAll={closeAll} detach={detach} reorder={reorder} moveOut={moveOut} takeDoc={takeDoc} />
      {host('center', <Center open={openDoc} openExternal={openExternal} openRecent={(r) => void openRecent(r)} theme={theme} setTheme={setTheme} />)}
      {docs.map((d) => {
        const props = { ...common, fileName: d.name, initialFile: d.file, onFileName: (n: string) => renameDoc(d.id, n), onDirty: (v: boolean) => setDirty(d.id, v), openExternal, newDoc: (t?: string) => openDoc(d.app, undefined, undefined, t), template: d.template, docId: d.id, sample: !!d.sample, startDirty: d.startDirty };
        return host(d.id, <OpenedDocCtx.Provider value={!!d.file}>{d.app === 'writer' ? <Writer {...props} /> : d.app === 'sheet' ? <Sheet {...props} /> : <Slide {...props} />}</OpenedDocCtx.Provider>);
      })}
      {pair && <SbsFrame pair={pair} dir={sbs.api.dir} active={active} docs={docs} sync={sbs.api.sync} setRatio={sbs.setRatio} onSync={sbs.api.toggleSync} onClose={sbs.endPair} setActive={setActive} />}
      {sbs.dialog}
      <ToastHost />
      <FieldMenu />
      <ChoiceHost />
      <PasswordHost />
      <AboutHost />
      <GuideHost />
      <LicenseHost />
    </div>
    </SbsCtx.Provider>
    </OpenCtx.Provider>
  );
}
