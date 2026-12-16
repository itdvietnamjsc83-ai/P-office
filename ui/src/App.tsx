import { useEffect, useRef, useState } from 'react';
import Center from './apps/Center';
import { templateById } from './apps/writer/templates';
import { purgeOld, startHeartbeat } from './shell/recovery';
import Writer from './apps/Writer';
import Sheet from './apps/Sheet';
import Slide from './apps/Slide';
import { ToastHost } from './shell/ui';
import { DocTabs, type DocApp, type OpenDoc } from './shell/DocTabs';
import { ActiveDocCtx, getWinMode } from './shell/docs';
import { fromDropped, openFile, openPath, FT, type OpenedFile } from './shell/files';
import { askConfirm, isDesktop, onCloseRequested, onFileDrop, openAppWindow, sendShortcut, setMenuHandler, setOpenPathsHandler, setWindowTitle, takePendingFiles, toggleFullscreen, zoomWindow } from './shell/desktop';
import { appOfName, type Recent } from './shell/recent';
import { notify } from './shell/ui';
import { APPS } from './shell/types';

const EXT: Record<DocApp, string> = { writer: '.docx', sheet: '.xlsx', slide: '.pptx' };
const DEMO: Record<DocApp, string> = { writer: 'Ke_hoach_2026.docx', sheet: 'Du_toan_2026.xlsx', slide: 'Bao_cao_tong_ket.pptx' };
const isApp = (h: string): h is DocApp => ['writer', 'sheet', 'slide'].includes(h);
let seq = 1;
const newId = () => Date.now() * 10 + (seq++ % 10);

/** Đọc #app hoặc #app:Ten_tep để mở ngay (dùng khi tách tệp ra cửa sổ riêng). */
function fromHash(): { docs: OpenDoc[]; active: number | 'center' } {
  const [h, nm] = location.hash.slice(1).split(':');
  if (!isApp(h)) return { docs: [], active: 'center' };
  const d = { id: newId(), app: h, name: nm ? decodeURIComponent(nm) : DEMO[h] };
  return { docs: [d], active: d.id };
}
const urlFor = (d: OpenDoc) => `${location.pathname}${location.search}#${d.app}:${encodeURIComponent(d.name)}`;

export default function App() {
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
    if (!baseName && !docs.some((d) => d.app === app && d.name === DEMO[app])) return DEMO[app];
    const base = baseName ? baseName.replace(/\.[^.]+$/, '') : 'Tai_lieu';
    let n = 1; while (docs.some((d) => d.name === `${base}_${n}${EXT[app]}`)) n++;
    return `${base}_${n}${EXT[app]}`;
  };
  const openInWindow = (d: OpenDoc) => openAppWindow(urlFor(d), `${d.name} – ${APPS[d.app].name}`);
  const openDoc = (app: DocApp, name?: string, file?: OpenedFile, template?: string) => {
    const existing = name && !file && docs.find((d) => d.app === app && d.name === name);
    if (existing) { setActive(existing.id); return; }
    const tpl = template ? templateById(template) : undefined;
    const d: OpenDoc = { id: newId(), app, name: name ?? (tpl ? nextName(app, tpl.file) : nextName(app)), file, template };
    if (getWinMode() === 'windows' && docs.length > 0 && !file) { openInWindow(d); return; }
    setDocs((x) => [...x, d]);
    setActive(d.id);
  };
  /** Mở tệp thật: chọn ứng dụng theo đuôi tệp, mỗi tệp một tab */
  const openExternal = (f: OpenedFile) => {
    const app = appOfName(f.name);
    if (!app) { notify(`Chưa hỗ trợ định dạng của ${f.name}`); return; }
    openDoc(app, f.name, f);
  };
  const openAny = async () => { const f = await openFile([FT.xlsx, FT.docx, FT.pptx]); if (f) openExternal(f); };
  const openRecent = async (r: Recent) => {
    const open = docs.find((d) => d.name === r.name && d.app === r.app); if (open) { setActive(open.id); return; }
    if (r.path === 'Tài liệu mẫu') { openDoc(r.app, r.name); return; }
    if (isDesktop() && /^(\/|[A-Za-z]:[\\/]|\\\\)/.test(r.path)) {
      try { openExternal(await openPath(r.path)); return; } catch { notify(`Không tìm thấy ${r.path} – tệp có thể đã bị đổi tên hoặc xóa. Chọn lại tệp.`); }
    } else
    notify(`Chọn lại tệp ${r.name} trong hộp thoại mở (trình duyệt không lưu đường dẫn tệp).`);
    const f = await openFile([FT.xlsx, FT.docx, FT.pptx]); if (f) openExternal(f);
  };
  const setDirty = (id: number, dirty: boolean) => setDocs((x) => x.map((d) => (d.id === id && !!d.dirty !== dirty ? { ...d, dirty } : d)));
  const renameDoc = (id: number, name: string) => setDocs((x) => x.map((d) => (d.id === id && d.name !== name ? { ...d, name } : d)));
  // kéo thả tệp vào cửa sổ
  useEffect(() => {
    const over = (e: DragEvent) => { if (e.dataTransfer?.types.includes('Files')) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; } };
    const drop = async (e: DragEvent) => { const fs = Array.from(e.dataTransfer?.files ?? []); if (!fs.length) return; e.preventDefault(); for (const f of fs) openExternal(await fromDropped(f)); };
    window.addEventListener('dragover', over); window.addEventListener('drop', drop);
    // bản cài đặt: kéo thả từ hệ điều hành có đường dẫn thật → Lưu ghi đè đúng tệp
    const off = onFileDrop((paths) => { void openPaths(paths); });
    return () => { window.removeEventListener('dragover', over); window.removeEventListener('drop', drop); off(); };
  });
  /** Mở các tệp theo đường dẫn (bản cài đặt): kéo thả, bấm đúp tệp trong Finder/Explorer */
  const openPaths = async (paths: string[]) => {
    for (const p of paths) {
      if (!appOfName(p)) { notify(`Chưa hỗ trợ định dạng của ${p}`); continue; }
      try { openExternal(await openPath(p)); } catch (e) { notify(`Không mở được ${p}: ${String(e)}`); }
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
      else if (id === 'zoom-in') zoomWindow(0.1);
      else if (id === 'zoom-out') zoomWindow(-0.1);
      else if (id === 'zoom-reset') zoomWindow('reset');
      else if (id === 'fullscreen') void toggleFullscreen();
      else if (id === 'about') notify(`P.Office ${__APP_VERSION__} – Writer, Sheet, Slide. Bản chạy thử, chưa cấp phép bản quyền.`);
    });
    return () => { setMenuHandler(undefined); setOpenPathsHandler(undefined); };
  });
  const docsRef = useRef(docs);
  docsRef.current = docs;
  useEffect(() => onCloseRequested(() => docsRef.current.filter((d) => d.dirty).map((d) => d.name)), []);
  useEffect(() => { void takePendingFiles().then((p) => { if (p.length) void openPaths(p); }); }, []);
  // nhắc khi đóng cửa sổ còn tệp chưa lưu
  useEffect(() => {
    const bu = (e: BeforeUnloadEvent) => { if (docs.some((d) => d.dirty)) { e.preventDefault(); e.returnValue = ''; } };
    window.addEventListener('beforeunload', bu); return () => window.removeEventListener('beforeunload', bu);
  }, [docs]);
  const closeDoc = async (id: number) => {
    const d = docs.find((x) => x.id === id);
    if (d?.dirty && !(await askConfirm(`“${d.name}” có thay đổi chưa lưu. Đóng và bỏ thay đổi?`, 'Đóng không lưu', 'Quay lại'))) return;
    setDocs((x) => {
      const i = x.findIndex((d) => d.id === id);
      const rest = x.filter((d) => d.id !== id);
      if (active === id) setActive(rest.length ? rest[Math.min(i, rest.length - 1)].id : 'center');
      return rest;
    });
  };
  const closeOthers = (id: number) => { setDocs((x) => x.filter((d) => d.id === id)); setActive(id); };
  const closeAll = () => { setDocs([]); setActive('center'); };
  const detach = (id: number) => { const d = docs.find((x) => x.id === id); if (!d) return; openInWindow(d); closeDoc(id); };
  const reorder = (from: number, to: number) => setDocs((x) => { const y = [...x]; const [m] = y.splice(from, 1); y.splice(to, 0, m); return y; });

  // Ctrl+Tab / Ctrl+Shift+Tab chuyển tab tệp; Ctrl+W đóng tab hiện hành
  useEffect(() => {
    const k = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      if (e.key === 'Tab' && docs.length) {
        e.preventDefault();
        const order: (number | 'center')[] = ['center', ...docs.map((d) => d.id)];
        const i = order.indexOf(active);
        setActive(order[(i + (e.shiftKey ? -1 : 1) + order.length) % order.length]);
      } else if ((e.key === 'w' || e.key === 'W') && typeof active === 'number' && !document.querySelector('.dlg, .pop-menu')) { e.preventDefault(); closeDoc(active); }
    };
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  });

  const common = { theme, setTheme, onHome: () => setActive('center') };
  const host = (id: number | 'center', node: React.ReactNode) => (
    <div key={String(id)} className="doc-host" hidden={active !== id} {...({ inert: active !== id ? '' : undefined } as object)}>
      <ActiveDocCtx.Provider value={active === id}>{node}</ActiveDocCtx.Provider>
    </div>
  );
  return (
    <div className="frame">
      <DocTabs docs={docs} active={active} setActive={setActive} openDoc={openDoc} openAny={() => void openAny()} closeDoc={closeDoc} closeOthers={closeOthers} closeAll={closeAll} detach={detach} reorder={reorder} />
      {host('center', <Center open={openDoc} openExternal={openExternal} openRecent={(r) => void openRecent(r)} theme={theme} setTheme={setTheme} />)}
      {docs.map((d) => {
        const props = { ...common, fileName: d.name, initialFile: d.file, onFileName: (n: string) => renameDoc(d.id, n), onDirty: (v: boolean) => setDirty(d.id, v), openExternal, newDoc: (t?: string) => openDoc(d.app, undefined, undefined, t), template: d.template, docId: d.id };
        return host(d.id, d.app === 'writer' ? <Writer {...props} /> : d.app === 'sheet' ? <Sheet {...props} /> : <Slide {...props} />);
      })}
      <ToastHost />
    </div>
  );
}
