import { useEffect, useState } from 'react';
import Center from './apps/Center';
import Writer from './apps/Writer';
import Sheet from './apps/Sheet';
import Slide from './apps/Slide';
import { ToastHost } from './shell/ui';
import { DocTabs, type DocApp, type OpenDoc } from './shell/DocTabs';
import { ActiveDocCtx, getWinMode } from './shell/docs';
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
  useEffect(() => {
    document.documentElement.dataset.theme = theme;
    try { localStorage.setItem('po-theme', theme); } catch { /* bỏ qua */ }
  }, [theme]);
  const cur = docs.find((d) => d.id === active);
  useEffect(() => {
    location.hash = cur ? cur.app : 'center';
    document.title = cur ? `${cur.name} – ${APPS[cur.app].name}` : 'P.Office Center';
  }, [cur]);

  const nextName = (app: DocApp) => {
    if (!docs.some((d) => d.app === app && d.name === DEMO[app])) return DEMO[app];
    let n = 1; while (docs.some((d) => d.name === `Tai_lieu_${n}${EXT[app]}`)) n++;
    return `Tai_lieu_${n}${EXT[app]}`;
  };
  const openInWindow = (d: OpenDoc) => window.open(urlFor(d), '_blank', 'popup=yes,width=1280,height=820');
  const openDoc = (app: DocApp, name?: string) => {
    const existing = name && docs.find((d) => d.app === app && d.name === name);
    if (existing) { setActive(existing.id); return; }
    const d: OpenDoc = { id: newId(), app, name: name ?? nextName(app) };
    if (getWinMode() === 'windows' && docs.length > 0) { openInWindow(d); return; }
    setDocs((x) => [...x, d]);
    setActive(d.id);
  };
  const closeDoc = (id: number) => {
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
      <DocTabs docs={docs} active={active} setActive={setActive} openDoc={openDoc} closeDoc={closeDoc} closeOthers={closeOthers} closeAll={closeAll} detach={detach} reorder={reorder} />
      {host('center', <Center open={openDoc} theme={theme} setTheme={setTheme} />)}
      {docs.map((d) => host(d.id,
        d.app === 'writer' ? <Writer {...common} fileName={d.name} /> : d.app === 'sheet' ? <Sheet {...common} fileName={d.name} /> : <Slide {...common} fileName={d.name} />,
      ))}
      <ToastHost />
    </div>
  );
}
