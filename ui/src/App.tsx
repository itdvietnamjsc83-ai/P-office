import { useEffect, useState } from 'react';
import Center from './apps/Center';
import Writer from './apps/Writer';
import Sheet from './apps/Sheet';
import Slide from './apps/Slide';
import { ToastHost } from './shell/ui';
import type { AppId } from './shell/types';

export default function App() {
  const [app, setApp] = useState<AppId>(() => { const h = location.hash.slice(1); return (['center', 'writer', 'sheet', 'slide'].includes(h) ? h : 'center') as AppId; });
  const [theme, setTheme] = useState<'light' | 'dark'>(() => { try { return (localStorage.getItem('po-theme') as 'light' | 'dark') || 'light'; } catch { return 'light'; } });
  useEffect(() => {
    document.documentElement.dataset.theme = theme;
    try { localStorage.setItem('po-theme', theme); } catch { /* bỏ qua */ }
  }, [theme]);
  useEffect(() => {
    location.hash = app;
  }, [app]);
  const common = { theme, setTheme, onHome: () => setApp('center') };
  return (
    <>
      {app === 'center' && <Center open={setApp} theme={theme} setTheme={setTheme} />}
      {app === 'writer' && <Writer {...common} />}
      {app === 'sheet' && <Sheet {...common} />}
      {app === 'slide' && <Slide {...common} />}
      <ToastHost />
    </>
  );
}
