import { useEffect, useMemo, useRef, useState, type ReactNode, type CSSProperties } from 'react';
import {
  Save, Undo2, Redo2, Search, Minus, Square, X, MessageSquare, FileDown, ChevronUp, ChevronDown,
  ArrowLeft, Home, FilePlus2, FolderOpen, Info, Printer, Share2, Settings, LogOut, Sun, Moon,
} from 'lucide-react';
import type { AppMeta, Tab } from './types';
import { RibbonBody, flattenCommands } from './Ribbon';
import { notify } from './ui';
import { isDesktop } from './desktop';
import { useActiveRef, WinModeOpt } from './docs';
import { loadRecent, type Recent } from './recent';

export interface ShellProps {
  meta: AppMeta;
  fileName: string;
  titleNote?: string;
  tabs: Tab[];
  children: ReactNode;
  leftPane?: ReactNode;
  rightPane?: ReactNode;
  belowRibbon?: ReactNode;
  statusLeft: ReactNode;
  statusRight?: ReactNode;
  zoom: number;
  setZoom: (z: number) => void;
  hideChrome?: boolean;
  printPreview: ReactNode;
  printSettings?: ReactNode;
  theme: 'light' | 'dark';
  setTheme: (t: 'light' | 'dark') => void;
  onHome: () => void;
  onUndo?: () => void;
  onRedo?: () => void;
  onComments?: () => void;
  requestTab?: { id: string; n: number };
  /* thao tác tệp thật (khi không truyền thì chỉ mô phỏng) */
  onNew?: () => void;
  onOpen?: () => void;
  onOpenRecent?: (r: Recent) => void;
  onSave?: () => void;
  onSaveAs?: () => void;
  dirty?: boolean;
  /** công tắc Tự lưu trên thanh truy cập nhanh */
  autoSave?: { on: boolean; toggle: () => void; ready: boolean };
  /** in thật / xuất PDF theo bố cục trang (khi không truyền thì chỉ mô phỏng) */
  onPrint?: (mode: 'print' | 'pdf') => void | Promise<unknown>;
  /** mẫu tài liệu ở trang Mới (id → tên); onNewTemplate tạo tài liệu mới từ mẫu */
  templates?: { id: string; name: string }[];
  onNewTemplate?: (id: string) => void;
}

type BsPage = 'home' | 'new' | 'open' | 'info' | 'saveas' | 'print' | 'export' | 'share' | 'options';

export function Shell(p: ShellProps) {
  const activeRef = useActiveRef();
  const [tabId, setTabId] = useState(p.tabs[0].id);
  const [collapsed, setCollapsed] = useState(false);
  const [peek, setPeek] = useState(false);
  const [backstage, setBackstage] = useState<BsPage | null>(null);
  const [query, setQuery] = useState('');
  const [searchOpen, setSearchOpen] = useState(false);
  const [keytips, setKeytips] = useState(false);
  const [saved, setSaved] = useState(true);
  const searchRef = useRef<HTMLInputElement>(null);

  const tab = p.tabs.find((t) => t.id === tabId) ?? p.tabs[0];
  useEffect(() => {
    if (!p.tabs.some((t) => t.id === tabId)) setTabId(p.tabs[0].id);
  }, [p.tabs, tabId]);
  useEffect(() => {
    if (p.requestTab) setTabId(p.requestTab.id);
  }, [p.requestTab]);

  const all = useMemo(() => flattenCommands(p.tabs), [p.tabs]);
  const results = query.trim()
    ? all.filter((x) => (x.cmd.label + ' ' + (x.cmd.tip ?? '')).toLowerCase().includes(query.trim().toLowerCase())).slice(0, 8)
    : [];

  // Ctrl + con lăn chuột: thu phóng vùng làm việc (bước 10%, 25–300%). Cần listener không passive để chặn thu phóng của trình duyệt.
  const wsRef = useRef<HTMLElement>(null);
  const zoomRef = useRef(p.zoom);
  zoomRef.current = p.zoom;
  useEffect(() => {
    const el = wsRef.current;
    if (!el) return;
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      const step = e.deltaY < 0 ? 10 : -10;
      p.setZoom(Math.max(25, Math.min(300, Math.round((zoomRef.current + step) / 10) * 10)));
    };
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => el.removeEventListener('wheel', onWheel);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Phím tắt chung và KeyTips
  useEffect(() => {
    let altAlone = false;
    const down = (e: KeyboardEvent) => {
      if (!activeRef.current) return;
      const k = e.key.toLowerCase();
      if (e.key === 'Alt') {
        altAlone = true;
        return;
      }
      altAlone = false;
      if ((e.ctrlKey || e.metaKey) && (e.key === '0' || e.key === ')')) { e.preventDefault(); p.setZoom(100); return; }
      if (keytips) {
        e.preventDefault();
        setKeytips(false);
        if (k === 'f') setBackstage('home');
        const t = p.tabs.find((t) => t.keytip.toLowerCase() === k);
        if (t) {
          setTabId(t.id);
          setPeek(true);
        }
        return;
      }
      if (e.altKey && k === 'q') {
        e.preventDefault();
        searchRef.current?.focus();
        setSearchOpen(true);
      } else if ((e.ctrlKey || e.metaKey) && k === 's') {
        e.preventDefault();
        if (e.shiftKey && p.onSaveAs) p.onSaveAs(); else if (p.onSave) p.onSave(); else { setSaved(true); notify(`Đã lưu ${p.fileName}`); }
      } else if ((e.ctrlKey || e.metaKey) && k === 'o' && p.onOpen) {
        e.preventDefault();
        p.onOpen();
      } else if ((e.ctrlKey || e.metaKey) && k === 'n' && p.onNew) {
        e.preventDefault();
        p.onNew();
      } else if (e.key === 'F12' && p.onSaveAs) {
        e.preventDefault();
        p.onSaveAs();
      } else if ((e.ctrlKey || e.metaKey) && k === 'p') {
        e.preventDefault();
        setBackstage('print');
      } else if ((e.ctrlKey || e.metaKey) && e.key === 'F1') {
        e.preventDefault();
        setCollapsed((c) => !c);
      } else if (e.key === 'Escape') {
        setBackstage(null);
        setKeytips(false);
      }
    };
    const up = (e: KeyboardEvent) => {
      if (!activeRef.current) return;
      if (e.key === 'Alt' && altAlone) {
        e.preventDefault();
        setKeytips((v) => !v);
      }
    };
    const input = () => { if (activeRef.current) setSaved(false); };
    window.addEventListener('keydown', down);
    window.addEventListener('keyup', up);
    window.addEventListener('input', input);
    return () => {
      window.removeEventListener('keydown', down);
      window.removeEventListener('keyup', up);
      window.removeEventListener('input', input);
    };
  }, [keytips, p.tabs, p.fileName]);

  const style = { '--acc': p.meta.accent, '--soft': p.meta.soft } as CSSProperties;
  const showRibbon = !collapsed || peek;

  return (
    <div className="app" style={style}>
      {/* 1–3. Thanh tiêu đề, thanh truy cập nhanh, ô tìm lệnh */}
      <header className="titlebar">
        <button className="app-logo" title="Về P.Office Center" onClick={p.onHome}>
          {p.meta.short}
        </button>
        <div className="qat">
          {p.autoSave && (
            <button className={'autosave' + (p.autoSave.on ? ' on' : '')} title={p.autoSave.on ? (p.autoSave.ready ? 'Tự lưu: Bật – tự ghi sau mỗi thay đổi' : 'Tự lưu: Bật – sẽ hoạt động sau khi tệp được lưu lên máy') : 'Tự lưu: Tắt'} onClick={p.autoSave.toggle} aria-pressed={p.autoSave.on}>
              <span className="sw"><i /></span> Tự lưu
            </button>
          )}
          <button title="Lưu (Ctrl+S)" onClick={() => { if (p.onSave) p.onSave(); else { setSaved(true); notify(`Đã lưu ${p.fileName}`); } }}>
            <Save size={15} />
          </button>
          <button title="Hoàn tác (Ctrl+Z)" onMouseDown={(e) => e.preventDefault()} onClick={p.onUndo}>
            <Undo2 size={15} />
          </button>
          <button title="Làm lại (Ctrl+Y)" onMouseDown={(e) => e.preventDefault()} onClick={p.onRedo}>
            <Redo2 size={15} />
          </button>
        </div>
        <div className="doc-title">
          {p.fileName}
          {p.titleNote && <b className="title-note"> {p.titleNote}</b>} – {p.meta.name}
          <span className="save-state">{(p.dirty !== undefined ? !p.dirty : saved) ? '· Đã lưu' : '· Chưa lưu'}</span>
        </div>
        <div className="cmd-search">
          <Search size={14} />
          <input
            ref={searchRef}
            value={query}
            placeholder="Tìm lệnh, trợ giúp (Alt+Q)"
            onFocus={() => setSearchOpen(true)}
            onBlur={() => setTimeout(() => setSearchOpen(false), 150)}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && results[0]) {
                results[0].cmd.onClick?.();
                setTabId(results[0].tab.id);
                setQuery('');
                searchRef.current?.blur();
              }
              if (e.key === 'Escape') searchRef.current?.blur();
            }}
          />
          {searchOpen && results.length > 0 && (
            <div className="search-pop">
              {results.map((r) => {
                const I = r.cmd.icon;
                return (
                  <button
                    key={r.tab.id + r.cmd.id}
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      r.cmd.onClick?.();
                      setTabId(r.tab.id);
                      setQuery('');
                      searchRef.current?.blur();
                    }}
                  >
                    {I && <I size={15} />}
                    <span>{r.cmd.label}</span>
                    <small>
                      {r.tab.label} › {r.group.label}
                    </small>
                  </button>
                );
              })}
            </div>
          )}
        </div>
        <button className="theme-btn" title="Giao diện sáng/tối" onClick={() => p.setTheme(p.theme === 'light' ? 'dark' : 'light')}>
          {p.theme === 'light' ? <Moon size={15} /> : <Sun size={15} />}
        </button>
        {/* nút cửa sổ chỉ để minh họa trên web; bản cài đặt dùng nút thật của hệ điều hành */}
        {!isDesktop() && (
          <div className="win-btns" aria-hidden>
            <span><Minus size={15} /></span>
            <span><Square size={12} /></span>
            <span><X size={15} /></span>
          </div>
        )}
      </header>

      {!p.hideChrome && (
        <>
          {/* 4–7. Hàng tab */}
          <nav className="tabs">
            <button className="tab file" onClick={() => setBackstage('home')}>
              Tệp{keytips && <i className="keytip">F</i>}
            </button>
            {p.tabs.map((t) => (
              <button
                key={t.id}
                className={['tab', t.id === tab.id && showRibbon ? 'on' : '', t.contextual ? 'ctx' : ''].join(' ')}
                onClick={() => {
                  setTabId(t.id);
                  if (collapsed) setPeek(t.id !== tab.id || !peek);
                }}
                onDoubleClick={() => setCollapsed((c) => !c)}
              >
                {t.label}
                {keytips && <i className="keytip">{t.keytip}</i>}
              </button>
            ))}
            <div className="tab-actions">
              <button className="pill" onClick={p.onComments ?? (() => notify('Ngăn Nhận xét'))}>
                <MessageSquare size={14} /> Nhận xét
              </button>
              <button className="pill" onClick={() => setBackstage('export')}>
                <FileDown size={14} /> Xuất PDF
              </button>
              <button className="pill" title="Thu gọn/mở Ribbon (Ctrl+F1)" onClick={() => { setCollapsed((c) => !c); setPeek(false); }}>
                {collapsed ? <ChevronDown size={14} /> : <ChevronUp size={14} />}
              </button>
            </div>
          </nav>
          {showRibbon && (
            <div className={collapsed ? 'ribbon-peek' : ''} onClick={() => collapsed && setTimeout(() => setPeek(false), 0)}>
              <RibbonBody tab={tab} />
            </div>
          )}
          {p.belowRibbon}
        </>
      )}

      <main className="workspace" ref={wsRef}>
        {!p.hideChrome && p.leftPane}
        <div className="work-center">{p.children}</div>
        {!p.hideChrome && p.rightPane}
      </main>

      <footer className="statusbar">
        <div className="st-left">{p.statusLeft}</div>
        <div className="st-right">
          {p.statusRight}
          <button className="st-z" onClick={() => p.setZoom(Math.max(25, p.zoom - 10))} title="Thu nhỏ">−</button>
          <input type="range" min={25} max={300} value={p.zoom} onChange={(e) => p.setZoom(+e.target.value)} aria-label="Thu phóng" />
          <button className="st-z" onClick={() => p.setZoom(Math.min(300, p.zoom + 10))} title="Phóng to">+</button>
          <button className="st-pct" onClick={() => p.setZoom(100)} title="Về 100%">{p.zoom}%</button>
        </div>
      </footer>

      {backstage && (
        <Backstage
          page={backstage}
          setPage={setBackstage}
          close={() => setBackstage(null)}
          meta={p.meta}
          fileName={p.fileName}
          printPreview={p.printPreview}
          printSettings={p.printSettings}
          onPrint={p.onPrint}
          templates={p.templates}
          onNewTemplate={p.onNewTemplate}
          onHome={p.onHome}
          theme={p.theme}
          setTheme={p.setTheme}
          onNew={p.onNew} onOpen={p.onOpen} onOpenRecent={p.onOpenRecent} onSaveAs={p.onSaveAs}
        />
      )}
    </div>
  );
}

/* ---------------- Trang Tệp (Backstage) ---------------- */
function Backstage(props: {
  page: BsPage;
  setPage: (p: BsPage) => void;
  close: () => void;
  meta: AppMeta;
  fileName: string;
  printPreview: ReactNode;
  printSettings?: ReactNode;
  onHome: () => void;
  theme: 'light' | 'dark';
  setTheme: (t: 'light' | 'dark') => void;
  onNew?: () => void;
  onOpen?: () => void;
  onOpenRecent?: (r: Recent) => void;
  onSaveAs?: () => void;
  onPrint?: (mode: 'print' | 'pdf') => void | Promise<unknown>;
  templates?: { id: string; name: string }[];
  onNewTemplate?: (id: string) => void;
}) {
  const recentList = loadRecent();
  const [printer, setPrinter] = useState('default');
  const nav: [BsPage, string, typeof Home][] = [
    ['home', 'Trang chủ', Home],
    ['new', 'Mới', FilePlus2],
    ['open', 'Mở', FolderOpen],
    ['info', 'Thông tin', Info],
    ['saveas', 'Lưu thành', Save],
    ['print', 'In', Printer],
    ['export', 'Xuất', FileDown],
    ['share', 'Chia sẻ', Share2],
  ];
  return (
    <div className="backstage">
      <aside className="bs-nav">
        <button className="bs-back" onClick={props.close} title="Quay lại (Esc)">
          <ArrowLeft size={18} />
        </button>
        {nav.map(([id, label, I]) => (
          <button key={id} className={props.page === id ? 'on' : ''} onClick={() => props.setPage(id)}>
            <I size={16} /> {label}
          </button>
        ))}
        <div className="bs-sep" />
        <button onClick={props.onHome}>
          <LogOut size={16} /> Đóng
        </button>
        <button className={props.page === 'options' ? 'on' : ''} onClick={() => props.setPage('options')}>
          <Settings size={16} /> Tùy chọn
        </button>
      </aside>
      <section className="bs-main">
        {(props.page === 'home' || props.page === 'new') && (
          <>
            <h1>{props.page === 'home' ? 'Chào buổi tối' : 'Mới'}</h1>
            <div className="tpl-row">
              {[{ id: '', name: 'Tài liệu trống' }, ...(props.templates ?? [])].map((t, i) => (
                <button key={t.id || 'blank'} className="tpl" data-tpl={t.id} onClick={() => { props.close(); if (i === 0) { if (props.onNew) props.onNew(); else notify('Tạo mới: Tài liệu trống'); } else if (props.onNewTemplate) props.onNewTemplate(t.id); else notify(`Tạo mới: ${t.name}`); }}>
                  <div className={'tpl-thumb' + (i === 0 ? ' blank' : '')}>{i > 0 && <><i /><i /><i /></>}</div>
                  {t.name}
                </button>
              ))}
            </div>
            <h3>Gần đây</h3>
            <table className="recent">
              <tbody>
                {recentList.slice(0, 8).map((r) => (
                  <tr key={r.app + r.name} onClick={() => props.onOpenRecent?.(r)} style={{ cursor: props.onOpenRecent ? 'pointer' : undefined }}>
                    <td>{r.name}</td>
                    <td className="muted">{r.path}</td>
                    <td className="muted">{r.when}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </>
        )}
        {props.page === 'open' && (
          <>
            <h1>Mở</h1>
            <div className="bs-cols">
              <div className="bs-list">
                <button className="on">Gần đây</button>
                <button onClick={() => props.onOpen ? props.onOpen() : notify('Hộp thoại mở tệp (bản dựng sau)')}>Máy tính này</button>
                <button onClick={() => props.onOpen ? props.onOpen() : notify('Hộp thoại mở tệp (bản dựng sau)')}>Duyệt… (Ctrl+O)</button>
              </div>
              <table className="recent">
                <tbody>
                  {recentList.map((r) => (
                    <tr key={r.app + r.name} onClick={() => props.onOpenRecent?.(r)} style={{ cursor: props.onOpenRecent ? 'pointer' : undefined }}><td>{r.name}</td><td className="muted">{r.path}</td><td className="muted">{r.when}</td></tr>
                  ))}
                </tbody>
              </table>
            </div>
          </>
        )}
        {props.page === 'info' && (
          <>
            <h1>Thông tin</h1>
            <div className="info-grid">
              <div>
                <div className="info-card"><b>Bảo vệ tài liệu</b><p>Đặt mật khẩu mở, hạn chế chỉnh sửa, đánh dấu bản cuối cùng.</p></div>
                <div className="info-card"><b>Kiểm tra tài liệu</b><p>Tìm nhận xét, thay đổi chưa xử lý, thuộc tính cá nhân trước khi chia sẻ.</p></div>
                <div className="info-card"><b>Phiên bản</b><p>Các bản tự lưu cục bộ trong 7 ngày gần nhất.</p></div>
              </div>
              <dl className="props">
                <dt>Tên tệp</dt><dd>{props.fileName}</dd>
                <dt>Tác giả</dt><dd>Người dùng</dd>
                <dt>Ứng dụng</dt><dd>{props.meta.name}</dd>
                <dt>Sửa lần cuối</dt><dd>Hôm nay</dd>
              </dl>
            </div>
          </>
        )}
        {props.page === 'print' && (
          <div className="print-page">
            <div className="print-settings">
              <h1>In</h1>
              <button className="btn primary big-print" onClick={() => { if (props.onPrint) { props.close(); void props.onPrint(printer === 'pdf' ? 'pdf' : 'print'); } else notify('Đã gửi lệnh in tới máy in mặc định'); }}>
                <Printer size={18} /> In
              </button>
              <label className="field">Máy in <select value={printer} onChange={(e) => setPrinter(e.target.value)}><option value="default">Máy in hệ thống (chọn trong hộp thoại in)</option><option value="pdf">Lưu thành PDF</option></select></label>
              <p className="muted small">Số bản, in hai mặt, theo bộ: chọn trong hộp thoại in của hệ điều hành.</p>
              {props.printSettings}
            </div>
            <div className="print-preview">{props.printPreview}</div>
          </div>
        )}
        {props.page === 'export' && (
          <>
            <h1>Xuất</h1>
            <div className="info-card wide">
              <b>Tạo tài liệu PDF</b>
              <p>Dựng PDF từ đúng bố cục trang đang hiển thị (khổ giấy, lề, đầu/chân trang). Hộp thoại in của hệ thống mở ra: chọn “Lưu thành PDF” rồi đặt tên tệp.</p>
              <button className="btn primary" onClick={() => { if (props.onPrint) { props.close(); void props.onPrint('pdf'); } else notify('Đã xuất PDF (bản dựng giao diện)'); }}>Xuất PDF</button>
            </div>
            <div className="info-card wide"><b>Đổi định dạng tệp</b><p>DOCX, DOTX, RTF, TXT · XLSX, CSV · PPTX, PNG/JPG.</p></div>
          </>
        )}
        {props.page === 'saveas' && (
          <>
            <h1>Lưu thành</h1>
            <p className="muted">Chọn nơi lưu và tên tệp trong hộp thoại của hệ điều hành.</p>
            <button className="btn primary" onClick={() => { props.close(); if (props.onSaveAs) props.onSaveAs(); else notify('Đã lưu'); }}>Lưu thành… (F12)</button>
          </>
        )}
        {props.page === 'share' && (
          <>
            <h1>Chia sẻ</h1>
            <p>Gửi tệp qua ứng dụng thư mặc định dưới dạng tệp đính kèm hoặc PDF (P2).</p>
          </>
        )}
        {props.page === 'options' && (
          <>
            <h1>Tùy chọn</h1>
            <div className="opt-row">
              <span>Giao diện</span>
              <div className="seg">
                <button className={props.theme === 'light' ? 'on' : ''} onClick={() => props.setTheme('light')}><Sun size={14} /> Sáng</button>
                <button className={props.theme === 'dark' ? 'on' : ''} onClick={() => props.setTheme('dark')}><Moon size={14} /> Tối</button>
              </div>
            </div>
            <WinModeOpt />
            <div className="opt-row"><span>Ngôn ngữ giao diện</span><select><option>Tiếng Việt</option><option>English</option></select></div>
            <div className="opt-row"><span>Tự động lưu mỗi</span><select><option>30 giây</option><option>1 phút</option><option>5 phút</option></select></div>
            <div className="opt-row"><span>Kiểm tra chính tả khi gõ</span><input type="checkbox" defaultChecked /></div>
          </>
        )}
      </section>
    </div>
  );
}
