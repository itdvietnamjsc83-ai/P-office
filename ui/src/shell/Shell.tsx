import { raw, rawA } from '../i18n/raw';
import { SaveBar } from './save-progress';
import { noteZoomPoint } from './zoom-point';
import { lang, saveLang, savedLang } from '../i18n/core';
import { Fragment, useContext, useEffect, useLayoutEffect, useMemo, useRef, useState, type ReactNode, type CSSProperties } from 'react';
import { DevInfo, showAbout } from './DevInfo';
import { useSpellAsType } from './spellpref';
import {
  Save, Undo2, Redo2, Search, Minus, Square, X, MessageSquare, FileDown, ChevronUp, ChevronDown,
  ArrowLeft, Home, FilePlus2, FolderOpen, Info, Printer, Share2, Settings, LogOut, Sun, Moon,
  Clock, Monitor, Pin, PinOff, Folder, FileText, Sheet as SheetIc, Presentation, ZoomIn,
} from 'lucide-react';
import type { AppMeta, Tab } from './types';
import { RibbonBody, TouchRow, flattenCommands } from './Ribbon';
import { notify } from './ui';
import { needLicense, useViewOnly, viewTabs } from './license';
import { LicenseBanner } from './LicenseUi';
import { attachShortcuts } from './shortcuts';
import { canUiScale, isDesktop, listPrinters, sendShortcut, setUiScale, stepUiScale, uiScale, UI_SCALES } from './desktop';
import { SharePage, shareFile, sharePdf, type ShareSrc } from './share';
import { fitZoom, installLongPress, isTouchApp, installTouchDrag, installTouchSelect, useFormFactor } from './formfactor';
import { PrintOptsCtx, PrintPanel, type PrinterInfo } from './PrintPanel';
import { PreviewZoom } from './PreviewZoom';
import { loadPrintOpts, savePrintOpts, type PrintOpts } from './print-opts';
import { createPortal } from 'react-dom';
import { FocusRead } from './focus-read';
import { KbLock } from './kb-lock';
import { ActiveDocCtx, OpenedDocCtx, OpenCtx, useActiveRef, WinModeOpt, HoldOpt } from './docs';
import { loadRecent, saveRecent, type Recent, placeOf } from './recent';
import { ProtectCard, type FileProtApi } from './FileProtUi';
import { recEvery, setRecEvery } from './recovery';
import { fmtDate, fmtSize, setUserName, userName, type DocProps, type DocPropsState } from './docprops';

export interface ShellProps {
  meta: AppMeta;
  fileName: string;
  titleNote?: string;
  /** đang đọc tệp vào: che vùng soạn và chưa nhận phím, để phím gõ sớm không rơi vào trang trống hay hoàn tác mất nội dung tệp */
  loading?: boolean;
  tabs: Tab[];
  children: ReactNode;
  leftPane?: ReactNode;
  rightPane?: ReactNode;
  belowRibbon?: ReactNode;
  statusLeft: ReactNode;
  statusRight?: ReactNode;
  /** bấm chuột phải thanh trạng thái (Sheet: Tùy chỉnh thanh trạng thái như Excel) */
  onStatusMenu?: (e: React.MouseEvent) => void;
  zoom: number;
  setZoom: (z: number) => void;
  /** vùng xem đang nhận thu phóng (Chia đôi); onZoomAt: Ctrl + con lăn bắt đầu ở đâu */
  zoomKey?: string;
  onZoomAt?: (at: Element) => void;
  /** bề rộng tự nhiên của trang (px ở 100%) và mức thu phóng mặc định: gập/mở máy gập, xoay màn hình thì thu phóng lại cho vừa */
  fit?: { width: number; def: number };
  /** mức thu phóng vừa bề rộng màn hình do ứng dụng tự tính (Sheet: các cột có dữ liệu) */
  fitTo?: (width: number) => number;
  hideChrome?: boolean;
  /** Chế độ tập trung: trên máy cảm ứng chỉ để đọc, bỏ cả hàng thẻ tệp và thanh trạng thái (focus-read.tsx) */
  zen?: boolean;
  /** thoát chế độ tập trung bằng Esc; phím khác của bàn phím rời (Slide: chuyển trang); nền tối thì chữ giờ, pin phải sáng */
  onZenExit?: () => void;
  onZenKey?: (e: KeyboardEvent) => void;
  zenDark?: boolean;
  printPreview: ReactNode;
  printSettings?: ReactNode;
  theme: 'light' | 'dark';
  setTheme: (t: 'light' | 'dark') => void;
  onHome: () => void;
  onUndo?: () => void;
  onRedo?: () => void;
  /** trạng thái nút Hoàn tác/Làm lại (bỏ trống = luôn bật) */
  canUndo?: boolean;
  canRedo?: boolean;
  onComments?: () => void;
  /** nút nổi bật trước Nhận xét (Slide: Trình chiếu) */
  tabAction?: ReactNode;
  requestTab?: { id: string; n: number };
  /** mở một trang của Tệp (vd. In – nút Xem trước khi in trong Thiết lập trang); đổi n để mở lại */
  requestPage?: { page: BsPage; n: number };
  /* thao tác tệp thật (khi không truyền thì chỉ mô phỏng) */
  onNew?: () => void;
  onOpen?: () => void;
  onOpenRecent?: (r: Recent) => void;
  onSave?: () => void;
  onSaveAs?: () => void;
  /** Tệp › Chia sẻ: nội dung tệp như khi Lưu */
  share?: ShareSrc;
  dirty?: boolean;
  /** công tắc Tự lưu trên thanh truy cập nhanh */
  autoSave?: { on: boolean; toggle: () => void; ready: boolean };
  /** in thật / xuất PDF theo bố cục trang (khi không truyền thì chỉ mô phỏng) */
  onPrint?: (mode: 'print' | 'pdf', opts?: PrintOpts) => void | Promise<unknown>;
  /** bảng In có lựa chọn "Trang hiện tại" */
  printCur?: boolean;
  /** mẫu tài liệu ở trang Mới (id → tên); onNewTemplate tạo tài liệu mới từ mẫu */
  templates?: { id: string; name: string }[];
  /** lệnh xuất sang định dạng khác của từng ứng dụng */
  exports?: { label: string; hint: string; run: () => void }[];
  onNewTemplate?: (id: string) => void;
  /** Tệp › Thông tin: thuộc tính tệp (sửa/xóa được, ghi vào tệp khi lưu) và số liệu thống kê */
  docInfo?: DocInfo;
  /** bảo vệ tệp: mật khẩu mở/sửa, chỉ đọc (Tệp › Thông tin, Lưu thành › Tùy chọn chung) */
  fileProt?: FileProtApi;
}
export type DocInfo = { st: DocPropsState; stats: [string, string][]; path?: string; onTitle?: (t: string) => void; onInspect?: () => InspectItem[] };
/** một mục Kiểm tra tài liệu tìm thấy; run: xử lý ngay (Xóa, Chấp nhận, Hiện lại) */
export type InspectItem = { label: string; act?: string; run?: () => void };

const withoutExt = (n: string) => n.replace(/\.(docx?|docm|xlsx?|xlsm|pptx?|pptm|csv|txt)$/i, '');
export type BsPage = 'home' | 'new' | 'open' | 'info' | 'saveas' | 'print' | 'export' | 'share' | 'options';

const ask = () => { needLicense(); };
/** chế độ xem (chưa có giấy phép): lệnh sửa mờ đi, Lưu và Mới mở hộp nhập mã */
const forView = (p: ShellProps): ShellProps => ({
  ...p, tabs: viewTabs(p.tabs, p.meta.id), onUndo: undefined, onRedo: undefined, canUndo: false, canRedo: false, autoSave: undefined, fileProt: undefined,
  onSave: ask, onSaveAs: ask, onNew: ask, onNewTemplate: ask, exports: undefined, docInfo: p.docInfo && { ...p.docInfo, onInspect: undefined },
});
export function Shell(p0: ShellProps) {
  const view = useViewOnly();
  const p = view ? forView(p0) : p0;
  const activeRef = useActiveRef();
  const [tabId, setTabId] = useState(p.tabs[0].id);
  const [collapsed, setCollapsed] = useState(false);
  const [peek, setPeek] = useState(false);
  const peekRef = useRef<HTMLDivElement>(null);
  // Ribbon nổi: bấm ra ngoài (tài liệu, mục trong menu thả xuống) hoặc Esc thì thu lại
  useEffect(() => {
    if (!peek) return;
    const onClick = (e: MouseEvent) => {
      const t = e.target as HTMLElement;
      if (peekRef.current?.contains(t) || t.closest('nav.tabs')) return;
      setTimeout(() => setPeek(false), 0);
    };
    const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') setPeek(false); };
    const tm = setTimeout(() => { window.addEventListener('click', onClick); window.addEventListener('keydown', onKey); });
    return () => { clearTimeout(tm); window.removeEventListener('click', onClick); window.removeEventListener('keydown', onKey); };
  }, [peek]);
  const [backstage, setBackstage] = useState<BsPage | null>(null);
  // Bản di động (Mục 7.10): điện thoại / màn ngoài máy gập dùng thanh lệnh dưới đáy + bảng lệnh trượt lên thay cho Ribbon
  const { ff, posture } = useFormFactor();
  const phone = ff === 'phone';
  const [sheet, setSheet] = useState(false);
  useEffect(() => { if (!phone) setSheet(false); }, [phone]);
  // màn trong máy gập / máy tính bảng (dự thảo 3.20): một hàng thẻ + một hàng lệnh lớn, nút Thêm mở đủ lệnh của thẻ;
  // gập nửa máy (Flex Mode) thì bảng đủ lệnh luôn mở ở nửa dưới
  const touch = ff !== 'desktop';
  const tablet = ff === 'tablet';
  const half = tablet && posture === 'half';
  const [more, setMore] = useState(false);
  useEffect(() => { if (!tablet) setMore(false); }, [tablet]);
  const tbarRef = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!more) return;
    const onDown = (e: PointerEvent) => {
      const t = e.target as HTMLElement;
      if (tbarRef.current?.contains(t) || t.closest('.menu, .pop-menu, .ctx-menu, .dropdown, [role="menu"], .dlg, .modal')) return;
      setMore(false);
    };
    const tm = setTimeout(() => window.addEventListener('pointerdown', onDown));
    return () => { clearTimeout(tm); window.removeEventListener('pointerdown', onDown); };
  }, [more]);
  // cỡ giao diện trên di động: nút A−/A+ riêng (không đổi bằng thao tác chạm); chỉ phóng phần khung app, không phóng tài liệu
  const [ui, setUi] = useState(uiScale());
  useEffect(() => { const on = () => setUi(uiScale()); window.addEventListener('po-ui-scale', on); return () => window.removeEventListener('po-ui-scale', on); }, []);
  const stepUi = (d: 1 | -1) => {
    const i = TOUCH_UI.findIndex((x) => x >= ui);
    const cur = i < 0 ? TOUCH_UI.length - 1 : i;
    setUiScale(TOUCH_UI[Math.max(0, Math.min(TOUCH_UI.length - 1, TOUCH_UI[cur] === ui ? cur + d : d > 0 ? cur : cur - 1))]);
  };
  /* Cỡ giao diện không được làm khung app tràn khỏi màn hình (góp ý 20/12/2026): sau mỗi lần đổi cỡ hoặc đổi màn hình (gập/mở, xoay)
     đo thanh tiêu đề, thanh trạng thái có bị đẩy ra ngoài không và phần khung chiếm quá nửa chiều cao không – tràn thì lùi về cỡ vừa,
     nút A+ khóa ở cỡ lớn nhất vừa màn hình */
  const appRef = useRef<HTMLDivElement>(null);
  const [uiCap, setUiCap] = useState(Infinity);
  const [fitTick, setFitTick] = useState(0); // đổi màn hình (gập/mở, xoay) → đo lại
  const uiFits = () => {
    const a = appRef.current;
    if (!a || !a.offsetWidth) return true; // tài liệu ở tab ẩn: không đo
    const q = (sel: string) => a.querySelector<HTMLElement>(':scope > ' + sel) ?? a.querySelector<HTMLElement>(sel);
    // thanh trạng thái: phần trái (trang, số từ) được co; tràn khi phần phải (chế độ xem, cỡ giao diện) không còn chỗ
    const sb = q('.statusbar'), sr = sb?.querySelector<HTMLElement>('.st-right');
    const sl = sb?.querySelector<HTMLElement>('.st-left');
    const over = (!!sb && !!sr && sb.offsetWidth > 0 && sr.getBoundingClientRect().right > sb.getBoundingClientRect().right + 1)
      || (!!sl && sl.offsetWidth > 0 && sl.scrollWidth > sl.clientWidth + 1) // số trang, số từ phải đọc được hết
      || ['.titlebar', '.statusbar'].some((sel) => { const e = q(sel); return !!e && e.offsetWidth > 0 && e.scrollWidth > e.clientWidth + 1; });
    const chromeH = ['.titlebar', '.t-tabs', '.t-bar', '.statusbar', '.m-bar'].reduce((h, sel) => h + (q(sel)?.getBoundingClientRect().height ?? 0), 0);
    return !over && chromeH <= window.innerHeight * 0.5;
  };
  useLayoutEffect(() => {
    // chỉ lùi cỡ người dùng đã phóng to; không tự thu nhỏ dưới 100% (cỡ giao diện chỉ đổi khi người dùng đổi)
    if (!touch || ui <= 100 || uiFits()) return;
    const lower = [...TOUCH_UI].reverse().find((x) => x < ui && x >= 100) ?? 100; // một nấc; còn tràn thì lần đo sau lùi tiếp
    setUiCap(ui);
    setUiScale(lower);
    setUi(lower);
    notify(`Cỡ giao diện lớn nhất vừa màn hình này là ${lower}%.`);
  }, [ui, ff, touch, fitTick]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (!touch) return;
    let t = 0;
    const on = () => { clearTimeout(t); t = window.setTimeout(() => { setUiCap(Infinity); setFitTick((n) => n + 1); }, 150); };
    window.addEventListener('resize', on);
    return () => { clearTimeout(t); window.removeEventListener('resize', on); };
  }, [touch]);
  const zLabel = p.meta.id === 'sheet' ? 'Trang tính' : p.meta.id === 'slide' ? 'Trang chiếu' : 'Tài liệu';
  /** mức vừa màn hình: Sheet tự tính theo cột có dữ liệu; Slide ở màn trong trừ bề rộng dải trang thu nhỏ */
  const fitNow = () => {
    if (p.fitTo) return p.fitTo(wsRef.current?.clientWidth || window.innerWidth);
    if (!p.fit) return 100;
    const side = ff === 'tablet' ? wsRef.current?.querySelector<HTMLElement>('.pane.left.thumbs')?.offsetWidth ?? 0 : 0;
    return fitZoom(p.fit.width, p.fit.def, ff, side);
  };
  const docActive = useContext(ActiveDocCtx), docOpened = useContext(OpenedDocCtx);
  const [touchSlot, setTouchSlot] = useState<HTMLElement | null>(null);
  useLayoutEffect(() => { setTouchSlot(touch ? document.getElementById('dt-touch') : null); }, [touch]);
  const nextUi = TOUCH_UI.find((x) => x > ui) ?? Infinity;
  const sizeBtns = touch && !p.hideChrome && (
    <SizeButtons zLabel={zLabel} zoom={p.zoom} setZoom={p.setZoom} fit={fitNow} ui={ui} stepUi={stepUi}
      uiMin={ui <= TOUCH_UI[0]} uiMax={nextUi === Infinity || nextUi >= uiCap} uiCap={uiCap} compact={phone} />
  );
  const firstFf = useRef(true);
  useEffect(() => {
    if (firstFf.current) { firstFf.current = false; return; }
    if (p.fit) p.setZoom(fitNow());
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ff]);
  useEffect(() => installLongPress(), []);
  useEffect(() => installTouchSelect(), []);
  useEffect(() => installTouchDrag(), []); // Slide: ngón tay kéo hình, tay nắm, đường nối như chuột
  const [query, setQuery] = useState('');
  const [searchOpen, setSearchOpen] = useState(false);
  const searchHide = useRef(0);
  const [keytips, setKeytips] = useState(false);
  const [saved, setSaved] = useState(true);
  const searchRef = useRef<HTMLInputElement>(null);

  const tab = p.tabs.find((t) => t.id === tabId) ?? p.tabs[0];
  // thẻ ngữ cảnh tự mở trên màn hình cảm ứng (vd. Danh sách khi con trỏ vào danh sách); mất thẻ thì về thẻ đang dùng trước đó
  const prevTab = useRef<string | null>(null);
  const autoSeen = useRef<Set<string>>(new Set());
  useEffect(() => {
    const auto = p.tabs.filter((t) => t.autoOpen).map((t) => t.id);
    const fresh = auto.find((id) => !autoSeen.current.has(id));
    autoSeen.current = new Set(auto);
    if (fresh && ff !== 'desktop' && tabId !== fresh) { if (!p.tabs.find((t) => t.id === tabId)?.contextual) prevTab.current = tabId; setTabId(fresh); return; }
    if (!p.tabs.some((t) => t.id === tabId)) {
      const back = prevTab.current && p.tabs.some((t) => t.id === prevTab.current) ? prevTab.current : p.tabs[0].id;
      prevTab.current = null;
      setTabId(back);
    }
  }, [p.tabs, tabId, ff]);
  useEffect(() => {
    if (p.requestTab) setTabId(p.requestTab.id);
  }, [p.requestTab]);
  const reqPage = p.requestPage?.page, reqN = p.requestPage?.n;
  useEffect(() => {
    if (reqPage && reqN) setBackstage(reqPage);
  }, [reqPage, reqN]);

  /* Rời Trang chủ, In, Xuất… về tài liệu: con trỏ trở lại đúng chỗ đang làm, để Ctrl+Z, phím mũi tên, gõ tiếp dùng được ngay không phải bấm chuột.
     (Trước đây bấm nút In rồi quay lại thì bàn phím không vào đâu.) */
  const work = useRef<{ el: HTMLElement; range?: Range } | null>(null);
  useEffect(() => {
    const keep = (e: FocusEvent) => {
      const el = e.target as HTMLElement; if (!wsRef.current?.contains(el) || !el.closest('.work-center')) return;
      const sl = window.getSelection(), r = el.isContentEditable && sl?.rangeCount && el.contains(sl.anchorNode) ? sl.getRangeAt(0).cloneRange() : undefined;
      work.current = { el, range: r ?? (work.current?.el === el ? work.current.range : undefined) };
    };
    document.addEventListener('focusin', keep); document.addEventListener('focusout', keep);
    return () => { document.removeEventListener('focusin', keep); document.removeEventListener('focusout', keep); };
  }, []);
  const hadBs = useRef(false);
  useEffect(() => {
    if (backstage) { hadBs.current = true; return; }
    if (!hadBs.current) return; hadBs.current = false;
    if (touch) return; // màn cảm ứng: đưa con trỏ vào trang là bàn phím ảo tự bật lên
    const id = requestAnimationFrame(() => {
      if (!activeRef.current) return; const now = document.activeElement; if (now && now !== document.body) return;
      const w = work.current, el = w?.el.isConnected ? w.el : wsRef.current?.querySelector<HTMLElement>('.sheet-scroll:not(.idle) .grid[tabindex]'); if (!el) return;
      el.focus({ preventScroll: true });
      if (w?.range && el.isContentEditable && el.contains(w.range.startContainer)) { const sl = window.getSelection()!; sl.removeAllRanges(); sl.addRange(w.range); }
    });
    return () => cancelAnimationFrame(id);
  }, [backstage]);

  const all = useMemo(() => flattenCommands(p.tabs), [p.tabs]);
  const results = query.trim()
    ? findCommands(all, query).filter((r) => !view || !r.cmd.disabled)
    : [];

  // Ctrl + con lăn chuột: thu phóng vùng làm việc (bước 10%, 25–300%) như Excel/Word/PowerPoint – CHỈ tài liệu, không phóng cả giao diện (S34).
  // Nghe ở window (pha bắt) để chặn trước mọi bộ thu phóng của trình duyệt/vỏ: bản cài đặt cũ có đoạn mã của Tauri nghe 'mousewheel' và
  // phóng to cả cửa sổ. Con lăn trên Ribbon, thanh trạng thái… vẫn thu phóng tài liệu như Office. Chỉ cửa sổ tài liệu đang hiện xử lý.
  // Chụm/mở hai ngón trên bàn di chuột macOS (gesture* của WebKit; Chromium gửi wheel + ctrlKey) cũng thu phóng tài liệu.
  const wsRef = useRef<HTMLElement>(null);
  const zoomRef = useRef(p.zoom);
  // chỉ nhận lại giá trị khi mức thu phóng thật sự đổi: lần vẽ lại khác (giữa hai khung hình khi đang chụm) không được kéo lùi về mức cũ
  const zoomProp = useRef(p.zoom);
  // Đang thu phóng liên tục (vừa gửi mức mới < 300 ms): các lần vẽ lại mang mức cũ về muộn (WebKit chậm) không được kéo lùi.
  // Ngừng thao tác 350 ms thì đồng bộ lại theo mức thật của tài liệu.
  const zoomSentAt = useRef(0), zoomKey = useRef(p.zoomKey);
  if (zoomProp.current !== p.zoom) { zoomProp.current = p.zoom; if (performance.now() - zoomSentAt.current > 300) zoomRef.current = p.zoom; }
  // Chia đôi: chuyển sang vùng xem khác thì thu phóng áp cho vùng đó
  const setZoomTo = useRef(p.setZoom); if (setZoomTo.current !== p.setZoom && p.zoomKey !== zoomKey.current) { zoomRef.current = zoomProp.current = p.zoom; zoomSentAt.current = 0; } setZoomTo.current = p.setZoom; zoomKey.current = p.zoomKey;
  useEffect(() => {
    const shown = (e?: Event) => { const el = wsRef.current; if (!el || !el.getClientRects().length || el.closest('[hidden]') || document.querySelector('.print-preview')) return false; const h = el.closest('.doc-host'), t = (e?.target as Element | null)?.closest?.('.doc-host.vis'); return t ? t === h : !h?.classList.contains('vis'); /* Xem song song: thu phóng đúng tài liệu dưới con trỏ */ }; // đang ở bản xem trước khi in: thu phóng trang xem trước (PreviewZoom)
    const clamp = (z: number) => Math.max(25, Math.min(300, Math.round(z)));
    // Gộp mọi lần đổi trong một khung hình (rAF): bàn di chuột Mac gửi 60–120 sự kiện/giây, vẽ lại mỗi sự kiện gây giật.
    let want = 0, raf = 0, sentT = 0;
    const apply = (z: number) => {
      want = clamp(z); zoomRef.current = want;
      if (!raf) raf = requestAnimationFrame(() => { raf = 0; zoomSentAt.current = performance.now(); setZoomTo.current(want);
        clearTimeout(sentT); sentT = window.setTimeout(() => { zoomRef.current = zoomProp.current; }, 350); });
    };
    let acc = 0, gesturing = false, zf = NaN;
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      if (!shown(e)) return; // cửa sổ tài liệu đang ẩn: để Shell đang hiện xử lý
      p.onZoomAt?.(e.target as Element); noteZoomPoint(e);
      e.stopImmediatePropagation();
      if (gesturing) return; // WebKit đang gửi gesture* cho cùng thao tác chụm → tránh phóng hai lần
      const dy = e.deltaMode === 1 ? e.deltaY * 33 : e.deltaMode === 2 ? e.deltaY * 400 : e.deltaY;
      // Chụm hai ngón trên bàn di chuột (ctrlKey + bước nhỏ, lẻ): phóng liền mạch theo tỷ lệ như Word/Safari, không nhảy bậc 10%
      if (e.ctrlKey && !e.metaKey && Math.abs(dy) < 50 && (dy % 1 !== 0 || Math.abs(dy) < 10)) {
        // giữ phần lẻ giữa các sự kiện (làm tròn mỗi bước sẽ mất dần độ phóng khi chụm chậm)
        const cur = Math.round(zf) === zoomRef.current ? zf : zoomRef.current;
        zf = Math.max(25, Math.min(300, cur * Math.exp(-dy / 100)));
        apply(zf);
        return;
      }
      // con lăn chuột / Ctrl+cuộn hai ngón: bậc 10% như Office (cộng dồn các bước nhỏ)
      acc += dy;
      if (Math.abs(acc) < 40 && Math.abs(dy) < 40) return;
      const step = acc < 0 ? 10 : -10; acc = 0;
      apply(Math.round((zoomRef.current + step) / 10) * 10);
    };
    const block = (e: Event) => { e.preventDefault(); if (shown(e)) e.stopImmediatePropagation(); };
    const blockMw = (e: Event) => { if ((e as WheelEvent).ctrlKey || (e as WheelEvent).metaKey) block(e); };
    let base = 100;
    const gStart = (e: Event) => { block(e); base = zoomRef.current; gesturing = true; noteZoomPoint(e); };
    const gChange = (e: Event) => { block(e); noteZoomPoint(e); const sc = (e as Event & { scale?: number }).scale; if (shown(e) && sc) apply(base * sc); };
    const gEnd = (e: Event) => { block(e); gesturing = false; };
    const onCmd = (e: Event) => {
      if (!shown()) return;
      const d = (e as CustomEvent<number | 'reset'>).detail;
      apply(d === 'reset' ? 100 : Math.round((zoomRef.current + d) / 10) * 10);
    };
    // màn hình cảm ứng (bản di động): chụm/mở hai ngón CHỈ thu phóng tài liệu, giao diện giữ nguyên (cỡ giao diện chỉnh bằng nút riêng)
    let pinch: { d: number; z: number } | null = null;
    const dist = (t: TouchList) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
    const tStart = (e: TouchEvent) => { if (e.touches.length === 2 && shown() && !(e.target instanceof Element && e.target.closest('[data-own-pinch]'))) pinch = { d: dist(e.touches), z: zoomRef.current }; };
    const tMove = (e: TouchEvent) => {
      // hai ngón ở BẤT KỲ đâu (kể cả trang chủ, lúc đang chuyển tab) không bao giờ để WebView phóng cả giao diện
      if (e.touches.length >= 2 && e.cancelable) e.preventDefault();
      if (!pinch || e.touches.length !== 2) return;
      const z = clamp(Math.round((pinch.z * dist(e.touches)) / pinch.d / 5) * 5);
      if (z !== zoomRef.current) setZoomTo.current(z);
    };
    const tEnd = (e: TouchEvent) => { if (e.touches.length < 2) pinch = null; };
    const opt = { capture: true, passive: false } as AddEventListenerOptions;
    window.addEventListener('wheel', onWheel, opt);
    window.addEventListener('touchstart', tStart, opt);
    window.addEventListener('touchmove', tMove, opt);
    window.addEventListener('touchend', tEnd, opt);
    window.addEventListener('mousewheel', blockMw, opt);
    window.addEventListener('gesturestart', gStart, opt);
    window.addEventListener('gesturechange', gChange, opt);
    window.addEventListener('gestureend', gEnd, opt);
    window.addEventListener('po-zoom', onCmd);
    return () => {
      window.removeEventListener('wheel', onWheel, opt); window.removeEventListener('mousewheel', blockMw, opt);
      window.removeEventListener('gesturestart', gStart, opt); window.removeEventListener('gesturechange', gChange, opt); window.removeEventListener('gestureend', gEnd, opt); cancelAnimationFrame(raf); clearTimeout(sentT);
      window.removeEventListener('po-zoom', onCmd);
      window.removeEventListener('touchstart', tStart, opt); window.removeEventListener('touchmove', tMove, opt); window.removeEventListener('touchend', tEnd, opt);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Mọi phím tắt ghi trên Ribbon/menu đều chạy được (Ctrl hoặc ⌘)
  const tabsRef = useRef(p.tabs);
  tabsRef.current = p.tabs;
  useEffect(() => attachShortcuts(() => tabsRef.current, () => activeRef.current), []); // eslint-disable-line react-hooks/exhaustive-deps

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
      } else if ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && k === 'n' && p.onNew) {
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

  useEffect(() => {
    if (!p.loading) return;
    const stop = (e: Event) => {
      if (!activeRef.current || (e.target as Element | null)?.closest?.('.dlg, .doc-tabs')) return;
      const k = e as KeyboardEvent;
      if (e.type === 'keydown' && ((k.ctrlKey || k.metaKey) && /^(tab|w|f4)$/i.test(k.key) || k.key === 'F11' || k.altKey)) return;
      e.preventDefault(); e.stopImmediatePropagation();
    };
    for (const t of ['keydown', 'beforeinput', 'paste', 'cut'] as const) window.addEventListener(t, stop, true);
    return () => { for (const t of ['keydown', 'beforeinput', 'paste', 'cut'] as const) window.removeEventListener(t, stop, true); };
  }, [p.loading]);

  const style = { '--acc': p.meta.accent, '--soft': p.meta.soft, '--ui': touch ? ui / 100 : 1, ...(p.theme === 'dark' ? { '--acc-tx': `color-mix(in srgb, ${p.meta.accent} 50%, #fff)`, '--soft': `color-mix(in srgb, ${p.meta.accent} 34%, #171b22)` } : {}) } as CSSProperties;
  const showRibbon = !collapsed || peek;

  const tbLead = (
    <>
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
        <button title="Hoàn tác (Ctrl+Z)" disabled={p.canUndo === false} onMouseDown={(e) => e.preventDefault()} onClick={p.onUndo}>
          <Undo2 size={15} />
        </button>
        <button title="Làm lại (Ctrl+Y)" disabled={p.canRedo === false} onMouseDown={(e) => e.preventDefault()} onClick={p.onRedo}>
          <Redo2 size={15} />
        </button>
      </div>
    </>
  );
  const tbTitle = (
    <div className="doc-title">
      {raw(p.fileName)}
      {p.fileProt?.readOnly && <b className="title-note"> (Chỉ đọc)</b>}
      {p.titleNote && <b className="title-note"> {p.titleNote}</b>}<span className="dt-app"> – {p.meta.name}</span>
      <span className="save-state">{(p.dirty !== undefined ? !p.dirty : saved) ? '· Đã lưu' : '· Chưa lưu'}</span>
    </div>
  );
  const tbSearch = (
    <div className="cmd-search">
      <Search size={14} />
      <input
        ref={searchRef}
        value={query}
        placeholder="Tìm lệnh, trợ giúp (Alt+Q)"
        onFocus={() => { clearTimeout(searchHide.current); setSearchOpen(true); }}
        onBlur={() => { searchHide.current = window.setTimeout(() => setSearchOpen(false), 150); }}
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
  );
  const tbRight = (
    <>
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
    </>
  );
  /* Tên thẻ không bao giờ bị cắt "…": hàng thẻ thiếu chỗ (cửa sổ hẹp, có thẻ ngữ cảnh, cỡ giao diện lớn) thì các phần phụ thu lại dần theo
     data-fit = 1…3, vẫn thiếu thì (4) hàng thẻ cuộn ngang được */
  const navRef = useRef<HTMLElement>(null);
  const tabKey = p.tabs.map((t) => t.id).join('|');
  useLayoutEffect(() => {
    const nav = navRef.current; if (!nav) return;
    // đo bằng khung chữ thật: scrollWidth làm tròn nên hụt dưới 1 px (đủ để hiện "…") không thấy được
    const rg = document.createRange();
    const clipped = (b: HTMLElement) => {
      if (b.scrollWidth > b.clientWidth + 1) return true;
      const r = b.getBoundingClientRect(); if (!r.width || !b.textContent) return false;
      const cs = getComputedStyle(b), z = nav.getBoundingClientRect().width / nav.offsetWidth; rg.selectNodeContents(b);
      return rg.getBoundingClientRect().width > r.width - (parseFloat(cs.paddingLeft) + parseFloat(cs.paddingRight)) * z + 0.1;
    };
    const cut = () => nav.scrollWidth > nav.clientWidth + 1 || Array.from(nav.querySelectorAll<HTMLElement>(':scope > .tab')).some(clipped);
    let w = -1;
    const fit = (force?: boolean) => {
      if (!nav.offsetParent || nav.contains(document.activeElement) && document.activeElement?.tagName === 'INPUT' || !force && nav.clientWidth === w) return;
      w = nav.clientWidth; let k = 0;
      for (delete nav.dataset.fit; k < 4 && cut();) nav.dataset.fit = String(++k);
      if (k === 4) nav.querySelector(':scope > .tab.on')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    };
    fit(true); void document.fonts?.ready.then(() => fit(true));
    const ro = new ResizeObserver(() => fit()); ro.observe(nav);
    return () => ro.disconnect();
  }, [tabKey, p.hideChrome, ff]); // ff: cắm màn hình DeX, mở máy gập thì hàng thẻ mới được dựng
  return (
    <div className={'app ff-' + ff + (posture === 'half' ? ' posture-half' : '')} style={style} ref={appRef}>
      {/* Máy cảm ứng (duyệt 26/12/2026): không có thanh tiêu đề; Hoàn tác, Làm lại, Tìm nằm cuối hàng thẻ tệp (DocTabs .dt-touch).
          Máy tính/DeX: tiêu đề gộp vào hàng thẻ (W73), chỉ đứng riêng khi ẩn Ribbon */}
      {touch ? (
        docActive && touchSlot && createPortal(
          <>
            <button title="Lưu (Ctrl+S)" aria-label="Lưu" onMouseDown={(e) => e.preventDefault()} onClick={() => { if (p.onSave) p.onSave(); else { setSaved(true); notify(`Đã lưu ${p.fileName}`); } }}><Save size={19} /></button>
            <button title="Hoàn tác (Ctrl+Z)" aria-label="Hoàn tác" disabled={p.canUndo === false} onMouseDown={(e) => e.preventDefault()} onClick={p.onUndo}><Undo2 size={20} /></button>
            <button title="Làm lại (Ctrl+Y)" aria-label="Làm lại" disabled={p.canRedo === false} onMouseDown={(e) => e.preventDefault()} onClick={p.onRedo}><Redo2 size={20} /></button>
            <button title="Tìm (Ctrl+F)" aria-label="Tìm" onClick={() => sendShortcut('f')}><Search size={19} /></button>
          </>, touchSlot)
      ) : (
        p.hideChrome && <header className="titlebar">{tbLead}{tbTitle}{tbSearch}{tbRight}</header>
      )}

      {!p.hideChrome && phone && <><LicenseBanner />{p.belowRibbon}</>}
      {!p.hideChrome && tablet && (
        <>
          <nav className="tabs t-tabs" aria-label="Thẻ lệnh">
            <button className="tab file" onClick={() => setBackstage('home')}>Tệp</button>
            {p.tabs.map((t) => (
              <button
                key={t.id}
                className={['tab', t.id === tab.id ? 'on' : '', t.contextual ? 'ctx' : ''].join(' ')}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => setTabId(t.id)}
              >
                {t.label}
              </button>
            ))}
            <button className="tab info" onMouseDown={(e) => e.preventDefault()} onClick={showAbout}><Info size={15} strokeWidth={1.6} />Thông tin phần mềm</button>
          </nav>
          <div className="t-bar" ref={tbarRef}>
            <TouchRow tab={tab} moreOn={more || half} onMore={() => { if (!half) setMore((m) => !m); }} />
            {more && !half && <CmdSheet tab={tab} close={() => setMore(false)} cls="t-more" />}
          </div>
          <LicenseBanner />
          {p.belowRibbon}
        </>
      )}
      {!p.hideChrome && ff === 'desktop' && (
        <>
          {/* 4–7. Hàng tab */}
          <nav className="tabs tb-merged" ref={navRef}>
            <div className="tb-in tb-lead">{tbLead}</div>
            <button className="tab file" onClick={() => setBackstage('home')}>
              Tệp{keytips && <i className="keytip">F</i>}
            </button>
            {p.tabs.map((t) => (
              <button
                key={t.id}
                className={['tab', t.id === tab.id && showRibbon ? 'on' : '', t.contextual ? 'ctx' : ''].join(' ')}
                // đổi tab Ribbon không lấy tiêu điểm khỏi trang đang soạn (như Office: phím tắt, Ctrl+Z vẫn dùng ngay)
                onMouseDown={(e) => e.preventDefault()}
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
            <button className="tab-info" title="Thông tin phần mềm: phiên bản, thành phần, nhà phát triển" aria-label="Thông tin phần mềm" onMouseDown={(e) => e.preventDefault()} onClick={showAbout}>
              <Info size={15} strokeWidth={1.6} /><span>Thông tin phần mềm</span>
            </button>
            <div className="tb-in tb-mid">{tbTitle}</div>
            <div className="tb-in tb-search">{tbSearch}</div>
            <div className="tab-actions">
              {p.tabAction}
              <button className="pill" title="Nhận xét" onClick={p.onComments ?? (() => notify('Ngăn Nhận xét'))}>
                <MessageSquare size={14} /><span className="pill-l">Nhận xét</span>
              </button>
              <button className="pill" title="Xuất PDF" onClick={() => setBackstage('export')}>
                <FileDown size={14} /><span className="pill-l">Xuất PDF</span>
              </button>
              <button className="pill" title="Thu gọn/mở Ribbon (Ctrl+F1)" onClick={() => { setCollapsed((c) => !c); setPeek(false); }}>
                {collapsed ? <ChevronDown size={14} /> : <ChevronUp size={14} />}
              </button>
            </div>
            <div className="tb-in tb-right">{tbRight}</div>
          </nav>
          {!collapsed && <RibbonBody tab={tab} />}
          {collapsed && (
            // Ribbon đang ẩn: bấm tab thì Ribbon nổi đè lên tài liệu; chọn lệnh xong (hoặc bấm ra ngoài, Esc) tự thu lại như Word
            <div className="ribbon-slot">
              {peek && (
                <div
                  className="ribbon-peek"
                  ref={peekRef}
                  onClick={(e) => {
                    const t = e.target as HTMLElement;
                    // ô chọn, ô nhập, nút mở menu: chờ chọn xong mới thu lại
                    if (t.closest('select, input, textarea, .has-menu, .rb-caret')) return;
                    if (t.closest('button')) setTimeout(() => setPeek(false), 0);
                  }}
                  onChange={() => setTimeout(() => setPeek(false), 0)}
                >
                  <RibbonBody tab={tab} />
                </div>
              )}
            </div>
          )}
          <LicenseBanner />
          {p.belowRibbon}
        </>
      )}

      <main className={`workspace ws-${p.meta.id}`} ref={wsRef}>
        {!p.hideChrome && p.leftPane}
        {phone && !p.hideChrome && <SaveBar />}
        <div className="work-center">{p.children}{p.loading && <div className="work-loading" role="status"><span className="spin" aria-hidden="true" />Đang mở {raw(p.fileName)}…</div>}{touch && !p.hideChrome && !p.loading && <KbLock app={appRef} active={docActive} opened={docOpened} view={view} />}{touch && p.zen && docActive && !backstage && <FocusRead app={appRef} light={p.theme !== 'dark' && !p.zenDark} onExit={p.onZenExit} onKey={p.onZenKey} />}</div>
        {!p.hideChrome && p.rightPane}
      </main>
      {!p.hideChrome && half && (
        <div className="t-dock"><CmdSheet tab={tab} docked cls="t-more" /></div>
      )}

      {!p.hideChrome && phone && (
        <PhoneBar
          tabs={p.tabs}
          tab={tab}
          open={sheet}
          onFile={() => { setSheet(false); setBackstage('home'); }}
          onTab={(id) => { if (id === tab.id) setSheet((o) => !o); else { setTabId(id); setSheet(true); } }}
          close={() => setSheet(false)}
          tail={sizeBtns}
        />
      )}

      <footer className="statusbar" onContextMenu={p.onStatusMenu}>
        <div className="st-left">{p.statusLeft}</div>
        <div className="st-right">
          {p.statusRight}
          {touch ? (
            tablet && sizeBtns
          ) : (
            <>
              <button className="st-z" onClick={() => p.setZoom(Math.max(25, p.zoom - 10))} title="Thu nhỏ">−</button>
              <input type="range" min={25} max={300} value={p.zoom} onChange={(e) => p.setZoom(+e.target.value)} aria-label="Thu phóng" />
              <button className="st-z" onClick={() => p.setZoom(Math.min(300, p.zoom + 10))} title="Phóng to">+</button>
              <button className="st-pct" onClick={() => p.setZoom(100)} title="Về 100%">{p.zoom}%</button>
            </>
          )}
        </div>
        {!phone && <SaveBar />}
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
          share={p.share}
          printCur={p.printCur}
          templates={p.templates}
          exports={p.exports}
          onNewTemplate={p.onNewTemplate}
          onHome={p.onHome}
          theme={p.theme}
          setTheme={p.setTheme}
          onNew={p.onNew} onOpen={p.onOpen} onOpenRecent={p.onOpenRecent} onSaveAs={p.onSaveAs}
          docInfo={p.docInfo} dirty={p.dirty} fileProt={p.fileProt}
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
  share?: ShareSrc;
  onPrint?: (mode: 'print' | 'pdf', opts?: PrintOpts) => void | Promise<unknown>;
  printCur?: boolean;
  templates?: { id: string; name: string }[];
  /** lệnh xuất sang định dạng khác của từng ứng dụng */
  exports?: { label: string; hint: string; run: () => void }[];
  onNewTemplate?: (id: string) => void;
  docInfo?: DocInfo;
  dirty?: boolean;
  fileProt?: FileProtApi;
}) {
  const openApi = useContext(OpenCtx);
  const phone = useFormFactor().ff === 'phone';
  const [recentAll, setRecentAll] = useState<Recent[]>(loadRecent);
  useEffect(() => { const h = () => setRecentAll(loadRecent()); window.addEventListener('poffice-recent', h); return () => window.removeEventListener('poffice-recent', h); }, []);
  // ngữ cảnh: mặc định chỉ tệp của ứng dụng đang dùng (như Word chỉ liệt kê tài liệu Word), có thể xem mọi loại tệp
  const [allTypes, setAllTypes] = useState(false);
  const [openSrc, setOpenSrc] = useState<'recent' | 'pc'>('recent');
  const [q, setQ] = useState('');
  const appId = props.meta.id;
  const recentList = recentAll.filter((r) => (allTypes || r.app === appId) && (!q || r.name.toLowerCase().includes(q.toLowerCase())));
  const openRecent = (r: Recent) => { props.close(); if (props.onOpenRecent) props.onOpenRecent(r); else openApi?.openRecent(r); };
  const browse = (dir?: string) => { props.close(); if (openApi) openApi.openIn(dir); else if (props.onOpen) props.onOpen(); };
  const togglePin = (r: Recent) => saveRecent(recentAll.map((x) => (x.name === r.name && x.app === r.app ? { ...x, pinned: !x.pinned } : x)));
  const isPath = (p: string) => /^(\/|[A-Za-z]:[\\/]|\\\\)/.test(p);
  const dirOf = (p: string) => p.replace(/[\\/][^\\/]*$/, '');
  const folders = [...new Set(recentAll.filter((r) => isPath(r.path)).map((r) => dirOf(r.path)))].slice(0, 12);
  const appIcon = (a: Recent['app']) => (a === 'writer' ? FileText : a === 'sheet' ? SheetIc : Presentation);
  const recentRows = (list: Recent[]) => (
    <table className="recent">
      <tbody>
        {list.map((r) => {
          const I = appIcon(r.app);
          return (
            <tr key={r.app + r.name + r.path} onClick={() => openRecent(r)} style={{ cursor: 'pointer' }} title={isPath(r.path) ? rawA(r.path) : rawA(r.name)}>
              <td><I size={15} className={'rc-ic rc-' + r.app} /> {raw(r.name)}</td>
              <td className="muted">{isPath(r.path) ? raw(dirOf(r.path)) : placeOf(r.path)}</td>
              <td className="muted">{r.when}</td>
              <td className="rc-pin"><button title={r.pinned ? 'Bỏ ghim' : 'Ghim lên đầu danh sách'} onClick={(e) => { e.stopPropagation(); togglePin(r); }}>{r.pinned ? <PinOff size={14} /> : <Pin size={14} />}</button></td>
            </tr>
          );
        })}
        {!list.length && <tr><td className="muted" colSpan={4}>Chưa có tệp nào{q ? ' khớp với từ tìm' : allTypes ? '' : ` của ${props.meta.name}`}.</td></tr>}
      </tbody>
    </table>
  );
  const hour = new Date().getHours();
  const greet = hour < 11 ? 'Chào buổi sáng' : hour < 13 ? 'Chào buổi trưa' : hour < 18 ? 'Chào buổi chiều' : 'Chào buổi tối';
  const [printer, setPrinter] = useState(() => { try { return localStorage.getItem('poffice.print.printer') ?? 'auto'; } catch { return 'auto'; } });
  const pickPrinter = (v: string) => { setPrinter(v); try { localStorage.setItem('poffice.print.printer', v); } catch { /* bỏ qua */ } };
  const [popts, setPopts0] = useState<PrintOpts>(loadPrintOpts);
  const setPopts = (o: PrintOpts) => { setPopts0(o); savePrintOpts(o); };
  const [printers, setPrinters] = useState<PrinterInfo[]>([]);
  useEffect(() => { if (props.page === 'print') void listPrinters().then(setPrinters); }, [props.page]);
  // Máy in đang dùng: lựa chọn đã lưu nếu còn; chưa chọn / máy in cũ không còn → máy in mặc định của máy tính (như Word)
  const curPrinter = printer === 'pdf' || printer === 'default' || printers.some((x) => 'printer:' + x.name === printer) ? printer : printers[0] ? 'printer:' + printers[0].name : 'default';
  // in đen trắng: người dùng chọn, hoặc "theo máy in" và máy in đang đặt in đen trắng (như Word: chữ màu nhạt vẫn in đen)
  const curInfo = curPrinter.startsWith('printer:') ? printers.find((x) => 'printer:' + x.name === curPrinter) : undefined;
  const monoEff = popts.color === 'mono' || ((popts.color ?? 'auto') === 'auto' && !!curInfo?.mono);
  const nav: [BsPage, string, typeof Home][] = [
    ['home', 'Trang chủ', Home],
    ['new', 'Mới', FilePlus2],
    ['open', 'Mở', FolderOpen],
    ['info', 'Thông tin', Info],
    ['saveas', 'Lưu thành tệp mới', Save],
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
        {!phone && <DevInfo side />}
        <button onClick={props.onHome}>
          <LogOut size={16} /> Đóng
        </button>
        <button className={props.page === 'options' ? 'on' : ''} onClick={() => props.setPage('options')}>
          <Settings size={16} /> Tùy chọn
        </button>
        <button onClick={showAbout}>
          <Info size={16} /> Thông tin phần mềm
        </button>
      </aside>
      <section className="bs-main">
        {(props.page === 'home' || props.page === 'new') && (
          <>
            <h1>{props.page === 'home' ? greet : 'Mới'}</h1>
            <div className="tpl-row">
              {[{ id: '', name: 'Tài liệu trống' }, ...(props.templates ?? [])].map((t, i) => (
                <button key={t.id || 'blank'} className="tpl" data-tpl={t.id} onClick={() => { props.close(); if (i === 0) { if (props.onNew) props.onNew(); else notify('Tạo mới: Tài liệu trống'); } else if (props.onNewTemplate) props.onNewTemplate(t.id); else notify(`Tạo mới: ${t.name}`); }}>
                  <div className={'tpl-thumb' + (i === 0 ? ' blank' : '')}>{i > 0 && <><i /><i /><i /></>}</div>
                  {t.name}
                </button>
              ))}
            </div>
            <h3>Gần đây</h3>
            {recentRows([...recentList.filter((r) => r.pinned), ...recentList.filter((r) => !r.pinned)].slice(0, 8))}
          </>
        )}
        {props.page === 'open' && (
          <>
            <h1>Mở</h1>
            <div className="bs-cols">
              <div className="bs-list">
                <button className={openSrc === 'recent' ? 'on' : ''} onClick={() => setOpenSrc('recent')}><Clock size={15} /> Gần đây</button>
                <button className={openSrc === 'pc' ? 'on' : ''} onClick={() => setOpenSrc('pc')}><Monitor size={15} /> Máy tính này</button>
                <button onClick={() => browse()}><FolderOpen size={15} /> Duyệt… (Ctrl+O)</button>
              </div>
              <div className="bs-open-main">
                {openSrc === 'recent' && (
                  <>
                    <div className="bs-filter">
                      <input placeholder="Tìm trong tệp gần đây" value={q} onChange={(e) => setQ(e.target.value)} />
                      <label><input type="checkbox" checked={allTypes} onChange={(e) => setAllTypes(e.target.checked)} /> Mọi loại tệp (Writer, Sheet, Slide)</label>
                    </div>
                    {recentList.some((r) => r.pinned) && <><h3>Đã ghim</h3>{recentRows(recentList.filter((r) => r.pinned))}</>}
                    <h3>{allTypes ? 'Tệp gần đây' : `Tệp ${props.meta.name} gần đây`}</h3>
                    {recentRows(recentList.filter((r) => !r.pinned))}
                  </>
                )}
                {openSrc === 'pc' && (
                  <>
                    <h3>Thư mục gần đây</h3>
                    {isDesktop() ? (
                      folders.length ? (
                        <table className="recent">
                          <tbody>
                            {folders.map((d) => (
                              <tr key={d} onClick={() => browse(d)} style={{ cursor: 'pointer' }} title={'Mở tệp trong ' + d}><td><Folder size={15} className="rc-ic" /> {raw(d.split(/[\\/]/).pop()) || raw(d)}</td><td className="muted">{raw(d)}</td></tr>
                            ))}
                          </tbody>
                        </table>
                      ) : <p className="muted">Chưa có thư mục nào. Bấm Duyệt để chọn tệp trên máy.</p>
                    ) : <p className="muted">Trình duyệt không cho ứng dụng web xem thư mục trên máy. Bấm Duyệt để chọn tệp; bản cài đặt hiện các thư mục đã dùng gần đây ở đây.</p>}
                    <button className="btn" onClick={() => browse()}><FolderOpen size={15} /> Duyệt…</button>
                  </>
                )}
              </div>
            </div>
          </>
        )}
        {props.page === 'info' && <InfoPage fileName={props.fileName} meta={props.meta} info={props.docInfo} dirty={props.dirty} prot={props.fileProt && { ...props.fileProt, openEncrypt: () => { props.close(); props.fileProt!.openEncrypt(); }, openOptions: () => { props.close(); props.fileProt!.openOptions(); } }} />}
        {props.page === 'print' && (
          <div className="print-page">
            <div className="print-settings">
              <h1>In</h1>
              <button className="btn primary big-print" onClick={() => { if (props.onPrint) { props.close(); void props.onPrint(curPrinter === 'pdf' ? 'pdf' : 'print', { ...popts, printer: curPrinter.startsWith('printer:') ? curPrinter.slice(8) : undefined, mono: monoEff }); } else notify('Đã gửi lệnh in tới máy in mặc định'); }}>
                <Printer size={18} /> {curPrinter === 'pdf' ? 'Lưu PDF' : 'In'}
              </button>
              <PrintPanel opts={popts} setOpts={setPopts} printer={curPrinter} setPrinter={pickPrinter} printers={printers} hasCur={props.printCur} />
              {props.printSettings && <div className="po-sect">Trang và bố cục</div>}
              {props.printSettings}
            </div>
            <PrintOptsCtx.Provider value={{ ...popts, mono: monoEff }}><PreviewZoom>{props.printPreview}</PreviewZoom></PrintOptsCtx.Provider>
          </div>
        )}
        {props.page === 'export' && (
          <>
            <h1>Xuất</h1>
            <div className="info-card wide">
              <b>Tạo tài liệu PDF</b>
              <p>Dựng PDF từ đúng bố cục trang đang hiển thị (khổ giấy, lề, đầu/chân trang). {isDesktop() ? 'Chọn nơi lưu, P.Office dựng tệp PDF ngay, không qua hộp thoại in.' : 'Hộp thoại in của hệ thống mở ra: chọn “Lưu thành PDF” rồi đặt tên tệp.'}</p>
              <button className="btn primary" onClick={() => { if (props.onPrint) { props.close(); void props.onPrint('pdf'); } else notify('Đã xuất PDF (bản dựng giao diện)'); }}>Xuất PDF</button>
            </div>
            {props.exports?.map((x) => (
              <div key={x.label} className="info-card wide"><b>{x.label.replace(/^Xuất /, 'Ghi ra tệp ')}</b><p>{x.hint}</p><button className="btn primary" onClick={() => { props.close(); x.run(); }}>{x.label}</button></div>
            ))}
          </>
        )}
        {props.page === 'saveas' && (
          <>
            <h1>Lưu thành tệp mới</h1>
            <p className="muted">Chọn nơi lưu và tên tệp trong hộp thoại của hệ điều hành.</p>
            <button className="btn primary" onClick={() => { props.close(); if (props.onSaveAs) props.onSaveAs(); else notify('Đã lưu'); }}>Lưu thành tệp mới… (F12)</button>
            {props.fileProt && props.onSaveAs && (
              <div className="info-card wide saveas-tools">
                <b>Công cụ › Tùy chọn chung</b>
                <p>Đặt mật khẩu để mở, mật khẩu để sửa{props.fileProt.kind !== 'slide' ? ', khuyên mở ở chế độ chỉ đọc' : ''} cho tệp sắp lưu.{props.fileProt.prot.open || props.fileProt.prot.modify ? ' Tệp đang có mật khẩu.' : ''}</p>
                <button className="btn" onClick={() => { const fp = props.fileProt!, sa = props.onSaveAs!; props.close(); fp.openOptions(sa); }}>Tùy chọn chung…</button>
              </div>
            )}
          </>
        )}
        {props.page === 'share' && (
          props.share && <SharePage mobile={!!isTouchApp()} doc={{ name: withoutExt(props.fileName), ext: props.share.ext, file: () => shareFile(withoutExt(props.fileName), props.share!), pdf: props.onPrint && (async () => { props.close(); await sharePdf(() => props.onPrint!('pdf')); }) }} />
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
            <HoldOpt />
            <UiScaleOpt />
            <div className="opt-row"><span>Tên người dùng (ghi vào Tác giả, Người sửa cuối, nhận xét)</span><input defaultValue={userName()} onBlur={(e) => { setUserName(e.target.value.trim()); notify('Đã lưu tên người dùng'); }} style={{ width: 220 }} /></div>
            <LangOpt />
            <RecEveryOpt />
            <SpellOpt />
          </>
        )}
      </section>
      {/* điện thoại: các mục trang Tệp xếp thành hàng ngang, khối nhà phát triển nằm ở thanh dưới như Trang chủ */}
      {phone && <DevInfo bar />}
    </div>
  );
}

/** Tìm lệnh (Alt+Q): gõ có dấu hay không dấu đều được ("in dam", "đậm"); tên bắt đầu bằng từ khóa đứng trước, rồi tới tên có chứa, cuối cùng là phần mô tả */
const fold = (s: string) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase();
export function findCommands<T extends { cmd: { label: string; tip?: string } }>(all: T[], query: string): T[] {
  // cách gọi quen: "in đậm", "in nghiêng", "canh giữa"
  const q = fold(query.trim()).replace(/^in (?=dam|nghieng)/, '').replace(/\bcanh\b/g, 'can'), exact = query.trim().toLowerCase(), words = q.split(/\s+/);
  const rank = (x: T) => {
    const l = fold(x.cmd.label), t = l + ' ' + fold(x.cmd.tip ?? ''), acc = x.cmd.label.toLowerCase().includes(exact) ? 0 : 1;
    return l === q ? 0 : l.startsWith(q) ? 1 + acc : l.includes(q) ? 3 + acc : t.includes(q) ? 5 : words.every((w) => t.includes(w)) ? 6 : -1;
  };
  return all.map((x) => [rank(x), x] as const).filter(([r]) => r >= 0).sort((a, b) => a[0] - b[0]).slice(0, 8).map(([, x]) => x);
}

/** Cỡ giao diện cả phần mềm (Ribbon, menu, chữ của giao diện) – tách khỏi thu phóng tài liệu bằng Ctrl + con lăn */
function UiScaleOpt() {
  const [v, setV] = useState(uiScale());
  useEffect(() => { const on = () => setV(uiScale()); window.addEventListener('po-ui-scale', on); return () => window.removeEventListener('po-ui-scale', on); }, []);
  if (!canUiScale()) return <div className="opt-row"><span>Cỡ giao diện</span><span className="muted">Bản web: dùng thu phóng của trình duyệt (Ctrl + / Ctrl −). Ctrl + con lăn chỉ thu phóng tài liệu.</span></div>;
  return (
    <div className="opt-row">
      <span>Cỡ giao diện (Ribbon, menu, thanh công cụ)</span>
      <div className="seg">
        <button aria-label="Thu nhỏ giao diện" onClick={() => stepUiScale(-1)} disabled={v <= UI_SCALES[0]}>−</button>
        <select aria-label="Cỡ giao diện" value={v} onChange={(e) => setUiScale(+e.target.value)}>{UI_SCALES.map((x) => <option key={x} value={x}>{x}%{x === 100 ? ' (mặc định)' : ''}</option>)}</select>
        <button aria-label="Phóng to giao diện" onClick={() => stepUiScale(1)} disabled={v >= UI_SCALES[UI_SCALES.length - 1]}>+</button>
      </div>
    </div>
  );
}

/* ---------------- Tệp › Thông tin (như Word: thuộc tính sửa được, ngày, người liên quan) ---------------- */
function InfoPage(p: { fileName: string; meta: AppMeta; info?: DocInfo; dirty?: boolean; prot?: FileProtApi }) {
  const [all, setAll] = useState(false);
  const info = p.info;
  const pr = info?.st.props;
  const set = (k: keyof DocProps, v: string) => { if (!info) return; info.st.setProps((x) => ({ ...x, [k]: v })); if (k === 'title') info.onTitle?.(v); };
  const view = useViewOnly();
  const field = (k: keyof DocProps, label: string, ph = 'Thêm ' + label.toLowerCase()) => (
    <><dt>{label}</dt><dd><input className="prop-in" disabled={view} value={pr?.[k] ?? ''} placeholder={ph} onChange={(e) => set(k, e.target.value)} /></dd></>
  );
  const personal = [pr?.creator && 'tác giả', pr?.lastModifiedBy && 'người sửa cuối', pr?.company && 'công ty', pr?.manager && 'quản lý'].filter(Boolean) as string[];
  const [checked, setChecked] = useState(false);
  const found: InspectItem[] = !checked || !info ? [] : [
    ...(personal.length ? [{ label: `Thông tin cá nhân: ${personal.join(', ')}`, act: 'Xóa', run: view ? undefined : () => info.st.strip() }] : []),
    ...(info.onInspect?.() ?? []),
  ];
  return (
    <>
      <h1>Thông tin</h1>
      <div className="info-path"><b>{raw(p.fileName)}</b>{info?.path && <span className="muted"> · {placeOf(info.path)}</span>}{p.dirty && <span className="muted"> · có thay đổi chưa lưu</span>}</div>
      <div className="info-grid">
        <div>
          <div className="info-card">
            <b>Kiểm tra tài liệu</b>
            <p>Trước khi chia sẻ: tìm thông tin cá nhân (tác giả, người sửa cuối, công ty, quản lý), nhận xét, thay đổi chưa xử lý và nội dung ẩn còn trong tệp.</p>
            <button className="btn" onClick={() => setChecked(true)} disabled={!info}>{checked ? 'Kiểm tra lại' : 'Kiểm tra tài liệu'}</button>
            {checked && (found.length ? (
              <ul className="inspect-list">
                {found.map((f) => <li key={f.label}><span>{f.label}</span>{f.run && <button className="btn sm" onClick={f.run}>{f.act}</button>}</li>)}
                {found.filter((f) => f.act === 'Xóa').length > 1 && <li><b>Xóa tất cả mục có nút Xóa</b><button className="btn sm" onClick={() => found.forEach((f) => { if (f.act === 'Xóa') f.run?.(); })}>Xóa tất cả</button></li>}
              </ul>
            ) : <p className="inspect-ok">Không tìm thấy thông tin cần xóa trước khi chia sẻ.{p.dirty ? ' Lưu tệp để áp dụng.' : ''}</p>)}
          </div>
          {p.prot ? <ProtectCard api={p.prot} /> : <div className="info-card"><b>Bảo vệ tài liệu</b><p>Đặt mật khẩu mở tệp, hạn chế chỉnh sửa.</p></div>}
          <div className="info-card"><b>Phiên bản</b><p>P.Office tự lưu bản phục hồi khi đang soạn; mở lại ở P.Office Center › Phục hồi tài liệu nếu ứng dụng bị tắt đột ngột.</p></div>
        </div>
        {info && pr ? (
          <div className="props-col">
            <h3>Thuộc tính</h3>
            <dl className="props">
              <dt>Kích thước</dt><dd>{fmtSize(info.st.size)}</dd>
              {info.stats.map(([k, v]) => <Fragment key={k}><dt>{k}</dt><dd>{raw(v)}</dd></Fragment>)}
              {field('title', 'Tiêu đề')}
              {field('keywords', 'Thẻ')}
              {field('description', 'Ghi chú')}
              {all && <>{field('subject', 'Chủ đề')}{field('category', 'Thể loại')}{field('company', 'Công ty')}{field('manager', 'Quản lý')}</>}
            </dl>
            <h3>Ngày liên quan</h3>
            <dl className="props">
              <dt>Sửa lần cuối</dt><dd>{fmtDate(pr.modified)}</dd>
              <dt>Ngày tạo</dt><dd>{fmtDate(pr.created)}</dd>
              <dt>In lần cuối</dt><dd>{fmtDate(pr.lastPrinted)}</dd>
            </dl>
            <h3>Người liên quan</h3>
            <dl className="props">
              {field('creator', 'Tác giả', 'Thêm tác giả')}
              <dt>Người sửa cuối</dt><dd>{raw(pr.lastModifiedBy) || '—'} {pr.lastModifiedBy && !view && <button className="link-btn" onClick={() => set('lastModifiedBy', '')}>Xóa</button>}</dd>
            </dl>
            <button className="link-btn" onClick={() => setAll((v) => !v)}>{all ? 'Ẩn bớt thuộc tính' : 'Hiện tất cả thuộc tính'}</button>
            <p className="muted small">Sửa xong bấm Lưu (Ctrl+S) để ghi thuộc tính vào tệp.</p>
          </div>
        ) : (
          <dl className="props">
            <dt>Tên tệp</dt><dd>{raw(p.fileName)}</dd>
            <dt>Ứng dụng</dt><dd>{p.meta.name}</dd>
          </dl>
        )}
      </div>
    </>
  );
}

/** Tùy chọn: kiểm tra chính tả khi gõ (gạch đỏ của hệ điều hành) – mặc định tắt */
/** Ngôn ngữ giao diện: có hiệu lực từ lần mở sau (như Office), tài liệu đang mở không bị dựng lại */
function LangOpt() {
  const [v, setV] = useState(savedLang());
  return (
    <div className="opt-row">
      <span>Ngôn ngữ giao diện</span>
      <div className="opt-lang">
        <div className="seg" translate="no">
          {([['vi', 'Tiếng Việt'], ['en', 'English']] as const).map(([l, n]) => <button key={l} className={v === l ? 'on' : ''} aria-pressed={v === l} onClick={() => { saveLang(l); setV(l); }}>{n}</button>)}
        </div>
        {v !== lang() && <span className="opt-note" role="status" translate="no">{v === 'en' ? 'Đóng P.Office rồi mở lại để dùng tiếng Anh. Close and reopen P.Office to use English.' : 'Close and reopen P.Office to use Vietnamese. Đóng P.Office rồi mở lại để dùng tiếng Việt.'}</span>}
      </div>
    </div>
  );
}
function RecEveryOpt() {
  const [v, setV] = useState(recEvery());
  return (
    <div className="opt-row">
      <span>Ghi bản sao phục hồi mỗi</span>
      <select aria-label="Ghi bản sao phục hồi mỗi" value={v} onChange={(e) => { setRecEvery(+e.target.value); setV(+e.target.value); }}>
        {[[10, '10 giây'], [20, '20 giây (mặc định)'], [30, '30 giây'], [60, '1 phút'], [300, '5 phút']].map(([n, l]) => <option key={n} value={+n * 1000}>{l}</option>)}
      </select>
    </div>
  );
}
function SpellOpt() {
  const [on, set] = useSpellAsType();
  return <div className="opt-row"><span>Kiểm tra chính tả khi gõ (gạch đỏ của hệ điều hành; tiếng Việt nên dùng Xem lại › Chính tả, F7)</span><input type="checkbox" checked={on} onChange={(e) => set(e.target.checked)} /></div>;
}

/** Thanh lệnh dưới đáy cho điện thoại và màn ngoài máy gập (như Office cho Android/iPhone):
    hàng tab cuộn ngang; chạm một tab thì bảng lệnh của tab đó trượt lên (cùng lệnh với Ribbon bản máy tính),
    chạm lệnh xong (hoặc chạm ra ngoài, chạm lại tab) thì bảng tự thu lại. */
function PhoneBar(props: { tabs: Tab[]; tab: Tab; open: boolean; onFile: () => void; onTab: (id: string) => void; close: () => void; /** hai nút chỉnh cỡ, đứng yên ở cuối thanh */ tail?: ReactNode }) {
  const { tabs, tab, open, close } = props;
  // Đóng đầu trang, chân trang: đặt ở dòng tên thẻ, luôn thấy mà không chiếm chỗ của hàng lệnh
  const quit = tab.groups.find((g) => g.id === 'hfclose')?.items.flatMap((i) => (i.type === 'big' ? [i.cmd] : []))[0];
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!open) return;
    const onDown = (e: PointerEvent) => {
      const t = e.target as HTMLElement;
      if (ref.current?.contains(t) || t.closest('.menu, .ctx-menu, .dropdown, [role="menu"], .dlg, .modal')) return;
      close();
    };
    const tm = setTimeout(() => window.addEventListener('pointerdown', onDown));
    return () => { clearTimeout(tm); window.removeEventListener('pointerdown', onDown); };
  }, [open, close]);
  return (
    <div className={'m-bar' + (open ? ' open' : '')} ref={ref}>
      {open && <CmdSheet tab={tab} close={close} />}
      {/* thẻ ngữ cảnh tự mở (vd. Danh sách): một hàng lệnh ngay trên thanh thẻ, Thêm mở bảng đủ lệnh */}
      {!open && tab.autoOpen && (
        <div className="m-quick">
          <div className="m-quick-h"><span className="m-quick-l">{tab.label}</span>
            {quit && <button type="button" className="m-quick-x" onMouseDown={(e) => e.preventDefault()} onClick={() => quit.onClick?.()}><X size={16} />{quit.label}</button>}</div>
          <TouchRow tab={quit ? { ...tab, groups: tab.groups.filter((g) => g.id !== 'hfclose') } : tab} onMore={() => props.onTab(tab.id)} moreOn={false} />
        </div>
      )}
      <div className="m-row">
        <nav className="m-tabs" aria-label="Thẻ lệnh">
          <button className="m-tab file" onClick={props.onFile}>Tệp</button>
          {tabs.map((t) => (
            <button
              key={t.id}
              className={'m-tab' + (t.id === tab.id && open ? ' on' : '') + (t.contextual ? ' ctx' : '')}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => props.onTab(t.id)}
            >
              {t.label}
            </button>
          ))}
          <button className="m-tab info" onMouseDown={(e) => e.preventDefault()} onClick={showAbout}><Info size={15} strokeWidth={1.6} />Thông tin phần mềm</button>
        </nav>
        {props.tail}
      </div>
    </div>
  );
}

/** Hai nút chỉnh cỡ ở thanh dưới trên máy cảm ứng (duyệt 26/12/2026): cỡ trang (45%) và cỡ giao diện (Aa); chạm mới mở bảng chỉnh,
    chạm ra ngoài hoặc chạm lại nút thì đóng – lúc đóng không gì nằm đè lên trang, ghi chú, thẻ trang tính. */
function SizeButtons(q: {
  zLabel: string; zoom: number; setZoom: (z: number) => void; fit: () => number;
  ui: number; stepUi: (d: 1 | -1) => void; uiMin: boolean; uiMax: boolean; uiCap: number; compact: boolean;
}) {
  const [open, setOpen] = useState<'' | 'z' | 'u'>('');
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!open) return;
    const down = (e: PointerEvent) => { if (!ref.current?.contains(e.target as Node)) setOpen(''); };
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') setOpen(''); };
    window.addEventListener('pointerdown', down, true); window.addEventListener('keydown', key, true);
    return () => { window.removeEventListener('pointerdown', down, true); window.removeEventListener('keydown', key, true); };
  }, [open]);
  const low = q.zLabel.toLowerCase();
  const z = (n: number) => q.setZoom(Math.max(25, Math.min(300, n)));
  const pop = (name: string, val: number, less: ReactNode, more: ReactNode, chips: ReactNode) => (
    <div className="sz-pop" role="group" aria-label={name}>
      <div className="sz-main">{less}<div className="sz-val"><b>{val}%</b><small>{name}</small></div>{more}</div>
      <div className="sz-chips">{chips}</div>
    </div>
  );
  return (
    // giữ con trỏ và bàn phím của trang khi chạm vào các nút này
    <div className={'sz' + (q.compact ? ' compact' : '')} ref={ref} onMouseDown={(e) => e.preventDefault()}>
      <button className={'sz-btn' + (open === 'z' ? ' on' : '')} aria-label={'Cỡ ' + low} aria-expanded={open === 'z'} onClick={() => setOpen(open === 'z' ? '' : 'z')}>
        {!q.compact && <ZoomIn size={15} />}<span className="z-pct">{q.zoom}%</span>
      </button>
      <button className={'sz-btn' + (open === 'u' ? ' on' : '')} aria-label="Cỡ giao diện" aria-expanded={open === 'u'} onClick={() => setOpen(open === 'u' ? '' : 'u')}>
        <span className="sz-aa" aria-hidden="true">A<small>a</small></span>{!q.compact && <span className="ui-pct">{q.ui}%</span>}
      </button>
      {open === 'z' && pop('Cỡ ' + low, q.zoom,
        <button aria-label={'Thu nhỏ ' + low} onClick={() => z(Math.round((q.zoom - 10) / 10) * 10)}>−</button>,
        <button aria-label={'Phóng to ' + low} onClick={() => z(Math.round((q.zoom + 10) / 10) * 10)}>+</button>,
        <><button className="main" onClick={() => z(q.fit())}>Vừa màn hình</button>{[100, 150].map((n) => <button key={n} onClick={() => z(n)}>{n}%</button>)}</>)}
      {open === 'u' && pop('Cỡ giao diện', q.ui,
        <button className="aa" aria-label="Thu nhỏ giao diện" disabled={q.uiMin} onClick={() => q.stepUi(-1)}>A−</button>,
        <button className="aa" aria-label="Phóng to giao diện" disabled={q.uiMax} title={q.uiMax ? 'Đã là cỡ lớn nhất vừa màn hình' : undefined} onClick={() => q.stepUi(1)}>A+</button>,
        <><button className="main" onClick={() => setUiScale(100)}>Mặc định</button>{[110, 125].map((n) => <button key={n} disabled={n >= q.uiCap} onClick={() => setUiScale(n)}>{n}%</button>)}</>)}
    </div>
  );
}

/** cỡ giao diện trên điện thoại, máy tính bảng, máy gập */
const TOUCH_UI = [90, 100, 110, 125, 150];

/** Bảng đủ lệnh của một thẻ (các nhóm Ribbon xếp dọc, nút lớn): điện thoại trượt lên từ thanh dưới đáy,
    màn trong mở từ nút Thêm, gập nửa máy thì nằm cố định ở nửa dưới (docked). Chạm lệnh xong tự thu lại (trừ docked). */
function CmdSheet({ tab, close, docked, cls }: { tab: Tab; close?: () => void; docked?: boolean; cls?: string }) {
  return (
    <div
      className={'m-sheet' + (cls ? ' ' + cls : '') + (docked ? ' docked' : '')}
      role="dialog"
      aria-label={'Lệnh ' + tab.label}
      onClick={(e) => {
        if (docked || !close) return;
        const t = e.target as HTMLElement;
        // mục bật/tắt giữ menu mở (tích nhiều mục liền) thì bảng lệnh cũng không thu lại
        if (t.closest('select, input, textarea, .has-menu, .rb-caret, .rb-gal-more, .m-sheet-head, [data-keep]')) return;
        if (t.closest('button')) setTimeout(close, 0);
      }}
      onChange={() => { if (!docked && close) setTimeout(close, 0); }}
    >
      <div className="m-sheet-head">
        {!docked && <span className="m-grip" />}
        <b>{tab.label}</b>
        {close && <button className="m-sheet-x" aria-label="Đóng" onClick={close}><ChevronDown size={18} /></button>}
      </div>
      <RibbonBody tab={tab} />
    </div>
  );
}
