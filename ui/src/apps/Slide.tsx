import { useFontList } from '../shell/fonts';
import { currentFormFactor, fitZoom } from '../shell/formfactor';
import { fxStar, slideLayoutIcon, tableIcon } from '../shell/menu-icons';
import { useDocProps } from '../shell/docprops';
import { useEffect, useMemo, useRef, useState } from 'react';
import {
  ClipboardPaste, Scissors, Copy, Paintbrush, Plus, LayoutTemplate, Bold, Italic, Underline, AlignLeft, AlignCenter,
  AlignRight, List, ListOrdered, RectangleHorizontal, Circle, ArrowRight, Star, Triangle, Table, Image, ChartColumn,
  Type, Omega, Monitor, MonitorSpeaker, Play, Presentation, PanelLeft, Timer, Sparkles, Trash2, CopyPlus, Layers, PaintBucket, Frame,
  Grid2x2, StickyNote, BookOpen, Search, Replace, MousePointer2, Film, Music, MessageSquarePlus, SpellCheck, Eye,
  FolderPlus, ChevronDown, ChevronRight, ChevronUp, RotateCcw, Settings2, X, Calendar, Hash,
  PanelRight, Wand2, Pencil, LayoutPanelTop, Heading, SquareDashed, Palette, Clock, MousePointerClick, Repeat, Brush, Info,
  Link2, EyeOff, Grid3x3, Crosshair, BringToFront, SendToBack, ArrowUp, ArrowDown, Rows3, Columns3, MessageSquare, Reply,
  AArrowUp, AArrowDown, Strikethrough, RemoveFormatting, Baseline, AlignJustify, ListIndentIncrease, ListIndentDecrease, ArrowUpDown,
  AlignVerticalJustifyCenter, AlignVerticalJustifyStart, AlignVerticalJustifyEnd, TextCursor, RotateCw, RotateCcwSquare, ClipboardCopy,
} from 'lucide-react';
import { CHART_TYPES, ChartDialog, type ChartSpec } from './writer/chart';
import { Shell } from '../shell/Shell';
import { APPS, big, ic, sel, sm, stack, type Tab } from '../shell/types';
import { PopupMenu, type MenuItem } from '../shell/Menu';
import { colorItems } from '../shell/colors';
import { useActiveRef } from '../shell/docs';
import { findShare, shareFind, useDocActivation } from '../shell/find-share';
import { Dialog, SymbolDialog, notify, soon } from '../shell/ui';
import { SpellDialog } from '../shell/SpellDialog';
import type { AppProps } from './Writer';
import {
  CLS_COLOR, CLS_LABEL, DIRS, EFFECTS, FONTS, LAYOUT_PRESETS, START_LABEL, THEMES, TRANSITIONS, animStyle, defaultMaster, expand,
  makeLayouts, newAnim, newTransition, timeline, uid, type Anim, type AnimClass, type HF, type Layout, type Master, type Ph,
  type Shape, type ShowSetup, type SlideT, type SlideSize, type Comment, type Para, type Rich, type Run, DEFAULT_SIZE, SIZE_PRESETS,
} from './slide/model';
import { SlideView, chartTheme, phRichOf, shapeRichOf, type Deck, type PhKey } from './slide/SlideView';
import { plainOf, restyleRich, paraText, richFromDom, richFromPlain, runCss } from './slide/rich';
import {
  PPT_SIZES, allRange, collapsed as isCollapsed, fmtSize, lineCol, mapParas, mapRuns, order, paraLen, plainText, plainWithMarks, richOfPlain, rtPoint, rtPos, runAt, runsIn,
  stepSize, wordAt, type PlainBase, type TPos,
} from './slide/textfmt';
import { typingSpan } from './writer/charfmt';
import { slidePrintPages, SLIDE_PRINT_LAYOUTS, type SlidePrintLayout } from './slide/print';
import { runPrint } from '../shell/print';
import type { PrintOpts } from '../shell/print-opts';
import { PrintPreview } from '../shell/PrintPreview';
import { TrimDialog, frameAt, frameOf, mediaApi, probeMedia } from './slide/media-ui';
import { START_LABEL as MEDIA_START, VOL_LEVELS, mediaExt, parseSec, volLabel } from './slide/media';
import type { Bullet, Media, MediaStart } from './slide/model';
import { CheckSquare, Square, Volume2, VolumeX, ImagePlus, ImageMinus, Clapperboard, Download, Pause, AudioLines } from 'lucide-react';
import { useRecovery } from '../shell/recovery';
import { MasterCanvas } from './slide/MasterView';
import { SlideShow } from './slide/SlideShow';
import { readPptx, type PptxFile } from './slide/pptx-read';
import { isCfb } from './ooxml/cfb';
import { useFileProt } from '../shell/FileProtUi';
import { writePptx } from './slide/pptx-write';
import { openFile, saveFile, FT, withExt, type FileRef, type OpenedFile } from '../shell/files';
import { addRecent } from '../shell/recent';

/* ---------- định dạng chữ trên trang chiếu ---------- */
type TTarget = { ph?: PhKey; sh?: string };
type TextFmt = { font: string; sz: number; b: boolean; i: boolean; u: boolean; st: boolean; al: Para['algn']; bu?: 'ul' | 'ol' | '' };
const isPh = (id: string | null | undefined): id is PhKey => id === 'title' || id === 'body' || id === 'body2';
/** khung chữ đang sửa trên trang chiếu (chỗ giữ chỗ hoặc hình; bỏ qua ô bảng) */
function editHostOf(n: Node | null): { el: HTMLElement; t: TTarget; plain: boolean } | null {
  const el = (n instanceof Element ? n : n?.parentElement)?.closest<HTMLElement>('[contenteditable="true"]');
  if (!el || el.tagName === 'TD' || !el.closest('.slide-stage .slide')) return null;
  const sh = el.closest<HTMLElement>('[data-sh]')?.dataset.sh, ph = el.closest<HTMLElement>('[data-ph]')?.dataset.ph;
  if (!sh && !isPh(ph)) return null;
  return { el, t: sh ? { sh } : { ph: ph as PhKey }, plain: !el.classList.contains('rt') };
}
/** định dạng tại con trỏ (đọc kiểu tính toán của trình duyệt) */
function domFmt(sl: Selection, root: HTMLElement, k: number): TextFmt {
  const n = sl.focusNode; const el = ((n instanceof HTMLElement ? n : n?.parentElement) ?? root) as HTMLElement;
  const cs = getComputedStyle(el);
  let u = false, st = false;
  for (let x: HTMLElement | null = el; x && x !== root.parentElement; x = x.parentElement) { const d = getComputedStyle(x).textDecorationLine; if (d.includes('underline')) u = true; if (d.includes('line-through')) st = true; if (x === root) break; }
  const ta = getComputedStyle(el.closest('.rt-p') ?? root).textAlign;
  return {
    font: (cs.fontFamily.split(',')[0] ?? '').replace(/["']/g, '').trim(), sz: Math.round((parseFloat(cs.fontSize) / (k || 1)) * 2) / 2,
    b: parseInt(cs.fontWeight) >= 600, i: cs.fontStyle === 'italic', u, st, al: ta === 'center' ? 'ctr' : ta === 'right' || ta === 'end' ? 'r' : ta === 'justify' ? 'just' : 'l',
  };
}

/** phần giữ lại của tệp đã mở để ghi lại không mất dữ liệu */
type DocKeep = Pick<PptxFile, 'keep' | 'objs' | 'layoutParts' | 'masterPart' | 'size' | 'scale' | 'offX' | 'offY'>;
const blankDeck = (): SlideT[] => [{ id: uid(), layout: 'title', title: 'Bấm để thêm tiêu đề', body: 'Bấm để thêm phụ đề', body2: '', notes: '', shapes: [], anims: [], transition: newTransition() }];

const S = (p: Partial<SlideT> & { title: string }): SlideT => ({ id: uid(), layout: 'content', body: '', body2: '', notes: '', shapes: [], anims: [], transition: newTransition(), ...p });
const initial = (): SlideT[] => {
  const shape: Shape = { id: uid(), kind: 'rect', x: 600, y: 300, w: 260, h: 140, fill: '#fbeaf1', stroke: '#9D174D', text: 'Ảnh · Bảng · Biểu đồ', name: 'Hình chữ nhật 1' };
  const s2 = S({
    title: 'Kết quả chính', body: '• Hoàn thành khung giao diện Ribbon\n• Writer, Sheet, Slide dùng chung nền tảng\n• Gõ tiếng Việt ổn định',
    notes: 'Nhấn mạnh tiến độ đúng kế hoạch.', transition: { ...newTransition('Đẩy'), dir: 'right' }, shapes: [shape], section: 'Kết quả',
    anims: [{ ...newAnim('body', 'in', 'Bay vào'), byPara: true }, { ...newAnim(shape.id, 'in', 'Thu phóng'), start: 'after', delay: 0.25 }, newAnim(shape.id, 'em', 'Phóng to')],
  });
  return [
    S({ title: 'BÁO CÁO TỔNG KẾT 2026', layout: 'title', body: 'P.OFFICE – bộ phần mềm văn phòng', notes: 'Chào hỏi, giới thiệu mục tiêu buổi báo cáo.', transition: newTransition('Mờ dần'), section: 'Mở đầu' }),
    s2,
    S({ title: 'Writer và Sheet', layout: 'two', body: '• Ribbon đủ tab\n• Mục lục tự cập nhật\n• Xem trước khi in', body2: '• Khoảng 120 hàm\n• Cố định ngăn\n• In nhiều trang tính', transition: newTransition('Quét') }),
    S({ title: 'Kế hoạch 2027', layout: 'section', body: 'Phát hành bản 1.0 và các bản 1.x', transition: newTransition('Thu phóng'), section: 'Định hướng' }),
    S({ title: 'Việc tiếp theo', body: '• Phát hành bản 1.0\n• Bổ sung chức năng P2\n• Thu thập phản hồi người dùng', transition: newTransition('Tách') }),
  ];
};

const num = (n: number) => n.toFixed(2).replace('.', ',');
const parse = (v: string) => +v.replace(',', '.');
const DURS = ['0,01', '0,25', '0,50', '0,60', '0,75', '1,00', '1,50', '2,00', '3,00'];
const DELAYS = ['0,00', '0,25', '0,50', '1,00', '1,50', '2,00', '3,00'];
const AFTERS = ['Không', '2', '3', '5', '10', '15', '30'];
const THEME_COLORS = ['#9D174D', '#3C81B5', '#0F766E', '#C00000', '#b45309', '#38bdf8'];
const TR_CLASS = (t: SlideT['transition']) => ({ 'Mờ dần': 'tr-fade', 'Đẩy': 'tr-push-' + t.dir, 'Quét': 'tr-wipe-' + t.dir, 'Tách': 'tr-split', 'Che': 'tr-cover-' + t.dir, 'Hiện ra': 'tr-reveal', 'Thu phóng': 'tr-zoom' } as Record<string, string>)[t.type];

/** biểu tượng bố cục trang chiếu: theo loại, tệp PPTX (loại custom) đoán theo tên bố cục */
function layIcon(l: { kind: string; name: string }) {
  if (l.kind !== 'custom') return slideLayoutIcon(l.kind);
  const n = l.name.toLowerCase();
  const k = /caption|chú thích/.test(n) ? (/picture|ảnh/.test(n) ? 'picture' : 'caption') : /vertical title|tiêu đề dọc/.test(n) ? 'vtitle' : /vertical|dọc/.test(n) ? 'vertical'
    : /comparison|so sánh/.test(n) ? 'compare' : /two|hai/.test(n) ? 'two' : /section|phần/.test(n) ? 'section' : /title only|chỉ tiêu đề/.test(n) ? 'titleOnly'
      : /blank|trống/.test(n) ? 'blank' : /title slide|trang tiêu đề/.test(n) ? 'title' : 'content';
  return slideLayoutIcon(k);
}

export default function Slide({ theme: uiTheme, setTheme, onHome, fileName, initialFile, onFileName, onDirty, openExternal, newDoc, docId, sample, startDirty }: AppProps) {
  const activeRef = useActiveRef();
  /* ô chọn phông: mọi phông đã cài trên máy + phông của bản trình chiếu */
  const fontList = useFontList();
  const [slides, setSlides] = useState<SlideT[]>(() => (initialFile || !sample ? blankDeck() : initial()));
  const [cur, setCur] = useState(0);
  /* Hoàn tác/Làm lại như PowerPoint: mọi thao tác trên trang chiếu (di chuyển, xóa, định dạng, dấu đầu dòng, sửa chữ…);
     kéo chuột liên tục (di chuyển/đổi cỡ) gộp thành một bước */
  const hist = useRef<{ past: { slides: SlideT[]; cur: number }[]; future: { slides: SlideT[]; cur: number }[]; last: SlideT[] | null; lastCur: number; skip: boolean; gesture: number }>({ past: [], future: [], last: null, lastCur: 0, skip: false, gesture: 0 });
  useEffect(() => {
    const h = hist.current;
    if (h.last && h.last !== slides && !h.skip) {
      if (h.gesture !== 2) { h.past.push({ slides: h.last, cur: h.lastCur }); if (h.past.length > 100) h.past.shift(); }
      if (h.gesture === 1) h.gesture = 2;
      h.future = [];
    }
    h.skip = false; h.last = slides; h.lastCur = cur;
  }, [slides]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { hist.current.lastCur = cur; }, [cur]);
  const [multi, setMulti] = useState<Set<number>>(new Set());
  const [objSel, setObjSel] = useState<string | null>(null);
  /** thumb: menu chuột phải của trang chiếu – dựng lại sau khi đã chọn trang vừa bấm (lệnh tác động đúng trang đó) */
  const [ctxMenu, setCtxMenu] = useState<{ x: number; y: number; items: MenuItem[]; thumb?: number } | null>(null);
  const [master, setMaster] = useState<Master>(defaultMaster);
  const [layouts, setLayouts] = useState<Layout[]>(makeLayouts);
  const [hf, setHf] = useState<HF>({ date: false, dateAuto: true, dateFixed: '15/12/2026', num: true, footer: true, footerText: sample ? 'P.OFFICE – Báo cáo tổng kết' : '', notOnTitle: true });
  const [zoom, setZoom] = useState(() => fitZoom(960, 72));
  const [view, setView] = useState<'normal' | 'sorter' | 'notes' | 'master'>('normal');
  const [masterSel, setMasterSel] = useState<string>('master');
  const [phSel, setPhSel] = useState<number | null>(null);
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set());
  const [show, setShow] = useState<null | { i: number; presenter: boolean }>(null);
  const [setup, setSetup] = useState<ShowSetup>({ loop: false, useTimings: true, showHidden: false, mode: 'full' });
  const [dlg, setDlg] = useState<null | 'spell' | 'hf' | 'setup' | 'secAdd' | 'secRename' | 'layoutRename' | 'find' | 'size' | 'link' | 'table' | 'numStart'>(null);
  // W54: hộp Tìm và Thay thế dùng chung giữa các tab tệp
  useDocActivation((act) => {
    if (!act) { if (dlg === 'find') setDlg(null); return; }
    if (findShare.open && dlg === null) setDlg('find');
  });
  const [slideSize, setSlideSize] = useState<SlideSize>(DEFAULT_SIZE);
  const [clip, setClip] = useState<{ kind: 'shapes'; items: Shape[] } | { kind: 'slides'; items: SlideT[] } | null>(null);
  const [fmtPainter, setFmtPainter] = useState<Partial<Shape> | null>(null);
  const fmtSticky = useRef(false);
  const fmtAt = useRef(0);
  const [selPane, setSelPane] = useState(false);
  const [cmtPane, setCmtPane] = useState(false);
  const [grid, setGrid] = useState(false);
  const [guides, setGuides] = useState(false);
  const [chartEdit, setChartEdit] = useState<{ id?: string; spec?: ChartSpec } | null>(null);
  const [cellSel, setCellSel] = useState<{ id: string; r: number; c: number } | null>(null);
  const [cmtFocus, setCmtFocus] = useState<string | null>(null);
  const [nameInput, setNameInput] = useState('');
  const [symbol, setSymbol] = useState(false);
  // điện thoại / màn ngoài máy gập: ngăn hiệu ứng, ghi chú đóng sẵn như PowerPoint di động
  const [animPane, setAnimPane] = useState(() => currentFormFactor() === 'desktop');
  const [animSel, setAnimSel] = useState<string | null>(null);
  const [painter, setPainter] = useState<Anim[] | null>(null);
  const [preview, setPreview] = useState<{ key: number; from: number } | null>(null);
  const [trKey, setTrKey] = useState(0);
  const [requestTab, setRequestTab] = useState<{ id: string; n: number }>();
  const [dragFrom, setDragFrom] = useState<number | null>(null);
  /* ---------- tệp ---------- */
  const [fileRef, setFileRef] = useState<FileRef | null>(null);
  const [docKeep, setDocKeep] = useState<DocKeep | null>(null);
  const [unsupported, setUnsupported] = useState<string[]>([]);
  const [docTitle, setDocTitle] = useState<string | undefined>();
  const snapshot = useMemo(() => JSON.stringify({ slides, master, layouts, hf, slideSize }), [slides, master, layouts, hf, slideSize]);
  const [savedSnap, setSavedSnap] = useState<string | null>(null);
  useEffect(() => { if (savedSnap === null && !initialFile) setSavedSnap(snapshot); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const [forceDirty, setForceDirty] = useState(!!startDirty);
  // bảo vệ tệp: mật khẩu mở/sửa, chế độ Chỉ đọc (Mục 7.11)
  const fprot = useFileProt('slide', () => setForceDirty(true));
  const dirty = forceDirty || (savedSnap !== null && snapshot !== savedSnap);
  useEffect(() => { onDirty?.(dirty); }, [dirty]); // eslint-disable-line react-hooks/exhaustive-deps
  const displayName = fileRef?.name ?? fileName ?? 'Bao_cao_tong_ket.pptx';
  const picInput = useRef<HTMLInputElement>(null);
  /* video/âm thanh (Chèn › Phương tiện) như PowerPoint */
  const videoInput = useRef<HTMLInputElement>(null);
  const audioInput = useRef<HTMLInputElement>(null);
  const posterInput = useRef<HTMLInputElement>(null);
  const [trimFor, setTrimFor] = useState<string | null>(null);
  const [, setMediaTick] = useState(0);
  useEffect(() => { const f = () => setMediaTick((n) => n + 1); window.addEventListener('po-media', f); return () => window.removeEventListener('po-media', f); }, []);
  const dprops = useDocProps();
  const loadFile = async (f: OpenedFile) => {
    try {
      // tệp có mật khẩu: hỏi mật khẩu mở/sửa trước khi đọc
      { const u = await fprot.unlock(f); if (!u) { notify(`Đã hủy mở ${f.name}.`); return; } f = u; }
      // PowerPoint 97–2003 (.ppt): dịch sang PPTX khi mở; lưu sẽ ghi ra tệp .pptx mới cạnh tệp gốc (không ghi đè .ppt)
      let legacy: string[] | null = null;
      if (isCfb(new Uint8Array(f.data, 0, Math.min(8, f.data.byteLength)))) {
        const { pptToPptx } = await import('./slide/ppt-read');
        const r = await pptToPptx(f.data); legacy = r.notes;
        f = { ...f, data: r.pptx, name: f.name.replace(/\.ppt$/i, '') + '.pptx', path: f.path?.replace(/\.ppt$/i, '.pptx'), handle: undefined };
      }
      void dprops.load(f.data);
      const x = await readPptx(f.data);
      setSlides(x.slides); setMaster(x.master); setLayouts(x.layouts); setHf(x.hf); setSlideSize(x.canvas);
      hist.current = { past: [], future: [], last: null, lastCur: 0, skip: true, gesture: 0 };
      setCur(0); setMulti(new Set()); setObjSel(null); setAnimSel(null); setView('normal');
      setDocKeep({ keep: x.keep, objs: x.objs, layoutParts: x.layoutParts, masterPart: x.masterPart, size: x.size, scale: x.scale, offX: x.offX, offY: x.offY });
      setUnsupported(x.unsupported); setDocTitle(x.title);
      setSavedSnap(JSON.stringify({ slides: x.slides, master: x.master, layouts: x.layouts, hf: x.hf, slideSize: x.canvas }));
      const ref = { name: f.name, path: f.path, handle: f.handle }; setFileRef(ref); onFileName?.(f.name); addRecent(f.name, 'slide', f.path);
      if (legacy) { if (legacy.length) setUnsupported([...x.unsupported, `Tệp PowerPoint 97–2003 – chưa đọc: ${legacy.join(', ')}`]); notify(`Đã mở tệp PowerPoint 97–2003. Khi lưu sẽ ghi thành ${f.name}${legacy.length ? ` (chưa đọc được: ${legacy.join(', ')})` : ''}.`); }
      else if (x.unsupported.length) notify(`Đã mở ${f.name}. Có ${x.unsupported.length} loại thành phần P.Office chưa chỉnh sửa được, sẽ giữ nguyên khi lưu.`); else notify(`Đã mở ${f.name}`);
    } catch (e) { notify(`Không đọc được tệp ${f.name}: ${(e as Error).message}`); }
  };
  useEffect(() => { if (initialFile) void loadFile(initialFile); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const doSave = async (forceDialog = false) => {
    try {
      const bytes = await dprops.apply(await writePptx({ slides, master, layouts, hf, title: docTitle ?? displayName.replace(/\.[^.]+$/, ''), ...(docKeep ?? {}), canvas: slideSize }));
      // tệp mở Chỉ đọc: Lưu buộc lưu thành tệp mới như PowerPoint
      const ref = await saveFile(await fprot.seal(bytes), withExt(displayName, 'pptx'), [FT.pptx], fileRef ?? undefined, forceDialog || fprot.readOnly);
      if (!ref) return;
      fprot.setReadOnly(false);
      setFileRef(ref); setSavedSnap(snapshot); setForceDirty(false);
      // lần lưu sau ghi lại trên chính tệp vừa ghi (master/bố cục/ảnh đã nằm trong đó)
      const again = await readPptx(bytes);
      setDocKeep({ keep: again.keep, objs: again.objs, layoutParts: again.layoutParts, masterPart: again.masterPart, size: again.size, scale: again.scale, offX: again.offX, offY: again.offY });
      const fix = (x: (typeof slides)[number], i: number) => ({ ...x, part: again.slides[i]?.part, trRaw: undefined, timingRaw: undefined });
      setSlides((ss) => ss.map(fix));
      // ảnh chụp "đã lưu" tính trên đúng các trang vừa ghi (sau khi gắn phần tệp mới) – không thì vừa lưu xong đã hiện Chưa lưu
      setSavedSnap(JSON.stringify({ slides: slides.map(fix), master, layouts, hf, slideSize }));
      onFileName?.(ref.name); addRecent(ref.name, 'slide', ref.path);
      notify(`Đã lưu ${ref.name}`);
    } catch (e) { notify(`Không lưu được: ${(e as Error).message}`); }
  };
  const doOpen = async () => { const f = await openFile([FT.pptx, FT.docx, FT.xlsx]); if (!f) return; if (openExternal) openExternal(f); else void loadFile(f); };

  useRecovery({ docId, app: 'slide', name: displayName, dirty, tick: snapshot, getBytes: async () => fprot.seal(await writePptx({ slides, master, layouts, hf, title: docTitle ?? displayName.replace(/\.[^.]+$/, ''), ...(docKeep ?? {}), canvas: slideSize })), path: fileRef?.path });
  /* ---------- tự lưu (AutoSave): chỉ ghi khi đã có tệp trên máy ---------- */
  const [autoSave, setAutoSave] = useState(false);
  const autoSaveRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const canAutoSave = !!(fileRef?.handle || fileRef?.path);
  useEffect(() => {
    if (!autoSave || !dirty || !canAutoSave) return;
    if (autoSaveRef.current) clearTimeout(autoSaveRef.current);
    autoSaveRef.current = setTimeout(() => { void doSave(false); }, 2000);
    return () => { if (autoSaveRef.current) clearTimeout(autoSaveRef.current); };
  }, [autoSave, dirty, snapshot]); // eslint-disable-line react-hooks/exhaustive-deps
  const toggleAutoSave = () => { const v = !autoSave; setAutoSave(v); notify(v ? (canAutoSave ? 'Tự lưu: Bật' : 'Tự lưu đã bật: sẽ tự ghi sau khi tệp được lưu lên máy lần đầu (Ctrl+S).') : 'Tự lưu: Tắt'); };
  const insertMedia = async (file: File, type: Media['type']) => {
    // tệp lớn mới báo "Đang chèn…" (tệp nhỏ chèn ngay, chỉ còn thông báo kết quả)
    const slow = setTimeout(() => notify(type === 'video' ? 'Đang chèn video…' : 'Đang chèn âm thanh…'), 600);
    try {
      const { media, poster, w: w0, h: h0 } = await probeMedia(file, type).finally(() => clearTimeout(slow));
      let w = w0, h = h0;
      if (type === 'video') { const k = Math.min(1, (slideSize.w * 0.7) / w0, (slideSize.h * 0.7) / h0); w = Math.round(w0 * k); h = Math.round(h0 * k); }
      const sh: Shape = { id: uid(), kind: 'image', x: Math.round((slideSize.w - w) / 2), y: Math.round((slideSize.h - h) / 2), w, h, fill: 'transparent', stroke: 'transparent', src: poster, name: file.name, media };
      patch({ shapes: [...s.shapes, sh] }); setObjSel(sh.id);
      notify(type === 'video' ? `Đã chèn video “${file.name}”. Tab Phát lại: Bắt đầu, Cắt video, Lặp lại…` : `Đã chèn âm thanh “${file.name}”. Tab Phát lại: Phát ở nền, Lặp lại…`);
    } catch { notify('Không đọc được tệp phương tiện này.'); }
  };
  const patchMedia = (id: string, mp: Partial<Media>) => { const sh = s.shapes.find((x) => x.id === id); if (sh?.media) patchShape(id, { media: { ...sh.media, ...mp } }); };
  const mediaToggle = (id: string) => mediaApi('edit', id)?.toggle();
  const saveMedia = async (sh: Shape) => {
    const m = sh.media!; const i0 = m.src.indexOf(','); const bin = atob(m.src.slice(i0 + 1)); const bytes = new Uint8Array(bin.length); for (let k = 0; k < bin.length; k++) bytes[k] = bin.charCodeAt(k);
    const ext = mediaExt(m); const base = (m.file ?? sh.name ?? (m.type === 'video' ? 'video' : 'am-thanh')).replace(/\.[^.]+$/, '');
    const r = await saveFile(bytes, `${base}.${ext}`, [{ desc: m.type === 'video' ? 'Video' : 'Âm thanh', ext: [ext], mime: m.mime }]);
    if (r) notify(`Đã lưu phương tiện “${r.name}”.`);
  };
  /** Ảnh bìa (Định dạng video › Ảnh bìa): Khung hiện tại / Ảnh từ tệp / Đặt lại (khung đầu) */
  const posterCurrent = (sh: Shape) => { const v = mediaApi('edit', sh.id)?.el(); const src = v && v instanceof HTMLVideoElement ? frameOf(v) : null; if (src) { patchShape(sh.id, { src }); notify('Đã đặt khung hiện tại làm ảnh bìa.'); } else notify('Phát hoặc tua video tới khung cần lấy rồi bấm lại.'); };
  const posterReset = async (sh: Shape) => { const fr = await frameAt(sh.media!.src, sh.media!.trimSt ?? 0); if (fr.poster) { patchShape(sh.id, { src: fr.poster }); notify('Đã đặt lại ảnh bìa về khung đầu của video.'); } };
  /** menu Bắt đầu, Âm lượng dùng chung cho tab Phát lại và menu chuột phải */
  const startItems = (sh: Shape): MenuItem[] => (['seq', 'auto', 'click'] as MediaStart[]).map((k) => ({ label: MEDIA_START[k], checked: sh.media!.start === k, icon: I16(k === 'auto' ? Clock : k === 'click' ? MousePointerClick : Play), onClick: () => patchMedia(sh.id, { start: k }) }));
  const volItems = (sh: Shape): MenuItem[] => [...VOL_LEVELS.map(([l, v]) => ({ label: l, checked: !sh.media!.mute && volLabel(sh.media!) === l, icon: I16(Volume2), onClick: () => patchMedia(sh.id, { vol: v, mute: undefined }) })), { label: 'Tắt tiếng', checked: !!sh.media!.mute, icon: I16(VolumeX), onClick: () => patchMedia(sh.id, { mute: true }) }];
  const insertPicture = (file: File) => {
    const r = new FileReader();
    r.onload = () => {
      const src = String(r.result);
      const img = new window.Image();
      img.onload = () => {
        const maxW = 400, maxH = 300; const k = Math.min(1, maxW / img.naturalWidth, maxH / img.naturalHeight);
        const w = Math.round(img.naturalWidth * k), h = Math.round(img.naturalHeight * k);
        const sh: Shape = { id: uid(), kind: 'image', x: Math.round((slideSize.w - w) / 2), y: Math.round((slideSize.h - h) / 2), w, h, fill: 'transparent', stroke: 'transparent', src, name: file.name };
        patch({ shapes: [...s.shapes, sh] }); setObjSel(sh.id);
      };
      img.src = src;
    };
    r.readAsDataURL(file);
  };

  const deck: Deck = { master, layouts, hf, size: slideSize };
  /* ---------- in: toàn trang, ghi chú, dàn ý, phát tay ---------- */
  const [printLayout, setPrintLayout] = useState<SlidePrintLayout>('full');
  const [printHidden, setPrintHidden] = useState(false);
  const [printFrame, setPrintFrame] = useState(false);
  const buildPrint = () => slidePrintPages(slides, deck, printLayout, { title: displayName.replace(/\.[^.]+$/, ''), hidden: printHidden, frame: printFrame });
  const previewKey = `${printLayout}|${printHidden}|${printFrame}|${slides.length}|${slideSize.w}x${slideSize.h}`;
  const printPreview = <PrintPreview key={previewKey} build={buildPrint} />;
  const printSettings = (
    <>
      <label className="field">Bố cục in<select value={printLayout} onChange={(e) => setPrintLayout(e.target.value as SlidePrintLayout)}>{SLIDE_PRINT_LAYOUTS.map((l) => <option key={l.id} value={l.id}>{l.name}</option>)}</select></label>
      <label className="check"><input type="checkbox" checked={printFrame} onChange={(e) => setPrintFrame(e.target.checked)} /> Đóng khung trang chiếu</label>
      <label className="check"><input type="checkbox" checked={printHidden} onChange={(e) => setPrintHidden(e.target.checked)} /> In cả trang chiếu ẩn</label>
    </>
  );
  const doPrint = (mode: 'print' | 'pdf', o?: PrintOpts) => { const d = buildPrint(); return runPrint({ title: displayName.replace(/\.[^.]+$/, ''), wMm: d.pw, hMm: d.ph, pages: d.pages }, mode, o); };
  const s = slides[cur];
  const layoutOf = (x: SlideT) => layouts.find((l) => l.id === x.layout) ?? layouts[0];

  /* ---------- thao tác trang chiếu ---------- */
  const undoRedo = (redo: boolean) => {
    // đang gõ trong khung chữ: hoàn tác thao tác gõ của chính khung đó
    const ae = document.activeElement as HTMLElement | null;
    if (ae?.isContentEditable) {
      const before = ae.innerHTML;
      document.execCommand(redo ? 'redo' : 'undo');
      if (ae.innerHTML !== before || !ae.closest('.slide-stage .slide')) return;
      ae.blur(); // hết bước gõ của khung chữ → hoàn tác thao tác trên trang (định dạng, di chuyển…)
    }
    const h = hist.current;
    const from = redo ? h.future : h.past, to = redo ? h.past : h.future;
    const st = from.pop();
    if (!st) return; // như Office: hết bước thì nút mờ, phím không làm gì
    to.push({ slides, cur });
    h.skip = true;
    const nc = Math.min(st.cur, st.slides.length - 1);
    setSlides(st.slides); setCur(nc);
    // như PowerPoint: đối tượng đang chọn vẫn được chọn nếu còn trên trang
    setObjSel((o) => (o && nc === cur && (isPh(o) || st.slides[nc]?.shapes.some((x) => x.id === o)) ? o : null));
  };
  /* nút Hoàn tác/Làm lại mờ khi hết bước (bước vừa làm chưa kịp ghi vào lịch sử cũng tính) */
  const hh = hist.current;
  const pendingStep = !!hh.last && hh.last !== slides && !hh.skip && hh.gesture !== 2;
  const canUndo = hh.past.length > 0 || pendingStep, canRedo = hh.future.length > 0 && !pendingStep;
  const patch = (p: Partial<SlideT>, i = cur) => setSlides((ss) => ss.map((x, k) => (k === i ? { ...x, ...p } : x)));
  const patchSel = (fn: (x: SlideT) => Partial<SlideT>) => {
    const set = multi.size > 1 ? multi : new Set([cur]);
    setSlides((ss) => ss.map((x, k) => (set.has(k) ? { ...x, ...fn(x) } : x)));
  };
  /** chữ nhiều định dạng (tệp PowerPoint): Kiểu nhanh/Chép định dạng đổi màu, cỡ, đậm, nghiêng của chữ thì áp cho mọi đoạn chữ */
  const withRichStyle = (sh: Shape, p: Partial<Shape>): Shape => {
    if (!sh.rich || p.rich) return sh;
    const r0 = sh.rich.paras.flatMap((x) => x.runs)[0];
    const st: Parameters<typeof restyleRich>[1] = {};
    if (p.textColor !== undefined && p.textColor !== r0?.color) st.color = p.textColor;
    if (p.textSize !== undefined && p.textSize !== r0?.sz) st.sz = p.textSize;
    if (p.bold !== undefined && p.bold !== !!r0?.b) st.b = p.bold;
    if (p.italic !== undefined && p.italic !== !!r0?.i) st.i = p.italic;
    if (p.font !== undefined && p.font !== r0?.font) st.font = p.font;
    return Object.keys(st).length ? { ...sh, rich: restyleRich(sh.rich, st) } : sh;
  };
  const patchShape = (id: string, p: Partial<Shape>) => patch({ shapes: s.shapes.map((x) => (x.id === id ? withRichStyle({ ...x, ...p }, p) : x)) });
  const select = (i: number, e?: React.MouseEvent) => {
    if (e?.ctrlKey || e?.metaKey) { const n = new Set(multi.size ? multi : [cur]); if (n.has(i)) n.delete(i); else n.add(i); setMulti(n); setCur(i); }
    else if (e?.shiftKey) { const a = Math.min(cur, i), b = Math.max(cur, i); setMulti(new Set(Array.from({ length: b - a + 1 }, (_, k) => a + k))); setCur(i); }
    else { setMulti(new Set()); setCur(i); }
    setObjSel(null); setAnimSel(null);
  };
  const addShape = (kind: Shape['kind']) => () => {
    const n = s.shapes.length + 1;
    const sh: Shape = { id: uid(), kind, x: 380, y: 220, w: kind === 'arrow' ? 200 : 160, h: kind === 'arrow' ? 80 : 120, fill: kind === 'text' ? 'transparent' : '#fbeaf1', stroke: kind === 'text' ? 'transparent' : master.accent, text: kind === 'text' ? 'Hộp văn bản' : undefined, name: (kind === 'text' ? 'Hộp văn bản ' : 'Hình ') + n };
    patch({ shapes: [...s.shapes, sh] });
    setObjSel(sh.id);
  };
  /* ---------- bộ nhớ tạm, chép định dạng, dấu đầu dòng, sắp xếp, bảng, biểu đồ, liên kết, kích thước, nhận xét ---------- */
  const curShape = () => s.shapes.find((x) => x.id === objSel);
  const copy = () => {
    const sh = curShape();
    if (sh) { setClip({ kind: 'shapes', items: [structuredClone(sh)] }); notify(`Đã sao chép ${sh.name ?? 'đối tượng'}`); void navigator.clipboard?.writeText(sh.text ?? sh.rows?.map((r) => r.join('\t')).join('\n') ?? '').catch(() => undefined); return; }
    const set = multi.size > 1 ? multi : new Set([cur]);
    const items = slides.filter((_, i) => set.has(i)).map((x) => structuredClone(x));
    setClip({ kind: 'slides', items }); notify(`Đã sao chép ${items.length} trang chiếu`);
  };
  const cut = () => { const sh = curShape(); copy(); if (sh) { patch({ shapes: s.shapes.filter((x) => x.id !== sh.id), anims: s.anims.filter((a) => a.target !== sh.id) }); setObjSel(null); } else del(); };
  const paste = () => {
    if (!clip) return notify('Bộ nhớ tạm trống.');
    if (clip.kind === 'shapes') {
      const added = clip.items.map((x) => ({ ...structuredClone(x), id: uid(), x: x.x + 20, y: x.y + 20, kobj: undefined, orig: undefined, part: undefined }));
      patch({ shapes: [...s.shapes, ...added] }); setObjSel(added[added.length - 1].id);
      setClip({ kind: 'shapes', items: added });
    } else {
      const added = clip.items.map((x) => ({ ...structuredClone(x), id: uid(), part: undefined, section: undefined, shapes: x.shapes.map((sh) => ({ ...sh, id: uid() })) }));
      setSlides((ss) => [...ss.slice(0, cur + 1), ...added, ...ss.slice(cur + 1)]); setCur(cur + 1); setMulti(new Set());
    }
  };
  // Chép định dạng như PowerPoint: bấm một lần – áp dụng một lần; bấm đúp – hàng loạt; bấm lại / Esc / phím bất kỳ – tắt
  const readShapeFmt = (sh: Shape): Partial<Shape> => ({ fill: sh.fill, stroke: sh.stroke, textColor: sh.textColor, textSize: sh.textSize, font: sh.font, bold: sh.bold, italic: sh.italic, textAlign: sh.textAlign });
  const copyFormat = () => {
    if (fmtPainter && Date.now() - fmtAt.current > 450) { setFmtPainter(null); return notify('Đã tắt chép định dạng.'); }
    const sh = curShape(); if (!sh) return notify('Chọn một hình để chép định dạng.');
    fmtSticky.current = false; fmtAt.current = Date.now();
    setFmtPainter(readShapeFmt(sh));
    notify('Chép định dạng: bấm vào hình đích (bấm đúp nút để chép hàng loạt, Esc để hủy)');
  };
  const copyFormatSticky = () => {
    const sh = curShape();
    const f = fmtPainter ?? (sh ? readShapeFmt(sh) : null);
    if (!f) return;
    fmtSticky.current = true; fmtAt.current = Date.now();
    setFmtPainter(f);
    notify('Chép định dạng hàng loạt: bấm vào từng hình cần áp dụng. Bấm lại nút, Esc hoặc phím bất kỳ để dừng.');
  };
  /* ---------- định dạng chữ như PowerPoint (nhóm Phông chữ, Đoạn văn; phím tắt) ----------
     Đang sửa chữ: áp cho phần bôi đen (con trỏ trong một từ → cả từ; ngoài từ → chữ gõ tiếp theo).
     Chọn cả hình/chỗ giữ chỗ (viền liền, không có con trỏ): áp cho toàn bộ chữ trong hình. */
  const ptPxNow = () => (slideSize.w * 12700) / (docKeep?.size?.cx ?? 12192000);
  const ptPxRef = useRef(1); ptPxRef.current = ptPxNow();
  const lay = layoutOf(s);
  const phBase = (key: PhKey): PlainBase => {
    const ph = lay.ph.find((x) => x.type === key); const isT = key === 'title'; const k = ptPxNow();
    return { sz: (ph?.size ?? 18) / k, font: isT ? master.titleFont : master.bodyFont, color: isT ? master.titleColor : master.textColor, b: isT, algn: ph?.align === 'center' ? 'ctr' : 'l', ptPx: k, anchor: 't', ins: [0, 0, 0, 0], lnPct: 1.45 / 1.2, bullets: !isT };
  };
  const shBase = (sh: Shape): PlainBase => {
    const k = ptPxNow(); const isT = sh.kind === 'text'; const emu = (px: number) => Math.round((px / k) * 12700);
    return {
      sz: (sh.textSize ? sh.textSize * (96 / 72) : 18) / k, font: sh.font ?? master.bodyFont, color: sh.textColor ?? master.textColor, b: sh.bold, i: sh.italic,
      algn: (sh.textAlign ?? (isT ? 'left' : 'center')) === 'center' ? 'ctr' : sh.textAlign === 'right' ? 'r' : 'l', ptPx: k, anchor: isT ? 't' : 'ctr', ins: [8, 4, 8, 4], lnPct: 1.3 / 1.2,
      bRaw: `<a:bodyPr wrap="square" lIns="${emu(8)}" tIns="${emu(4)}" rIns="${emu(8)}" bIns="${emu(4)}" rtlCol="0" anchor="${isT ? 't' : 'ctr'}"><a:normAutofit/></a:bodyPr>`,
    };
  };
  /** vùng chọn chữ cuối cùng trên trang chiếu (tọa độ mô hình) – giữ lại khi bấm sang Ribbon/ô chọn phông */
  const stageSel = useRef<{ t: TTarget; a: TPos; f: TPos; plain: boolean } | null>(null);
  const [tf, setTf] = useState<TextFmt | null>(null);
  const [editReq, setEditReq] = useState<{ id: string; n: number }>();
  const [lastFc, setLastFc] = useState('#C00000');
  const [notesOn, setNotesOnRaw] = useState(() => currentFormFactor() !== 'phone' && localStorage.getItem('poffice.slideNotes') !== '0'); // điện thoại: ghi chú đóng sẵn
  const setNotesOn = (v: boolean | ((x: boolean) => boolean)) => setNotesOnRaw((x) => { const n = typeof v === 'function' ? v(x) : v; localStorage.setItem('poffice.slideNotes', n ? '1' : '0'); return n; });
  const [notesH, setNotesH] = useState(() => Math.max(48, +(localStorage.getItem('poffice.slideNotesH') ?? 0) || 90));
  const notesDrag = (e: React.PointerEvent) => {
    if (e.button !== 0) return;
    e.preventDefault();
    const y0 = e.clientY, h0 = notesOn ? notesH : 0;
    const box = (e.currentTarget as HTMLElement).closest('.sl-center')?.getBoundingClientRect();
    const maxH = box ? box.height - 120 : 400;
    let moved = false, h = h0;
    const mv = (ev: PointerEvent) => {
      if (Math.abs(ev.clientY - y0) > 2) moved = true;
      h = Math.min(maxH, h0 + (y0 - ev.clientY));
      if (h < 30) { setNotesOn(false); setNotesH(h0 || notesH); return; }
      setNotesOn(true); setNotesH(Math.max(48, h));
    };
    const up = () => {
      window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up);
      if (!moved && h0 === 0) setNotesOn(true);
      if (moved && h >= 30) localStorage.setItem('poffice.slideNotesH', String(Math.round(Math.max(48, h))));
    };
    window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up);
  };
  const liveEl = (t: TTarget) => document.querySelector<HTMLElement>(`.slide-stage .slide ${t.ph ? `[data-ph="${t.ph}"]` : `[data-sh="${t.sh}"]`}`);
  const editableIn = (host: HTMLElement | null) => (!host ? null : host.matches('[contenteditable="true"]') ? host : host.querySelector<HTMLElement>('.rt[contenteditable="true"], .sl-shape-text[contenteditable="true"]'));
  /** đọc vùng chọn đang có trong khung chữ trên trang (tọa độ mô hình); null nếu không ở trong khung chữ đang sửa */
  const readStageSel = () => {
    const sl = window.getSelection(); if (!sl?.rangeCount) return null;
    const h = editHostOf(sl.anchorNode);
    if (!h || !(h.el === document.activeElement || h.el.contains(document.activeElement))) return null;
    let a: TPos | null, f: TPos | null;
    if (h.plain) { const { text, at } = plainText(h.el, [[sl.anchorNode, sl.anchorOffset], [sl.focusNode, sl.focusOffset]]); a = at[0] < 0 ? null : lineCol(text, at[0]); f = at[1] < 0 ? null : lineCol(text, at[1]); }
    else { a = rtPos(h.el, sl.anchorNode, sl.anchorOffset); f = rtPos(h.el, sl.focusNode, sl.focusOffset); }
    return a && f ? { v: { t: h.t, a, f, plain: h.plain }, sl, h } : null;
  };
  useEffect(() => {
    const on = () => {
      if (!activeRef.current) return;
      const x = readStageSel(); if (!x) return;
      const { sl, h } = x;
      stageSel.current = x.v;
      const nf: TextFmt = { ...domFmt(sl, h.el, h.plain ? ptPxRef.current : +(h.el.dataset.k || 1)), bu: buKindRef.current(x.v.t, x.v.a[0]) };
      setTf((o) => (o && JSON.stringify(o) === JSON.stringify(nf) ? o : nf));
    };
    document.addEventListener('selectionchange', on);
    return () => document.removeEventListener('selectionchange', on);
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  // bấm sang hình/trang khác: bỏ vùng chọn chữ đã nhớ
  useEffect(() => { const t = stageSel.current?.t; if (t && (t.ph ?? t.sh) !== objSel) { stageSel.current = null; setTf(null); } }, [objSel, cur]);
  const textSelOn = () => { const t = stageSel.current?.t; return !!t && (t.ph ?? t.sh) === objSel; };
  /** đưa con trỏ/vùng bôi đen về khung chữ sau khi vẽ lại (định dạng xong vẫn gõ tiếp được như PowerPoint) */
  const restoreSel = (t: TTarget, a: TPos, f: TPos, typing?: Partial<CSSStyleDeclaration>) => {
    if (t.sh) setEditReq({ id: t.sh, n: Date.now() });
    let tries = 0, done = false;
    const place = () => {
      const rt = liveEl(t)?.querySelector<HTMLElement>('.rt[contenteditable="true"]');
      if (!rt) return false;
      if (document.activeElement !== rt) rt.focus();
      const [an, ao] = rtPoint(rt, a), [fn, fo] = rtPoint(rt, f);
      try { window.getSelection()!.setBaseAndExtent(an, ao, fn, fo); } catch { /* bỏ qua */ }
      return true;
    };
    const go = () => {
      if (place()) { if (!done) { done = true; setTimeout(() => { place(); if (typing) typingSpan(window.getSelection()!, typing); }, 40); } return; }
      if (++tries < 15) requestAnimationFrame(go);
    };
    requestAnimationFrame(go);
  };
  const cssOfRun = (r: Rich, x: Run): Partial<CSSStyleDeclaration> => {
    const c = runCss(r, x);
    return { fontSize: `${c.fontSize}px`, color: String(c.color), fontFamily: String(c.fontFamily), fontWeight: String(c.fontWeight), fontStyle: String(c.fontStyle), textDecoration: String(c.textDecoration) };
  };
  /** lõi định dạng chữ: kind = run (ký tự), para (đoạn văn), box (cả khung chữ) */
  const textOp = (kind: 'run' | 'para' | 'box', apply: (r: Rich, a: TPos, f: TPos) => Rich | null, opt?: { table?: (sh: Shape) => Partial<Shape> | null; typing?: (r: Rich, a: TPos) => Run | null }) => {
    if (view !== 'normal') return;
    const id = objSel;
    if (!id) { notify('Chọn chữ hoặc một hình có chữ để định dạng.'); return; }
    const t: TTarget = isPh(id) ? { ph: id } : { sh: id };
    const sh = t.sh ? s.shapes.find((x) => x.id === t.sh) : undefined;
    if (t.sh && !sh) return;
    if (sh?.kind === 'table') { const p = opt?.table?.(sh); if (p) patchShape(sh.id, p); else notify('Lệnh này chưa áp dụng cho bảng.'); return; }
    if (sh && (['image', 'chart', 'keep', 'line'].includes(sh.kind) || sh.kids)) { notify('Đối tượng đang chọn không có chữ.'); return; }
    const host = liveEl(t); const ed = editableIn(host); const focused = !!ed && document.activeElement === ed;
    // đang gõ trong khung: đọc vùng chọn ngay lúc này (sự kiện selectionchange có thể chưa kịp tới khi bấm phím nhanh)
    if (focused) { const x = readStageSel(); if (x && (x.v.t.ph ?? x.v.t.sh) === id) stageSel.current = x.v; }
    const ss = textSelOn() ? stageSel.current : null;
    const r0 = t.ph ? phRichOf(s, t.ph, lay) : shapeRichOf(sh!);
    let r: Rich; let cut: number[] | undefined;
    if (r0) r = focused && ed!.classList.contains('rt') ? richFromDom(ed!, r0) : r0;
    else {
      const text = focused && !ed!.classList.contains('rt') ? plainText(ed!).text.replace(/\n$/, '') : t.ph ? s[t.ph] : sh!.text ?? '';
      ({ rich: r, cut } = richOfPlain(text, t.ph ? phBase(t.ph) : shBase(sh!)));
    }
    let [a, f] = allRange(r);
    if (ss) {
      const fix = (p: TPos): TPos => { const pi = Math.min(p[0], r.paras.length - 1); return [pi, Math.min(paraLen(r.paras[pi]), Math.max(0, p[1] - (ss.plain && cut ? cut[pi] ?? 0 : 0)))]; };
      a = fix(ss.a); f = fix(ss.f);
    }
    let typing: Partial<CSSStyleDeclaration> | undefined;
    const keep: [TPos, TPos] = [a, f]; // con trỏ/vùng chọn trả lại sau khi định dạng (con trỏ trong từ vẫn ở chỗ cũ như PowerPoint)
    if (ss && kind === 'run' && isCollapsed(a, f)) {
      const w = wordAt(r, a);
      if (w) [a, f] = w;
      else {
        const x = opt?.typing?.(r, a); if (!x) return;
        typing = cssOfRun(r, x);
        if (r0 && focused) { typingSpan(window.getSelection()!, typing); return; }
      }
    }
    const nr = typing ? r : apply(r, a, f);
    if (!nr) return;
    if (focused) ed!.blur();
    if (t.ph) patch({ [t.ph]: plainOf(nr), phRich: { ...s.phRich, [t.ph]: nr } } as Partial<SlideT>);
    else patchShape(t.sh!, { rich: nr, text: plainOf(nr) || undefined });
    if (ss) restoreSel(t, keep[0], keep[1], typing);
  };
  /** định dạng ký tự: mk nhận các đoạn chữ trong vùng (để bật/tắt), trả về hàm đổi đoạn chữ */
  const fmtRun = (mk: (runs: Run[]) => (x: Run, p: Para) => Run, table?: (sh: Shape) => Partial<Shape> | null) =>
    textOp('run', (r, a, f) => { const runs = runsIn(r, a, f); return mapRuns(r, a, f, mk(runs.length ? runs : [runAt(r, a)!])); }, {
      table, typing: (r, a) => { const x = runAt(r, a); const p = r.paras[a[0]]; return x && p ? mk([x])(x, p) : null; },
    });
  const fmtPara = (mk: (paras: Para[], r: Rich) => (p: Para, i: number) => Para, table?: (sh: Shape) => Partial<Shape> | null) =>
    textOp('para', (r, a, f) => { const [s0, e0] = order(a, f); return mapParas(r, a, f, mk(r.paras.slice(s0[0], e0[0] + 1), r)); }, { table });
  const toggleRun = (k: 'b' | 'i' | 'u' | 'strike') => fmtRun((runs) => { const on = !runs.every((x) => !!x[k]); return (x) => ({ ...x, [k]: on || undefined }); },
    k === 'b' || k === 'i' ? (sh) => ({ [k === 'b' ? 'bold' : 'italic']: !sh[k === 'b' ? 'bold' : 'italic'] }) : undefined);
  const setFontName = (font: string) => fmtRun(() => (x) => ({ ...x, font }), () => ({ font }));
  const setFontSize = (v: string) => { const pt = parseFloat(v.replace(',', '.')); if (!(pt >= 1 && pt <= 4000)) return notify('Cỡ chữ phải từ 1 đến 4000.'); fmtRun(() => (x) => ({ ...x, sz: pt }), () => ({ textSize: pt })); };
  const growFont = (dir: 1 | -1) => fmtRun(() => (x) => ({ ...x, sz: stepSize(x.sz, dir) }), (sh) => ({ textSize: stepSize(sh.textSize ?? 18, dir) }));
  const setFontColor = (c: string) => fmtRun(() => (x, p) => ({ ...x, color: c || p.color }), (sh) => ({ textColor: c || undefined }));
  const clearCharFmt = () => fmtRun(() => (x, p) => ({ ...x, sz: p.sz, font: p.font, color: p.color, b: p.b, i: p.i, u: p.u, strike: undefined, base: undefined }), () => ({ font: undefined, textSize: undefined, bold: undefined, italic: undefined, textColor: undefined }));
  const alignPara = (al: Para['algn']) => fmtPara(() => (p) => ({ ...p, algn: al }));
  const listLevel = (d: 1 | -1) => fmtPara((_ps, r) => (p) => {
    const lvl = Math.max(0, Math.min(8, p.lvl + d)); if (lvl === p.lvl) return p;
    return { ...p, lvl, marL: Math.max(0, p.marL + d * 36 * r.ptPx) };
  });
  const lineSpacing = (pct: number) => fmtPara(() => (p) => ({ ...p, ln: { pct } }));
  const anchorText = (anchor: Rich['anchor']) => textOp('box', (r) => ({ ...r, anchor, bRaw: r.bRaw?.replace(/\sanchor="[^"]*"/, ` anchor="${anchor}"`) ?? r.bRaw }));
  /** Dấu đầu dòng/Đánh số: bật cho các đoạn đang chọn; tất cả đã có thì tắt (như PowerPoint) */
  /** Dấu đầu dòng / đánh số cho các đoạn đang chọn. spec: dấu (ch) hoặc kiểu số (auto); null = bỏ. Bấm nút: bật/tắt theo dấu/kiểu dùng gần nhất. */
  const setBullet = (spec: { ch?: string; auto?: string } | null, toggle = false) => fmtPara((ps, r) => {
    const kind = spec?.auto ? 'ol' : 'ul';
    const want = (bu: Para['bu']) => (kind === 'ul' ? !!bu && !bu.auto : !!bu?.auto);
    const off = !spec || (toggle && ps.every((p) => !paraText(p).trim() || want(p.bu)));
    const ind = 27 * r.ptPx;
    return (p) => {
      if (off) return p.bu ? { ...p, bu: null } : p;
      const bu: Bullet = spec!.auto ? { auto: spec!.auto, ...(p.bu?.auto && p.bu.start ? { start: p.bu.start } : {}) } : { ch: spec!.ch, font: 'Arial', ...(p.bu?.color ? { color: p.bu.color } : {}) };
      return p.indent < 0 ? { ...p, bu } : { ...p, bu, marL: p.marL + ind, indent: -ind };
    };
  });
  const [lastBu, setLastBu] = useState(() => localStorage.getItem('poffice.slideBu') || '•');
  const [lastNum, setLastNum] = useState(() => localStorage.getItem('poffice.slideNum') || 'arabicPeriod');
  const bullets = (kind: 'ul' | 'ol') => setBullet(kind === 'ul' ? { ch: lastBu } : { auto: lastNum }, true);
  const pickBu = (ch: string) => { setLastBu(ch); localStorage.setItem('poffice.slideBu', ch); setBullet({ ch }); };
  const pickNum = (auto: string) => { setLastNum(auto); localStorage.setItem('poffice.slideNum', auto); setBullet({ auto }); };
  const BU_LIB = ['•', '○', '■', '□', '◆', '❖', '➢', '►', '✓', '★', '–', '→'];
  const NUM_LIB_S: [string, string][] = [['arabicPeriod', '1. 2. 3.'], ['arabicParenR', '1) 2) 3)'], ['romanUcPeriod', 'I. II. III.'], ['alphaUcPeriod', 'A. B. C.'], ['alphaLcParenR', 'a) b) c)'], ['alphaLcPeriod', 'a. b. c.'], ['romanLcPeriod', 'i. ii. iii.'], ['arabicParenBoth', '(1) (2) (3)'], ['arabicPlain', '1 2 3']];
  const buMenu = (): MenuItem[] => [
    { header: true, label: 'Thư viện dấu đầu dòng' },
    { label: 'Không', preview: <span className="num-prev none">Không</span>, onClick: () => setBullet(null) },
    ...BU_LIB.map((b) => ({ label: b, checked: curFmt?.bu === 'ul' && lastBu === b, preview: <span className="bu-prev">{b}</span>, onClick: () => pickBu(b) })),
    { sep: true },
    { label: 'Tăng cấp danh sách (Tab ở đầu đoạn)', onClick: () => listLevel(1) },
    { label: 'Giảm cấp danh sách (Shift+Tab)', onClick: () => listLevel(-1) },
  ];
  const numMenu = (): MenuItem[] => [
    { header: true, label: 'Thư viện đánh số' },
    { label: 'Không', preview: <span className="num-prev none">Không</span>, onClick: () => setBullet(null) },
    ...NUM_LIB_S.map(([id, l]) => ({ label: l, checked: curFmt?.bu === 'ol' && lastNum === id, preview: <span className="num-prev">{l.split(" ").map((x, i) => <span key={i}>{x}<i /></span>)}</span>, onClick: () => pickNum(id) })),
    { header: true, label: 'Số chạy tiếp hay đánh lại (tại đoạn có con trỏ)' },
    { label: 'Đánh số lại từ 1', onClick: () => setNumStart(1) },
    { label: 'Bắt đầu từ số…', onClick: () => { setNumStartV('1'); setDlg('numStart'); } },
    { header: true, label: 'Cấp' },
    { label: 'Tăng cấp danh sách (Tab ở đầu đoạn)', onClick: () => listLevel(1) },
    { label: 'Giảm cấp danh sách (Shift+Tab)', onClick: () => listLevel(-1) },
  ];
  const [numStartV, setNumStartV] = useState('1');
  /** Bắt đầu từ (PowerPoint: Dấu đầu dòng và đánh số › Bắt đầu từ): đặt cho đoạn đánh số đầu tiên trong vùng chọn; 0 = chạy tiếp như cũ */
  const setNumStart = (n: number) => fmtPara((ps) => {
    const first = ps.find((p) => p.bu?.auto);
    return (p) => (p === first && p.bu ? { ...p, bu: n > 1 ? { ...p.bu, start: n } : (({ start: _s, ...rest }) => rest)(p.bu) } : p);
  });
  /** định dạng hiện hành cho Ribbon: theo con trỏ khi đang sửa chữ, theo hình khi chọn cả hình */
  const objFmt = (): TextFmt | null => {
    if (!objSel) return null;
    if (isPh(objSel)) {
      const r = phRichOf(s, objSel, lay); const b = phBase(objSel);
      const p0 = r?.paras[0]; const x = r ? runAt(r, [0, 0]) : undefined;
      return x && p0 ? { font: x.font, sz: x.sz, b: !!x.b, i: !!x.i, u: !!x.u, st: !!x.strike, al: p0.algn, bu: !p0.bu ? '' : p0.bu.auto ? 'ol' : 'ul' } : { font: b.font, sz: b.sz, b: !!b.b, i: false, u: false, st: false, al: b.algn };
    }
    const sh = s.shapes.find((x) => x.id === objSel); if (!sh) return null;
    if (sh.kind === 'table') return { font: sh.font ?? master.bodyFont, sz: sh.textSize ?? 18, b: !!sh.bold, i: !!sh.italic, u: false, st: false, al: 'l' };
    const r = shapeRichOf(sh);
    if (r) { const x = runAt(r, [0, 0]); const b0 = r.paras[0]?.bu; return x ? { font: x.font, sz: x.sz, b: !!x.b, i: !!x.i, u: !!x.u, st: !!x.strike, al: r.paras[0]?.algn ?? 'l', bu: !b0 ? '' : b0.auto ? 'ol' : 'ul' } : null; }
    const b = shBase(sh); return { font: b.font, sz: b.sz, b: !!b.b, i: !!b.i, u: false, st: false, al: b.algn };
  };
  const curFmt = textSelOn() && tf ? tf : objFmt();
  /** Đặt lại trang chiếu (Trang đầu › Đặt lại): chỗ giữ chỗ về vị trí và định dạng của bố cục, giữ nội dung */
  const resetSlide = () => {
    patchSel((x) => {
      const l = layoutOf(x);
      const phRich: NonNullable<SlideT['phRich']> = {};
      const out: Partial<SlideT> = { phBox: x.phRaw ? x.phBox : undefined };
      for (const k of ['title', 'body', 'body2'] as const) {
        const r = x.phRich?.[k]; if (!r) continue;
        const lr = l.phRich?.[k];
        if (lr) phRich[k] = richFromPlain(lr, x[k]);
        else out[k] = plainWithMarks(richFromPlain(r, x[k]));
      }
      out.phRich = Object.keys(phRich).length ? phRich : undefined;
      return out;
    });
    setObjSel(null);
    notify(multi.size > 1 ? `Đã đặt lại ${multi.size} trang chiếu theo bố cục.` : `Đã đặt lại trang chiếu theo bố cục “${layoutOf(s).name}”.`);
  };
  /** Enter: vào sửa chữ của hình đang chọn và bôi đen toàn bộ chữ (như PowerPoint) */
  const editObjText = (id: string) => {
    const sh = s.shapes.find((x) => x.id === id);
    if (sh && (['table', 'chart', 'image', 'keep', 'line'].includes(sh.kind) || sh.kids)) return false;
    if (sh) setEditReq({ id, n: Date.now() });
    let tries = 0;
    const go = () => {
      const host = liveEl(isPh(id) ? { ph: id } : { sh: id }); const ed = editableIn(host);
      if (!ed) { if (++tries < 15) requestAnimationFrame(go); return; }
      ed.focus();
      const sel = window.getSelection(); const rg = document.createRange(); rg.selectNodeContents(ed); sel?.removeAllRanges(); sel?.addRange(rg);
    };
    requestAnimationFrame(go);
    return true;
  };
  const arrange = (how: 'front' | 'back' | 'fwd' | 'bwd') => {
    const sh = curShape(); if (!sh) return notify('Chọn một đối tượng.');
    const a = s.shapes.filter((x) => x.id !== sh.id); const i = s.shapes.indexOf(sh);
    const j = how === 'front' ? a.length : how === 'back' ? 0 : how === 'fwd' ? Math.min(a.length, i + 1) : Math.max(0, i - 1);
    a.splice(j, 0, sh); patch({ shapes: a });
  };
  const QUICK: [string, string, string, string][] = [['Nhạt', '#fbeaf1', '#9D174D', '#1e293b'], ['Xanh dương', '#e3f0f9', '#3C81B5', '#1e293b'], ['Ngọc', '#e6f4f1', '#0F766E', '#1e293b'], ['Vàng', '#fef3c7', '#b45309', '#1e293b'], ['Đậm', master.accent, master.accent, '#ffffff'], ['Tối', '#1e293b', '#1e293b', '#ffffff'], ['Viền', 'transparent', master.accent, master.accent], ['Trắng', '#ffffff', '#94a3b8', '#1e293b']];
  const quickStyle = (q: (typeof QUICK)[number]) => { const sh = curShape(); if (!sh) return notify('Chọn một hình.'); patchShape(sh.id, { fill: q[1], stroke: q[2], textColor: q[3] }); };
  const insertTable = (r: number, c: number) => {
    const rows = Array.from({ length: r }, (_, i) => Array.from({ length: c }, (_, j) => (i === 0 ? `Cột ${j + 1}` : '')));
    const h = Math.min(slideSize.h - 200, r * 40);
    const sh: Shape = { id: uid(), kind: 'table', x: 80, y: 160, w: slideSize.w - 160, h, fill: master.accent, stroke: '#94a3b8', rows, colW: Array(c).fill(1 / c), hdr: true, textSize: 14, name: `Bảng ${s.shapes.filter((x) => x.kind === 'table').length + 1}` };
    patch({ shapes: [...s.shapes, sh] }); setObjSel(sh.id); setDlg(null);
  };
  const tableOp = (op: 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'delRow' | 'delCol') => {
    const sh = curShape(); if (!sh?.rows) return;
    const r = cellSel?.id === sh.id ? cellSel.r : sh.rows.length - 1, c = cellSel?.id === sh.id ? cellSel.c : sh.rows[0].length - 1;
    let rows = sh.rows.map((x) => [...x]); let colW = sh.colW ?? rows[0].map(() => 1 / rows[0].length);
    const cols = rows[0].length;
    if (op === 'rowAbove' || op === 'rowBelow') rows.splice(op === 'rowAbove' ? r : r + 1, 0, Array(cols).fill(''));
    else if (op === 'delRow') { if (rows.length <= 1) return; rows.splice(r, 1); }
    else if (op === 'colLeft' || op === 'colRight') { const at = op === 'colLeft' ? c : c + 1; rows = rows.map((x) => { const y = [...x]; y.splice(at, 0, ''); return y; }); colW = [...colW]; colW.splice(at, 0, 1 / cols); const t = colW.reduce((a, b) => a + b, 0); colW = colW.map((v) => v / t); }
    else { if (cols <= 1) return; rows = rows.map((x) => { const y = [...x]; y.splice(c, 1); return y; }); colW = [...colW]; colW.splice(c, 1); const t = colW.reduce((a, b) => a + b, 0); colW = colW.map((v) => v / t); }
    // ô gộp của bảng đọc từ tệp: chèn/xóa hàng, cột cùng chỗ để ô gộp không lệch
    let span = sh.span?.map((x) => [...x]);
    if (span) {
      if (op === 'rowAbove' || op === 'rowBelow') span.splice(op === 'rowAbove' ? r : r + 1, 0, Array(cols).fill(null));
      else if (op === 'delRow') span.splice(r, 1);
      else if (op === 'colLeft' || op === 'colRight') span = span.map((x) => { const y = [...x]; y.splice(op === 'colLeft' ? c : c + 1, 0, null); return y; });
      else span = span.map((x) => { const y = [...x]; y.splice(c, 1); return y; });
      if (span.some((x) => x.some((v) => v === 0)) && !span.flat().some((v) => Array.isArray(v))) span = undefined;
    }
    const h = op.startsWith('row') ? sh.h + Math.round(sh.h / sh.rows.length) : op === 'delRow' ? Math.max(30, sh.h - Math.round(sh.h / sh.rows.length)) : sh.h;
    patchShape(sh.id, { rows, colW, h, span });
  };
  const setCell = (id: string, r: number, c: number, text: string) => { const sh = s.shapes.find((x) => x.id === id); if (!sh?.rows) return; const rows = sh.rows.map((x) => [...x]); rows[r][c] = text; patchShape(id, { rows }); };
  const insertChart = (spec: ChartSpec) => {
    const sh: Shape = { id: uid(), kind: 'chart', x: 120, y: 130, w: slideSize.w - 240, h: Math.min(slideSize.h - 180, 380), fill: 'transparent', stroke: 'transparent', chart: spec, name: `Biểu đồ ${s.shapes.filter((x) => x.kind === 'chart').length + 1}` };
    patch({ shapes: [...s.shapes, sh] }); setObjSel(sh.id);
  };
  const applySize = (sz: SlideSize, fit: boolean) => {
    if (sz.w === slideSize.w && sz.h === slideSize.h) return setDlg(null);
    const ky = sz.h / slideSize.h, kx = sz.w / slideSize.w;
    if (fit) {
      const f = (v: number, k: number) => Math.round(v * k);
      setLayouts((ls) => ls.map((l) => ({ ...l, ph: l.ph.map((p) => ({ ...p, x: f(p.x, kx), y: f(p.y, ky), w: f(p.w, kx), h: f(p.h, ky) })) })));
      setSlides((ss) => ss.map((x) => ({ ...x, shapes: x.shapes.map((sh) => ({ ...sh, x: f(sh.x, kx), y: f(sh.y, ky), w: f(sh.w, kx), h: f(sh.h, ky) })) })));
    }
    setSlideSize(sz); setDlg(null);
    notify(`Kích thước trang chiếu: ${SIZE_PRESETS.find((p) => p.w === sz.w && p.h === sz.h)?.name ?? `${sz.w} × ${sz.h}`}`);
  };
  const userName = () => localStorage.getItem('poffice.user') || 'Người dùng';
  const addComment = (text: string) => {
    const n = s.comments?.length ?? 0;
    const cm: Comment = { id: uid(), author: userName(), text, time: new Date().toISOString(), x: 30 + n * 28, y: 20 };
    patch({ comments: [...(s.comments ?? []), cm] }); setCmtFocus(cm.id);
  };
  const findAll = () => {
    const out: { i: number; target: string; label: string; text: string }[] = [];
    slides.forEach((x, i) => {
      out.push({ i, target: 'title', label: 'tiêu đề', text: x.title }, { i, target: 'body', label: 'nội dung', text: x.body }, { i, target: 'body2', label: 'nội dung 2', text: x.body2 });
      x.shapes.forEach((sh) => { if (sh.text) out.push({ i, target: sh.id, label: sh.name ?? 'hình', text: sh.text }); sh.rows?.forEach((r, ri) => r.forEach((cell, ci) => cell && out.push({ i, target: `${sh.id}@${ri},${ci}`, label: `${sh.name ?? 'bảng'} ô ${ri + 1},${ci + 1}`, text: cell }))); });
      out.push({ i, target: 'notes', label: 'ghi chú', text: x.notes });
    });
    return out;
  };
  const replaceIn = (i: number, target: string, fn: (t: string) => string) => {
    setSlides((ss) => ss.map((x, k) => {
      if (k !== i) return x;
      if (target === 'title' || target === 'body' || target === 'body2' || target === 'notes') return { ...x, [target]: fn(x[target]) };
      const [sid, rc] = target.split('@');
      return { ...x, shapes: x.shapes.map((sh) => { if (sh.id !== sid) return sh; if (rc) { const [r, c] = rc.split(',').map(Number); const rows = sh.rows!.map((row) => [...row]); rows[r][c] = fn(rows[r][c]); return { ...sh, rows }; } return { ...sh, text: fn(sh.text ?? '') }; }) };
    }));
  };
  const newSlide = (layout?: string) => {
    const l = layout ?? (layoutOf(s).kind === 'title' || layoutOf(s).kind === 'section' ? 'content' : s.layout);
    const n: SlideT = { id: uid(), layout: l, title: 'Tiêu đề trang chiếu', body: '• Nội dung', body2: '• Nội dung', notes: '', shapes: [], anims: [], transition: { ...s.transition } };
    setSlides((ss) => [...ss.slice(0, cur + 1), n, ...ss.slice(cur + 1)]);
    setCur(cur + 1); setMulti(new Set());
  };
  const dup = () => {
    setSlides((ss) => [...ss.slice(0, cur + 1), { ...structuredClone(ss[cur]), id: uid(), section: undefined }, ...ss.slice(cur + 1)]);
    setCur(cur + 1);
  };
  const del = () => {
    const set = multi.size > 1 ? multi : new Set([cur]);
    if (set.size >= slides.length) return notify('Bài trình chiếu cần ít nhất một trang chiếu.');
    const ss = slides.map((x) => ({ ...x }));
    // nếu xóa trang đầu phần, chuyển tên phần sang trang còn lại kế tiếp
    ss.forEach((x, k) => { if (set.has(k) && x.section) { const nx = ss.find((_, j) => j > k && !set.has(j)); if (nx && !nx.section && sectionOfIn(ss, ss.indexOf(nx)) === k) nx.section = x.section; } });
    setSlides(ss.filter((_, k) => !set.has(k)));
    setCur(Math.max(0, Math.min(...set) - 1)); setMulti(new Set());
  };
  const move = (from: number, to: number) => {
    if (from === to || from + 1 === to) return;
    setSlides((ss) => { const a = [...ss]; const [x] = a.splice(from, 1); a.splice(to > from ? to - 1 : to, 0, x); return a; });
    setCur(to > from ? to - 1 : to); setMulti(new Set());
  };

  /* ---------- phần (section) ---------- */
  const sectionOfIn = (arr: SlideT[], i: number) => { for (let k = i; k >= 0; k--) if (arr[k].section) return k; return -1; };
  const sectionOf = (i: number) => sectionOfIn(slides, i);
  const secStart = sectionOf(cur);
  const sectionRange = (start: number) => { let e = start + 1; while (e < slides.length && !slides[e].section) e++; return [start, e] as const; };
  const moveSection = (dir: -1 | 1) => {
    if (secStart < 0) return;
    const [a, b] = sectionRange(secStart);
    const block = slides.slice(a, b);
    if (dir === -1) { const pa = sectionOf(a - 1); if (pa < 0) return; setSlides([...slides.slice(0, pa), ...block, ...slides.slice(pa, a), ...slides.slice(b)]); setCur(pa); }
    else { if (b >= slides.length) return; const [, nb] = sectionRange(b); setSlides([...slides.slice(0, a), ...slides.slice(b, nb), ...block, ...slides.slice(nb)]); setCur(a + nb - b); }
  };

  /* ---------- hiệu ứng ---------- */
  const target = objSel ?? 'title';
  const targetName = (t: string) => { const base = t.split('#')[0]; return base === 'title' ? 'Tiêu đề' : base === 'body' ? 'Nội dung' : base === 'body2' ? 'Nội dung 2' : s.shapes.find((x) => x.id === base)?.name ?? 'Hình'; };
  const curAnim = s.anims.find((a) => a.id === animSel) ?? [...s.anims].reverse().find((a) => a.target === target);
  const patchAnim = (p: Partial<Anim>) => { if (!curAnim) return notify('Chọn một hiệu ứng trong ngăn hiệu ứng hoặc chọn đối tượng có hiệu ứng.'); patch({ anims: s.anims.map((a) => (a.id === curAnim.id ? { ...a, ...p } : a)) }); };
  const playFrom = (id: string | null, list = s.anims) => {
    const from = id ? Math.max(0, list.findIndex((a) => a.id === id)) : 0;
    setPreview({ key: Date.now(), from });
  };
  const setEffect = (cls: AnimClass, effect: string, add = false) => {
    const a = newAnim(target, cls, effect);
    const list = add ? [...s.anims, a] : [...s.anims.filter((x) => x.target !== target), a];
    patch({ anims: list });
    setAnimSel(a.id);
    notify(`${add ? 'Đã thêm' : 'Đã đặt'} hiệu ứng “${effect}” cho ${targetName(target)}`);
  };
  const moveAnim = (d: -1 | 1) => {
    if (!curAnim) return;
    const i = s.anims.findIndex((a) => a.id === curAnim.id), j = i + d;
    if (j < 0 || j >= s.anims.length) return;
    const a = [...s.anims]; [a[i], a[j]] = [a[j], a[i]];
    patch({ anims: a });
    setAnimSel(curAnim.id);
  };
  const previewTl = useMemo(() => {
    if (!preview) return null;
    const list = s.anims.slice(preview.from).map((a, i) => (i === 0 ? { ...a, start: 'click' as const } : a));
    return timeline(expand({ ...s, anims: list }));
  }, [preview, s]);
  useEffect(() => {
    if (!preview || !previewTl) return;
    const total = previewTl.groupLen.reduce((a, b) => a + b + 300, 0) + 900;
    const t = setTimeout(() => setPreview(null), total);
    return () => clearTimeout(t);
  }, [preview, previewTl]);
  const pickTarget = (id: string | null) => {
    setObjSel(id);
    if (fmtPainter && id && s.shapes.some((x) => x.id === id)) { patchShape(id, fmtPainter); if (!fmtSticky.current) { setFmtPainter(null); notify('Đã chép định dạng.'); } return; }
    if (id && animSel && !s.anims.some((a) => a.id === animSel && a.target === id)) setAnimSel(null);
    if (painter && id) {
      const copies = painter.map((a) => ({ ...a, id: uid(), target: id }));
      patch({ anims: [...s.anims.filter((x) => x.target !== id), ...copies] });
      setPainter(null);
      notify(`Đã chép ${copies.length} hiệu ứng sang ${targetName(id)}`);
    }
  };
  const tl = useMemo(() => timeline(s.anims), [s.anims]);
  const clickNo = (a: Anim) => { const t = tl.items.find((x) => x.id === a.id); return t ? (s.anims[0]?.start !== 'click' ? t.g : t.g + 1) : 0; };
  const badges: Record<string, number[]> = {};
  s.anims.forEach((a) => { const n = clickNo(a); const b = (badges[a.target] ??= []); if (!b.includes(n)) b.push(n); });

  /* ---------- Slide Master ---------- */
  const usedBy = (id: string) => slides.filter((x) => x.layout === id).length;
  const masterLayout: Layout = { id: 'master', name: 'Slide Master', kind: 'content', ph: layouts.find((l) => l.kind === 'content')?.ph ?? LAYOUT_PRESETS.content.ph, showFooter: true };
  const editing = masterSel === 'master' ? masterLayout : layouts.find((l) => l.id === masterSel) ?? masterLayout;
  const isMaster = editing.id === 'master';
  const patchLayout = (id: string, p: Partial<Layout>) => setLayouts((ls) => ls.map((l) => (l.id === id ? { ...l, ...p } : l)));
  const onPh = (i: number, p: Partial<Ph>) => {
    if (isMaster) {
      // sửa trên Master: tiêu đề áp dụng cho mọi bố cục có tiêu đề kiểu nội dung, vùng nội dung áp dụng cho bố cục "Tiêu đề và nội dung"
      const t = masterLayout.ph[i];
      setLayouts((ls) => ls.map((l) => {
        const ok = t.type === 'title' ? ['content', 'two', 'compare', 'titleOnly', 'custom'].includes(l.kind) : l.kind === 'content';
        return ok ? { ...l, ph: l.ph.map((x) => (x.type === t.type ? { ...x, ...p } : x)) } : l;
      }));
    } else patchLayout(editing.id, { ph: editing.ph.map((x, k) => (k === i ? { ...x, ...p } : x)) });
  };
  const insertLayout = () => {
    const id = 'custom-' + uid();
    setLayouts((ls) => [...ls, { id, name: 'Bố cục tùy chỉnh ' + (ls.filter((l) => l.kind === 'custom').length + 1), kind: 'custom', ph: structuredClone(LAYOUT_PRESETS.titleOnly.ph), showFooter: true }]);
    setMasterSel(id); setPhSel(null);
  };
  const addPh = (type: Ph['type']) => {
    if (isMaster) return notify('Chọn một bố cục con ở ngăn trái để chèn chỗ giữ chỗ.');
    let t = type;
    if (t === 'body' && editing.ph.some((x) => x.type === 'body')) {
      if (editing.ph.some((x) => x.type === 'body2')) return notify('Bố cục đã có hai vùng nội dung.');
      t = 'body2';
    }
    if (t === 'pic' && editing.ph.some((x) => x.type === 'pic')) return notify('Bố cục đã có chỗ giữ chỗ ảnh.');
    patchLayout(editing.id, { ph: [...editing.ph, { type: t, x: 300, y: 200, w: 360, h: 200, size: t === 'pic' ? 18 : 22 }] });
  };
  const toggleTitle = () => {
    if (isMaster) return;
    const has = editing.ph.some((x) => x.type === 'title');
    patchLayout(editing.id, { ph: has ? editing.ph.filter((x) => x.type !== 'title') : [{ type: 'title', x: 70, y: 85, w: 820, h: 80, size: 38 }, ...editing.ph] });
  };
  const enterMaster = () => { setView('master'); setMasterSel(s.layout); setPhSel(null); setRequestTab({ id: 'master', n: Date.now() }); };
  const closeMaster = () => { setView('normal'); setRequestTab({ id: 'home', n: Date.now() }); };
  const applyTheme = (m: Partial<Master>) => setMaster((x) => ({ ...x, ...m }));

  /* ---------- phím tắt như PowerPoint ---------- */
  /** ngăn đang làm việc: ngăn hình thu nhỏ (Delete xóa trang, mũi tên chuyển trang) hay trang chiếu (mũi tên dịch hình) */
  const paneRef = useRef<'thumbs' | 'stage'>('stage');
  // giữ hình thu nhỏ của trang đang xem trong tầm nhìn ngăn trái
  useEffect(() => {
    const el = thumbsRef.current?.querySelector<HTMLElement>('.thumb.on');
    el?.scrollIntoView({ block: 'nearest' });
  }, [cur]);
  // Lăn chuột trên vùng trang chiếu: hết chỗ cuộn thì sang trang trước/sau
  const buKindRef = useRef<(t: TTarget, pi: number) => 'ul' | 'ol' | ''>(() => '');
  buKindRef.current = (tt, pi) => {
    const sh = tt.sh ? s.shapes.find((x) => x.id === tt.sh) : undefined;
    const r = tt.ph ? phRichOf(s, tt.ph, lay) : sh ? shapeRichOf(sh) : undefined;
    const bu = r?.paras[pi]?.bu;
    return !bu ? '' : bu.auto ? 'ol' : 'ul';
  };
  const [usePv, setUsePv] = useState(() => localStorage.getItem('poffice.presenterView') !== '0');
  const thumbsRef = useRef<HTMLElement>(null);
  // độ rộng ngăn hình thu nhỏ: kéo mép phải để đổi (hình thu nhỏ to/nhỏ theo), nhớ cho lần sau
  const [thumbsW, setThumbsW] = useState(() => Math.max(140, Math.min(520, +(localStorage.getItem('poffice.slideThumbsW') ?? 0) || 210)));
  const thumbsDrag = (e: React.PointerEvent) => {
    if (e.button !== 0) return;
    e.preventDefault();
    const x0 = e.clientX, w0 = thumbsW; let w = w0;
    const mv = (ev: PointerEvent) => { w = Math.max(140, Math.min(Math.min(520, window.innerWidth * 0.45), w0 + ev.clientX - x0)); setThumbsW(w); };
    const up = () => { window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); localStorage.setItem('poffice.slideThumbsW', String(Math.round(w))); };
    window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up);
  };
  const wheelRef = useRef({ acc: 0, t: 0 });
  const stageWheel = (e: React.WheelEvent<HTMLDivElement>) => {
    if (e.ctrlKey || e.metaKey || Math.abs(e.deltaY) < Math.abs(e.deltaX)) return;
    const tg = e.target as HTMLElement;
    if (tg.closest('textarea, .notes, [contenteditable="true"]')) {
      const ed = tg.closest<HTMLElement>('textarea, [contenteditable="true"]');
      if (ed && ed.scrollHeight > ed.clientHeight + 1) return;
    }
    const el = e.currentTarget, down = e.deltaY > 0;
    if (down ? el.scrollTop + el.clientHeight < el.scrollHeight - 1 : el.scrollTop > 0) { wheelRef.current.acc = 0; return; }
    const w = wheelRef.current, now = performance.now();
    if (now - w.t < 350) return;
    if (Math.sign(w.acc) !== Math.sign(e.deltaY)) w.acc = 0;
    w.acc += e.deltaMode === 1 ? e.deltaY * 33 : e.deltaY;
    if (Math.abs(w.acc) < 60) return;
    w.acc = 0; w.t = now;
    const j = cur + (down ? 1 : -1);
    if (j < 0 || j >= slides.length) return;
    select(j);
    el.scrollTop = down ? 0 : el.scrollHeight;
  };
  const fmtClip = useRef<Partial<Shape> | null>(null);
  const objOrder = () => [
    ...lay.ph.filter((p) => p.type !== 'pic').map((p) => p.type as string),
    ...(['title', 'body', 'body2'] as const).filter((k) => s.phBox?.[k] && !lay.ph.some((p) => p.type === k)),
    ...s.shapes.filter((x) => !x.hidden).map((x) => x.id),
  ];
  /** Tab/Shift+Tab: chọn đối tượng kế tiếp/trước đó trên trang chiếu */
  const cycleObj = (d: 1 | -1) => {
    const L = objOrder(); if (!L.length) return;
    const i = objSel ? L.indexOf(objSel) : -1;
    setObjSel(L[i < 0 ? (d > 0 ? 0 : L.length - 1) : (i + d + L.length) % L.length]);
  };
  const dupShape = (sh: Shape) => {
    const c: Shape = { ...structuredClone(sh), id: uid(), x: sh.x + 20, y: sh.y + 20, kobj: undefined, orig: undefined };
    patch({ shapes: [...s.shapes, c] }); setObjSel(c.id);
  };
  /** Tab trong khung chữ: ở đầu đoạn (hoặc chọn nhiều đoạn) thì hạ cấp danh sách, còn lại chèn ký tự tab */
  const tabAtStart = (el: HTMLElement) => {
    const ss = stageSel.current; if (!ss) return false;
    if (ss.a[0] !== ss.f[0]) return true;
    if (!isCollapsed(ss.a, ss.f)) return false;
    if (!ss.plain) return ss.a[1] === 0;
    const line = plainText(el).text.split('\n')[ss.a[0]] ?? '';
    return /^\s*([•▪]|\d+[.)])?\s*$/.test(line.slice(0, ss.a[1]));
  };
  useEffect(() => {
    const k = (e: KeyboardEvent) => {
      if (!activeRef.current || show || dlg) return;
      const tg = e.target as HTMLElement;
      const inText = tg.isContentEditable || ['INPUT', 'TEXTAREA', 'SELECT'].includes(tg.tagName);
      const stageEd = inText && tg.isContentEditable && tg.tagName !== 'TD' && !!tg.closest('.slide-stage .slide');
      const ctrl = e.ctrlKey || e.metaKey;
      const done = () => { e.preventDefault(); e.stopPropagation(); };
      if (fmtPainter && !['Shift', 'Control', 'Alt', 'Meta', 'CapsLock', 'Fn', 'AltGraph'].includes(e.key)) setFmtPainter(null);
      if (e.key === 'F5' && !ctrl && !e.altKey) { done(); setShow({ i: e.shiftKey ? cur : 0, presenter: false }); return; }
      if (ctrl && !e.shiftKey && !e.altKey && e.code === 'KeyM') { done(); newSlide(); return; }
      // Alt+P: Phát/Tạm dừng video, âm thanh đang chọn (như PowerPoint)
      if (e.altKey && !ctrl && e.code === 'KeyP' && objSel && s.shapes.find((x) => x.id === objSel)?.media) { done(); mediaToggle(objSel); return; }
      if (ctrl && !e.altKey && !e.shiftKey && (e.code === 'KeyH' || e.code === 'KeyF') && (!inText || stageEd)) { done(); setDlg('find'); return; }
      // Hoàn tác/Làm lại: đang gõ trên trang thì hoàn tác phần gõ trước, hết thì hoàn tác thao tác trên trang
      if (ctrl && !e.altKey && (!inText || stageEd) && (e.code === 'KeyZ' || e.code === 'KeyY')) { done(); undoRedo(e.code === 'KeyY' || e.shiftKey); return; }
      // định dạng chữ: khi đang sửa chữ trên trang hoặc đang chọn cả hình/chỗ giữ chỗ
      if (view === 'normal' && (stageEd || (!inText && objSel))) {
        if (ctrl && e.shiftKey && !e.altKey && (e.code === 'Period' || e.key === '>')) { done(); growFont(1); return; }
        if (ctrl && e.shiftKey && !e.altKey && (e.code === 'Comma' || e.key === '<')) { done(); growFont(-1); return; }
        if (ctrl && !e.shiftKey && !e.altKey) {
          const act: Record<string, () => void> = {
            BracketRight: () => growFont(1), BracketLeft: () => growFont(-1), KeyB: () => toggleRun('b'), KeyI: () => toggleRun('i'), KeyU: () => toggleRun('u'),
            Space: clearCharFmt, KeyL: () => alignPara('l'), KeyE: () => alignPara('ctr'), KeyR: () => alignPara('r'), KeyJ: () => alignPara('just'),
          };
          const fn = act[e.code]; if (fn) { done(); fn(); return; }
        }
        if (e.altKey && e.shiftKey && !ctrl && (e.key === 'ArrowRight' || e.key === 'ArrowLeft')) { done(); listLevel(e.key === 'ArrowRight' ? 1 : -1); return; }
      }
      if (stageEd) {
        // Esc: thoát sửa chữ, chọn cả hình chứa chữ; Tab: cấp danh sách/ký tự tab
        if (e.key === 'Escape') { done(); tg.blur(); stageSel.current = null; setTf(null); return; }
        if (e.key === 'Tab' && !ctrl && !e.altKey) {
          done();
          if (e.shiftKey || tabAtStart(tg)) listLevel(e.shiftKey ? -1 : 1);
          else document.execCommand('insertText', false, '\t');
          return;
        }
        return;
      }
      if (inText) return;
      if (ctrl && !e.altKey && !e.shiftKey && e.code === 'KeyC') { done(); copy(); return; }
      if (ctrl && !e.altKey && !e.shiftKey && e.code === 'KeyX') { done(); cut(); return; }
      if (ctrl && !e.altKey && !e.shiftKey && e.code === 'KeyV') { done(); paste(); return; }
      const inStage = view === 'normal' && paneRef.current === 'stage';
      const sh = objSel ? s.shapes.find((x) => x.id === objSel) : undefined;
      if (e.key === 'Escape') {
        if (painter) { setPainter(null); return; }
        if (inStage && objSel) { done(); setObjSel(null); return; }
      }
      if (inStage && e.key === 'Enter' && objSel && !ctrl && !e.altKey && editObjText(objSel)) { done(); return; }
      if (inStage && e.key === 'Tab' && !ctrl && !e.altKey) { done(); cycleObj(e.shiftKey ? -1 : 1); return; }
      if (inStage && sh) {
        const ar = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key as 'ArrowLeft'];
        if (ar && e.altKey && !ctrl && !e.shiftKey && ar[0]) { done(); patchShape(sh.id, { rot: ((((sh.rot ?? 0) + 15 * ar[0]) % 360) + 360) % 360 || undefined }); return; }
        if (ar && !e.altKey) {
          done(); const d = ctrl ? 1 : 6;
          // Shift+mũi tên: đổi cỡ (phải/lên: lớn hơn); mũi tên: dịch hình (Ctrl: dịch từng điểm ảnh)
          if (e.shiftKey) patchShape(sh.id, ar[0] ? { w: Math.max(10, sh.w + ar[0] * d) } : { h: Math.max(10, sh.h - ar[1] * d) });
          else patchShape(sh.id, { x: sh.x + ar[0] * d, y: sh.y + ar[1] * d });
          return;
        }
        if (ctrl && e.shiftKey && !e.altKey && e.code === 'BracketRight') { done(); arrange('fwd'); return; }
        if (ctrl && e.shiftKey && !e.altKey && e.code === 'BracketLeft') { done(); arrange('bwd'); return; }
        if (ctrl && !e.shiftKey && !e.altKey && e.code === 'KeyD') { done(); dupShape(sh); return; }
        if (ctrl && e.shiftKey && !e.altKey && e.code === 'KeyC') { done(); fmtClip.current = readShapeFmt(sh); notify('Đã sao chép định dạng (Ctrl+Shift+V để dán).'); return; }
        if (ctrl && e.shiftKey && !e.altKey && e.code === 'KeyV') { done(); if (fmtClip.current) patchShape(sh.id, fmtClip.current); else notify('Chưa sao chép định dạng (Ctrl+Shift+C).'); return; }
        if (ctrl && !e.shiftKey && !e.altKey && e.code === 'KeyK') { done(); setDlg('link'); return; }
        if (e.key === 'Delete' || e.key === 'Backspace') { done(); patch({ shapes: s.shapes.filter((x) => x.id !== sh.id), anims: s.anims.filter((a) => a.target !== sh.id) }); setObjSel(null); return; }
      }
      // chuyển trang chiếu: PageUp/PageDown mọi lúc; mũi tên/Home/End ở ngăn hình thu nhỏ, chế độ Sắp xếp trang hoặc khi chưa chọn hình
      if (view === 'normal' || view === 'sorter') {
        const thumbs = view === 'sorter' || paneRef.current === 'thumbs';
        const nav = (i: number, ext = false) => {
          const j = Math.max(0, Math.min(slides.length - 1, i));
          if (ext) { const a = Math.min(cur, j), b = Math.max(cur, j); const m = new Set(multi.size ? multi : [cur]); for (let x = a; x <= b; x++) m.add(x); setMulti(m); setCur(j); setObjSel(null); }
          else select(j);
        };
        if (!ctrl && !e.altKey && (e.key === 'PageDown' || e.key === 'PageUp')) { done(); nav(cur + (e.key === 'PageDown' ? 1 : -1)); return; }
        if ((thumbs || !objSel) && !ctrl && !e.altKey) {
          if (e.key === 'ArrowDown' || e.key === 'ArrowRight') { done(); nav(cur + 1, e.shiftKey && thumbs); return; }
          if (e.key === 'ArrowUp' || e.key === 'ArrowLeft') { done(); nav(cur - 1, e.shiftKey && thumbs); return; }
          if (e.key === 'Home' || e.key === 'End') { done(); nav(e.key === 'Home' ? 0 : slides.length - 1, e.shiftKey && thumbs); return; }
        }
        if (thumbs && !objSel && (e.key === 'Delete' || e.key === 'Backspace')) { done(); del(); return; }
        if (thumbs && ctrl && !e.shiftKey && !e.altKey && e.code === 'KeyA') { done(); setMulti(new Set(slides.map((_, i) => i))); return; }
        if (!objSel && ctrl && !e.shiftKey && !e.altKey && e.code === 'KeyD') { done(); dup(); return; }
      }
    };
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  });

  /* ---------- Ribbon ---------- */
  /* ---------- menu chuột phải: hình thu nhỏ và vùng trang chiếu ---------- */
  const thumbMenu = (e: React.MouseEvent, i: number) => {
    e.preventDefault(); e.stopPropagation();
    if (i !== cur && !multi.has(i)) select(i);
    setCtxMenu({ x: e.clientX, y: e.clientY, items: [], thumb: i });
  };
  const I16 = (C: typeof Plus) => <C size={16} strokeWidth={1.6} />;
  const bgMenu = (): MenuItem[] => colorItems((c) => { if (c) applyTheme({ bg: c }); }, { current: master.bg });
  const thumbMenuItems = (i: number): MenuItem[] => {
    const sl = slides[i]; if (!sl) return [];
    return [
      { label: 'Cắt', shortcut: 'Ctrl+X', onClick: cut }, { label: 'Sao chép', shortcut: 'Ctrl+C', onClick: copy }, { label: 'Dán', shortcut: 'Ctrl+V', disabled: !clip, onClick: paste },
      { sep: true },
      { label: 'Trang mới', shortcut: 'Ctrl+M', onClick: () => newSlide() }, { label: 'Nhân bản trang chiếu', shortcut: 'Ctrl+D', onClick: dup }, { label: 'Xóa trang chiếu', shortcut: 'Delete', onClick: del },
      { sep: true },
      { label: 'Thêm phần', onClick: () => { setNameInput('Phần không tên'); setDlg('secAdd'); } },
      ...(sl.section ? [{ label: 'Đổi tên phần', onClick: () => { setNameInput(sl.section ?? ''); setDlg('secRename'); } }, { label: 'Xóa phần (giữ trang chiếu)', onClick: () => patch({ section: undefined }, i) }] : []),
      { sep: true },
      { label: 'Bố cục', icon: I16(LayoutTemplate), sub: layoutMenu },
      { label: 'Đặt lại trang chiếu', icon: I16(RotateCcw), onClick: resetSlide },
      { label: 'Định dạng nền', icon: I16(PaintBucket), sub: bgMenu, subCols: 10 },
      { sep: true },
      { label: sl.hidden ? 'Hiện trang chiếu' : 'Ẩn trang chiếu', onClick: () => patchSel(() => ({ hidden: !sl.hidden || undefined })) },
      { label: 'Nhận xét mới', onClick: () => { setSelPane(false); setCmtPane(true); setCmtFocus('new'); } },
    ];
  };
  const stageMenu = (e: React.MouseEvent) => {
    const t = e.target as HTMLElement;
    if (t.closest('textarea, input, [contenteditable="true"]') && window.getSelection()?.toString()) return; // giữ menu sửa chữ của hệ thống khi đang chọn chữ
    e.preventDefault();
    const sh = s.shapes.find((x) => x.id === objSel);
    const ph = isPh(objSel) ? objSel : null;
    const items: MenuItem[] = [
      { label: 'Cắt', shortcut: 'Ctrl+X', onClick: cut }, { label: 'Sao chép', shortcut: 'Ctrl+C', onClick: copy }, { label: 'Dán', shortcut: 'Ctrl+V', disabled: !clip, onClick: paste },
      { sep: true },
    ];
    const comment = { label: 'Nhận xét mới', onClick: () => { setSelPane(false); setCmtPane(true); setCmtFocus('new'); } };
    if (sh?.media) {
      const isV = sh.media.type === 'video', playing = !!mediaApi('edit', sh.id)?.playing();
      items.push(
        { label: playing ? 'Tạm dừng' : 'Phát', icon: I16(playing ? Pause : Play), shortcut: 'Alt+P', onClick: () => mediaToggle(sh.id) },
        { label: isV ? 'Cắt video…' : 'Cắt âm thanh…', icon: I16(Scissors), onClick: () => setTrimFor(sh.id) },
        { label: 'Bắt đầu', icon: I16(Play), sub: startItems(sh) },
        { label: 'Âm lượng', icon: I16(Volume2), sub: volItems(sh) },
        { label: 'Lưu phương tiện thành…', icon: I16(Download), onClick: () => void saveMedia(sh) },
        { sep: true },
      );
    }
    if (sh) {
      const canTxt = !['table', 'chart', 'image', 'keep', 'line'].includes(sh.kind) && !sh.kids;
      if (canTxt) items.push({ label: 'Sửa văn bản', icon: I16(TextCursor), shortcut: 'Enter', onClick: () => editObjText(sh.id) }, { sep: true });
      items.push(
        { label: 'Đưa lên trước', icon: I16(BringToFront), sub: [{ label: 'Đưa lên trên cùng', onClick: () => arrange('front') }, { label: 'Đưa lên một lớp', shortcut: 'Ctrl+Shift+]', onClick: () => arrange('fwd') }] },
        { label: 'Đưa ra sau', icon: I16(SendToBack), sub: [{ label: 'Đưa xuống dưới cùng', onClick: () => arrange('back') }, { label: 'Đưa xuống một lớp', shortcut: 'Ctrl+Shift+[', onClick: () => arrange('bwd') }] },
        { sep: true },
        { label: sh.href ? 'Sửa liên kết…' : 'Liên kết…', icon: I16(Link2), shortcut: 'Ctrl+K', onClick: () => setDlg('link') },
        ...(sh.href ? [{ label: 'Bỏ liên kết', onClick: () => patchShape(sh.id, { href: undefined }) }] : []),
        { label: 'Kiểu nhanh', icon: I16(Palette), sub: QUICK.map((q) => ({ label: q[0], icon: <i className="qs-sw" style={{ background: q[1], borderColor: q[2] }} />, onClick: () => quickStyle(q) })) },
        { label: 'Xoay phải 90°', onClick: () => patchShape(sh.id, { rot: (((sh.rot ?? 0) + 90) % 360) || undefined }) },
        { sep: true },
        { label: sh.hidden ? 'Hiện hình' : 'Ẩn hình', icon: I16(sh.hidden ? Eye : EyeOff), onClick: () => patchShape(sh.id, { hidden: !sh.hidden || undefined }) },
        { label: sh.media ? (sh.media.type === 'video' ? 'Xóa video' : 'Xóa âm thanh') : 'Xóa hình', icon: I16(Trash2), shortcut: 'Delete', onClick: () => { patch({ shapes: s.shapes.filter((x) => x.id !== sh.id), anims: s.anims.filter((a) => a.target !== sh.id) }); setObjSel(null); } },
        comment,
      );
    } else {
      if (ph) items.push(
        { label: 'Sửa văn bản', icon: I16(TextCursor), shortcut: 'Enter', onClick: () => editObjText(ph) },
        { label: 'Dấu đầu dòng', icon: I16(List), onClick: () => bullets('ul') }, { label: 'Đánh số', icon: I16(ListOrdered), onClick: () => bullets('ol') },
        { sep: true },
      );
      items.push(
        { label: 'Bố cục', icon: I16(LayoutTemplate), sub: layoutMenu },
        { label: 'Đặt lại trang chiếu', icon: I16(RotateCcw), onClick: resetSlide },
        { sep: true },
        { label: 'Lưới và đường căn', icon: I16(Grid3x3), sub: () => [{ label: 'Lưới', checked: grid, onClick: () => setGrid((v) => !v) }, { label: 'Đường căn', checked: guides, onClick: () => setGuides((v) => !v) }] },
        { label: 'Định dạng nền', icon: I16(PaintBucket), sub: bgMenu, subCols: 10 },
        { sep: true },
        { label: 'Trang mới', shortcut: 'Ctrl+M', onClick: () => newSlide() }, { label: 'Nhân bản trang chiếu', shortcut: 'Ctrl+D', onClick: dup }, { label: 'Xóa trang chiếu', onClick: del },
        comment,
      );
    }
    setCtxMenu({ x: e.clientX, y: e.clientY, items });
  };
  const shape = s.shapes.find((x) => x.id === objSel);
  const layoutMenu = (): MenuItem[] => layouts.map((l) => ({ label: l.name, icon: layIcon(l), checked: l.id === s.layout, onClick: () => patchSel(() => ({ layout: l.id })) }));
  const newMenu = (): MenuItem[] => [{ header: true, label: 'Chọn bố cục' }, ...layouts.map((l) => ({ label: l.name, icon: layIcon(l), onClick: () => newSlide(l.id) }))];
  const sectionMenu = (): MenuItem[] => [
    { label: 'Thêm phần', onClick: () => { setNameInput('Phần không tên'); setDlg('secAdd'); } },
    { label: 'Đổi tên phần', disabled: secStart < 0, onClick: () => { setNameInput(slides[secStart].section ?? ''); setDlg('secRename'); } },
    { label: 'Xóa phần (giữ trang chiếu)', disabled: secStart < 0, onClick: () => patch({ section: undefined }, secStart) },
    { label: 'Xóa phần và trang chiếu', disabled: secStart < 0, onClick: () => { const [a, b] = sectionRange(secStart); if (b - a >= slides.length) return notify('Không thể xóa toàn bộ trang chiếu.'); setSlides(slides.filter((_, k) => k < a || k >= b)); setCur(Math.max(0, a - 1)); } },
    { sep: true },
    { label: 'Di chuyển phần lên', disabled: secStart <= 0, onClick: () => moveSection(-1) },
    { label: 'Di chuyển phần xuống', disabled: secStart < 0, onClick: () => moveSection(1) },
    { sep: true },
    { label: 'Thu gọn tất cả', onClick: () => setCollapsed(new Set(slides.filter((x) => x.section).map((x) => x.id))) },
    { label: 'Mở rộng tất cả', onClick: () => setCollapsed(new Set()) },
  ];
  const colorMenu = (apply: (c: string) => void, current: string) => () => colorItems(apply, { current });
  const fx = (cls: AnimClass) => EFFECTS[cls].map((e) => ({ label: '★ ' + e, style: { color: CLS_COLOR[cls], fontWeight: 600, padding: '6px 4px', display: 'block' }, active: curAnim?.effect === e && curAnim?.target === target, onClick: () => setEffect(cls, e) }));
  const addFxMenu = (): MenuItem[] => (['in', 'em', 'out'] as AnimClass[]).flatMap((c): MenuItem[] => [{ header: true, label: CLS_LABEL[c] }, ...EFFECTS[c].map((e) => ({ label: e, icon: fxStar(CLS_COLOR[c]), onClick: () => setEffect(c, e, true) }))]);
  const themeGallery = (width: number) => ({ type: 'gallery' as const, width, entries: THEMES.map((t) => ({ label: t.name, active: t.m.bg === master.bg && t.m.accent === master.accent, style: { background: t.m.bg, color: t.m.titleColor, fontFamily: t.m.titleFont, borderBottom: `4px solid ${t.m.accent}`, padding: '10px 6px', display: 'block' }, onClick: () => applyTheme(t.m) })) });

  /* ô phông/cỡ của Ribbon theo định dạng hiện hành; danh sách cỡ chữ như PowerPoint */
  const fontVal = curFmt?.font ?? master.bodyFont;
  const fontOpts = fontList.includes(fontVal) ? fontList : [fontVal, ...fontList];
  const sizeVal = curFmt ? fmtSize(curFmt.sz) : '';
  const sizeOpts = [...(sizeVal && !PPT_SIZES.map(fmtSize).includes(sizeVal) ? [sizeVal] : !sizeVal ? [''] : []), ...PPT_SIZES.map(fmtSize)];
  const curPara = (): Para | undefined => {
    const id = objSel; if (!id) return undefined;
    const sh = isPh(id) ? undefined : s.shapes.find((x) => x.id === id);
    const r = isPh(id) ? phRichOf(s, id, lay) : sh ? shapeRichOf(sh) : undefined;
    return r?.paras[textSelOn() ? Math.min(stageSel.current!.a[0], r.paras.length - 1) : 0];
  };
  const lineSpacingMenu = (): MenuItem[] => {
    const p = curPara(); const cur = p?.ln?.pct ?? (p?.ln ? 0 : 1);
    return ['1,0', '1,5', '2,0', '2,5', '3,0'].map((v) => ({ label: v, checked: Math.abs(cur - parse(v)) < 0.01, onClick: () => lineSpacing(parse(v)) }));
  };
  const alignTextMenu = (): MenuItem[] => {
    const id = objSel; const sh = id && !isPh(id) ? s.shapes.find((x) => x.id === id) : undefined;
    const r = isPh(id) ? phRichOf(s, id, lay) : sh ? shapeRichOf(sh) : undefined;
    const cur = r?.anchor ?? (sh ? (sh.kind === 'text' ? 't' : 'ctr') : 't');
    return [
      { label: 'Trên', icon: <AlignVerticalJustifyStart size={16} />, checked: cur === 't', onClick: () => anchorText('t') },
      { label: 'Giữa', icon: <AlignVerticalJustifyCenter size={16} />, checked: cur === 'ctr', onClick: () => anchorText('ctr') },
      { label: 'Dưới', icon: <AlignVerticalJustifyEnd size={16} />, checked: cur === 'b', onClick: () => anchorText('b') },
    ];
  };

  const tabs: Tab[] = [];
  if (view === 'master') {
    tabs.push({ id: 'master', label: 'Slide Master', keytip: 'M', contextual: true, groups: [
      { id: 'edit', label: 'Sửa mẫu', items: [big({ id: 'inslayout', label: 'Chèn bố cục', icon: LayoutPanelTop, onClick: insertLayout }), stack(
        [sm({ id: 'duplayout', label: 'Nhân bản bố cục', icon: CopyPlus, disabled: isMaster, onClick: () => { const id = 'custom-' + uid(); setLayouts((ls) => [...ls, { ...structuredClone(editing), id, kind: 'custom', name: editing.name + ' (bản sao)' }]); setMasterSel(id); } })],
        [sm({ id: 'renlayout', label: 'Đổi tên', icon: Pencil, disabled: isMaster, onClick: () => { setNameInput(editing.name); setDlg('layoutRename'); } })],
        [sm({ id: 'dellayout', label: 'Xóa bố cục', icon: Trash2, disabled: isMaster || usedBy(editing.id) > 0 || layouts.length < 2, tip: 'Chỉ xóa được bố cục không có trang chiếu nào dùng', onClick: () => { setLayouts((ls) => ls.filter((l) => l.id !== editing.id)); setMasterSel('master'); } })],
      )] },
      { id: 'ml', label: 'Bố cục mẫu', items: [big({ id: 'insph', label: 'Chèn chỗ giữ chỗ', icon: SquareDashed, disabled: isMaster, menu: [
        { label: 'Nội dung', onClick: () => addPh('body') }, { label: 'Ảnh', onClick: () => addPh('pic') },
      ] }), stack(
        [sm({ id: 'phtitle', label: 'Tiêu đề', icon: Heading, active: editing.ph.some((x) => x.type === 'title'), disabled: isMaster, onClick: toggleTitle })],
        [sm({ id: 'phfoot', label: 'Chân trang', icon: Hash, active: editing.showFooter, disabled: isMaster, onClick: () => patchLayout(editing.id, { showFooter: !editing.showFooter }) })],
        [sm({ id: 'delph', label: 'Xóa chỗ giữ chỗ', icon: Trash2, disabled: isMaster || phSel == null, onClick: () => { patchLayout(editing.id, { ph: editing.ph.filter((_, k) => k !== phSel) }); setPhSel(null); } })],
      )] },
      { id: 'mtheme', label: 'Sửa chủ đề', items: [themeGallery(280), stack(
        [sel({ id: 'tfont', label: 'Phông tiêu đề', options: fontList.includes(master.titleFont) ? fontList : [master.titleFont, ...fontList], value: master.titleFont, width: 120, onChange: (v) => applyTheme({ titleFont: v }) })],
        [sel({ id: 'bfont', label: 'Phông nội dung', options: fontList.includes(master.bodyFont) ? fontList : [master.bodyFont, ...fontList], value: master.bodyFont, width: 120, onChange: (v) => applyTheme({ bodyFont: v }) })],
      )] },
      { id: 'mbg', label: 'Nền', items: [stack(
        [sm({ id: 'bgc', label: 'Màu nền', icon: PaintBucket, swatch: master.bg, menu: colorMenu((c) => { if (c) applyTheme({ bg: c }); }, master.bg), menuCols: 10 })],
        [sm({ id: 'acc', label: 'Màu nhấn', icon: Palette, swatch: master.accent, menu: colorMenu((c) => { if (c) applyTheme({ accent: c }); }, master.accent), menuCols: 10 })],
        [sm({ id: 'tcol', label: 'Màu tiêu đề', icon: Type, swatch: master.titleColor, menu: colorMenu((c) => { if (c) applyTheme({ titleColor: c }); }, master.titleColor), menuCols: 10 })],
      ), stack(
        [sm({ id: 'hidebg', label: 'Ẩn đồ họa nền', icon: Eye, active: !!editing.hideBg, disabled: isMaster, onClick: () => patchLayout(editing.id, { hideBg: !editing.hideBg }) })],
        [sm({ id: 'bar', label: 'Dải màu nhấn', icon: Frame, active: master.showBar, onClick: () => applyTheme({ showBar: !master.showBar }) })],
        [sm({ id: 'logo', label: 'Logo ' + master.logo, icon: Sparkles, active: master.showLogo, onClick: () => applyTheme({ showLogo: !master.showLogo }) })],
      )] },
      { id: 'close', label: 'Đóng', items: [big({ id: 'closem', label: 'Đóng chế độ xem mẫu', icon: X, onClick: closeMaster })] },
    ] });
  }
  tabs.push(
    { id: 'home', label: 'Trang đầu', keytip: 'H', groups: [
      { id: 'clip', label: 'Bộ nhớ tạm', items: [big({ id: 'paste', label: 'Dán', icon: ClipboardPaste, shortcut: 'Ctrl+V', disabled: !clip, onClick: paste }), stack([sm({ id: 'cut', label: 'Cắt', icon: Scissors, shortcut: 'Ctrl+X', onClick: cut })], [sm({ id: 'copy', label: 'Sao chép', icon: Copy, shortcut: 'Ctrl+C', onClick: copy })], [sm({ id: 'fp', label: 'Chép định dạng', icon: Paintbrush, active: !!fmtPainter, tip: 'Chép định dạng hình – bấm một lần: áp dụng một lần; bấm đúp: chép hàng loạt. Bấm lại nút, Esc hoặc phím bất kỳ để dừng', onClick: copyFormat, onDoubleClick: copyFormatSticky })])] },
      { id: 'slides', label: 'Trang chiếu', items: [big({ id: 'new', label: 'Trang mới', icon: Plus, shortcut: 'Ctrl+M', onClick: () => newSlide(), menu: newMenu }), stack(
        [sm({ id: 'layout', label: 'Bố cục', icon: LayoutTemplate, menu: layoutMenu })],
        [sm({ id: 'reset', label: 'Đặt lại', icon: RotateCcw, tip: 'Đặt lại vị trí, cỡ và định dạng chỗ giữ chỗ về mặc định của bố cục', onClick: resetSlide })],
        [sm({ id: 'section', label: 'Phần', icon: FolderPlus, menu: sectionMenu })],
      ), stack([sm({ id: 'dup', label: 'Nhân bản', icon: CopyPlus, shortcut: 'Ctrl+D', onClick: dup })], [sm({ id: 'del', label: 'Xóa trang', icon: Trash2, onClick: del })])] },
      { id: 'font', label: 'Phông chữ', items: [stack(
        [sel({ id: 'fn', label: 'Phông', options: fontOpts, value: fontVal, width: 110, onChange: setFontName }), sel({ id: 'fs', label: 'Cỡ phông', options: sizeOpts, value: sizeVal, width: 52, onChange: setFontSize }),
          ic({ id: 'grow', label: 'Tăng cỡ phông', icon: AArrowUp, shortcut: 'Ctrl+Shift+>', onClick: () => growFont(1) }), ic({ id: 'shrink', label: 'Giảm cỡ phông', icon: AArrowDown, shortcut: 'Ctrl+Shift+<', onClick: () => growFont(-1) })],
        [ic({ id: 'b', label: 'Đậm', icon: Bold, shortcut: 'Ctrl+B', active: !!curFmt?.b, onClick: () => toggleRun('b') }), ic({ id: 'i', label: 'Nghiêng', icon: Italic, shortcut: 'Ctrl+I', active: !!curFmt?.i, onClick: () => toggleRun('i') }),
          ic({ id: 'u', label: 'Gạch chân', icon: Underline, shortcut: 'Ctrl+U', active: !!curFmt?.u, onClick: () => toggleRun('u') }), ic({ id: 'st', label: 'Gạch ngang chữ', icon: Strikethrough, active: !!curFmt?.st, onClick: () => toggleRun('strike') }),
          ic({ id: 'clrf', label: 'Xóa mọi định dạng', icon: RemoveFormatting, shortcut: 'Ctrl+Space', onClick: clearCharFmt }),
          ic({ id: 'fc', label: 'Màu phông', icon: Baseline, swatch: lastFc, onClick: () => setFontColor(lastFc), menu: () => colorItems((c) => { if (c) setLastFc(c); setFontColor(c); }, { current: lastFc }), menuCols: 10 })],
      )] },
      { id: 'para', label: 'Đoạn văn', items: [stack(
        [ic({ id: 'ul', label: 'Dấu đầu dòng', icon: List, active: curFmt?.bu === 'ul', onClick: () => bullets('ul'), menu: buMenu, menuCols: 6 }), ic({ id: 'ol', label: 'Đánh số', icon: ListOrdered, active: curFmt?.bu === 'ol', onClick: () => bullets('ol'), menu: numMenu, menuCols: 3 }),
          ic({ id: 'lvdn', label: 'Giảm cấp danh sách', icon: ListIndentDecrease, shortcut: 'Alt+Shift+←', onClick: () => listLevel(-1) }), ic({ id: 'lvup', label: 'Tăng cấp danh sách', icon: ListIndentIncrease, shortcut: 'Alt+Shift+→', onClick: () => listLevel(1) }),
          ic({ id: 'lsp', label: 'Giãn dòng', icon: ArrowUpDown, menu: lineSpacingMenu })],
        [ic({ id: 'al', label: 'Căn trái', icon: AlignLeft, shortcut: 'Ctrl+L', active: curFmt?.al === 'l', onClick: () => alignPara('l') }), ic({ id: 'ac', label: 'Căn giữa', icon: AlignCenter, shortcut: 'Ctrl+E', active: curFmt?.al === 'ctr', onClick: () => alignPara('ctr') }),
          ic({ id: 'ar', label: 'Căn phải', icon: AlignRight, shortcut: 'Ctrl+R', active: curFmt?.al === 'r', onClick: () => alignPara('r') }), ic({ id: 'aj', label: 'Căn đều', icon: AlignJustify, shortcut: 'Ctrl+J', active: curFmt?.al === 'just', onClick: () => alignPara('just') }),
          ic({ id: 'va', label: 'Căn văn bản', icon: AlignVerticalJustifyCenter, menu: alignTextMenu })],
      )] },
      { id: 'draw', label: 'Vẽ', items: [stack(
        [ic({ id: 'r', label: 'Hình chữ nhật', icon: RectangleHorizontal, onClick: addShape('rect') }), ic({ id: 'e', label: 'Hình elip', icon: Circle, onClick: addShape('ellipse') }), ic({ id: 't', label: 'Tam giác', icon: Triangle, onClick: addShape('triangle') })],
        [ic({ id: 'a', label: 'Mũi tên khối', icon: ArrowRight, onClick: addShape('arrow') }), ic({ id: 's', label: 'Ngôi sao', icon: Star, onClick: addShape('star') }), ic({ id: 'tb', label: 'Hộp văn bản', icon: Type, onClick: addShape('text') })],
      ), stack([sm({ id: 'arr', label: 'Sắp xếp', icon: Layers, menu: [{ label: 'Đưa lên trên cùng', icon: <BringToFront size={16} />, onClick: () => arrange('front') }, { label: 'Đưa lên một lớp', icon: <ArrowUp size={16} />, onClick: () => arrange('fwd') }, { label: 'Đưa xuống một lớp', icon: <ArrowDown size={16} />, onClick: () => arrange('bwd') }, { label: 'Đưa xuống dưới cùng', icon: <SendToBack size={16} />, onClick: () => arrange('back') }, { sep: true }, { label: 'Ngăn Chọn…', icon: <Layers size={16} />, onClick: () => { setCmtPane(false); setSelPane(true); } }] })], [sm({ id: 'qs', label: 'Kiểu nhanh', icon: Palette, menu: QUICK.map((q) => ({ label: q[0], icon: <i className="qs-sw" style={{ background: q[1], borderColor: q[2] }} />, onClick: () => quickStyle(q) })) })])] },
      { id: 'edit', label: 'Chỉnh sửa', items: [stack([sm({ id: 'find', label: 'Tìm', icon: Search, shortcut: 'Ctrl+F', onClick: () => setDlg('find') })], [sm({ id: 'rep', label: 'Thay thế', icon: Replace, shortcut: 'Ctrl+H', onClick: () => setDlg('find') })], [sm({ id: 'sel', label: 'Ngăn Chọn', icon: MousePointer2, active: selPane, onClick: () => { setCmtPane(false); setSelPane((v) => !v); } })])] },
    ] },
    { id: 'insert', label: 'Chèn', keytip: 'N', groups: [
      { id: 'sl', label: 'Trang chiếu', items: [big({ id: 'new2', label: 'Trang mới', icon: Plus, onClick: () => newSlide(), menu: newMenu })] },
      { id: 'tables', label: 'Bảng', items: [big({ id: 'table', label: 'Bảng', icon: Table, onClick: () => setDlg('table'), menu: [{ header: true, label: 'Chèn nhanh' }, ...[[2, 3], [3, 3], [3, 4], [4, 4], [5, 4], [6, 5]].map(([r, c]) => ({ label: `Bảng ${r} × ${c}`, icon: tableIcon(c, r), onClick: () => insertTable(r, c) })), { sep: true }, { label: 'Chèn bảng…', onClick: () => setDlg('table') }] })] },
      { id: 'img', label: 'Hình ảnh', items: [big({ id: 'pic', label: 'Ảnh', icon: Image, onClick: () => picInput.current?.click() })] },
      { id: 'ill', label: 'Minh họa', items: [stack([sm({ id: 'shapes', label: 'Hình khối', icon: RectangleHorizontal, onClick: addShape('rect') })], [sm({ id: 'chart', label: 'Biểu đồ', icon: ChartColumn, onClick: () => setChartEdit({}) })])] },
      { id: 'links', label: 'Liên kết', items: [big({ id: 'link', label: 'Liên kết', icon: Link2, shortcut: 'Ctrl+K', onClick: () => (curShape() ? setDlg('link') : notify('Chọn một hình hoặc ảnh để gắn liên kết.')) })] },
      { id: 'txt', label: 'Văn bản', items: [big({ id: 'tbox', label: 'Hộp văn bản', icon: Type, onClick: addShape('text') }), stack(
        [sm({ id: 'hf', label: 'Đầu trang và chân trang', icon: Frame, onClick: () => setDlg('hf') })],
        [sm({ id: 'dt', label: 'Ngày và giờ', icon: Calendar, onClick: () => setDlg('hf') })],
        [sm({ id: 'sn', label: 'Số trang chiếu', icon: Hash, onClick: () => setDlg('hf') })],
      )] },
      { id: 'sym', label: 'Ký hiệu', items: [big({ id: 'symbol', label: 'Ký hiệu', icon: Omega, onClick: () => setSymbol(true) })] },
      { id: 'media', label: 'Phương tiện', items: [
        big({ id: 'video', label: 'Video', icon: Film, tip: 'Chèn video vào trang chiếu (MP4, MOV, WebM…)', menu: [{ label: 'Video trên máy tính này…', icon: I16(Film), onClick: () => videoInput.current?.click() }] }),
        big({ id: 'audio', label: 'Âm thanh', icon: Music, tip: 'Chèn âm thanh vào trang chiếu (MP3, M4A, WAV…)', menu: [{ label: 'Âm thanh trên máy tính này…', icon: I16(Music), onClick: () => audioInput.current?.click() }] }),
      ] },
    ] },
    { id: 'design', label: 'Thiết kế', keytip: 'G', groups: [
      { id: 'themes', label: 'Chủ đề', items: [themeGallery(380)] },
      { id: 'cust', label: 'Tùy chỉnh', items: [big({ id: 'size', label: 'Kích thước trang chiếu', icon: Monitor, onClick: () => setDlg('size'), menu: [...SIZE_PRESETS.map((p) => ({ label: p.name, checked: p.w === slideSize.w && p.h === slideSize.h, onClick: () => applySize({ w: p.w, h: p.h }, true) })), { sep: true }, { label: 'Kích thước tùy chỉnh…', onClick: () => setDlg('size') }] }), big({ id: 'bg', label: 'Định dạng nền', icon: PaintBucket, menu: colorMenu((c) => { if (c) applyTheme({ bg: c }); }, master.bg), menuCols: 10 }), big({ id: 'gomaster', label: 'Slide Master', icon: LayoutTemplate, onClick: enterMaster })] },
    ] },
    { id: 'trans', label: 'Chuyển tiếp', keytip: 'K', groups: [
      { id: 'prev', label: 'Xem trước', items: [big({ id: 'trprev', label: 'Xem trước', icon: Play, onClick: () => setTrKey(Date.now()) })] },
      { id: 'tr', label: 'Chuyển tiếp tới trang này', items: [{ type: 'gallery', width: 400, entries: TRANSITIONS.map((t) => ({ label: t, active: s.transition.type === t, onClick: () => { patchSel((x) => ({ transition: { ...x.transition, type: t } })); setTrKey(Date.now()); } })) }, big({ id: 'tropt', label: 'Tùy chọn hiệu ứng', icon: Settings2, menu: () => DIRS.map(([d, l]) => ({ label: l, checked: s.transition.dir === d, onClick: () => { patchSel((x) => ({ transition: { ...x.transition, dir: d } })); setTrKey(Date.now()); } })) })] },
      { id: 'timing', label: 'Thời gian', items: [stack(
        [sel({ id: 'trdur', label: 'Thời lượng (giây)', options: DURS.slice(1), value: num(s.transition.dur), width: 70, onChange: (v) => patchSel((x) => ({ transition: { ...x.transition, dur: parse(v) } })) })],
        [sm({ id: 'all', label: 'Áp dụng cho tất cả', icon: Copy, onClick: () => { setSlides((ss) => ss.map((x) => ({ ...x, transition: { ...s.transition } }))); notify('Đã áp dụng chuyển tiếp cho tất cả trang chiếu'); } })],
      ), stack(
        [sm({ id: 'onclick', label: 'Khi bấm chuột', icon: MousePointerClick, active: s.transition.onClick, onClick: () => patchSel((x) => ({ transition: { ...x.transition, onClick: !x.transition.onClick } })) })],
        [sel({ id: 'after', label: 'Tự chuyển sau (giây)', options: AFTERS, value: s.transition.after == null ? 'Không' : String(s.transition.after), width: 70, onChange: (v) => patchSel((x) => ({ transition: { ...x.transition, after: v === 'Không' ? null : +v } })) })],
      )] },
    ] },
    { id: 'anim', label: 'Hiệu ứng', keytip: 'A', groups: [
      { id: 'prev', label: 'Xem trước', items: [big({ id: 'play', label: 'Xem trước', icon: Play, onClick: () => playFrom(null) })] },
      { id: 'fx', label: `Hiệu ứng cho: ${targetName(target)}`, items: [{ type: 'gallery', width: 470, entries: [...fx('in'), ...fx('em'), ...fx('out')] }, big({ id: 'fxopt', label: 'Tùy chọn hiệu ứng', icon: Settings2, menu: () => [
        { header: true, label: 'Hướng' }, ...DIRS.map(([d, l]) => ({ label: l, checked: curAnim?.dir === d, onClick: () => patchAnim({ dir: d }) })),
        { header: true, label: 'Trình tự' },
        { label: 'Cả khối', checked: !curAnim?.byPara, onClick: () => patchAnim({ byPara: false }) },
        { label: 'Theo từng đoạn', checked: !!curAnim?.byPara, disabled: !curAnim || !['body', 'body2'].includes(curAnim.target), onClick: () => patchAnim({ byPara: true }) },
      ] })] },
      { id: 'adv', label: 'Hiệu ứng nâng cao', items: [big({ id: 'addfx', label: 'Thêm hiệu ứng', icon: Wand2, menu: addFxMenu }), stack(
        [sm({ id: 'pane', label: 'Ngăn hiệu ứng', icon: PanelRight, active: animPane, onClick: () => setAnimPane(!animPane) })],
        [sm({ id: 'painter', label: 'Chép hiệu ứng', icon: Brush, active: !!painter, tip: 'Chọn đối tượng nguồn, bấm Chép hiệu ứng, rồi bấm đối tượng đích', onClick: () => { if (painter) return setPainter(null); const src = s.anims.filter((a) => a.target === target); if (!src.length) return notify('Đối tượng đang chọn chưa có hiệu ứng để chép.'); setPainter(src); notify('Bấm vào đối tượng cần áp dụng hiệu ứng (Esc để hủy).'); } })],
        [sm({ id: 'clear', label: 'Xóa hiệu ứng của đối tượng', icon: Trash2, onClick: () => patch({ anims: s.anims.filter((a) => a.target !== target) }) })],
      )] },
      { id: 'time', label: 'Thời gian', items: [stack(
        [sel({ id: 'start', label: 'Bắt đầu', options: Object.values(START_LABEL), value: START_LABEL[curAnim?.start ?? 'click'], width: 150, onChange: (v) => patchAnim({ start: (Object.keys(START_LABEL) as Anim['start'][]).find((k) => START_LABEL[k] === v) }) })],
        [sel({ id: 'dur', label: 'Thời lượng (giây)', options: DURS, value: num(curAnim?.dur ?? 0.6), width: 70, onChange: (v) => patchAnim({ dur: parse(v) }) })],
        [sel({ id: 'delay', label: 'Độ trễ (giây)', options: DELAYS, value: num(curAnim?.delay ?? 0), width: 70, onChange: (v) => patchAnim({ delay: parse(v) }) })],
      ), stack(
        [sm({ id: 'up', label: 'Chuyển lên trước', icon: ChevronUp, onClick: () => moveAnim(-1) })],
        [sm({ id: 'down', label: 'Chuyển xuống sau', icon: ChevronDown, onClick: () => moveAnim(1) })],
      )] },
    ] },
    { id: 'show', label: 'Trình chiếu', keytip: 'S', groups: [
      { id: 'start', label: 'Bắt đầu trình chiếu', items: [big({ id: 'begin', label: 'Từ đầu', icon: Play, shortcut: 'F5', onClick: () => setShow({ i: 0, presenter: false }) }), big({ id: 'cur', label: 'Từ trang hiện tại', icon: Presentation, shortcut: 'Shift+F5', onClick: () => setShow({ i: cur, presenter: false }) }), big({ id: 'custom', label: 'Trình chiếu tùy chỉnh (P2)', icon: Repeat, onClick: soon('Trình chiếu tùy chỉnh (P2)') })] },
      { id: 'setup', label: 'Thiết lập', items: [big({ id: 'setupdlg', label: 'Thiết lập trình chiếu', icon: Settings2, onClick: () => setDlg('setup') }), stack(
        [sm({ id: 'hide', label: s.hidden ? 'Hiện trang' : 'Ẩn trang', icon: Eye, active: !!s.hidden, onClick: () => { const v = !s.hidden; patchSel(() => ({ hidden: v })); } })],
        [sm({ id: 'rehearse', label: 'Diễn tập thời gian (P2)', icon: Timer, onClick: soon('Diễn tập thời gian (P2)') })],
        [sm({ id: 'timings', label: 'Dùng thời gian tự chuyển', icon: Clock, active: setup.useTimings, onClick: () => setSetup({ ...setup, useTimings: !setup.useTimings }) })],
      )] },
      { id: 'mon', label: 'Màn hình', items: [big({ id: 'presenter', label: 'Chế độ người thuyết trình', icon: Monitor, onClick: () => setShow({ i: cur, presenter: true }) }), stack(
        [sm({ id: 'usepv', label: 'Dùng chế độ người thuyết trình', tip: 'Khi máy nối thêm màn hình hoặc máy chiếu: màn hình thứ hai chiếu cho khán giả, màn hình này hiện ghi chú, trang tiếp theo và đồng hồ', icon: MonitorSpeaker, active: usePv, onClick: () => { const v = !usePv; setUsePv(v); localStorage.setItem('poffice.presenterView', v ? '1' : '0'); } })],
      )] },
    ] },
    { id: 'review', label: 'Xem lại', keytip: 'R', groups: [
      { id: 'p', label: 'Soát lỗi', items: [big({ id: 'spell', label: 'Chính tả', icon: SpellCheck, shortcut: 'F7', onClick: () => setDlg('spell') })] },
      { id: 'c', label: 'Nhận xét', items: [big({ id: 'nc', label: 'Nhận xét mới', icon: MessageSquarePlus, onClick: () => { setSelPane(false); setCmtPane(true); setCmtFocus('new'); } }), stack([sm({ id: 'cpane', label: 'Hiện nhận xét', icon: MessageSquare, active: cmtPane, onClick: () => { setSelPane(false); setCmtPane((v) => !v); } })], [sm({ id: 'cdel', label: 'Xóa nhận xét của trang', icon: Trash2, disabled: !s.comments?.length, onClick: () => patch({ comments: [] }) })])] },
    ] },
    { id: 'view', label: 'Xem', keytip: 'W', groups: [
      { id: 'pv', label: 'Chế độ xem bản trình bày', items: [
        big({ id: 'normal', label: 'Thường', icon: PanelLeft, active: view === 'normal', onClick: () => setView('normal') }),
        big({ id: 'sorter', label: 'Sắp xếp trang', icon: Grid2x2, active: view === 'sorter', onClick: () => setView('sorter') }),
        big({ id: 'notesv', label: 'Trang ghi chú', icon: StickyNote, active: view === 'notes', onClick: () => setView('notes') }),
        big({ id: 'reading', label: 'Chế độ đọc', icon: BookOpen, onClick: () => { setSetup({ ...setup, mode: 'window' }); setShow({ i: cur, presenter: false }); } }),
      ] },
      { id: 'master', label: 'Chế độ xem mẫu', items: [big({ id: 'sm', label: 'Slide Master', icon: LayoutTemplate, active: view === 'master', onClick: () => (view === 'master' ? closeMaster() : enterMaster()) })] },
      { id: 'showg', label: 'Hiển thị', items: [stack([sm({ id: 'grid', label: 'Đường lưới', icon: Grid3x3, active: grid, onClick: () => setGrid((v) => !v) })], [sm({ id: 'guides', label: 'Đường căn', icon: Crosshair, active: guides, onClick: () => setGuides((v) => !v) })]), stack([sm({ id: 'notesp', label: 'Ghi chú', icon: StickyNote, active: notesOn && view === 'normal', onClick: () => { if (view !== 'normal') { setView('normal'); setNotesOn(true); } else setNotesOn((v) => !v); } })], [sm({ id: 'selp', label: 'Ngăn Chọn', icon: Layers, active: selPane, onClick: () => { setCmtPane(false); setSelPane((v) => !v); } })])] },
    ] },
  );
  if (shape?.kind === 'table' && view !== 'master') {
    tabs.push({ id: 'tdesign', label: 'Thiết kế bảng', keytip: 'JT', contextual: true, groups: [
      { id: 'opt', label: 'Tùy chọn kiểu bảng', items: [stack([sm({ id: 'hdr', label: 'Hàng tiêu đề', icon: Rows3, active: !!shape.hdr, onClick: () => patchShape(shape.id, { hdr: !shape.hdr }) })], [sm({ id: 'tdel', label: 'Xóa bảng', icon: Trash2, onClick: () => { patch({ shapes: s.shapes.filter((x) => x.id !== shape.id) }); setObjSel(null); } })])] },
      { id: 'tstyles', label: 'Kiểu bảng', items: [{ type: 'gallery', width: 320, entries: QUICK.filter((q) => q[1] !== 'transparent').map((q) => ({ label: q[0], active: shape.fill === q[1], style: { background: q[1], color: q[3], border: `1px solid ${q[2]}`, padding: '4px 8px', fontSize: 12 }, onClick: () => patchShape(shape.id, { fill: q[1], stroke: q[2] === shape.stroke ? q[2] : q[2] }) })) }, stack(
        [sm({ id: 'tfill', label: 'Màu tiêu đề', icon: PaintBucket, swatch: shape.fill, menu: colorMenu((c) => patchShape(shape.id, { fill: c || 'transparent' }), shape.fill), menuCols: 10 })],
        [sm({ id: 'tline', label: 'Màu viền', icon: Frame, swatch: shape.stroke, menu: colorMenu((c) => patchShape(shape.id, { stroke: c || 'transparent' }), shape.stroke), menuCols: 10 })],
        [sel({ id: 'tsz', label: 'Cỡ chữ', options: ['10', '12', '14', '16', '18', '20', '24'], value: String(shape.textSize ?? 14), width: 60, onChange: (v) => patchShape(shape.id, { textSize: +v }) })],
      )] },
    ] }, { id: 'tlayout', label: 'Bố cục bảng', keytip: 'JL', contextual: true, groups: [
      { id: 'rc', label: 'Hàng và cột', items: [big({ id: 'rabove', label: 'Chèn hàng trên', icon: Rows3, onClick: () => tableOp('rowAbove') }), big({ id: 'rbelow', label: 'Chèn hàng dưới', icon: Rows3, onClick: () => tableOp('rowBelow') }), big({ id: 'cleft', label: 'Chèn cột trái', icon: Columns3, onClick: () => tableOp('colLeft') }), big({ id: 'cright', label: 'Chèn cột phải', icon: Columns3, onClick: () => tableOp('colRight') }), stack([sm({ id: 'drow', label: 'Xóa hàng', icon: Trash2, onClick: () => tableOp('delRow') })], [sm({ id: 'dcol', label: 'Xóa cột', icon: Trash2, onClick: () => tableOp('delCol') })])] },
      { id: 'tsize', label: 'Kích thước', items: [stack([sel({ id: 'tw', label: 'Rộng', options: [String(shape.w)], value: String(shape.w), width: 70 })], [sel({ id: 'th', label: 'Cao', options: [String(shape.h)], value: String(shape.h), width: 70 })])] },
    ] });
  } else if (shape?.kind === 'chart' && view !== 'master') {
    tabs.push({ id: 'cdesign', label: 'Thiết kế biểu đồ', keytip: 'JC', contextual: true, groups: [
      { id: 'ctype', label: 'Loại biểu đồ', items: [{ type: 'gallery', width: 420, entries: CHART_TYPES.map((t) => ({ label: t.label, active: shape.chart?.type === t.id, onClick: () => patchShape(shape.id, { chart: { ...shape.chart!, type: t.id } }) })) }] },
      { id: 'cdata', label: 'Dữ liệu', items: [big({ id: 'cedit', label: 'Sửa dữ liệu', icon: Table, onClick: () => setChartEdit({ id: shape.id, spec: shape.chart }) })] },
      { id: 'celts', label: 'Thành phần', items: [stack(
        [sm({ id: 'cleg', label: 'Chú giải', icon: List, active: shape.chart?.legend !== 'none', onClick: () => patchShape(shape.id, { chart: { ...shape.chart!, legend: shape.chart?.legend === 'none' ? 'bottom' : 'none' } }) })],
        [sm({ id: 'clab', label: 'Nhãn dữ liệu', icon: Hash, active: !!shape.chart?.labels, onClick: () => patchShape(shape.id, { chart: { ...shape.chart!, labels: !shape.chart?.labels } }) })],
        [sm({ id: 'cgrid', label: 'Đường lưới', icon: Grid3x3, active: !!shape.chart?.grid, onClick: () => patchShape(shape.id, { chart: { ...shape.chart!, grid: !shape.chart?.grid } }) })],
      ), stack([sm({ id: 'cdel', label: 'Xóa biểu đồ', icon: Trash2, onClick: () => { patch({ shapes: s.shapes.filter((x) => x.id !== shape.id) }); setObjSel(null); } })])] },
    ] });
  } else if (shape?.media && view !== 'master') {
    const md = shape.media, isV = md.type === 'video';
    const chk = (on: boolean | undefined) => (on ? CheckSquare : Square);
    const playing = !!mediaApi('edit', shape.id)?.playing();
    const preview = { id: 'mprev', label: 'Xem trước', items: [big({ id: 'mplay', label: playing ? 'Tạm dừng' : 'Phát', icon: playing ? Pause : Play, shortcut: 'Alt+P', tip: isV ? 'Phát thử video ngay trên trang chiếu' : 'Phát thử âm thanh', onClick: () => mediaToggle(shape.id) })] };
    tabs.push({ id: 'mediafmt', label: isV ? 'Định dạng video' : 'Định dạng âm thanh', keytip: 'JM', contextual: true, groups: [
      preview,
      ...(isV ? [{ id: 'poster', label: 'Ảnh bìa', items: [big({ id: 'mposter', label: 'Ảnh bìa', icon: Clapperboard, tip: 'Ảnh hiện trên trang chiếu khi video chưa phát', menu: () => [
        { label: 'Khung hiện tại', icon: I16(Frame), onClick: () => posterCurrent(shape) },
        { label: 'Ảnh từ tệp…', icon: I16(ImagePlus), onClick: () => posterInput.current?.click() },
        { label: 'Đặt lại ảnh bìa', icon: I16(ImageMinus), onClick: () => void posterReset(shape) },
      ] })] }] : []),
      { id: 'marrange', label: 'Sắp xếp', items: [stack([sm({ id: 'mfront', label: 'Đưa lên trước', icon: BringToFront, onClick: () => arrange('front') })], [sm({ id: 'mback', label: 'Đưa ra sau', icon: SendToBack, onClick: () => arrange('back') })], [sm({ id: 'mhide', label: shape.hidden ? 'Hiện hình' : 'Ẩn hình', icon: shape.hidden ? Eye : EyeOff, onClick: () => patchShape(shape.id, { hidden: !shape.hidden || undefined }) })])] },
      { id: 'mdel', label: 'Xóa', items: [big({ id: 'mdelete', label: isV ? 'Xóa video' : 'Xóa âm thanh', icon: Trash2, onClick: () => { patch({ shapes: s.shapes.filter((x) => x.id !== shape.id), anims: s.anims.filter((a) => a.target !== shape.id) }); setObjSel(null); } })] },
    ] });
    tabs.push({ id: 'playback', label: 'Phát lại', keytip: 'JN', contextual: true, groups: [
      preview,
      { id: 'medit', label: 'Chỉnh sửa', items: [
        big({ id: 'mtrim', label: isV ? 'Cắt video' : 'Cắt âm thanh', icon: Scissors, tip: 'Bỏ đoạn đầu, đoạn cuối khi phát (tệp gốc giữ nguyên)', onClick: () => setTrimFor(shape.id) }),
        stack(
          [{ id: 'mfin', label: 'Mờ dần vào', size: 'input', width: 54, value: (md.fadeIn ?? 0).toFixed(2).replace('.', ','), tip: 'Số giây âm lượng (và hình) tăng dần lúc bắt đầu', onChange: (v) => { const x = parseSec(v); if (x !== null) patchMedia(shape.id, { fadeIn: x || undefined }); } }],
          [{ id: 'mfout', label: 'Mờ dần ra', size: 'input', width: 54, value: (md.fadeOut ?? 0).toFixed(2).replace('.', ','), tip: 'Số giây giảm dần trước khi kết thúc', onChange: (v) => { const x = parseSec(v); if (x !== null) patchMedia(shape.id, { fadeOut: x || undefined }); } }],
        ),
      ] },
      { id: 'mopts', label: isV ? 'Tùy chọn video' : 'Tùy chọn âm thanh', items: [
        stack(
          [sm({ id: 'mvol', label: 'Âm lượng: ' + volLabel(md), icon: md.mute ? VolumeX : Volume2, menu: () => volItems(shape) })],
          [sel({ id: 'mstart', label: 'Bắt đầu', labeled: true, icon: Play, width: 150, options: Object.values(MEDIA_START), value: MEDIA_START[md.start], onChange: (v) => { const k = (Object.keys(MEDIA_START) as MediaStart[]).find((x) => MEDIA_START[x] === v); if (k) patchMedia(shape.id, { start: k }); } })],
        ),
        stack(...(isV ? [
          [sm({ id: 'mfull', label: 'Phát toàn màn hình', icon: chk(md.full), active: !!md.full, onClick: () => patchMedia(shape.id, { full: !md.full || undefined }) })],
          [sm({ id: 'mhidev', label: 'Ẩn khi không phát', icon: chk(md.hide), active: !!md.hide, onClick: () => patchMedia(shape.id, { hide: !md.hide || undefined }) })],
        ] : [
          [sm({ id: 'macross', label: 'Phát qua các trang chiếu', icon: chk(md.across), active: !!md.across, onClick: () => patchMedia(shape.id, { across: !md.across || undefined }) })],
          [sm({ id: 'mhidea', label: 'Ẩn khi trình chiếu', icon: chk(md.hide), active: !!md.hide, onClick: () => patchMedia(shape.id, { hide: !md.hide || undefined }) })],
        ])),
        stack(
          [sm({ id: 'mloop', label: 'Lặp lại cho tới khi dừng', icon: chk(md.loop), active: !!md.loop, onClick: () => patchMedia(shape.id, { loop: !md.loop || undefined }) })],
          [sm({ id: 'mrewind', label: 'Tua lại sau khi phát', icon: chk(md.rewind), active: !!md.rewind, onClick: () => patchMedia(shape.id, { rewind: !md.rewind || undefined }) })],
        ),
      ] },
      ...(!isV ? [{ id: 'mstyle', label: 'Kiểu âm thanh', items: [
        big({ id: 'mnostyle', label: 'Không có kiểu', icon: RotateCcw, tip: 'Đặt lại: Theo trình tự bấm, không phát qua các trang, không lặp, hiện biểu tượng', onClick: () => patchMedia(shape.id, { start: 'seq', across: undefined, loop: undefined, hide: undefined }) }),
        big({ id: 'mbg', label: 'Phát ở nền', icon: AudioLines, active: md.start === 'auto' && !!md.across && !!md.loop && !!md.hide, tip: 'Tự động phát, phát qua các trang chiếu, lặp lại, ẩn biểu tượng khi trình chiếu', onClick: () => patchMedia(shape.id, { start: 'auto', across: true, loop: true, hide: true }) }),
      ] }] : []),
    ] });
  } else if (shape && view !== 'master') {
    tabs.push({ id: 'shapefmt', label: 'Định dạng hình', keytip: 'JD', contextual: true, groups: [
      { id: 'ins', label: 'Chèn hình', items: [stack([ic({ id: 'r2', label: 'Hình chữ nhật', icon: RectangleHorizontal, onClick: addShape('rect') }), ic({ id: 'e2', label: 'Elip', icon: Circle, onClick: addShape('ellipse') }), ic({ id: 'a2', label: 'Mũi tên', icon: ArrowRight, onClick: addShape('arrow') })])] },
      { id: 'styles', label: 'Kiểu hình', items: [{ type: 'gallery', width: 300, entries: [['#fbeaf1', '#9D174D'], ['#e3f0f9', '#3C81B5'], ['#e6f4f1', '#0F766E'], ['#fef3c7', '#b45309'], ['#1e293b', '#1e293b']].map(([f, st]) => ({ label: 'Abc', style: { background: f, color: st, border: `2px solid ${st}`, padding: '8px 6px', display: 'block' }, onClick: () => patchShape(shape.id, { fill: f, stroke: st }) })) }] },
      { id: 'fill', label: 'Tô và viền', items: [stack([sm({ id: 'fillc', label: 'Màu tô', icon: PaintBucket, swatch: shape.fill, menu: colorMenu((c) => patchShape(shape.id, { fill: c || 'transparent' }), shape.fill), menuCols: 10 })], [sm({ id: 'line', label: 'Đường viền', icon: Frame, swatch: shape.stroke, menu: colorMenu((c) => patchShape(shape.id, { stroke: c || 'transparent' }), shape.stroke), menuCols: 10 })])] },
      { id: 'arrange', label: 'Sắp xếp', items: [stack([sm({ id: 'front', label: 'Đưa lên trước', icon: Layers, onClick: () => patch({ shapes: [...s.shapes.filter((x) => x.id !== shape.id), shape] }) })], [sm({ id: 'back', label: 'Đưa ra sau', icon: Layers, onClick: () => patch({ shapes: [shape, ...s.shapes.filter((x) => x.id !== shape.id)] }) })], [sm({ id: 'delshape', label: 'Xóa hình', icon: Trash2, onClick: () => { patch({ shapes: s.shapes.filter((x) => x.id !== shape.id) }); setObjSel(null); } })])] },
      { id: 'size', label: 'Kích thước', items: [stack([sel({ id: 'h', label: 'Cao', options: [String(shape.h)], value: String(shape.h), width: 70 })], [sel({ id: 'w', label: 'Rộng', options: [String(shape.w)], value: String(shape.w), width: 70 })])] },
    ] });
  }

  /* ---------- ngăn trái ---------- */
  const isHiddenBySection = (i: number) => { const st = sectionOf(i); return st >= 0 && collapsed.has(slides[st].id); };
  const sectionHeader = (i: number, wide = false) => {
    const x = slides[i];
    if (!x.section) return null;
    const [a, b] = sectionRange(i);
    const col = collapsed.has(x.id);
    return (
      <div className={'sec-h' + (wide ? ' wide' : '') + (secStart === i ? ' on' : '')} onClick={() => select(i)} onDoubleClick={() => { setCur(i); setNameInput(x.section!); setDlg('secRename'); }} title="Bấm đúp để đổi tên phần">
        <button className="icon-btn" onClick={(e) => { e.stopPropagation(); const n = new Set(collapsed); if (col) n.delete(x.id); else n.add(x.id); setCollapsed(n); }}>{col ? <ChevronRight size={13} /> : <ChevronDown size={13} />}</button>
        <span>{x.section}</span><small>({b - a})</small>
      </div>
    );
  };
  const dnd = (i: number) => ({
    draggable: true,
    onDragStart: (e: React.DragEvent) => { setDragFrom(i); e.dataTransfer.effectAllowed = 'move'; },
    onDragOver: (e: React.DragEvent) => { e.preventDefault(); },
    onDrop: (e: React.DragEvent) => {
      e.preventDefault();
      if (dragFrom != null) { const r = (e.currentTarget as HTMLElement).getBoundingClientRect(); const after = view === 'sorter' ? e.clientX > r.left + r.width / 2 : e.clientY > r.top + r.height / 2; move(dragFrom, i + (after ? 1 : 0)); }
      setDragFrom(null);
    },
  });
  const thumbs = (
    <aside ref={thumbsRef} className="pane left thumbs" style={{ width: thumbsW }} onMouseDownCapture={() => { paneRef.current = 'thumbs'; }}>
      {slides.map((x, i) => (
        <div key={x.id}>
          {sectionHeader(i)}
          {!isHiddenBySection(i) && (
            <div className={'thumb' + (i === cur ? ' on' : '') + (multi.has(i) ? ' multi' : '') + (x.hidden ? ' hidden' : '')} onClick={(e) => select(i, e)} onContextMenu={(e) => thumbMenu(e, i)} {...dnd(i)}>
              <span className="num">{x.hidden ? <s>{i + 1}</s> : i + 1}</span>
              <SlideView s={x} deck={deck} scale={(thumbsW - 48) / slideSize.w} num={i + 1} />
              {x.anims.length > 0 && <span className="star" title="Có hiệu ứng">★</span>}
            </div>
          )}
        </div>
      ))}
      <button className="thumb-add" onClick={() => newSlide()}><Plus size={14} /> Trang mới</button>
    </aside>
  );
  const masterPane = (
    <aside className="pane left thumbs master-pane">
      <div className={'mthumb root' + (isMaster ? ' on' : '')} onClick={() => { setMasterSel('master'); setPhSel(null); }}>
        <MasterCanvas deck={deck} layout={masterLayout} scale={0.19} />
        <small>Slide Master · cả bài</small>
      </div>
      {layouts.map((l) => (
        <div key={l.id} className={'mthumb' + (masterSel === l.id ? ' on' : '')} onClick={() => { setMasterSel(l.id); setPhSel(null); }}>
          <MasterCanvas deck={deck} layout={l} scale={0.15} />
          <small>{l.name} · {usedBy(l.id) ? `${usedBy(l.id)} trang` : 'chưa dùng'}</small>
        </div>
      ))}
    </aside>
  );

  /* ---------- ngăn hiệu ứng ---------- */
  const setA = (id: string, p: Partial<Anim>) => patch({ anims: s.anims.map((x) => (x.id === id ? { ...x, ...p } : x)) });
  const animList = (
    <aside className="pane right">
      <div className="pane-h fx-h">Ngăn hiệu ứng <button className="icon-btn" title="Đóng" onClick={() => setAnimPane(false)}><X size={14} /></button></div>
      <div className="fx-play">
        <button className="btn" disabled={!s.anims.length} onClick={() => playFrom(animSel)}><Play size={13} /> {animSel ? 'Phát từ dòng chọn' : 'Phát tất cả'}</button>
      </div>
      {s.anims.length === 0 && <div className="muted">Chọn tiêu đề, nội dung hoặc một hình rồi chọn hiệu ứng ở tab Hiệu ứng.</div>}
      {s.anims.map((a, i) => (
        <div key={a.id} className={'anim-item' + (a.id === animSel ? ' on' : '')} onClick={() => { setAnimSel(a.id === animSel ? null : a.id); setObjSel(a.target); }}>
          <div className="fx-row">
            <span className="fx-no">{a.start === 'click' ? clickNo(a) : ''}</span>
            <span className="fx-ic" title={START_LABEL[a.start]}>{a.start === 'click' ? <MousePointerClick size={12} /> : a.start === 'after' ? <Clock size={12} /> : '⇉'}</span>
            <span style={{ color: CLS_COLOR[a.cls] }}>★</span>
            <span className="fx-name">{a.effect}: {targetName(a.target)}{a.byPara ? ' (từng đoạn)' : ''}</span>
            <button className="icon-btn" title="Lên" disabled={i === 0} onClick={(e) => { e.stopPropagation(); const l = [...s.anims]; [l[i - 1], l[i]] = [l[i], l[i - 1]]; patch({ anims: l }); }}><ChevronUp size={12} /></button>
            <button className="icon-btn" title="Xuống" disabled={i === s.anims.length - 1} onClick={(e) => { e.stopPropagation(); const l = [...s.anims]; [l[i + 1], l[i]] = [l[i], l[i + 1]]; patch({ anims: l }); }}><ChevronDown size={12} /></button>
            <button className="icon-btn" title="Xóa" onClick={(e) => { e.stopPropagation(); patch({ anims: s.anims.filter((x) => x.id !== a.id) }); }}><Trash2 size={12} /></button>
          </div>
          {a.id === animSel && (
            <div className="fx-detail" onClick={(e) => e.stopPropagation()}>
              <label>Bắt đầu<select value={a.start} onChange={(e) => setA(a.id, { start: e.target.value as Anim['start'] })}>{Object.entries(START_LABEL).map(([k, v]) => <option key={k} value={k}>{v}</option>)}</select></label>
              <label>Thời lượng<input type="number" step={0.25} min={0} value={a.dur} onChange={(e) => setA(a.id, { dur: +e.target.value })} /> giây</label>
              <label>Độ trễ<input type="number" step={0.25} min={0} value={a.delay} onChange={(e) => setA(a.id, { delay: +e.target.value })} /> giây</label>
            </div>
          )}
        </div>
      ))}
      <div className="fx-legend"><span style={{ color: CLS_COLOR.in }}>★ Xuất hiện</span><span style={{ color: CLS_COLOR.em }}>★ Nhấn mạnh</span><span style={{ color: CLS_COLOR.out }}>★ Biến mất</span></div>
    </aside>
  );

  /* ---------- ngăn Chọn, ngăn Nhận xét ---------- */
  const selectionPane = (
    <aside className="pane right sel-pane">
      <div className="pane-h fx-h">Ngăn Chọn <span><button className="link-btn" onClick={() => patch({ shapes: s.shapes.map((x) => ({ ...x, hidden: false })) })}>Hiện tất cả</button> <button className="link-btn" onClick={() => patch({ shapes: s.shapes.map((x) => ({ ...x, hidden: true })) })}>Ẩn tất cả</button> <button className="icon-btn" title="Đóng" onClick={() => setSelPane(false)}><X size={14} /></button></span></div>
      {[...s.shapes].reverse().map((sh) => (
        <div key={sh.id} className={'sel-item' + (objSel === sh.id ? ' on' : '') + (sh.hidden ? ' off' : '')} onClick={() => setObjSel(sh.id)}>
          <input value={sh.name ?? ''} placeholder={sh.kind === 'table' ? 'Bảng' : sh.kind === 'chart' ? 'Biểu đồ' : sh.kind === 'image' ? 'Ảnh' : sh.kind === 'text' ? 'Hộp văn bản' : 'Hình'} onChange={(e) => patchShape(sh.id, { name: e.target.value })} onClick={(e) => { e.stopPropagation(); setObjSel(sh.id); }} />
          <button className="icon-btn" title={sh.hidden ? 'Hiện' : 'Ẩn'} onClick={(e) => { e.stopPropagation(); patchShape(sh.id, { hidden: !sh.hidden }); }}>{sh.hidden ? <EyeOff size={13} /> : <Eye size={13} />}</button>
        </div>
      ))}
      {(['title', 'body', 'body2'] as const).filter((k) => layoutOf(s).ph.some((p) => p.type === k)).map((k) => (
        <div key={k} className={'sel-item ph' + (objSel === k ? ' on' : '')} onClick={() => setObjSel(k)}><span>{k === 'title' ? 'Tiêu đề' : k === 'body' ? 'Nội dung' : 'Nội dung 2'}</span></div>
      ))}
      <div className="muted" style={{ marginTop: 8 }}>Thứ tự từ trên xuống = lớp trên cùng trước. Đổi tên trực tiếp; biểu tượng mắt để ẩn/hiện; đối tượng ẩn vẫn được lưu vào PPTX.</div>
    </aside>
  );
  const commentPane = (
    <aside className="pane right cmt-pane">
      <div className="pane-h fx-h">Nhận xét · trang {cur + 1} <button className="icon-btn" title="Đóng" onClick={() => setCmtPane(false)}><X size={14} /></button></div>
      <NewComment key={cmtFocus === 'new' ? 'n' + (s.comments?.length ?? 0) : 'x'} autoFocus={cmtFocus === 'new'} onAdd={addComment} />
      {(s.comments ?? []).map((cm, i) => (
        <div key={cm.id} className={'cmt-item' + (cmtFocus === cm.id ? ' on' : '')} onClick={() => setCmtFocus(cm.id)}>
          <div className="cmt-head"><b>{i + 1}. {cm.author}</b><small>{new Date(cm.time).toLocaleString('vi-VN')}</small><button className="icon-btn" title="Xóa" onClick={(e) => { e.stopPropagation(); patch({ comments: s.comments!.filter((x) => x.id !== cm.id) }); }}><Trash2 size={12} /></button></div>
          <div className="cmt-text">{cm.text}</div>
          {cm.replies?.map((r, k) => <div key={k} className="cmt-reply"><Reply size={11} /> <b>{r.author}</b>: {r.text}</div>)}
          {cmtFocus === cm.id && <NewComment placeholder="Trả lời…" onAdd={(t) => patch({ comments: s.comments!.map((x) => (x.id === cm.id ? { ...x, replies: [...(x.replies ?? []), { author: userName(), text: t, time: new Date().toISOString() }] } : x)) })} />}
        </div>
      ))}
      {!s.comments?.length && <div className="muted">Chưa có nhận xét trên trang này. Nhận xét được lưu cùng tệp PPTX.</div>}
    </aside>
  );

  /* ---------- vùng giữa ---------- */
  const scale = (zoom / 100) * 0.9;
  const trName = TR_CLASS(s.transition);
  const trStyle = trName && trKey ? { animation: `${trName} ${s.transition.dur}s ease both` } : undefined;
  let center;
  if (view === 'master') {
    center = (
      <div className="slide-stage">
        <div className="master-note">Đang sửa: <b>{editing.name}</b>{isMaster ? ' – thay đổi áp dụng cho mọi bố cục và mọi trang chiếu' : ` – ${usedBy(editing.id)} trang chiếu dùng bố cục này`}. Kéo để di chuyển, kéo góc để đổi cỡ chỗ giữ chỗ.</div>
        <MasterCanvas deck={deck} layout={editing} scale={scale} sel={phSel} onSel={setPhSel} onPh={onPh} editable />
      </div>
    );
  } else if (view === 'sorter') {
    center = (
      <div ref={thumbsRef as React.RefObject<HTMLDivElement>} className="sorter" onMouseDownCapture={() => { paneRef.current = 'thumbs'; }}>
        {slides.map((x, i) => (
          <div key={x.id} className={'sorter-cell' + (x.section ? ' sec-start' : '')}>
            {sectionHeader(i, true)}
            {!isHiddenBySection(i) && (
              <div className={'thumb big' + (i === cur ? ' on' : '') + (multi.has(i) ? ' multi' : '') + (x.hidden ? ' hidden' : '')} onClick={(e) => select(i, e)} onDoubleClick={() => { setCur(i); setView('normal'); }} {...dnd(i)}>
                <SlideView s={x} deck={deck} scale={0.26} num={i + 1} />
                <span className="num">{i + 1} · {x.transition.type}{x.transition.after != null ? ` · ${x.transition.after}s` : ''}{x.anims.length ? ' · ★' : ''}</span>
              </div>
            )}
          </div>
        ))}
      </div>
    );
  } else {
    center = (
      <div className={'slide-stage' + (painter ? ' painter' : '')} onContextMenu={stageMenu} onWheel={stageWheel}
        onMouseDownCapture={(e) => { paneRef.current = 'stage'; if (!(e.target as HTMLElement).closest('[contenteditable="true"]') && stageSel.current) { stageSel.current = null; setTf(null); } }}>
        {painter && <div className="master-note">Chép hiệu ứng: bấm vào đối tượng đích (Esc để hủy)</div>}
        <div key={trKey} style={trStyle}>
          {preview && previewTl ? (
            <SlideView key={preview.key} s={s} deck={deck} scale={scale} num={cur + 1} animOf={(t) => animStyle(previewTl.items, t, previewTl.groups, previewTl.groupLen, true)} />
          ) : (
            <SlideView s={s} deck={deck} scale={scale} num={cur + 1} editable editReq={editReq} onEdit={(p) => patch(p)} selected={objSel} onSelect={pickTarget} onShapeDrag={patchShape} onGesture={(on) => { hist.current.gesture = on ? 1 : 0; }} badges={animPane && !selPane && !cmtPane ? badges : undefined}
              onCell={setCell} onCellFocus={(id, r, c) => setCellSel({ id, r, c })} onShapeDblClick={(id) => { const sh = s.shapes.find((x) => x.id === id); if (sh?.kind === 'chart') setChartEdit({ id, spec: sh.chart }); }}
              showHidden={false} grid={grid} guides={guides} showComments={cmtPane} onCommentClick={(id) => { setCmtPane(true); setCmtFocus(id); }} />
          )}
        </div>
        {view === 'notes' && <textarea className="notes" style={{ width: slideSize.w * scale, height: 220 }} placeholder="Bấm để thêm ghi chú của người thuyết trình" value={s.notes} onChange={(e) => patch({ notes: e.target.value })} />}
      </div>
    );
    // ngăn ghi chú ở dưới vùng trang chiếu: kéo thanh chia để đổi cao, kéo sát xuống để ẩn; nút Ghi chú để ẩn/hiện
    if (view === 'normal') center = (
      <div className="sl-center">
        {center}
        {notesOn ? (
          <div className="notes-pane" style={{ height: notesH }}>
            <div className="notes-split" title="Kéo để đổi chiều cao ngăn ghi chú (kéo hết xuống để ẩn)" onPointerDown={notesDrag} onDoubleClick={() => setNotesOn(false)} />
            <textarea className="notes" placeholder="Bấm để thêm ghi chú của người thuyết trình" value={s.notes} onChange={(e) => patch({ notes: e.target.value })} />
          </div>
        ) : (
          <div className="notes-split off" title="Kéo lên hoặc bấm để hiện ngăn ghi chú" onPointerDown={notesDrag} />
        )}
      </div>
    );
  }

  const secLabel = secStart >= 0 ? ` · Phần: ${slides[secStart].section}` : '';
  return (
    <>
      <Shell
        onComments={() => setCmtPane((v) => !v)}
        tabAction={<button className="pill pill-show" title="Trình chiếu từ trang hiện tại (Shift+F5). Từ đầu: F5" onClick={() => setShow({ i: cur, presenter: false })}><Presentation size={14} /><span className="pill-l">Trình chiếu</span></button>}
        meta={APPS.slide}
        fileName={displayName}
        fileProt={fprot.api}
        docInfo={{
          st: dprops, path: fileRef?.path,
          stats: [['Số trang chiếu', String(slides.length)], ['Trang ẩn', String(slides.filter((x) => x.hidden).length)], ['Nhận xét', String(slides.reduce((n, x) => n + (x.comments?.length ?? 0), 0))]],
          onInspect: () => [slides.some((x) => x.comments?.length) ? 'nhận xét' : '', slides.some((x) => x.notes?.trim()) ? 'ghi chú người thuyết trình' : '', slides.some((x) => x.hidden) ? 'trang chiếu ẩn' : ''].filter(Boolean),
        }}
        titleNote={view === 'master' ? 'Slide Master' : undefined}
        onOpen={doOpen}
        onSave={() => void doSave(false)}
        onSaveAs={() => void doSave(true)}
        onNew={newDoc}
        dirty={dirty}
        autoSave={{ on: autoSave, toggle: toggleAutoSave, ready: canAutoSave }}
        belowRibbon={unsupported.length > 0 && (
          <div className="info-bar" role="status">
            <Info size={14} /> Tệp có thành phần P.Office chưa chỉnh sửa được: {unsupported.join(', ')}. Các phần này được giữ nguyên khi lưu.
          </div>
        )}
        tabs={tabs}
        requestTab={requestTab}
        leftPane={view === 'master' ? masterPane : view !== 'sorter' && <>{thumbs}<div className="pane-split" title="Kéo để đổi độ rộng ngăn trang chiếu (bấm đúp: mặc định)" onPointerDown={thumbsDrag} onDoubleClick={() => { setThumbsW(210); localStorage.removeItem('poffice.slideThumbsW'); }} /></>}
        rightPane={view === 'normal' && (selPane ? selectionPane : cmtPane ? commentPane : animPane && animList)}
        statusLeft={<><span>{view === 'master' ? 'Slide Master' : `Trang chiếu ${cur + 1}/${slides.length}${secLabel}`}</span>{multi.size > 1 && <span>Đã chọn {multi.size} trang</span>}<span>Tiếng Việt</span></>}
        statusRight={<>
          <button className={'st-view st-wide' + (notesOn && view === 'normal' ? ' on' : '')} title="Ghi chú – hiện/ẩn ngăn ghi chú của người thuyết trình" onClick={() => { if (view !== 'normal') setView('normal'); setNotesOn((v) => (view !== 'normal' ? true : !v)); }}><StickyNote size={14} /><span>Ghi chú</span></button>
          <button className={'st-view st-wide' + (cmtPane ? ' on' : '')} title="Nhận xét – hiện/ẩn ngăn nhận xét" onClick={() => { setSelPane(false); setCmtPane((v) => !v); }}><MessageSquare size={14} /><span>Nhận xét</span></button>
          <button className={'st-view' + (view === 'normal' ? ' on' : '')} title="Thường – soạn trang chiếu" onClick={() => setView('normal')}><PanelLeft size={14} /></button>
          <button className={'st-view' + (view === 'sorter' ? ' on' : '')} title="Sắp xếp trang" onClick={() => setView('sorter')}><Grid2x2 size={14} /></button>
          <button className="st-view" title="Chế độ đọc" onClick={() => { setSetup({ ...setup, mode: 'window' }); setShow({ i: cur, presenter: false }); }}><BookOpen size={14} /></button>
          <button className="st-view st-wide st-show" title="Trình chiếu từ trang hiện tại (Shift+F5)" onClick={() => setShow({ i: cur, presenter: false })}><Presentation size={14} /><span>Trình chiếu</span></button>
        </>}
        zoom={zoom}
        fit={{ width: 960, def: 72 }}
        setZoom={setZoom}
        printPreview={printPreview}
        printSettings={printSettings}
        onPrint={doPrint}
        theme={uiTheme}
        setTheme={setTheme}
        onHome={onHome}
        canUndo={canUndo}
        canRedo={canRedo}
        onUndo={() => undoRedo(false)}
        onRedo={() => undoRedo(true)}
      >
        {center}
      </Shell>
      {fprot.dialogs}
      <input ref={picInput} type="file" accept="image/*" hidden onChange={(e) => { const f = e.target.files?.[0]; if (f) insertPicture(f); e.target.value = ''; }} />
      <input ref={videoInput} type="file" accept="video/*,.mp4,.m4v,.mov,.webm,.ogv,.wmv,.avi,.mkv" hidden aria-label="Chọn video" onChange={(e) => { const f = e.target.files?.[0]; if (f) void insertMedia(f, 'video'); e.target.value = ''; }} />
      <input ref={audioInput} type="file" accept="audio/*,.mp3,.m4a,.wav,.ogg,.oga,.wma,.aac,.flac,.aif,.aiff" hidden aria-label="Chọn âm thanh" onChange={(e) => { const f = e.target.files?.[0]; if (f) void insertMedia(f, 'audio'); e.target.value = ''; }} />
      <input ref={posterInput} type="file" accept="image/*" hidden aria-label="Chọn ảnh bìa" onChange={(e) => { const f = e.target.files?.[0]; const id = objSel; if (f && id) { const r = new FileReader(); r.onload = () => { patchShape(id, { src: String(r.result) }); notify('Đã đặt ảnh bìa từ tệp.'); }; r.readAsDataURL(f); } e.target.value = ''; }} />
      {trimFor && (() => { const sh = s.shapes.find((x) => x.id === trimFor && x.media); return sh ? <TrimDialog sh={sh} onClose={() => setTrimFor(null)} onOk={(a, b) => { patchMedia(sh.id, { trimSt: a, trimEnd: b }); setTrimFor(null); notify(a || b ? 'Đã cắt phương tiện (tệp gốc giữ nguyên).' : 'Đã bỏ cắt.'); }} /> : null; })()}
      {symbol && <SymbolDialog onClose={() => setSymbol(false)} onInsert={(c) => { document.execCommand('insertText', false, c); setSymbol(false); }} />}
      {dlg === 'spell' && <SpellDialog title="Chính tả – toàn bộ bài trình chiếu" onClose={() => setDlg(null)}
        segments={slides.flatMap((x, i) => [
          { id: `${i}:title`, text: x.title, label: `Trang ${i + 1} · tiêu đề` }, { id: `${i}:body`, text: x.body, label: `Trang ${i + 1} · nội dung` }, { id: `${i}:body2`, text: x.body2, label: `Trang ${i + 1} · nội dung 2` },
          ...x.shapes.filter((sh) => sh.text).map((sh) => ({ id: `${i}:shape:${sh.id}`, text: sh.text!, label: `Trang ${i + 1} · ${sh.name ?? 'hình'}` })),
          { id: `${i}:notes`, text: x.notes, label: `Trang ${i + 1} · ghi chú` },
        ]).filter((sg) => sg.text)}
        onReplace={(id, m, to) => { const [si, kind, shId] = id.split(':'); const i = +si; const fix = (t: string) => t.slice(0, m.start) + to + t.slice(m.end);
          setSlides((ss) => ss.map((x, k) => k !== i ? x : kind === 'shape' ? { ...x, shapes: x.shapes.map((sh) => (sh.id === shId ? { ...sh, text: fix(sh.text ?? '') } : sh)) } : { ...x, [kind]: fix(x[kind as 'title' | 'body' | 'body2' | 'notes']) })); }} />}
      {dlg === 'find' && <FindDialog items={findAll} onGo={(i, target) => { setCur(i); setMulti(new Set()); setObjSel(target.split('@')[0] === 'notes' ? null : target.split('@')[0]); }} onReplace={replaceIn} onClose={() => { shareFind({ open: false }); setDlg(null); }} />}
      {dlg === 'size' && <SizeDialog size={slideSize} onClose={() => setDlg(null)} onApply={applySize} />}
      {dlg === 'table' && <TableDialog onClose={() => setDlg(null)} onInsert={insertTable} />}
      {dlg === 'link' && curShape() && <LinkDialog href={curShape()!.href ?? ''} count={slides.length} onClose={() => setDlg(null)} onApply={(h) => { patchShape(objSel!, { href: h || undefined }); setDlg(null); }} />}
      {chartEdit && <ChartDialog init={chartEdit.spec} edit={!!chartEdit.id} theme={chartTheme(master)} onClose={() => setChartEdit(null)} onDone={(spec) => { if (chartEdit.id) patchShape(chartEdit.id, { chart: spec }); else insertChart(spec); setChartEdit(null); }} />}
      {dlg === 'hf' && <HFDialog hf={hf} onClose={() => setDlg(null)} onApply={(h) => { setHf(h); setDlg(null); }} />}
      {dlg === 'setup' && <SetupDialog setup={setup} onClose={() => setDlg(null)} onApply={(x) => { setSetup(x); setDlg(null); }} />}
      {dlg === 'numStart' && (
        <Dialog title="Bắt đầu đánh số từ" width={320} onClose={() => setDlg(null)}
          footer={<><button className="btn primary" onClick={() => { const n = Math.max(1, Math.min(9999, Math.round(+numStartV) || 1)); setDlg(null); setTimeout(() => setNumStart(n), 0); }}>OK</button><button className="btn" onClick={() => setDlg(null)}>Hủy</button></>}>
          <label className="field">Bắt đầu từ<input autoFocus type="number" min={1} max={9999} value={numStartV} onChange={(e) => setNumStartV(e.target.value)} /></label>
          <p className="muted small">Áp cho đoạn đánh số đầu tiên trong vùng chọn; các đoạn sau chạy tiếp từ số này.</p>
        </Dialog>
      )}
      {(dlg === 'secAdd' || dlg === 'secRename' || dlg === 'layoutRename') && (
        <Dialog title={dlg === 'secAdd' ? 'Thêm phần' : dlg === 'secRename' ? 'Đổi tên phần' : 'Đổi tên bố cục'} width={360} onClose={() => setDlg(null)}
          footer={<><button className="btn primary" onClick={() => {
            const n = nameInput.trim() || (dlg === 'layoutRename' ? editing.name : 'Phần không tên');
            if (dlg === 'secAdd') patch({ section: n });
            else if (dlg === 'secRename') patch({ section: n }, secStart);
            else patchLayout(editing.id, { name: n });
            setDlg(null);
          }}>{dlg === 'secAdd' ? 'Thêm' : 'Đổi tên'}</button><button className="btn" onClick={() => setDlg(null)}>Hủy</button></>}>
          <label className="field">{dlg === 'layoutRename' ? 'Tên bố cục' : 'Tên phần'}<input autoFocus value={nameInput} onChange={(e) => setNameInput(e.target.value)} /></label>
          {dlg === 'secAdd' && <div className="muted">Phần mới bắt đầu từ trang chiếu {cur + 1}.</div>}
        </Dialog>
      )}
      {ctxMenu && <PopupMenu x={ctxMenu.x} y={ctxMenu.y} items={ctxMenu.thumb !== undefined ? thumbMenuItems(ctxMenu.thumb) : ctxMenu.items} onClose={() => setCtxMenu(null)} />}
      {show && <SlideShow slides={slides} deck={deck} start={show.i} presenter={show.presenter} setup={setup} onExit={(i, ink) => {
        if (ink) setSlides((ss) => ss.map((x) => (ink[x.id]?.length ? { ...x, ink: [...(x.ink ?? []), ...ink[x.id]] } : x)));
        setShow(null); setCur(i); if (setup.mode === 'window') setSetup((x) => ({ ...x, mode: 'full' }));
      }} />}
    </>
  );
}

function HFDialog({ hf, onClose, onApply }: { hf: HF; onClose: () => void; onApply: (h: HF) => void }) {
  const [h, setH] = useState(hf);
  const ck = (k: 'date' | 'num' | 'footer' | 'notOnTitle', label: string) => <label className="field inline"><input type="checkbox" checked={h[k]} onChange={(e) => setH({ ...h, [k]: e.target.checked })} />{label}</label>;
  return (
    <Dialog title="Đầu trang và chân trang" width={460} onClose={onClose}
      footer={<><button className="btn primary" onClick={() => onApply(h)}>Áp dụng cho tất cả</button><button className="btn" onClick={onClose}>Hủy</button></>}>
      <b>Bao gồm trên trang chiếu</b>
      {ck('date', 'Ngày và giờ')}
      {h.date && (
        <div className="indent">
          <label className="field inline"><input type="radio" checked={h.dateAuto} onChange={() => setH({ ...h, dateAuto: true })} />Tự cập nhật</label>
          <label className="field inline"><input type="radio" checked={!h.dateAuto} onChange={() => setH({ ...h, dateAuto: false })} />Cố định <input value={h.dateFixed} disabled={h.dateAuto} onChange={(e) => setH({ ...h, dateFixed: e.target.value })} /></label>
        </div>
      )}
      {ck('num', 'Số trang chiếu')}
      {ck('footer', 'Chân trang')}
      {h.footer && <input className="indent" value={h.footerText} onChange={(e) => setH({ ...h, footerText: e.target.value })} />}
      {ck('notOnTitle', 'Không hiện trên trang chiếu tiêu đề')}
      <div className="muted">Vị trí và định dạng chân trang lấy từ Slide Master.</div>
    </Dialog>
  );
}

function SetupDialog({ setup, onClose, onApply }: { setup: ShowSetup; onClose: () => void; onApply: (s: ShowSetup) => void }) {
  const [x, setX] = useState(setup);
  return (
    <Dialog title="Thiết lập trình chiếu" width={440} onClose={onClose}
      footer={<><button className="btn primary" onClick={() => onApply(x)}>OK</button><button className="btn" onClick={onClose}>Hủy</button></>}>
      <b>Kiểu trình chiếu</b>
      <label className="field inline"><input type="radio" checked={x.mode === 'full'} onChange={() => setX({ ...x, mode: 'full' })} />Người thuyết trình trình bày (toàn màn hình)</label>
      <label className="field inline"><input type="radio" checked={x.mode === 'window'} onChange={() => setX({ ...x, mode: 'window' })} />Người xem tự duyệt (trong cửa sổ)</label>
      <b>Tùy chọn</b>
      <label className="field inline"><input type="checkbox" checked={x.loop} onChange={(e) => setX({ ...x, loop: e.target.checked })} />Lặp liên tục cho đến khi nhấn Esc</label>
      <label className="field inline"><input type="checkbox" checked={x.showHidden} onChange={(e) => setX({ ...x, showHidden: e.target.checked })} />Chiếu cả trang chiếu ẩn</label>
      <b>Chuyển trang</b>
      <label className="field inline"><input type="radio" checked={!x.useTimings} onChange={() => setX({ ...x, useTimings: false })} />Thủ công</label>
      <label className="field inline"><input type="radio" checked={x.useTimings} onChange={() => setX({ ...x, useTimings: true })} />Dùng thời gian tự chuyển (nếu có)</label>
      <b>Màn hình</b>
      <label className="field">Trình chiếu trên<select><option>Tự động (màn hình chính)</option><option>Màn hình thứ hai (bản desktop)</option></select></label>
    </Dialog>
  );
}

function NewComment({ onAdd, autoFocus, placeholder }: { onAdd: (t: string) => void; autoFocus?: boolean; placeholder?: string }) {
  const [t, setT] = useState('');
  return (
    <div className="cmt-new">
      <textarea autoFocus={autoFocus} rows={2} placeholder={placeholder ?? 'Viết nhận xét… (Ctrl+Enter để gửi)'} value={t} onChange={(e) => setT(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && t.trim()) { onAdd(t.trim()); setT(''); } }} />
      <button className="btn primary" disabled={!t.trim()} onClick={() => { onAdd(t.trim()); setT(''); }}>Gửi</button>
    </div>
  );
}

type FindItem = { i: number; target: string; label: string; text: string };
function FindDialog(p: { items: () => FindItem[]; onGo: (i: number, target: string) => void; onReplace: (i: number, target: string, fn: (t: string) => string) => void; onClose: () => void }) {
  const [q, setQ] = useState(findShare.open ? findShare.text : '');
  const [rep, setRep] = useState(findShare.open ? findShare.rep : '');
  useEffect(() => { shareFind({ open: true, text: q, rep }); }, [q, rep]);
  const [mc, setMc] = useState(false);
  const [pos, setPos] = useState(-1);
  const [msg, setMsg] = useState('');
  const hits = () => { if (!q) return []; const f = mc ? q : q.toLowerCase(); return p.items().filter((it) => (mc ? it.text : it.text.toLowerCase()).includes(f)); };
  const esc = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const rx = () => new RegExp(esc(q), mc ? 'g' : 'gi');
  const next = () => { const h = hits(); if (!h.length) return setMsg('Không tìm thấy “' + q + '”.'); const n = (pos + 1) % h.length; setPos(n); p.onGo(h[n].i, h[n].target); setMsg(`${n + 1}/${h.length}: trang ${h[n].i + 1} · ${h[n].label}`); };
  const replaceOne = () => { const h = hits(); if (!h.length) return setMsg('Không tìm thấy.'); const n = pos >= 0 && pos < h.length ? pos : 0; const it = h[n]; let done = false; p.onReplace(it.i, it.target, (t) => t.replace(rx(), (m) => { if (done) return m; done = true; return rep; })); setMsg(`Đã thay 1 chỗ ở trang ${it.i + 1} · ${it.label}`); setPos(n - 1); };
  const replaceAll = () => { const h = hits(); let n = 0; h.forEach((it) => p.onReplace(it.i, it.target, (t) => t.replace(rx(), () => { n++; return rep; }))); setMsg(`Đã thay ${n} chỗ trong ${h.length} đối tượng.`); setPos(-1); };
  return (
    <Dialog title="Tìm và thay thế" width={460} onClose={p.onClose} footer={<><button className="btn" onClick={p.onClose}>Đóng</button><button className="btn" onClick={replaceOne} disabled={!q}>Thay thế</button><button className="btn" onClick={replaceAll} disabled={!q}>Thay tất cả</button><button className="btn primary" onClick={next} disabled={!q}>Tìm tiếp</button></>}>
      <label className="field">Tìm gì<input autoFocus value={q} onChange={(e) => { setQ(e.target.value); setPos(-1); }} onKeyDown={(e) => e.key === 'Enter' && next()} /></label>
      <label className="field">Thay bằng<input value={rep} onChange={(e) => setRep(e.target.value)} /></label>
      <label className="field inline"><input type="checkbox" checked={mc} onChange={(e) => setMc(e.target.checked)} />Phân biệt chữ hoa/thường</label>
      <div className="muted">{msg || 'Tìm trong tiêu đề, nội dung, hộp văn bản, ô bảng và ghi chú của mọi trang chiếu.'}</div>
    </Dialog>
  );
}

function SizeDialog({ size, onClose, onApply }: { size: SlideSize; onClose: () => void; onApply: (s: SlideSize, fit: boolean) => void }) {
  const preset = SIZE_PRESETS.find((p) => p.w === size.w && p.h === size.h);
  const [sel, setSel] = useState(preset ? preset.name : 'custom');
  const [wcm, setWcm] = useState('33,867'); const [hcm, setHcm] = useState((33.867 * size.h / size.w).toFixed(3).replace('.', ','));
  const [fit, setFit] = useState(true);
  const custom = sel === 'custom';
  const parseCm = (v: string) => parseFloat(v.replace(',', '.')) || 0;
  const target = (): SlideSize => { if (!custom) { const p = SIZE_PRESETS.find((x) => x.name === sel)!; return { w: p.w, h: p.h }; } const w = parseCm(wcm), h = parseCm(hcm); return { w: 960, h: w > 0 && h > 0 ? Math.round((960 * h) / w) : 540 }; };
  return (
    <Dialog title="Kích thước trang chiếu" width={440} onClose={onClose} footer={<><button className="btn" onClick={onClose}>Hủy</button><button className="btn primary" onClick={() => onApply(target(), fit)}>OK</button></>}>
      <label className="field">Trang chiếu định cỡ cho<select value={sel} onChange={(e) => setSel(e.target.value)}>{SIZE_PRESETS.map((p) => <option key={p.name} value={p.name}>{p.name}</option>)}<option value="custom">Tùy chỉnh</option></select></label>
      {custom && <div className="row" style={{ gap: 10 }}><label className="field">Rộng (cm)<input value={wcm} onChange={(e) => setWcm(e.target.value)} /></label><label className="field">Cao (cm)<input value={hcm} onChange={(e) => setHcm(e.target.value)} /></label></div>}
      <b>Khi đổi kích thước, nội dung hiện có</b>
      <label className="field inline"><input type="radio" checked={fit} onChange={() => setFit(true)} />Co giãn cho vừa trang mới</label>
      <label className="field inline"><input type="radio" checked={!fit} onChange={() => setFit(false)} />Giữ nguyên kích thước (có thể tràn ra ngoài)</label>
      <div className="muted">Tỷ lệ mới: {target().w} × {target().h} (16:9 = 960 × 540; 4:3 = 960 × 720). Tệp PPTX được ghi lại với khổ trang tương ứng.</div>
    </Dialog>
  );
}

function TableDialog({ onClose, onInsert }: { onClose: () => void; onInsert: (r: number, c: number) => void }) {
  const [r, setR] = useState(3); const [c, setC] = useState(4);
  return (
    <Dialog title="Chèn bảng" width={340} onClose={onClose} footer={<><button className="btn" onClick={onClose}>Hủy</button><button className="btn primary" onClick={() => onInsert(Math.max(1, Math.min(30, r)), Math.max(1, Math.min(12, c)))}>OK</button></>}>
      <label className="field">Số cột<input type="number" min={1} max={12} value={c} onChange={(e) => setC(+e.target.value)} autoFocus /></label>
      <label className="field">Số hàng<input type="number" min={1} max={30} value={r} onChange={(e) => setR(+e.target.value)} /></label>
      <div className="muted">Hàng đầu là hàng tiêu đề (tắt ở tab Thiết kế bảng). Bấm vào ô để gõ; kéo thanh trên để di chuyển bảng.</div>
    </Dialog>
  );
}

function LinkDialog({ href, count, onClose, onApply }: { href: string; count: number; onClose: () => void; onApply: (h: string) => void }) {
  const isUrl = /^https?:/i.test(href) || (!href.startsWith('slide:') && !['next', 'prev', 'first', 'last'].includes(href));
  const [kind, setKind] = useState<'url' | 'slide' | 'act'>(href.startsWith('slide:') ? 'slide' : ['next', 'prev', 'first', 'last'].includes(href) ? 'act' : 'url');
  const [url, setUrl] = useState(isUrl ? href : 'https://');
  const [n, setN] = useState(href.startsWith('slide:') ? +href.slice(6) : 1);
  const [act, setAct] = useState(['next', 'prev', 'first', 'last'].includes(href) ? href : 'next');
  const value = () => (kind === 'url' ? (url.trim() === 'https://' ? '' : url.trim()) : kind === 'slide' ? `slide:${n}` : act);
  return (
    <Dialog title="Liên kết và hành động" width={440} onClose={onClose} footer={<><button className="btn" onClick={onClose}>Hủy</button>{href && <button className="btn" onClick={() => onApply('')}>Gỡ liên kết</button>}<button className="btn primary" onClick={() => onApply(value())}>OK</button></>}>
      <label className="field inline"><input type="radio" checked={kind === 'url'} onChange={() => setKind('url')} />Trang web hoặc tệp (URL)</label>
      {kind === 'url' && <input className="indent" autoFocus value={url} onChange={(e) => setUrl(e.target.value)} />}
      <label className="field inline"><input type="radio" checked={kind === 'slide'} onChange={() => setKind('slide')} />Trang chiếu trong bài</label>
      {kind === 'slide' && <select className="indent" value={n} onChange={(e) => setN(+e.target.value)}>{Array.from({ length: count }, (_, i) => <option key={i} value={i + 1}>Trang chiếu {i + 1}</option>)}</select>}
      <label className="field inline"><input type="radio" checked={kind === 'act'} onChange={() => setKind('act')} />Hành động khi bấm</label>
      {kind === 'act' && <select className="indent" value={act} onChange={(e) => setAct(e.target.value)}><option value="next">Trang kế tiếp</option><option value="prev">Trang trước</option><option value="first">Trang đầu</option><option value="last">Trang cuối</option></select>}
      <div className="muted">Khi trình chiếu, bấm vào đối tượng để đi theo liên kết. Liên kết được lưu cùng tệp PPTX.</div>
    </Dialog>
  );
}
