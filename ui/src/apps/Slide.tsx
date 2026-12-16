import { useFontList } from '../shell/fonts';
import { fxStar, slideLayoutIcon, tableIcon } from '../shell/menu-icons';
import { useDocProps } from '../shell/docprops';
import { useEffect, useMemo, useRef, useState } from 'react';
import {
  ClipboardPaste, Scissors, Copy, Paintbrush, Plus, LayoutTemplate, Bold, Italic, Underline, AlignLeft, AlignCenter,
  AlignRight, List, ListOrdered, RectangleHorizontal, Circle, ArrowRight, Star, Triangle, Table, Image, ChartColumn,
  Type, Omega, Monitor, Play, Presentation, Timer, Sparkles, Trash2, CopyPlus, Layers, PaintBucket, Frame,
  Grid2x2, StickyNote, BookOpen, Search, Replace, MousePointer2, Film, Music, MessageSquarePlus, SpellCheck, Eye,
  FolderPlus, ChevronDown, ChevronRight, ChevronUp, RotateCcw, Settings2, X, Calendar, Hash,
  PanelRight, Wand2, Pencil, LayoutPanelTop, Heading, SquareDashed, Palette, Clock, MousePointerClick, Repeat, Brush, Info,
  Link2, EyeOff, Grid3x3, Crosshair, BringToFront, SendToBack, ArrowUp, ArrowDown, Rows3, Columns3, MessageSquare, Reply,
} from 'lucide-react';
import { CHART_TYPES, ChartDialog, type ChartSpec } from './writer/chart';
import { Shell } from '../shell/Shell';
import { APPS, big, ic, sel, sm, stack, type Tab } from '../shell/types';
import { PopupMenu, type MenuItem } from '../shell/Menu';
import { colorItems } from '../shell/colors';
import { useActiveRef } from '../shell/docs';
import { Dialog, SymbolDialog, notify, soon } from '../shell/ui';
import { SpellDialog } from '../shell/SpellDialog';
import type { AppProps } from './Writer';
import {
  CLS_COLOR, CLS_LABEL, DIRS, EFFECTS, FONTS, LAYOUT_PRESETS, START_LABEL, THEMES, TRANSITIONS, animStyle, defaultMaster, expand,
  makeLayouts, newAnim, newTransition, timeline, uid, type Anim, type AnimClass, type HF, type Layout, type Master, type Ph,
  type Shape, type ShowSetup, type SlideT, type SlideSize, type Comment, DEFAULT_SIZE, SIZE_PRESETS,
} from './slide/model';
import { SlideView, chartTheme, phRichOf, type Deck } from './slide/SlideView';
import { plainOf, restyleRich, paraText } from './slide/rich';
import { slidePrintPages, SLIDE_PRINT_LAYOUTS, type SlidePrintLayout } from './slide/print';
import { runPrint } from '../shell/print';
import type { PrintOpts } from '../shell/print-opts';
import { PrintPreview } from '../shell/PrintPreview';
import { useRecovery } from '../shell/recovery';
import { MasterCanvas } from './slide/MasterView';
import { SlideShow } from './slide/SlideShow';
import { readPptx, type PptxFile } from './slide/pptx-read';
import { writePptx } from './slide/pptx-write';
import { openFile, saveFile, FT, withExt, type FileRef, type OpenedFile } from '../shell/files';
import { addRecent } from '../shell/recent';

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
  const [zoom, setZoom] = useState(72);
  const [view, setView] = useState<'normal' | 'sorter' | 'notes' | 'master'>('normal');
  const [masterSel, setMasterSel] = useState<string>('master');
  const [phSel, setPhSel] = useState<number | null>(null);
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set());
  const [show, setShow] = useState<null | { i: number; presenter: boolean }>(null);
  const [setup, setSetup] = useState<ShowSetup>({ loop: false, useTimings: true, showHidden: false, mode: 'full' });
  const [dlg, setDlg] = useState<null | 'spell' | 'hf' | 'setup' | 'secAdd' | 'secRename' | 'layoutRename' | 'find' | 'size' | 'link' | 'table'>(null);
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
  const [animPane, setAnimPane] = useState(true);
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
  const dirty = forceDirty || (savedSnap !== null && snapshot !== savedSnap);
  useEffect(() => { onDirty?.(dirty); }, [dirty]); // eslint-disable-line react-hooks/exhaustive-deps
  const displayName = fileRef?.name ?? fileName ?? 'Bao_cao_tong_ket.pptx';
  const picInput = useRef<HTMLInputElement>(null);
  const dprops = useDocProps();
  const loadFile = async (f: OpenedFile) => {
    try {
      void dprops.load(f.data);
      const x = await readPptx(f.data);
      setSlides(x.slides); setMaster(x.master); setLayouts(x.layouts); setHf(x.hf); setSlideSize(x.canvas);
      hist.current = { past: [], future: [], last: null, lastCur: 0, skip: true, gesture: 0 };
      setCur(0); setMulti(new Set()); setObjSel(null); setAnimSel(null); setView('normal');
      setDocKeep({ keep: x.keep, objs: x.objs, layoutParts: x.layoutParts, masterPart: x.masterPart, size: x.size, scale: x.scale, offX: x.offX, offY: x.offY });
      setUnsupported(x.unsupported); setDocTitle(x.title);
      setSavedSnap(JSON.stringify({ slides: x.slides, master: x.master, layouts: x.layouts, hf: x.hf, slideSize: x.canvas }));
      const ref = { name: f.name, path: f.path, handle: f.handle }; setFileRef(ref); onFileName?.(f.name); addRecent(f.name, 'slide', f.path);
      if (x.unsupported.length) notify(`Đã mở ${f.name}. Có ${x.unsupported.length} loại thành phần P.Office chưa chỉnh sửa được, sẽ giữ nguyên khi lưu.`); else notify(`Đã mở ${f.name}`);
    } catch (e) { notify(`Không đọc được tệp ${f.name}: ${(e as Error).message}`); }
  };
  useEffect(() => { if (initialFile) void loadFile(initialFile); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const doSave = async (forceDialog = false) => {
    try {
      const bytes = await dprops.apply(await writePptx({ slides, master, layouts, hf, title: docTitle ?? displayName.replace(/\.[^.]+$/, ''), ...(docKeep ?? {}), canvas: slideSize }));
      const ref = await saveFile(bytes, withExt(displayName, 'pptx'), [FT.pptx], fileRef ?? undefined, forceDialog);
      if (!ref) return;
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

  useRecovery({ docId, app: 'slide', name: displayName, dirty, tick: snapshot, getBytes: () => writePptx({ slides, master, layouts, hf, title: docTitle ?? displayName.replace(/\.[^.]+$/, ''), ...(docKeep ?? {}), canvas: slideSize }) , path: fileRef?.path });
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
  const bulletsRef = useRef<((kind: 'ul' | 'ol') => void) | null>(null);
  const undoRedo = (redo: boolean) => {
    // đang gõ trong khung chữ: hoàn tác thao tác gõ của chính khung đó
    const ae = document.activeElement as HTMLElement | null;
    if (ae?.isContentEditable) { document.execCommand(redo ? 'redo' : 'undo'); return; }
    const h = hist.current;
    const from = redo ? h.future : h.past, to = redo ? h.past : h.future;
    const st = from.pop();
    if (!st) { notify(redo ? 'Không còn thao tác để làm lại.' : 'Không còn thao tác để hoàn tác.'); return; }
    to.push({ slides, cur });
    h.skip = true;
    setSlides(st.slides); setCur(Math.min(st.cur, st.slides.length - 1)); setObjSel(null);
  };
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
  const BUL = /^(\s*)(?:[•–\-▪]\s|\d+[.)]\s)?(.*)$/;
  const bullets = (kind: 'ul' | 'ol') => {
    const key = objSel === 'body2' ? 'body2' : objSel === 'title' ? 'title' : 'body';
    // đang gõ trong khung chữ: ghi phần vừa gõ trước rồi mới đổi dấu đầu dòng
    const ae = document.activeElement as HTMLElement | null;
    if (ae?.classList.contains('rt') && ae.isContentEditable) { ae.blur(); setTimeout(() => bulletsRef.current?.(kind), 0); return; }
    // tệp PowerPoint: bật/tắt dấu đầu dòng của đoạn (giữ định dạng), như PowerPoint
    const lay = layouts.find((l) => l.id === s.layout);
    const r = phRichOf(s, key, lay);
    if (r) {
      const want = (bu: (typeof r.paras)[number]['bu']) => (kind === 'ul' ? !!bu && !bu.auto : !!bu?.auto);
      const all = r.paras.every((p) => !paraText(p).trim() || want(p.bu));
      const ind = 27 * r.ptPx; // 342900 EMU như PowerPoint
      const paras = r.paras.map((p) => {
        if (all) return { ...p, bu: null };
        const bu = kind === 'ul' ? { ch: '•', font: 'Arial' } : { auto: 'arabicPeriod', start: 1 };
        return p.indent < 0 ? { ...p, bu } : { ...p, bu, marL: p.marL + ind, indent: -ind };
      });
      const nr = { ...r, paras };
      patch({ [key]: plainOf(nr), phRich: { ...s.phRich, [key]: nr } } as Partial<SlideT>);
      return;
    }
    const lines = (s[key] || '').split('\n');
    const has = (l: string) => (kind === 'ul' ? /^\s*[•▪]\s/.test(l) : /^\s*\d+[.)]\s/.test(l));
    const all = lines.every((l) => !l.trim() || has(l));
    let n = 0;
    const out = lines.map((l) => { const m = BUL.exec(l)!; const ind = m[1], t = m[2]; if (!t.trim()) return l; if (all) return ind + t; n++; return ind + (kind === 'ul' ? '• ' : `${n}. `) + t; });
    patch({ [key]: out.join('\n') } as Partial<SlideT>);
  };
  bulletsRef.current = bullets;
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
    const h = op.startsWith('row') ? sh.h + Math.round(sh.h / sh.rows.length) : op === 'delRow' ? Math.max(30, sh.h - Math.round(sh.h / sh.rows.length)) : sh.h;
    patchShape(sh.id, { rows, colW, h });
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

  /* ---------- phím tắt ---------- */
  useEffect(() => {
    const k = (e: KeyboardEvent) => {
      if (!activeRef.current || show || dlg) return;
      const inText = (e.target as HTMLElement).isContentEditable || ['INPUT', 'TEXTAREA', 'SELECT'].includes((e.target as HTMLElement).tagName);
      if (e.key === 'F5') { e.preventDefault(); setShow({ i: e.shiftKey ? cur : 0, presenter: false }); }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'm') { e.preventDefault(); newSlide(); }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'd' && !inText) { e.preventDefault(); dup(); }
      if (!inText && (e.key === 'Delete' || e.key === 'Backspace') && objSel && s.shapes.some((x) => x.id === objSel)) { e.preventDefault(); patch({ shapes: s.shapes.filter((x) => x.id !== objSel), anims: s.anims.filter((a) => a.target !== objSel) }); setObjSel(null); }
      if (e.key === 'Escape' && painter) setPainter(null);
      if (fmtPainter && !['Shift', 'Control', 'Alt', 'Meta', 'CapsLock', 'Fn', 'AltGraph'].includes(e.key)) setFmtPainter(null);
      if ((e.ctrlKey || e.metaKey) && !inText && e.key.toLowerCase() === 'c') { e.preventDefault(); copy(); }
      if ((e.ctrlKey || e.metaKey) && !inText && e.key.toLowerCase() === 'x') { e.preventDefault(); cut(); }
      if ((e.ctrlKey || e.metaKey) && !inText && e.key.toLowerCase() === 'v') { e.preventDefault(); paste(); }
      if ((e.ctrlKey || e.metaKey) && !inText && !e.altKey && (e.key.toLowerCase() === 'z' || e.key.toLowerCase() === 'y')) { e.preventDefault(); undoRedo(e.key.toLowerCase() === 'y' || (e.key.toLowerCase() === 'z' && e.shiftKey)); }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'h' && !e.shiftKey) { e.preventDefault(); setDlg('find'); }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f' && !e.shiftKey) { e.preventDefault(); setDlg('find'); }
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
  const thumbMenuItems = (i: number): MenuItem[] => {
    const sl = slides[i]; if (!sl) return [];
    return [
      { label: 'Cắt', shortcut: 'Ctrl+X', onClick: cut }, { label: 'Sao chép', shortcut: 'Ctrl+C', onClick: copy }, { label: 'Dán', shortcut: 'Ctrl+V', disabled: !clip, onClick: paste },
      { sep: true },
      { label: 'Trang mới', shortcut: 'Ctrl+M', onClick: () => newSlide() }, { label: 'Nhân bản trang chiếu', shortcut: 'Ctrl+D', onClick: dup }, { label: 'Xóa trang chiếu', onClick: del },
      { sep: true },
      { label: 'Thêm phần', onClick: () => { setNameInput('Phần không tên'); setDlg('secAdd'); } },
      { label: sl.hidden ? 'Hiện trang chiếu' : 'Ẩn trang chiếu', onClick: () => patch({ hidden: !sl.hidden }, i) },
    ];
  };
  const stageMenu = (e: React.MouseEvent) => {
    const t = e.target as HTMLElement;
    if (t.closest('textarea, input, [contenteditable="true"]') && window.getSelection()?.toString()) return; // giữ menu sửa chữ của hệ thống khi đang chọn chữ
    e.preventDefault();
    const sh = s.shapes.find((x) => x.id === objSel);
    const items: MenuItem[] = [
      { label: 'Cắt', shortcut: 'Ctrl+X', onClick: cut }, { label: 'Sao chép', shortcut: 'Ctrl+C', onClick: copy }, { label: 'Dán', shortcut: 'Ctrl+V', disabled: !clip, onClick: paste },
      { sep: true },
    ];
    if (sh) items.push(
      { label: 'Đưa lên trước', onClick: () => patch({ shapes: [...s.shapes.filter((x) => x.id !== sh.id), sh] }) },
      { label: 'Đưa ra sau', onClick: () => patch({ shapes: [sh, ...s.shapes.filter((x) => x.id !== sh.id)] }) },
      { label: sh.hidden ? 'Hiện hình' : 'Ẩn hình', onClick: () => patchShape(sh.id, { hidden: !sh.hidden }) },
      { label: 'Xóa hình', shortcut: 'Delete', onClick: () => { patch({ shapes: s.shapes.filter((x) => x.id !== sh.id) }); setObjSel(null); } },
    );
    else items.push(
      { label: 'Trang mới', shortcut: 'Ctrl+M', onClick: () => newSlide() }, { label: 'Nhân bản trang chiếu', shortcut: 'Ctrl+D', onClick: dup }, { label: 'Xóa trang chiếu', onClick: del },
      { sep: true },
      { label: 'Lưới', checked: grid, onClick: () => setGrid((v) => !v) }, { label: 'Đường căn', checked: guides, onClick: () => setGuides((v) => !v) },
    );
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
        [sm({ id: 'reset', label: 'Đặt lại', icon: RotateCcw, onClick: () => notify('Đã đặt lại chỗ giữ chỗ theo bố cục “' + layoutOf(s).name + '”') })],
        [sm({ id: 'section', label: 'Phần', icon: FolderPlus, menu: sectionMenu })],
      ), stack([sm({ id: 'dup', label: 'Nhân bản', icon: CopyPlus, shortcut: 'Ctrl+D', onClick: dup })], [sm({ id: 'del', label: 'Xóa trang', icon: Trash2, onClick: del })])] },
      { id: 'font', label: 'Phông chữ', items: [stack([sel({ id: 'fn', label: 'Phông', options: fontList.includes(master.bodyFont) ? fontList : [master.bodyFont, ...fontList], value: master.bodyFont, width: 110 }), sel({ id: 'fs', label: 'Cỡ', options: ['18', '24', '28', '32', '40'], value: '28', width: 52 })], [ic({ id: 'b', label: 'Đậm', icon: Bold, onClick: () => document.execCommand('bold') }), ic({ id: 'i', label: 'Nghiêng', icon: Italic, onClick: () => document.execCommand('italic') }), ic({ id: 'u', label: 'Gạch chân', icon: Underline, onClick: () => document.execCommand('underline') })])] },
      { id: 'para', label: 'Đoạn văn', items: [stack([ic({ id: 'ul', label: 'Dấu đầu dòng', icon: List, onClick: () => bullets('ul') }), ic({ id: 'ol', label: 'Đánh số', icon: ListOrdered, onClick: () => bullets('ol') })], [ic({ id: 'al', label: 'Căn trái', icon: AlignLeft, onClick: () => document.execCommand('justifyLeft') }), ic({ id: 'ac', label: 'Căn giữa', icon: AlignCenter, onClick: () => document.execCommand('justifyCenter') }), ic({ id: 'ar', label: 'Căn phải', icon: AlignRight, onClick: () => document.execCommand('justifyRight') })])] },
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
      { id: 'media', label: 'Phương tiện (P2)', items: [stack([sm({ id: 'video', label: 'Video', icon: Film, onClick: soon('Video (P2)') })], [sm({ id: 'audio', label: 'Âm thanh', icon: Music, onClick: soon('Âm thanh (P2)') })])] },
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
      { id: 'mon', label: 'Màn hình', items: [big({ id: 'presenter', label: 'Chế độ người thuyết trình', icon: Monitor, onClick: () => setShow({ i: cur, presenter: true }) })] },
    ] },
    { id: 'review', label: 'Xem lại', keytip: 'R', groups: [
      { id: 'p', label: 'Soát lỗi', items: [big({ id: 'spell', label: 'Chính tả', icon: SpellCheck, shortcut: 'F7', onClick: () => setDlg('spell') })] },
      { id: 'c', label: 'Nhận xét', items: [big({ id: 'nc', label: 'Nhận xét mới', icon: MessageSquarePlus, onClick: () => { setSelPane(false); setCmtPane(true); setCmtFocus('new'); } }), stack([sm({ id: 'cpane', label: 'Hiện nhận xét', icon: MessageSquare, active: cmtPane, onClick: () => { setSelPane(false); setCmtPane((v) => !v); } })], [sm({ id: 'cdel', label: 'Xóa nhận xét của trang', icon: Trash2, disabled: !s.comments?.length, onClick: () => patch({ comments: [] }) })])] },
    ] },
    { id: 'view', label: 'Xem', keytip: 'W', groups: [
      { id: 'pv', label: 'Chế độ xem bản trình bày', items: [
        big({ id: 'normal', label: 'Thường', icon: Presentation, active: view === 'normal', onClick: () => setView('normal') }),
        big({ id: 'sorter', label: 'Sắp xếp trang', icon: Grid2x2, active: view === 'sorter', onClick: () => setView('sorter') }),
        big({ id: 'notesv', label: 'Trang ghi chú', icon: StickyNote, active: view === 'notes', onClick: () => setView('notes') }),
        big({ id: 'reading', label: 'Chế độ đọc', icon: BookOpen, onClick: () => { setSetup({ ...setup, mode: 'window' }); setShow({ i: cur, presenter: false }); } }),
      ] },
      { id: 'master', label: 'Chế độ xem mẫu', items: [big({ id: 'sm', label: 'Slide Master', icon: LayoutTemplate, active: view === 'master', onClick: () => (view === 'master' ? closeMaster() : enterMaster()) })] },
      { id: 'showg', label: 'Hiển thị', items: [stack([sm({ id: 'grid', label: 'Đường lưới', icon: Grid3x3, active: grid, onClick: () => setGrid((v) => !v) })], [sm({ id: 'guides', label: 'Đường căn', icon: Crosshair, active: guides, onClick: () => setGuides((v) => !v) })], [sm({ id: 'selp', label: 'Ngăn Chọn', icon: Layers, active: selPane, onClick: () => { setCmtPane(false); setSelPane((v) => !v); } })])] },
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
    <aside className="pane left thumbs">
      {slides.map((x, i) => (
        <div key={x.id}>
          {sectionHeader(i)}
          {!isHiddenBySection(i) && (
            <div className={'thumb' + (i === cur ? ' on' : '') + (multi.has(i) ? ' multi' : '') + (x.hidden ? ' hidden' : '')} onClick={(e) => select(i, e)} onContextMenu={(e) => thumbMenu(e, i)} {...dnd(i)}>
              <span className="num">{x.hidden ? <s>{i + 1}</s> : i + 1}</span>
              <SlideView s={x} deck={deck} scale={0.17} num={i + 1} />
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
      {!s.comments?.length && <div className="muted">Chưa có nhận xét trên trang này. Nhận xét được ghi vào PPTX và hiện trong PowerPoint/LibreOffice.</div>}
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
      <div className="sorter">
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
      <div className={'slide-stage' + (painter ? ' painter' : '')} onContextMenu={stageMenu}>
        {painter && <div className="master-note">Chép hiệu ứng: bấm vào đối tượng đích (Esc để hủy)</div>}
        <div key={trKey} style={trStyle}>
          {preview && previewTl ? (
            <SlideView key={preview.key} s={s} deck={deck} scale={scale} num={cur + 1} animOf={(t) => animStyle(previewTl.items, t, previewTl.groups, previewTl.groupLen, true)} />
          ) : (
            <SlideView s={s} deck={deck} scale={scale} num={cur + 1} editable onEdit={(p) => patch(p)} selected={objSel} onSelect={pickTarget} onShapeDrag={patchShape} onGesture={(on) => { hist.current.gesture = on ? 1 : 0; }} badges={animPane && !selPane && !cmtPane ? badges : undefined}
              onCell={setCell} onCellFocus={(id, r, c) => setCellSel({ id, r, c })} onShapeDblClick={(id) => { const sh = s.shapes.find((x) => x.id === id); if (sh?.kind === 'chart') setChartEdit({ id, spec: sh.chart }); }}
              showHidden={false} grid={grid} guides={guides} showComments={cmtPane} onCommentClick={(id) => { setCmtPane(true); setCmtFocus(id); }} />
          )}
        </div>
        <textarea className="notes" style={{ width: slideSize.w * scale, height: view === 'notes' ? 220 : 70 }} placeholder="Bấm để thêm ghi chú của người thuyết trình" value={s.notes} onChange={(e) => patch({ notes: e.target.value })} />
      </div>
    );
  }

  const secLabel = secStart >= 0 ? ` · Phần: ${slides[secStart].section}` : '';
  return (
    <>
      <Shell
        meta={APPS.slide}
        fileName={displayName}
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
        leftPane={view === 'master' ? masterPane : view !== 'sorter' && thumbs}
        rightPane={view === 'normal' && (selPane ? selectionPane : cmtPane ? commentPane : animPane && animList)}
        statusLeft={<><span>{view === 'master' ? 'Slide Master' : `Trang chiếu ${cur + 1}/${slides.length}${secLabel}`}</span>{multi.size > 1 && <span>Đã chọn {multi.size} trang</span>}<span>Tiếng Việt</span></>}
        statusRight={<>
          <button className={'st-view' + (view === 'normal' ? ' on' : '')} title="Thường" onClick={() => setView('normal')}><Presentation size={14} /></button>
          <button className={'st-view' + (view === 'sorter' ? ' on' : '')} title="Sắp xếp trang" onClick={() => setView('sorter')}><Grid2x2 size={14} /></button>
          <button className="st-view" title="Chế độ đọc" onClick={() => { setSetup({ ...setup, mode: 'window' }); setShow({ i: cur, presenter: false }); }}><BookOpen size={14} /></button>
          <button className="st-view" title="Trình chiếu (F5)" onClick={() => setShow({ i: cur, presenter: false })}><Play size={14} /></button>
        </>}
        zoom={zoom}
        setZoom={setZoom}
        printPreview={printPreview}
        printSettings={printSettings}
        onPrint={doPrint}
        theme={uiTheme}
        setTheme={setTheme}
        onHome={onHome}
        onUndo={() => undoRedo(false)}
        onRedo={() => undoRedo(true)}
      >
        {center}
      </Shell>
      <input ref={picInput} type="file" accept="image/*" hidden onChange={(e) => { const f = e.target.files?.[0]; if (f) insertPicture(f); e.target.value = ''; }} />
      {symbol && <SymbolDialog onClose={() => setSymbol(false)} onInsert={(c) => { document.execCommand('insertText', false, c); setSymbol(false); }} />}
      {dlg === 'spell' && <SpellDialog title="Chính tả – toàn bộ bài trình chiếu" onClose={() => setDlg(null)}
        segments={slides.flatMap((x, i) => [
          { id: `${i}:title`, text: x.title, label: `Trang ${i + 1} · tiêu đề` }, { id: `${i}:body`, text: x.body, label: `Trang ${i + 1} · nội dung` }, { id: `${i}:body2`, text: x.body2, label: `Trang ${i + 1} · nội dung 2` },
          ...x.shapes.filter((sh) => sh.text).map((sh) => ({ id: `${i}:shape:${sh.id}`, text: sh.text!, label: `Trang ${i + 1} · ${sh.name ?? 'hình'}` })),
          { id: `${i}:notes`, text: x.notes, label: `Trang ${i + 1} · ghi chú` },
        ]).filter((sg) => sg.text)}
        onReplace={(id, m, to) => { const [si, kind, shId] = id.split(':'); const i = +si; const fix = (t: string) => t.slice(0, m.start) + to + t.slice(m.end);
          setSlides((ss) => ss.map((x, k) => k !== i ? x : kind === 'shape' ? { ...x, shapes: x.shapes.map((sh) => (sh.id === shId ? { ...sh, text: fix(sh.text ?? '') } : sh)) } : { ...x, [kind]: fix(x[kind as 'title' | 'body' | 'body2' | 'notes']) })); }} />}
      {dlg === 'find' && <FindDialog items={findAll} onGo={(i, target) => { setCur(i); setMulti(new Set()); setObjSel(target.split('@')[0] === 'notes' ? null : target.split('@')[0]); }} onReplace={replaceIn} onClose={() => setDlg(null)} />}
      {dlg === 'size' && <SizeDialog size={slideSize} onClose={() => setDlg(null)} onApply={applySize} />}
      {dlg === 'table' && <TableDialog onClose={() => setDlg(null)} onInsert={insertTable} />}
      {dlg === 'link' && curShape() && <LinkDialog href={curShape()!.href ?? ''} count={slides.length} onClose={() => setDlg(null)} onApply={(h) => { patchShape(objSel!, { href: h || undefined }); setDlg(null); }} />}
      {chartEdit && <ChartDialog init={chartEdit.spec} edit={!!chartEdit.id} theme={chartTheme(master)} onClose={() => setChartEdit(null)} onDone={(spec) => { if (chartEdit.id) patchShape(chartEdit.id, { chart: spec }); else insertChart(spec); setChartEdit(null); }} />}
      {dlg === 'hf' && <HFDialog hf={hf} onClose={() => setDlg(null)} onApply={(h) => { setHf(h); setDlg(null); }} />}
      {dlg === 'setup' && <SetupDialog setup={setup} onClose={() => setDlg(null)} onApply={(x) => { setSetup(x); setDlg(null); }} />}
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
  const [q, setQ] = useState('');
  const [rep, setRep] = useState('');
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
      <div className="muted">Khi trình chiếu, bấm vào đối tượng để đi theo liên kết. Ghi vào PPTX dạng hyperlink / hành động PowerPoint.</div>
    </Dialog>
  );
}
