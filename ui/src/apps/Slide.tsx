import { pick, t as t18 } from '../i18n/core';
import { progPart, withProgress } from '../shell/save-progress';
import { raw, rawA } from '../i18n/raw';
import { useFontList } from '../shell/fonts';
import { currentFormFactor, fitZoom, fromPad, useFormFactor } from '../shell/formfactor';
import { fieldClip, fieldPaste } from '../shell/field-clip';
import { readClipboard } from '../shell/clipboard';
import { lastShared, newClipId, onShared, putShared } from '../shell/clip-share';
import { fxStar, slideLayoutIcon, tableIcon } from '../shell/menu-icons';
import { useDocProps } from '../shell/docprops';
import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { flushSync } from 'react-dom';
import {
  ClipboardPaste, Focus, Scissors, Copy, Paintbrush, Plus, LayoutTemplate, Bold, Italic, Underline, AlignLeft, AlignCenter,
  AlignRight, List, ListOrdered, RectangleHorizontal, Circle, ArrowRight, Star, Triangle, Table, Image, ChartColumn,
  Droplet,
  Type, Omega, Monitor, MonitorSpeaker, Play, Presentation, PanelLeft, Timer, Sparkles, Trash2, CopyPlus, Layers, PaintBucket, Frame,
  Grid2x2, StickyNote, BookOpen, Search, Replace, MousePointer2, Film, Music, MessageSquarePlus, SpellCheck, Eye,
  FolderPlus, ChevronDown, ChevronRight, ChevronUp, RotateCcw, Settings2, X, Calendar, Hash,
  PanelRight, Wand2, Pencil, LayoutPanelTop, Heading, SquareDashed, Palette, Clock, MousePointerClick, Repeat, Brush, Info,
  Link2, EyeOff, Grid3x3, Crosshair, BringToFront, SendToBack, ArrowUp, ArrowDown, Rows3, Columns3, MessageSquare, Reply,
  AArrowUp, AArrowDown, Strikethrough, RemoveFormatting, Baseline, AlignJustify, ListIndentIncrease, ListIndentDecrease, ArrowUpDown,
  AlignVerticalJustifyCenter, AlignVerticalJustifyStart, AlignVerticalJustifyEnd, TextCursor, RotateCw, RotateCcwSquare, ClipboardCopy, Group, Ungroup, FlipHorizontal2, FlipVertical2,
  AlignHorizontalJustifyStart, AlignHorizontalJustifyCenter, AlignHorizontalJustifyEnd, AlignHorizontalSpaceAround, AlignVerticalSpaceAround, Workflow, Camera, WandSparkles, Eraser } from 'lucide-react';
import { CHART_TYPES, ChartDialog, type ChartSpec } from './writer/chart';
import { Shell, type ShellProps } from '../shell/Shell';
import { SlideFocus } from './slide/SlideFocus';
import { APPS, big, ic, sel, sm, stack, type Tab } from '../shell/types';
import { PopupMenu, type MenuItem } from '../shell/Menu';
import { parseColor, withAlpha } from '../shell/color-alpha';
import { colorItems, FontColorIcon } from '../shell/colors';
import { useActiveRef } from '../shell/docs';
import { sbsRibbon, splitCmd, useSbs, useSelfSplit } from '../shell/side-by-side';
import { lockedNow, useViewOnly, viewItems } from '../shell/license';
import { findShare, rememberFind, shareFind, useDocActivation } from '../shell/find-share';
import { FindField } from '../shell/find-history';
import { Dialog, SymbolDialog, notify, soon } from '../shell/ui';
import { SpellDialog } from '../shell/SpellDialog';
import type { AppProps } from './Writer';
import { PaneShell, SplitHost, SplitShell, SplitView, keepSplitDir, savedSplitDir, type SplitActs, type SplitDir } from './writer/split-pane';
import {
  CLS_COLOR, CLS_LABEL, DIRS, EFFECTS, FONTS, LAYOUT_PRESETS, START_LABEL, THEMES, TRANSITIONS, animStyle, defaultMaster, expand,
  makeLayouts, newAnim, newTransition, timeline, uid, type Anim, type AnimClass, type HF, type Layout, type Master, type Ph,
  type Shape, type ShowSetup, type SlideT, type SlideSize, type Comment, type Para, type Rich, type Run, DEFAULT_CX, DEFAULT_SIZE, SIZE_PRESETS, ptPxOf, sameSize,
} from './slide/model';
import { SlideView, chartTheme, hrefLabel, inkShape, phRichOf, shapeRichOf, type Deck, type PhKey } from './slide/SlideView';
import { alignBoxes, canGroup, changeLayout, groupShapes, levelOf, mapShapes, moveSlides, outerBox, refollow, relink, removeSlides, repoint, resizeDeck, scaleKids, themeSwap, ungroupShape, type AlignHow } from './slide/ops';
import { restyleTable } from './slide/table-xml';
import { cellRich, cellsOf, clearCells, emptyToo, growRng, lineCells, pasteCells, putCells, subTable, tableStep, type CellRng, type TblOp } from './slide/cell-ops';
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
import { cloneShapes, followAll, isConn, lineKind, rerouted, shortest, targets, type PhBoxes } from './slide/connect';
import { CornerDownRight, Minus, Route, Spline, Unlink } from 'lucide-react';
import { CheckSquare, Square, Volume2, VolumeX, ImagePlus, ImageMinus, Clapperboard, Download, Pause, AudioLines } from 'lucide-react';
import { dropBlobs, srcData } from '../shell/blobs';
import { SESSION_ID, useRecovery } from '../shell/recovery';
import { heightForText, shrinkToFit } from './slide/autofit';
import { shapesFromHtml, shapesToHtml } from './slide/clip-html';
import { writeClip } from './sheet/clip';
import { chartClip } from '../shell/chart-clip';
import { followLayouts, retemplate, withTemplates } from './slide/template';
import { SHAPE_LIB, isDrawnLine, usedShape, type LibShape } from './slide/shape-lib';
import { TEXT_BOX, newRich, shapeOfLib, wordArt, type Look } from './slide/new-shape';
import { smartOf } from './slide/smart-art';
import { SmartDialog } from '../shell/smart-dialog';
import { ScreenshotPanel, underButton } from '../shell/screenshot';
import { drawByMouse, drawShape, type Drawn } from '../shell/draw-shape';
import { ShapeSizeDialog, askNumber, hostOf, readImage, shapeCtx, shapeGallery, shapeTab, textBoxMenu, wordArtMenu, type ShapeHost } from '../shell/shape-fmt';
import { FillEffectsDialog as ShapeGradDialog } from './sheet/gradient-dialog';
import { baseColor, fillNow, fillToGrad, gradWith, patchFill } from './slide/shape-style';
import { unpackShapes } from './slide/shape-carry';
import { MasterCanvas } from './slide/MasterView';
import { SlideShow } from './slide/SlideShow';
import { CustShowDialog, orderOf, type CustShow } from './slide/cust-show';
import { readPptx, type PptxFile } from './slide/pptx-read';
import { isCfb } from './ooxml/cfb';
import { useFileProt } from '../shell/FileProtUi';
import { writePptx } from './slide/pptx-write';
import { openFiles, saveFile, FT, OPEN_TYPES, withExt, type FileRef, type OpenedFile } from '../shell/files';
import { addRecent } from '../shell/recent';

/* ---------- định dạng chữ trên trang chiếu ---------- */
type TTarget = { ph?: PhKey; sh?: string; /** ô bảng [hàng, cột] */ cell?: [number, number] };
type TextFmt = { font: string; sz: number; b: boolean; i: boolean; u: boolean; st: boolean; al: Para['algn'] | ''; bu?: 'ul' | 'ol' | '' };
const isPh = (id: string | null | undefined): id is PhKey => id === 'title' || id === 'body' || id === 'body2';
/** khung chữ đang sửa trên trang chiếu (chỗ giữ chỗ, hình, ô bảng) */
function editHostOf(n: Node | null): { el: HTMLElement; t: TTarget; plain: boolean } | null {
  const el = (n instanceof Element ? n : n?.parentElement)?.closest<HTMLElement>('[contenteditable="true"]');
  if (!el || !el.closest('.slide-stage .slide')) return null;
  const sh = el.closest<HTMLElement>('[data-sh]')?.dataset.sh, ph = el.closest<HTMLElement>('[data-ph]')?.dataset.ph;
  if (!sh && !isPh(ph)) return null;
  if (el.tagName === 'TD') { const rt = el.querySelector<HTMLElement>('.rt'), q = el.dataset.rc?.split(',').map(Number); return q && sh ? { el: rt ?? el, t: { sh, cell: [q[0], q[1]] }, plain: !rt } : null; }
  return { el, t: sh ? { sh } : { ph: ph as PhKey }, plain: !el.classList.contains('rt') };
}
/** định dạng tại con trỏ; đang bôi nhiều chữ thì chỉ giữ phần giống nhau, lẫn lộn để trống */
function domFmt(sl: Selection, root: HTMLElement, k: number): TextFmt {
  const one = nodeFmt(sl.focusNode, root, k); if (sl.isCollapsed || !sl.rangeCount) return one;
  const g = sl.getRangeAt(0), w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT), seen = new Set<HTMLElement>(), l: TextFmt[] = [];
  for (let n = w.nextNode() as Text | null; n; n = w.nextNode() as Text | null) {
    if (!g.intersectsNode(n)) continue;
    const a = n === g.startContainer ? g.startOffset : 0, b = n === g.endContainer ? g.endOffset : n.length;
    if (b <= a || !n.data.slice(a, b).replace(/\u200b/g, '') || seen.has(n.parentElement!)) continue;
    seen.add(n.parentElement!); l.push(nodeFmt(n, root, k));
  }
  if (!l.length) return one;
  const all = <K extends keyof TextFmt>(q: K) => l.every((x) => x[q] === l[0][q]);
  return { font: all('font') ? l[0].font : '', sz: all('sz') ? l[0].sz : NaN, b: l.every((x) => x.b), i: l.every((x) => x.i), u: l.every((x) => x.u), st: l.every((x) => x.st), al: all('al') ? l[0].al : '' };
}
function nodeFmt(n: Node | null, root: HTMLElement, k: number): TextFmt {
  const el = ((n instanceof HTMLElement ? n : n?.parentElement) ?? root) as HTMLElement;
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
type DocKeep = Pick<PptxFile, 'keep' | 'objs' | 'layoutParts' | 'masterPart' | 'size' | 'scale' | 'offX' | 'offY'> & { masterO: Master; layoutsO: Layout[]; hO: number };
/** toàn bộ phần sửa được của bài (một bước Hoàn tác = một bộ này) */
type DocSt = { slides: SlideT[]; master: Master; layouts: Layout[]; hf: HF; slideSize: SlideSize; /** các bản trình chiếu tùy chỉnh */ shows: CustShow[] };
const NO_SHOWS: CustShow[] = [];
type ClipData = { kind: 'shapes'; items: Shape[]; doc: string; from: string } | { kind: 'slides'; items: SlideT[]; doc: string; layouts: Layout[]; ptPx: number };
/** bộ nhớ tạm dùng chung giữa các bài trình chiếu đang mở; mark = chữ đã đưa vào bộ nhớ tạm của máy cùng lúc (null: không đưa được) */
const CLIP: { data: ClipData | null; mark: string | null } = { data: null, mark: null };
// bản chép ở cửa sổ khác; chép ở Sheet thì bản hình, trang chiếu cũ hết hiệu lực
onShared((s) => { if (s.app === 'slide') { if (s.data !== CLIP.data) { CLIP.data = s.data as ClipData; CLIP.mark = s.text; } } else { CLIP.data = null; CLIP.mark = null; } });
{ const s = lastShared<ClipData>('slide'); if (s) { CLIP.data = s.data; CLIP.mark = s.text; } }
const giveClip = (d: ClipData) => { if (CLIP.data === d) putShared({ app: 'slide', id: newClipId(), text: CLIP.mark, data: d }); };
const blankDeck = (): SlideT[] => [{ id: uid(), layout: 'title', title: '', body: '', body2: '', notes: '', shapes: [], anims: [], transition: newTransition() }];

const S = (p: Partial<SlideT> & { title: string }): SlideT => ({ id: uid(), layout: 'content', body: '', body2: '', notes: '', shapes: [], anims: [], transition: newTransition(), ...p });
const initial = (): SlideT[] => {
  const shape: Shape = { id: uid(), kind: 'rect', x: 600, y: 300, w: 260, h: 140, fill: '#fbeaf1', stroke: '#9D174D', text: 'Ảnh · Bảng · Biểu đồ', name: 'Hình chữ nhật 1' };
  const s2 = S({
    title: 'Kết quả chính', body: 'Hoàn thành khung giao diện Ribbon\nWriter, Sheet, Slide dùng chung nền tảng\nGõ tiếng Việt ổn định',
    notes: 'Nhấn mạnh tiến độ đúng kế hoạch.', transition: { ...newTransition('Đẩy'), dir: 'right' }, shapes: [shape], section: 'Kết quả',
    anims: [{ ...newAnim('body', 'in', 'Bay vào'), byPara: true }, { ...newAnim(shape.id, 'in', 'Thu phóng'), start: 'after', delay: 0.25 }, newAnim(shape.id, 'em', 'Phóng to')],
  });
  return [
    S({ title: 'BÁO CÁO TỔNG KẾT 2026', layout: 'title', body: 'P.OFFICE – bộ phần mềm văn phòng', notes: 'Chào hỏi, giới thiệu mục tiêu buổi báo cáo.', transition: newTransition('Mờ dần'), section: 'Mở đầu' }),
    s2,
    S({ title: 'Writer và Sheet', layout: 'two', body: 'Ribbon đủ tab\nMục lục tự cập nhật\nXem trước khi in', body2: 'Khoảng 120 hàm\nCố định ngăn\nIn nhiều trang tính', transition: newTransition('Quét') }),
    S({ title: 'Kế hoạch 2027', layout: 'section', body: 'Phát hành bản 1.0 và các bản 1.x', transition: newTransition('Thu phóng'), section: 'Định hướng' }),
    S({ title: 'Việc tiếp theo', body: 'Phát hành bản 1.0\nBổ sung chức năng P2\nThu thập phản hồi người dùng', transition: newTransition('Tách') }),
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

export default function Slide({ theme: uiTheme, setTheme, onHome, fileName, initialFile, onFileName, onDirty, openExternal, newDoc, docId, sample, startDirty, pane }: AppProps) {
  /* Chia đôi (31/12/2026, như Writer): vùng thứ hai là một Slide nữa của cùng bài (pane), chung nội dung và Hoàn tác, riêng trang đang xem, thu phóng, ngăn */
  const splitRef = useRef<SplitHost | null>(null), tabRef = useActiveRef(), sbsAll = useSbs();
  /** chỉ vùng vừa chạm nhận phím tắt, dán, định dạng */
  const activeRef = useMemo(() => ({ get current() { return tabRef.current && (pane ? pane.low : !splitRef.current?.low); } }), []); // eslint-disable-line react-hooks/exhaustive-deps
  const [split, setSplit0] = useState<SplitHost | null>(null), [splitPct, setSplitPct] = useState(50), [splitDir, setSplitDir0] = useState<SplitDir>(savedSplitDir);
  const setSplit = (h: SplitHost | null) => { splitRef.current = h; setSplit0(h); };
  const first = pane?.doc as unknown as DocSt | undefined;
  const STAGE = '.doc-host.act ' + (pane ? '.writer-split .slide-stage' : '.slide-stage:not(.writer-split *)');
  /* ô chọn phông: mọi phông đã cài trên máy + phông của bản trình chiếu */
  const fontList = useFontList();
  const [slides, setSlides0] = useState<SlideT[]>(() => first ? first.slides : (initialFile || !sample ? blankDeck() : initial()));
  const phBoxRef = useRef<(x: SlideT) => PhBoxes>(() => ({}));
  /** mọi thao tác trên trang đi qua đây: hình dời, đổi cỡ, xoay hoặc bị xóa thì đường nối đang dính tự cập nhật */
  const setSlides = useCallback((u: SlideT[] | ((ss: SlideT[]) => SlideT[]), load?: boolean) => { if (load || !lockedNow()) setSlides0((ss) => (typeof u === 'function' ? followAll(ss, u(ss), phBoxRef.current) : u)); }, []);
  const [cur, setCur] = useState(pane?.top0 ?? 0);
  /** chế độ tập trung trên máy cảm ứng: chỉ xem trang chiếu (slide/SlideFocus.tsx) */
  const touchUi = useFormFactor().ff !== 'desktop', [zen, setZen] = useState(false), zenKeys = useRef<((e: KeyboardEvent) => void) | null>(null);
  /* Hoàn tác/Làm lại như PowerPoint: mọi thao tác trên trang chiếu (di chuyển, xóa, định dạng, dấu đầu dòng, sửa chữ…);
     kéo chuột liên tục (di chuyển/đổi cỡ) gộp thành một bước */
  const [multi, setMulti] = useState<Set<number>>(new Set());
  const [objSel, setObjSel] = useState<string | null>(null);
  /** nhiều đối tượng đang chọn (chỉ có hiệu lực khi chứa objSel – đối tượng bấm sau cùng) */
  const [objs, setObjs] = useState<string[]>([]);
  /** thumb: menu chuột phải của trang chiếu – dựng lại sau khi đã chọn trang vừa bấm (lệnh tác động đúng trang đó) */
  const [ctxMenu, setCtxMenu] = useState<{ x: number; y: number; items: MenuItem[]; thumb?: number } | null>(null);
  const viewLock = useViewOnly();
  const [master, setMaster0] = useState<Master>(first?.master ?? defaultMaster);
  const [layoutsSt, setLayouts0] = useState<Layout[]>(first?.layouts ?? makeLayouts);
  const [hf, setHf0] = useState<HF>(first?.hf ?? { date: false, dateAuto: true, dateFixed: '15/12/2026', num: true, footer: true, footerText: sample ? 'P.OFFICE – Báo cáo tổng kết' : '', notOnTitle: true });
  const [shows, setShows0] = useState<CustShow[]>(first?.shows ?? NO_SHOWS);
  const [zoom, setZoom] = useState(() => pane?.zoom0 ?? fitZoom(960, 72, currentFormFactor(), Math.max(140, Math.min(520, +(localStorage.getItem('poffice.slideThumbsW') ?? 0) || 210))));
  const [view, setView] = useState<'normal' | 'sorter' | 'notes' | 'master'>('normal');
  const [masterSel, setMasterSel] = useState<string>('master');
  const [phSel, setPhSel] = useState<number | null>(null);
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set());
  const [show, setShow] = useState<null | { i: number; presenter: boolean; /** trình chiếu tùy chỉnh: thứ tự trang */ order?: number[]; /** diễn tập: đo thời gian từng trang */ rehearse?: boolean }>(null);
  const playShow = (c: CustShow) => { const order = orderOf(c, slides); if (!order.length) { notify('Bản trình chiếu này không còn trang nào.'); return; } setDlg(null); setShow({ i: order[0], presenter: false, order }); };
  const [setup, setSetup] = useState<ShowSetup>({ loop: false, useTimings: true, showHidden: false, mode: 'full' });
  const [dlg, setDlg] = useState<null | 'spell' | 'hf' | 'setup' | 'secAdd' | 'secRename' | 'layoutRename' | 'find' | 'size' | 'link' | 'table' | 'numStart' | 'custom'>(null);
  // W54: hộp Tìm và Thay thế dùng chung giữa các tab tệp
  useDocActivation((act) => {
    if (act && (pane ? !pane.low : splitRef.current?.low)) return;
    if (act) setClipN((n) => n + 1);
    if (!act) { if (dlg === 'find') setDlg(null); return; }
    if (findShare.open && dlg === null) setDlg('find');
  });
  const [slideSize, setSlideSize0] = useState<SlideSize>(first?.slideSize ?? DEFAULT_SIZE);
  /** mọi thay đổi do người dùng đi qua đây; chế độ xem thì không đổi được gì */
  const guard = <T,>(set: (v: T) => void) => (v: T) => { if (!lockedNow()) set(v); };
  const setMaster = guard(setMaster0), setLayouts = guard(setLayouts0), setHf = guard(setHf0), setShows = guard(setShows0), setSlideSize = guard(setSlideSize0);
  /* Hoàn tác/Làm lại: gồm cả Slide Master, bố cục, chân trang và khổ trang */
  const docSt = useMemo<DocSt>(() => ({ slides, master, layouts: layoutsSt, hf, slideSize, shows }), [slides, master, layoutsSt, hf, slideSize, shows]);
  /** bố cục kèm chữ mẫu theo Slide Master hiện hành */
  const layouts = useMemo(() => layoutsSt.map((l) => withTemplates(l, master, ptPxOf(slideSize))), [layoutsSt, master, slideSize]);
  const ownHist = useRef<{ past: { st: DocSt; cur: number }[]; future: { st: DocSt; cur: number }[]; last: DocSt | null; skip: boolean; gesture: number }>({ past: [], future: [], last: null, skip: false, gesture: 0 });
  const hist = (pane?.hist as typeof ownHist | undefined) ?? ownHist, curWas = useRef(cur);
  const sameSt = (a: DocSt, b: DocSt) => (Object.keys(a) as (keyof DocSt)[]).every((k) => a[k] === b[k]);
  useEffect(() => {
    const h = hist.current;
    if (h.last && !sameSt(h.last, docSt) && !h.skip) {
      if (h.gesture !== 2) { h.past.push({ st: h.last, cur: curWas.current }); if (h.past.length > 100) h.past.shift(); }
      if (h.gesture === 1) h.gesture = 2;
      h.future = [];
    }
    h.skip = false; h.last = docSt; curWas.current = cur;
  }, [docSt]); // eslint-disable-line react-hooks/exhaustive-deps
  /* vùng kia vừa sửa: nhận nội dung, giữ nguyên trang đang xem ở vùng này (kể cả khi vùng kia thêm, xóa, dời trang) */
  const link = pane ?? split, mine = useRef({ slides, cur }); mine.current = { slides, cur };
  const take = useCallback((d: DocSt) => {
    const id = mine.current.slides[mine.current.cur]?.id, at = d.slides.findIndex((x) => x.id === id);
    setSlides0(d.slides); setMaster0(d.master); setLayouts0(d.layouts); setHf0(d.hf); setSlideSize0(d.slideSize); setShows0(d.shows ?? NO_SHOWS);
    const to = at >= 0 ? at : Math.min(mine.current.cur, d.slides.length - 1); curKeep.current = to; setCur(to); setMulti(new Set());
  }, []);
  const curKeep = useRef(-1);
  useEffect(() => { if (link) return link.onDoc(take); }, [link, take]);
  useEffect(() => { link?.shareDoc(docSt, take); }, [link, docSt, take]);
  /* cuộn đồng bộ: sang trang ở vùng đang dùng thì vùng kia sang theo bấy nhiêu trang */
  useEffect(() => {
    if (!link) return; const k = pane ? 'low' : 'top';
    link.step[k] = (d) => setCur((c) => { const n = Math.max(0, Math.min(mine.current.slides.length - 1, c + d)); curKeep.current = n; return n; });
    return () => { link.step[k] = undefined; };
  }, [link, pane]);
  useEffect(() => {
    const d = cur - curWas.current; curWas.current = cur;
    if (curKeep.current === cur) { curKeep.current = -1; return; } curKeep.current = -1;
    if (d && link?.sync && activeRef.current) link.step[pane ? 'top' : 'low']?.(d);
  }, [cur]); // eslint-disable-line react-hooks/exhaustive-deps
  const [, setClipN] = useState(0);
  const [fmtPainter, setFmtPainter] = useState<Partial<Shape> | null>(null);
  /** Chép định dạng của chữ (bôi đen chữ nguồn → bôi đen chữ đích) */
  const [txtPainter, setTxtPainter] = useState<{ run: Run; para: Para } | null>(null);
  const fmtSticky = useRef(false);
  const fmtAt = useRef(0);
  const [selPane, setSelPane] = useState(false);
  const [cmtPane, setCmtPane] = useState(false);
  const [grid, setGrid] = useState(false);
  const [guides, setGuides] = useState(false);
  const [chartEdit, setChartEdit] = useState<{ id?: string; spec?: ChartSpec } | null>(null);
  const [cellSel, setCellSel] = useState<{ id: string; r: number; c: number } | null>(null);
  /** vùng ô đang chọn trong bảng: mọi lệnh định dạng, phím xóa, chép chỉ tác động các ô này */
  const [cellRng, setCellRng] = useState<CellRng | null>(null);
  const [cmtFocus, setCmtFocus] = useState<string | null>(null);
  const [nameInput, setNameInput] = useState('');
  const [symbol, setSymbol] = useState(false);
  const [animPane, setAnimPane] = useState(false); // đóng sẵn ở mọi loại máy (máy tính đổi theo 686f411; di động vốn đóng)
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
  /** bài lúc lưu gần nhất – so theo tham chiếu từng phần (không phải dựng lại chuỗi cả bài sau mỗi thao tác) */
  const [savedSt, setSavedSt] = useState<DocSt | null>(() => (initialFile ? null : docSt));
  const [forceDirty, setForceDirty] = useState(!!startDirty);
  // bảo vệ tệp: mật khẩu mở/sửa, chế độ Chỉ đọc (Mục 7.11)
  const fprot = useFileProt('slide', () => setForceDirty(true));
  const dirty = forceDirty || (savedSt !== null && (Object.keys(docSt) as (keyof DocSt)[]).some((k) => docSt[k] !== savedSt[k]));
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
  const [loading, setLoading] = useState(!!initialFile);
  const blobs = useRef<string[]>([]);
  useEffect(() => { const l = blobs.current; return () => dropBlobs(l); }, []);
  const loadFile = async (f: OpenedFile) => {
    setLoading(true);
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
      const x = await readPptx(f.data, blobs.current);
      setSlides(x.slides, true); setMaster0(x.master); setLayouts0(x.layouts); setHf0(x.hf); setSlideSize0(x.canvas); const xs = x.shows?.length ? x.shows : NO_SHOWS; setShows0(xs);
      hist.current = { past: [], future: [], last: null, skip: true, gesture: 0 };
      setCur(0); setMulti(new Set()); setObjSel(null); setAnimSel(null); setView('normal');
      setDocKeep({ keep: x.keep, objs: x.objs, layoutParts: x.layoutParts, masterPart: x.masterPart, size: x.size, scale: x.scale, offX: x.offX, offY: x.offY, masterO: x.master, layoutsO: x.layouts, hO: x.canvas.h });
      setUnsupported(x.unsupported); setDocTitle(x.title);
      setSavedSt({ slides: x.slides, master: x.master, layouts: x.layouts, hf: x.hf, slideSize: x.canvas, shows: xs });
      const ref = { name: f.name, path: f.path, handle: f.handle }; setFileRef(ref); onFileName?.(f.name); addRecent(f.name, 'slide', f.path);
      if (legacy) { if (legacy.length) setUnsupported([...x.unsupported, `Tệp PowerPoint 97–2003 – chưa đọc: ${legacy.join(', ')}`]); notify(`Đã mở tệp PowerPoint 97–2003. Khi lưu sẽ ghi thành ${f.name}${legacy.length ? ` (chưa đọc được: ${legacy.join(', ')})` : ''}.`); }
      else if (x.unsupported.length) notify(`Đã mở ${f.name}. Có ${x.unsupported.length} loại thành phần P.Office chưa chỉnh sửa được, sẽ giữ nguyên khi lưu.`); else notify(`Đã mở ${f.name}`);
    } catch (e) { notify(`Không đọc được tệp ${f.name}: ${(e as Error).message}`); } finally { setLoading(false); }
  };
  useEffect(() => { if (initialFile) void loadFile(initialFile); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  /** Lưu theo lệnh của người dùng: đưa chữ đang gõ dở vào tài liệu trước rồi mới ghi (bấm Lưu, Ctrl+S, F12 khi con trỏ còn trong khung chữ) */
  const flushRef = useRef<() => void>(() => undefined);
  const doSaveRef = useRef<(f?: boolean) => Promise<void>>(async () => undefined);
  const userSave = (forceDialog = false) => { if (!pane) flushRef.current(); return doSaveRef.current(forceDialog); };
  const doSave = async (forceDialog = false) => {
    if (pane) { pane.act().save(forceDialog); return; }
    try { await withProgress(displayName, async () => {
      progPart(0.02, 0.7); const made = await writePptx({ slides, master, layouts, hf, shows, title: docTitle ?? displayName.replace(/\.[^.]+$/, ''), ...(docKeep ?? {}), canvas: slideSize }); progPart(0.7, 0.86);
      const bytes = await dprops.apply(made); progPart(0.86, 0.93);
      // tệp mở Chỉ đọc: Lưu buộc lưu thành tệp mới như PowerPoint
      const sealed = await fprot.seal(bytes); progPart(0.93, 1);
      const ref = await saveFile(sealed, withExt(displayName, 'pptx'), [FT.pptx], fileRef ?? undefined, forceDialog || fprot.readOnly);
      if (!ref) return null;
      fprot.setReadOnly(false);
      // lần lưu sau vẫn vá trên gói đã mở ban đầu: mọi lần lưu cho cùng một kết quả, Hoàn tác qua mốc lưu vẫn đủ XML gốc
      setFileRef(ref); setSavedSt(docSt); setForceDirty(false);
      onFileName?.(ref.name); addRecent(ref.name, 'slide', ref.path);
      notify(`Đã lưu ${ref.name}`); return ref;
      });
    } catch (e) { notify(`Không lưu được: ${(e as Error).message}`); }
  };
  doSaveRef.current = doSave;
  const doOpen = async () => { const fs = await openFiles(OPEN_TYPES); if (!fs.length) return; if (openExternal) openExternal(fs); else void loadFile(fs[0]); };

  useRecovery({ docId, app: 'slide', name: displayName, dirty, tick: docSt, getBytes: async () => fprot.seal(await writePptx({ slides, master, layouts, hf, shows, title: docTitle ?? displayName.replace(/\.[^.]+$/, ''), ...(docKeep ?? {}), canvas: slideSize })), path: fileRef?.path });
  /* ---------- tự lưu (AutoSave): chỉ ghi khi đã có tệp trên máy ---------- */
  const [autoSave, setAutoSave] = useState(false);
  const autoSaveRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const canAutoSave = !!(fileRef?.handle || fileRef?.path);
  useEffect(() => {
    if (!autoSave || !dirty || !canAutoSave) return;
    if (autoSaveRef.current) clearTimeout(autoSaveRef.current);
    autoSaveRef.current = setTimeout(() => { void doSave(false); }, 2000);
    return () => { if (autoSaveRef.current) clearTimeout(autoSaveRef.current); };
  }, [autoSave, dirty, docSt]); // eslint-disable-line react-hooks/exhaustive-deps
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
  /** video/âm thanh liên kết ngoài không có trong bài: chọn lại tệp, nhúng vào bài, giữ vị trí và cỡ */
  const relinkId = useRef<string | null>(null);
  const relinkMedia = (sh: Shape) => { relinkId.current = sh.id; (sh.lost?.type === 'audio' ? audioInput : videoInput).current?.click(); };
  const pickMedia = async (file: File, type: Media['type']) => {
    const id = relinkId.current; relinkId.current = null;
    if (!id) return insertMedia(file, type);
    try { const { media, poster } = await probeMedia(file, type); patchShape(id, { media, lost: undefined, ...(type === 'video' ? { src: poster } : {}) }); notify(`Đã gắn lại “${file.name}” vào bài trình bày.`); }
    catch { notify('Không đọc được tệp phương tiện này.'); }
  };
  const patchMedia = (id: string, mp: Partial<Media>) => { const sh = s.shapes.find((x) => x.id === id); if (sh?.media) patchShape(id, { media: { ...sh.media, ...mp } }); };
  const mediaToggle = (id: string) => mediaApi('edit', id)?.toggle();
  const saveMedia = async (sh: Shape) => {
    const m = sh.media!; const bytes = srcData(m.src)?.bytes; if (!bytes) return;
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
  /** chỗ giữ chỗ ảnh vừa bấm: ảnh chọn xong lấp đầy khung, phần thừa được cắt */
  const picPh = useRef<Ph | null>(null);
  const insertPictures = async (files: File[], at?: Ph | null) => {
    const read = (file: File) => new Promise<{ src: string; w: number; h: number; name: string } | null>((res) => {
      const r = new FileReader(); r.onerror = () => res(null);
      r.onload = () => { const src = String(r.result); const img = new window.Image(); img.onerror = () => res(null); img.onload = () => res({ src, w: img.naturalWidth || 300, h: img.naturalHeight || 200, name: file.name }); img.src = src; };
      r.readAsDataURL(file);
    });
    const got = (await Promise.all(files.map(read))).filter((x) => x !== null);
    if (!got.length) return notify('Không đọc được ảnh này.');
    const n0 = s.shapes.length;
    const added = got.map((g, i): Shape => {
      const base = { id: uid(), kind: 'image' as const, fill: 'transparent', stroke: 'transparent', src: g.src, name: g.name || `Ảnh ${n0 + i + 1}` };
      if (at && i === 0) {
        const k = at.w / at.h, c = g.w / g.h; const cut = c > k ? (1 - k / c) / 2 : (1 - c / k) / 2;
        return { ...base, x: at.x, y: at.y, w: at.w, h: at.h, ...(cut > 0.002 ? { crop: (c > k ? [cut, 0, cut, 0] : [0, cut, 0, cut]) as Shape['crop'] } : {}) };
      }
      const k = Math.min(1, (slideSize.w * 0.6) / g.w, (slideSize.h * 0.6) / g.h); const w = Math.round(g.w * k), h = Math.round(g.h * k), d = i * 24;
      return { ...base, x: Math.round((slideSize.w - w) / 2) + d, y: Math.round((slideSize.h - h) / 2) + d, w, h };
    });
    setSlides((ss) => ss.map((x, i) => (i === cur ? { ...x, shapes: [...x.shapes, ...added] } : x)));
    pickObjs(added.map((x) => x.id));
  };

  /* ---------- Chia đôi: hai vùng xem của cùng bài ---------- */
  const goZen = () => { if (pane) { pane.act().focusAt?.(cur); return; } setZen(true); };
  /** thu trang chiếu cho vừa vùng xem (chỉ đổi cách xem); người dùng tự phóng thì thôi; bỏ chia thì về mức cũ */
  const splitFit = useRef<{ from: number; to: number } | null>(null);
  const fitPane = () => {
    const box = document.querySelector<HTMLElement>(STAGE), was = splitFit.current; if (!box || view !== 'normal' || (was && zoom !== was.to)) return;
    const from = was?.from ?? zoom, to = Math.max(10, Math.min(from, Math.floor(100 * Math.min((box.clientWidth - 44) / (slideSize.w * 0.9), (box.clientHeight - 44) / (slideSize.h * 0.9)))));
    splitFit.current = { from, to }; if (to !== zoom) setZoom(to);
  };
  const fitRef = useRef(fitPane); fitRef.current = fitPane;
  useEffect(() => { if (!pane) return; pane.fitLow = () => fitRef.current(); const t = setTimeout(() => fitRef.current(), 60); return () => { clearTimeout(t); pane.fitLow = undefined; }; }, [pane]);
  useEffect(() => {
    if (pane) return; const f = splitFit.current;
    if (!split) { if (f && zoom === f.to) setZoom(f.from); splitFit.current = null; return; }
    const t = setTimeout(() => { fitRef.current(); split.fitLow?.(); }, 90); return () => clearTimeout(t);
  }, [split, splitDir, splitPct]); // eslint-disable-line react-hooks/exhaustive-deps
  const splitActs = useRef<SplitActs>(null!);
  splitActs.current = { save: (as) => void userSave(as), close: () => setSplit(null), focus: () => setZen(true), focusAt: (i) => { setCur(i); setZen(true); }, unfocus: () => setZen(false), newWindow: () => undefined, dir: (d) => splitAs(d), read: () => undefined, preview: () => undefined, print: () => undefined };
  const toggleSplit = () => {
    if (pane) { pane.act().close(); return; }
    if (split) { setSplit(null); return; }
    const h = new SplitHost('slide', () => splitActs.current, zoom, cur); h.own = true; h.hist = hist; h.doc = docSt as unknown as Record<string, unknown>;
    setSplitPct(50); setSplit(h);
  };
  const splitAs = (d: SplitDir, sync?: boolean) => { if (pane) { pane.act().dir(d); return; } keepSplitDir(d); setSplitDir0(d); setSplitPct(50); if (!split) toggleSplit(); const h = splitRef.current; if (h && sync !== undefined && h.sync !== sync) h.toggleSync(); };
  useSelfSplit(docId, { start: (d, sync) => splitAs(d === 'lr' ? 'side' : 'stack', sync), stop: () => setSplit(null) });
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
  phBoxRef.current = (x) => { const l = layoutOf(x); const b = (k: PhKey) => x.phBox?.[k] ?? l?.ph.find((q) => q.type === k); return { title: b('title'), body: b('body'), body2: b('body2') }; };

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
    to.push({ st: docSt, cur });
    h.skip = true;
    const nc = Math.min(st.cur, st.st.slides.length - 1);
    setSlides(st.st.slides); setMaster(st.st.master); setLayouts(st.st.layouts); setHf(st.st.hf); setSlideSize(st.st.slideSize); setShows(st.st.shows); setCur(nc); setMulti(new Set());
    // như PowerPoint: đối tượng đang chọn vẫn được chọn nếu còn trên trang
    setObjSel((o) => (o && nc === cur && (isPh(o) || st.st.slides[nc]?.shapes.some((x) => x.id === o)) ? o : null));
  };
  /* nút Hoàn tác/Làm lại mờ khi hết bước (bước vừa làm chưa kịp ghi vào lịch sử cũng tính) */
  const hh = hist.current;
  const pendingStep = !!hh.last && hh.last !== docSt && !hh.skip && hh.gesture !== 2;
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
  /** đổi nhiều đối tượng một lần. Nhóm: màu tô/viền/chữ áp cho mọi hình con; đổi cỡ thì hình con co giãn theo */
  const applyTo = (x: Shape, p: Partial<Shape>): Shape => {
    if (p.fill === 'transparent' && !('fillX' in p) && x.fillX?.kind === 'img') p = { ...p, fillX: { kind: 'none' } }; // đang tô bằng ảnh thì bỏ cả ảnh
    if (x.kind === 'table') { const { fillX: _f, lineX: _l, shadow: _s, ...q } = p; return restyleTable(x, q); }
    if (x.kids && !p.kids) {
      const st = Object.fromEntries((['fill', 'stroke', 'textColor', 'textSize', 'font', 'bold', 'italic', 'fillX', 'lineX', 'shadow'] as const).filter((k) => k in p).map((k) => [k, p[k]])) as Partial<Shape>;
      const g = Object.keys(st).length ? { ...x, kids: x.kids.map((k) => applyTo(k, st)) } : x;
      const sized = p.w !== undefined || p.h !== undefined ? scaleKids(g, p.w ?? x.w, p.h ?? x.h) : g;
      return { ...sized, ...p, fill: x.fill, stroke: x.stroke, fillX: x.fillX, lineX: x.lineX, shadow: x.shadow };
    }
    return withRichStyle({ ...x, ...p }, p);
  };
  const patchShapes = (m: Record<string, Partial<Shape>>) => setSlides((ss) => ss.map((x, i) => (i === cur ? { ...x, shapes: x.shapes.map((sh) => (m[sh.id] ? applyTo(sh, m[sh.id]) : sh)) } : x)));
  const patchShape = (id: string, p: Partial<Shape>) => patchShapes({ [id]: p });
  const select = (i: number, e?: React.MouseEvent) => {
    if (e?.ctrlKey || e?.metaKey) { const n = new Set(multi.size ? multi : [cur]); if (n.has(i)) n.delete(i); else n.add(i); setMulti(n); setCur(i); }
    else if (e?.shiftKey) { const a = Math.min(cur, i), b = Math.max(cur, i); setMulti(new Set(Array.from({ length: b - a + 1 }, (_, k) => a + k))); setCur(i); }
    else { setMulti(new Set()); setCur(i); }
    setObjSel(null); setAnimSel(null);
  };
  /* ---------- chọn nhiều đối tượng ---------- */
  const selIds: string[] = objSel ? (objs.length > 1 && objs.includes(objSel) ? objs : [objSel]) : [];
  const selShapes = s.shapes.filter((x) => selIds.includes(x.id));
  const multiObj = selIds.length > 1;
  const pickObjs = (ids: string[]) => { setObjs(ids); setObjSel(ids[ids.length - 1] ?? null); };
  /** áp cho mọi hình đang chọn */
  const patchSelShapes = (p: Partial<Shape> | ((x: Shape) => Partial<Shape>)) => patchShapes(Object.fromEntries(selShapes.map((x) => [x.id, typeof p === 'function' ? p(x) : p])));
  const phBoxOf = (k: PhKey) => { const ph = layoutOf(s).ph.find((x) => x.type === k); return s.phBox?.[k] ?? (ph && { x: ph.x, y: ph.y, w: ph.w, h: ph.h }); };
  /** khung mới cho hình và chỗ giữ chỗ (kéo chuột, phím mũi tên, căn) */
  const patchBoxes = (m: Record<string, Partial<Shape>>) => setSlides((ss) => ss.map((x, i) => {
    if (i !== cur) return x;
    let phBox = x.phBox;
    for (const k of ['title', 'body', 'body2'] as const) if (m[k]) { const b = phBoxOf(k); if (b) phBox = { ...phBox, [k]: { x: m[k].x ?? b.x, y: m[k].y ?? b.y, w: m[k].w ?? b.w, h: m[k].h ?? b.h } }; }
    return { ...x, ...(phBox !== x.phBox ? { phBox } : {}), shapes: x.shapes.map((sh) => (m[sh.id] ? applyTo(sh, m[sh.id]) : sh)) };
  }));
  const selBoxes = () => selIds.flatMap((id) => { const b = isPh(id) ? phBoxOf(id) : s.shapes.find((x) => x.id === id); return b ? [{ id, x: b.x, y: b.y, w: b.w, h: b.h, rot: 'rot' in b ? (b as Shape).rot : undefined }] : []; });
  const alignObjs = (how: AlignHow) => {
    const l = selBoxes(); if (!l.length) return notify('Chọn đối tượng để căn.');
    if ((how === 'dh' || how === 'dv') && l.length < 3 && !alignSlide) return notify('Chọn ít nhất ba đối tượng để dàn đều (hoặc bật Căn theo trang chiếu).');
    const n = alignBoxes(l, how, slideSize, alignSlide); patchBoxes(Object.fromEntries(l.map((b, i) => [b.id, n[i]])));
  };
  const delObjs = () => {
    if (!selIds.length) return;
    const gone = new Set(selIds); const phs = selIds.filter(isPh);
    setSlides((ss) => ss.map((x, i) => (i !== cur ? x : {
      ...x, shapes: x.shapes.filter((k) => !gone.has(k.id)), anims: x.anims.filter((a) => !gone.has(a.target.split('#')[0]) || isPh(a.target.split('#')[0])),
      ...Object.fromEntries(phs.map((k) => [k, ''])), ...(phs.length && x.phRich ? { phRich: Object.fromEntries(Object.entries(x.phRich).map(([k, v]) => [k, gone.has(k) ? { ...v, paras: v.paras.slice(0, 1).map((q) => ({ ...q, runs: [] })) } : v])) } : {}),
    })));
    setObjSel(null);
  };
  const groupObjs = () => {
    const l = selShapes; if (l.length < 2) return notify('Chọn từ hai hình trở lên để nhóm (giữ Shift hoặc Ctrl khi bấm).');
    const bad = l.filter((x) => !canGroup(x)); if (bad.length) return notify(`Không nhóm được: ${bad.map((x) => x.name ?? 'bảng/biểu đồ/phương tiện').join(', ')}.`);
    const g = groupShapes(l, uid(), `Nhóm ${s.shapes.filter((x) => x.kids).length + 1}`); const ids = new Set(l.map((x) => x.id)); const top = Math.max(...l.map((x) => s.shapes.indexOf(x)));
    patch({ shapes: s.shapes.flatMap((x, i) => (i === top ? [g] : ids.has(x.id) ? [] : [x])), anims: s.anims.filter((a) => !ids.has(a.target)) }); setObjSel(g.id);
  };
  const ungroupObjs = () => {
    const gs = selShapes.filter((x) => x.kids?.length); if (!gs.length) return notify('Chọn một nhóm hình để bỏ nhóm.');
    const out = new Map(gs.map((g) => [g.id, ungroupShape(g).map((k) => (s.shapes.some((x) => x.id === k.id) ? { ...k, id: uid() } : k))]));
    patch({ shapes: s.shapes.flatMap((x) => out.get(x.id) ?? [x]), anims: s.anims.filter((a) => !out.has(a.target)) }); pickObjs([...out.values()].flat().map((x) => x.id));
  };
  const flipObjs = (k: 'flipH' | 'flipV') => patchSelShapes((x) => ({ [k]: !x[k] || undefined }));
  const rotObjs = (d: number) => patchSelShapes((x) => ({ rot: ((((x.rot ?? 0) + d) % 360) + 360) % 360 || undefined }));
  const [alignSlide, setAlignSlide] = useState(false);
  /* ---------- đường kẻ, đường nối: đang chọn hai hình thì nối ngay; không thì kéo trên trang từ hình này sang hình kia ---------- */
  const [drawIt, setDrawIt] = useState<Shape | null>(null);
  const tgOf = () => targets(s.shapes, phBoxRef.current(s));
  const startLine = (it: LibShape) => {
    const sh: Shape = { id: uid(), kind: 'line', x: 0, y: 0, w: it.w, h: it.h, fill: 'transparent', stroke: '#000000', name: `${it.name} ${s.shapes.length + 1}`, prst: it.prst, ...(it.adj ? { adj: it.adj } : {}), lineX: { c: '#000000', w: 2, ...(it.head ? { head: it.head } : {}), ...(it.tail ? { tail: it.tail } : {}) } };
    const T = tgOf(), two = selIds.filter((id) => T.has(id));
    if (two.length === 2 && selIds.length === 2) {
      const joined = shortest({ ...sh, cx: { st: { id: two[0], idx: 0 }, end: { id: two[1], idx: 0 } } }, T);
      patch({ shapes: [...s.shapes, joined] }); setObjSel(joined.id); return;
    }
    if (view !== 'normal') setView('normal');
    setObjSel(null); setDrawIt(sh);
  };
  const endLine = (geo: Partial<Shape>, dragged: boolean) => {
    const sh = drawIt; setDrawIt(null); if (!sh) return;
    if (dragged && Math.hypot(geo.w ?? 0, geo.h ?? 0) < 4) return;
    patch({ shapes: [...s.shapes, { ...sh, ...geo }] }); setObjSel(sh.id);
  };
  const lineSel = selShapes.filter(isConn);
  const changeLines = (fn: (x: Shape) => Shape) => { const ids = new Set(lineSel.map((x) => x.id)); patch({ shapes: s.shapes.map((x) => (ids.has(x.id) ? fn(x) : x)) }); };
  /** kiểu đường, nối lại, gỡ khỏi hình – dùng chung cho menu chuột phải và menu Sắp xếp */
  const lineMenu = (): MenuItem[] => {
    const T = tgOf(); const kinds = new Set(lineSel.map(lineKind));
    return [
      { label: 'Kiểu đường nối', icon: I16(Spline), sub: ([['straight', 'Đường thẳng', Minus], ['bent', 'Gấp khúc', CornerDownRight], ['curved', 'Đường cong', Spline]] as const).map(([k, label, ic]) => ({ label, icon: I16(ic), checked: kinds.size === 1 && kinds.has(k), onClick: () => changeLines((x) => (lineKind(x) === k ? x : rerouted({ ...x, adj: undefined }, T, k))) })) },
      { label: 'Nối lại đường ngắn nhất', icon: I16(Route), disabled: !lineSel.some((x) => x.cx?.st && x.cx.end), onClick: () => changeLines((x) => shortest(x, T)) },
      { label: 'Gỡ đường nối khỏi hình', icon: I16(Unlink), disabled: !lineSel.some((x) => x.cx), onClick: () => changeLines((x) => ({ ...x, cx: undefined })) },
    ];
  };
  /** hình trong thư viện Hình khối */
  const slideLook = (): Look => ({ accent: '#fbeaf1', edge: '#000000', font: master.bodyFont, sz: 18 / ptPxNow(), ptPx: ptPxNow() });
  /** đặt hình mới lên trang chiếu: theo khung vừa kéo, chỗ vừa bấm hoặc giữa trang */
  const putShape = (sh: Shape, d: Drawn | null, edit = false) => {
    const el = document.querySelector<HTMLElement>(STAGE + ' .slide'), r = el?.getBoundingClientRect(), z = r && r.width ? r.width / slideSize.w : 1; let { w, h } = sh;
    if (d && !d.click) { w = Math.max(sh.kind === 'line' ? 0 : 4, d.w / z); h = Math.max(sh.kind === 'line' ? 0 : 4, d.h / z); }
    const at = d && !d.home && r, x = at ? (d.x - r.left) / z : (slideSize.w - w) / 2, y = at ? (d.y - r.top) / z : (slideSize.h - h) / 2, R = Math.round;
    const n: Shape = { ...sh, x: R(x), y: R(y), w: R(w), h: R(h), name: `${sh.name ?? 'Hình'} ${s.shapes.length + 1}` };
    patch({ shapes: [...s.shapes, n] }); setObjSel(n.id);
    if (edit) { setEditReq({ id: n.id, n: Date.now() }); setTimeout(() => { const ed = document.activeElement as HTMLElement | null; if (ed?.isContentEditable && ed.closest(STAGE)) window.getSelection()?.selectAllChildren(ed); }, 60); }
  };
  const putShapeRef = useRef(putShape); putShapeRef.current = putShape;
  const addPrst = async (it: LibShape) => {
    if (isDrawnLine(it)) { usedShape(it); return startLine(it); }
    let d: Drawn | null = null; if (drawByMouse() || it.free) { if (view !== 'normal') setView('normal'); setObjSel(null); d = await drawShape(() => document.querySelector<HTMLElement>(STAGE), it); if (!d) return; } else usedShape(it);
    const own = it.free || it.kind === 'line' || it.text === 'v';
    const sh: Shape = own ? { ...shapeOfLib(it, slideLook(), d), ...(it.text ? { rich: newRich('Hộp văn bản', slideLook(), '#000000', true, 'vert'), text: 'Hộp văn bản', fill: 'transparent', stroke: 'transparent', fillX: { kind: 'none' as const }, lineX: null } : {}) }
      : it.text ? { id: uid(), kind: 'text', x: 0, y: 0, w: 220, h: 40, fill: 'transparent', stroke: 'transparent', text: 'Hộp văn bản', name: it.name }
      : { id: uid(), kind: 'rect', x: 0, y: 0, w: it.w, h: it.h, fill: '#fbeaf1', stroke: '#000000', name: it.name, prst: it.prst };
    putShapeRef.current(sh, d, !!it.text && !!d && !d.home);
  };
  const slideAcc = (): string[] => chartTheme(master);
  const insertWordArt = (i: number) => { if (view !== 'normal') setView('normal'); putShape(wordArt(i, { ...slideLook(), accents: slideAcc() }, t18('Nhập chữ ở đây')), null, true); };
  const [smart, setSmart] = useState<null | { sh?: Shape }>(null), [shot, setShot] = useState<{ x: number; y: number } | null>(null);
  const putSmart = (sh: Shape) => {
    const o = smart?.sh; setSmart(null); if (!o) return putShape(sh, null);
    const n: Shape = { ...scaleKids(sh, o.w, o.h), id: o.id, x: o.x, y: o.y, rot: o.rot, name: `${sh.name} ${/\d+$/.exec(o.name ?? '')?.[0] ?? 1}` }; patch({ shapes: s.shapes.map((x) => (x.id === o.id ? n : x)) }); setObjSel(n.id);
  };
  const insertShot = async (url: string, name: string) => { const b = await (await fetch(url)).blob(); void insertPictures([new File([b], name + '.png', { type: 'image/png' })], null); };
  const shapeMenu = (): MenuItem[] => shapeGallery(addPrst);
  /** nút hình có sẵn trên Ribbon */
  const KIND_NAME: Partial<Record<Shape['kind'], string>> = { rect: 'Hình chữ nhật', ellipse: 'Hình elip', triangle: 'Tam giác', arrow: 'Mũi tên phải', star: 'Sao 5 cánh' };
  const addShape = (kind: Shape['kind']) => () => void addPrst(kind === 'text' ? TEXT_BOX : SHAPE_LIB.flatMap((g) => g.items).find((x) => x.name === KIND_NAME[kind])!);
  /* ---------- bộ nhớ tạm, chép định dạng, dấu đầu dòng, sắp xếp, bảng, biểu đồ, liên kết, kích thước, nhận xét ---------- */
  const curShape = () => s.shapes.find((x) => x.id === objSel);
  const docKey = `${SESSION_ID}:${docId}`;
  useEffect(() => { setCellRng((g) => (g && g.id !== objSel ? null : g)); }, [objSel]);
  useEffect(() => { setCellRng(null); }, [cur]);
  const setClip = (d: ClipData, text: string, html: string | Promise<string> = '') => {
    CLIP.data = d; CLIP.mark = null; setClipN((n) => n + 1);
    if (html) { void Promise.resolve(html).then((h) => (CLIP.data === d ? writeClip(h, text) : false)).then((ok) => { if (ok && CLIP.data === d) CLIP.mark = text; giveClip(d); }); return; }
    void (async () => { try { await navigator.clipboard?.writeText(text); if (CLIP.data === d) CLIP.mark = text; } catch { /* dán bằng bản trong P.Office */ } giveClip(d); })();
  };
  /** HTML của các hình; có biểu đồ thì kèm ảnh vẽ sẵn cho phần mềm khác */
  const clipOf = (items: Shape[]): string | Promise<string> => {
    const ch: Shape[] = [], walk = (l: Shape[]) => l.forEach((x) => { if (x.chart) ch.push(x); if (x.kids) walk(x.kids); }); walk(items);
    const k = ptPxNow(); if (!ch.length) return shapesToHtml(items, k, undefined, mapShapes(items, (x) => (!x.rich && x.text && !['table', 'keep'].includes(x.kind) ? { ...x, rich: richOfPlain(x.text, shBase(x)).rich } : x)));
    return Promise.all(ch.map(async (x) => [x.id, await chartClip({ ...x.chart!, w: x.w, h: x.h }, chartTheme(master))] as const)).then((l) => shapesToHtml(items, k, new Map(l)));
  };
  /** đang gõ chữ trong khung/ô bảng trên trang chiếu: Cắt/Sao chép/Dán của thanh lệnh, menu tác động lên CHỮ đang chọn (trước đây lấy cả trang chiếu,
   *  Cắt là mất luôn trang). Trả về true khi đã xử lý. */
  const textCmd = (cmd: 'cut' | 'copy') => {
    if (fieldClip(cmd, notify)) return true; // ghi chú trang chiếu, ô nhập khác
    const ed = document.activeElement as HTMLElement | null, sl = window.getSelection();
    if (!ed?.isContentEditable || !ed.closest('.slide-stage .slide') || !sl || !ed.contains(sl.anchorNode)) return false;
    // đặt lại vùng chọn: WebKit cắt từ chọn bằng bấm đúp thì nuốt luôn dấu cách, dán lại dính chữ
    if (!sl.isCollapsed) { const r = sl.getRangeAt(0).cloneRange(); sl.removeAllRanges(); sl.addRange(r); document.execCommand(cmd); return true; }
    if (selShapes.length) return false;
    notify('Chọn chữ trước rồi bấm lại lệnh.'); return true;
  };
  const copy = () => {
    if (textCmd('copy')) return;
    { const tb = curShape(), g = rngOf(tb); if (tb && g) { const x = subTable(tb, g); setClip({ kind: 'shapes', items: [x], doc: docKey, from: '' }, x.rows!.map((r) => r.join('\t')).join('\n'), clipOf([x])); notify(`Đã sao chép ${cellsOf(tb, g).length} ô`); return; } }
    if (selShapes.length) {
      setClip({ kind: 'shapes', items: selShapes, doc: docKey, from: s.id }, selShapes.map((sh) => sh.text ?? sh.rows?.map((r) => r.join('\t')).join('\n') ?? '').filter(Boolean).join('\n'), clipOf(selShapes));
      notify(multiObj ? `Đã sao chép ${selShapes.length} đối tượng` : `Đã sao chép ${selShapes[0].name ?? 'đối tượng'}`); return;
    }
    const set = multi.size > 1 ? multi : new Set([cur]);
    const items = slides.filter((_, i) => set.has(i));
    setClip({ kind: 'slides', items, doc: docKey, layouts, ptPx: ptPxNow() }, items.map((x) => [x.title, x.body, x.body2].filter(Boolean).join('\n')).join('\n\n')); notify(`Đã sao chép ${items.length} trang chiếu`);
  };
  const cut = () => { if (textCmd('cut')) return; { const tb = curShape(), g = rngOf(tb); if (tb && g) { copy(); patchShape(tb.id, clearCells(tb, cellsOf(tb, g))); return; } } if (selShapes.length) { copy(); delObjs(); } else { copy(); del(); } };
  /** hình mang sang bài khác: bỏ phần gắn với tệp cũ; đối tượng chỉ có XML gốc (SmartArt…) không mang theo được */
  const foreign = (l: Shape[]) => {
    const ok = l.filter((x) => !(x.kind === 'keep' && !x.kids));
    if (ok.length < l.length) notify(`${l.length - ok.length} đối tượng chưa dán được sang bài khác (P.Office giữ nguyên nhưng chưa dựng lại được).`);
    return mapShapes(ok, (x) => ({ ...x, kobj: undefined, kpart: undefined, sp: undefined, orig: undefined, hrefO: undefined, cellFmt0: undefined, tmap: undefined, ...(x.href?.startsWith('slide:') ? { href: undefined } : {}), ...(x.media ? { media: { ...x.media, orig: undefined } } : {}) }));
  };
  const pasteClip = () => {
    const c = CLIP.data; if (!c) return;
    { const tb = curShape(), g = rngOf(tb), src = c.kind === 'shapes' && c.items.length === 1 && c.items[0].rows ? c.items[0] : null; if (tb && g && src) { patchShape(tb.id, pasteCells(tb, src, g.r0, g.c0, shBase(tb))); return; } }
    const other = c.doc !== docKey;
    if (c.kind === 'shapes') {
      const d = c.from === s.id ? 20 : 0;
      const from = (other ? foreign(c.items) : c.items);
      const added = cloneShapes(from, uid, d);
      if (!added.length) return;
      patch({ shapes: [...s.shapes, ...added] }); pickObjs(added.map((x) => x.id));
      CLIP.data = { ...c, items: added, from: s.id, doc: docKey };
      return;
    }
    const k = c.ptPx / ptPxNow();
    const added = c.items.map((x): SlideT => {
      if (!other) return { ...dupSlide(x) };
      const was = c.layouts.find((l) => l.id === x.layout);
      const to = layouts.find((l) => l.name === was?.name) ?? layouts.find((l) => l.kind === was?.kind && l.kind !== 'custom') ?? layouts.find((l) => l.kind === 'content') ?? layouts[0];
      const n = changeLayout({ ...x, layout: '\u0000' }, was, to, ptPxNow(), emptyRich(to));
      return { ...n, id: uid(), part: undefined, phFrom: undefined, bgRaw: undefined, trRaw: undefined, timingRaw: undefined, cmtOrig: undefined, mediaOrig: undefined, section: undefined, shapes: foreign(x.shapes),
        ...(n.phRich && k !== 1 ? { phRich: Object.fromEntries(Object.entries(n.phRich).map(([q, v]) => [q, repoint(v, 1, ptPxNow())])) } : {}) };
    });
    insertSlides(added, slides, cur + 1);
  };
  /** chữ, bảng, ảnh chép từ phần mềm khác */
  const pasteOutside = (files: File[], text: string, html = '') => {
    // có định dạng: hộp văn bản, bảng (ô gộp, tô, viền), ảnh; ảnh chụp kèm theo của Excel/Word thì bỏ qua
    const stage = document.querySelector<HTMLElement>(STAGE + ' .slide') ?? document.querySelector<HTMLElement>('.slide-stage .slide');
    // hình vẽ chép từ Sheet, Writer, bài khác: vẫn là hình sửa được, đặt giữa trang
    const vec = cloneShapes(unpackShapes(html, ptPxNow()), uid, 0);
    if (vec.length) {
      const x0 = Math.min(...vec.map((x) => x.x)), y0 = Math.min(...vec.map((x) => x.y)), w = Math.max(...vec.map((x) => x.x + x.w)) - x0, h = Math.max(...vec.map((x) => x.y + x.h)) - y0, dx = Math.max(0, (slideSize.w - w) / 2) - x0, dy = Math.max(0, (slideSize.h - h) / 2) - y0;
      const only = Array.from(new DOMParser().parseFromString(html, 'text/html').querySelectorAll('[data-po-chart]')).map((e) => e.outerHTML).join(''), cnt: Record<string, number> = {};
      const more = only && stage ? shapesFromHtml(only, { font: master.bodyFont, color: master.textColor, accent: master.accent, ptPx: ptPxNow(), size: slideSize }, (k) => { cnt[k] ??= s.shapes.length; return `${k} ${++cnt[k]}`; }, (q, k) => heightForText(stage, q, k)) ?? [] : [];
      const made = [...vec.map((x, i) => ({ ...x, x: x.x + dx, y: x.y + dy, name: x.name || `Hình ${s.shapes.length + i + 1}` })), ...more];
      patch({ shapes: [...s.shapes, ...made] }); pickObjs(made.map((x) => x.id)); return true;
    }
    if (/<(table|p|li|span|b|strong|h\d|div)\b|data-po-chart/i.test(html) && stage) {
      const cnt: Record<string, number> = {};
      const made = shapesFromHtml(html, { font: master.bodyFont, color: master.textColor, accent: master.accent, ptPx: ptPxNow(), size: slideSize }, (k) => { cnt[k] ??= s.shapes.length; return `${k} ${++cnt[k]}`; }, (q, w) => heightForText(stage, q, w));
      if (made && (made.some((x) => x.kind !== 'text') || made.some((x) => x.text?.trim()))) { patch({ shapes: [...s.shapes, ...made] }); pickObjs(made.map((x) => x.id)); return true; }
    }
    const imgs = files.filter((f) => f.type.startsWith('image/'));
    if (imgs.length) { void insertPictures(imgs, freePicPh()); return true; }
    const t = text.replace(/\r\n?/g, '\n').replace(/\n+$/, ''); if (!t.trim()) return false;
    const rows = t.split('\n').map((l) => l.split('\t'));
    const n = Math.max(...rows.map((x) => x.length));
    if (n > 1 && rows.length <= 200) {
      const h = Math.min(slideSize.h - 60, rows.length * 34);
      const sh: Shape = { id: uid(), kind: 'table', x: 60, y: Math.max(20, Math.round((slideSize.h - h) / 2)), w: slideSize.w - 120, h, fill: master.accent, stroke: '#000000', rows: rows.map((x) => [...x, ...Array(n - x.length).fill('')]), colW: Array(n).fill(1 / n), hdr: true, textSize: rows.length > 12 ? 12 : 16, name: `Bảng ${s.shapes.filter((x) => x.kind === 'table').length + 1}` };
      patch({ shapes: [...s.shapes, sh] }); setObjSel(sh.id); return true;
    }
    const lines = t.split('\n').reduce((k, l) => k + Math.max(1, Math.ceil(l.length / 60)), 0);
    const h = Math.min(slideSize.h - 40, lines * 24 + 12);
    const sh: Shape = { id: uid(), kind: 'text', x: Math.round((slideSize.w - 600) / 2), y: Math.round((slideSize.h - h) / 2), w: 600, h, fill: 'transparent', stroke: 'transparent', text: t, name: `Hộp văn bản ${s.shapes.length + 1}` };
    patch({ shapes: [...s.shapes, sh] }); setObjSel(sh.id); return true;
  };
  /** bộ nhớ tạm của máy có nội dung mới hơn nội dung chép trong P.Office thì dán nội dung đó */
  const pasteData = (files: File[], text: string, html = '') => {
    const same = CLIP.data && (CLIP.mark === null ? !files.length : !files.length && (text === CLIP.mark || text.replace(/\r\n/g, '\n') === CLIP.mark));
    if (same) return pasteClip();
    if (!pasteOutside(files, text, html)) { if (CLIP.data) pasteClip(); else notify('Bộ nhớ tạm trống.'); }
  };
  const paste = async () => {
    // đang gõ chữ: giữ khung và vị trí con trỏ trước khi chờ đọc bộ nhớ tạm, để chữ vào đúng chỗ con trỏ như Ctrl+V
    const ae = document.activeElement as HTMLElement | null, sl = window.getSelection();
    const at = ae?.isContentEditable && ae.closest('.slide-stage .slide') && sl?.rangeCount && ae.contains(sl.anchorNode) ? sl.getRangeAt(0).cloneRange() : null;
    const into = fieldPaste();
    try {
      const c = await readClipboard(), { files, html } = c, text = files.length ? '' : c.text; // có ảnh thì dán ảnh
      if (into) { into(c.text); return; }
      const clipSame = CLIP.data && CLIP.mark !== null && text.replace(/\r\n/g, '\n') === CLIP.mark;
      if (at && ae?.isConnected && ae.contains(at.startContainer) && !files.length && text && !clipSame) {
        ae.focus(); const g = window.getSelection()!; g.removeAllRanges(); g.addRange(at); document.execCommand('insertText', false, text.replace(/\r\n/g, '\n')); return;
      }
      pasteData(files, text, html);
    } catch { if (CLIP.data && !into) pasteClip(); else notify('Bấm Ctrl+V để dán nội dung chép từ phần mềm khác.'); }
  };
  // Ctrl+V: dùng sự kiện dán của trình duyệt để nhận được cả ảnh, bảng, chữ chép từ phần mềm khác
  const pasteAt = useRef(0);
  const freePicPh = () => { const p = lay.ph.find((x) => x.type === 'pic'); return p && !s.shapes.some((x) => x.kind === 'image' && Math.abs(x.x - p.x) < 4 && Math.abs(x.y - p.y) < 4) ? p : null; };
  useEffect(() => {
    const on = (e: ClipboardEvent) => {
      if (!activeRef.current || show || dlg || shpDlg) return;
      const t = e.target as HTMLElement; if (t.isContentEditable || ['INPUT', 'TEXTAREA', 'SELECT'].includes(t.tagName)) return;
      e.preventDefault(); pasteAt.current = Date.now();
      pasteData(Array.from(e.clipboardData?.files ?? []), e.clipboardData?.getData('text/plain') ?? '', e.clipboardData?.getData('text/html') ?? '');
    };
    document.addEventListener('paste', on);
    return () => document.removeEventListener('paste', on);
  });
  // Chép định dạng như PowerPoint: bấm một lần – áp dụng một lần; bấm đúp – hàng loạt; bấm lại / Esc / phím bất kỳ – tắt
  const [shpDlg, setShpDlg] = useState<'grad' | 'size' | null>(null), shpImg = useRef<HTMLInputElement>(null);
  const readShapeFmt = (sh: Shape): Partial<Shape> => ({ fill: sh.fill, stroke: sh.stroke, ...(sh.kids || ['table', 'chart', 'image', 'keep'].includes(sh.kind) ? {} : { ...(sh.kind === 'line' ? {} : { fillX: fillNow(sh) }), ...(sh.lineX !== undefined ? { lineX: sh.lineX } : {}), shadow: sh.shadow }), textColor: sh.textColor, textSize: sh.textSize, font: sh.font, bold: sh.bold, italic: sh.italic, textAlign: sh.textAlign });
  const copyFormat = () => {
    if (fmtPainter && Date.now() - fmtAt.current > 450) { setFmtPainter(null); return notify('Đã tắt chép định dạng.'); }
    if (txtPainter) { setTxtPainter(null); return notify('Đã tắt chép định dạng.'); }
    const tx = textSelOn() || isPh(objSel) ? srcTextFmt() : null;
    if (tx) { fmtSticky.current = false; fmtAt.current = Date.now(); setTxtPainter(tx); return notify('Chép định dạng: bôi đen chữ đích (bấm đúp nút để chép hàng loạt, Esc để hủy)'); }
    const sh = curShape(); if (!sh) return notify('Chọn chữ hoặc một hình để chép định dạng.');
    fmtSticky.current = false; fmtAt.current = Date.now();
    setFmtPainter(readShapeFmt(sh));
    notify('Chép định dạng: bấm vào hình đích (bấm đúp nút để chép hàng loạt, Esc để hủy)');
  };
  const copyFormatSticky = () => {
    const tx = txtPainter ?? (textSelOn() || isPh(objSel) ? srcTextFmt() : null);
    if (tx) { fmtSticky.current = true; fmtAt.current = Date.now(); setTxtPainter(tx); return notify('Chép định dạng hàng loạt: bôi đen từng đoạn chữ cần áp dụng. Bấm lại nút, Esc hoặc phím bất kỳ để dừng.'); }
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
  const ptPxNow = () => ptPxOf(slideSize);
  const ptPxRef = useRef(1); ptPxRef.current = ptPxNow();
  const lay = layoutOf(s);
  const phBase = (key: PhKey): PlainBase => {
    const ph = lay.ph.find((x) => x.type === key); const isT = key === 'title'; const k = ptPxNow();
    return { sz: (ph?.size ?? 18) / k, font: isT ? master.titleFont : master.bodyFont, color: isT ? master.titleColor : master.textColor, b: isT, algn: ph?.align === 'center' ? 'ctr' : 'l', ptPx: k, anchor: 't', ins: [0, 0, 0, 0], lnPct: 1.45 / 1.2, bullets: !isT };
  };
  const shBase = (sh: Shape): PlainBase => {
    const k = ptPxNow(); const isT = sh.kind === 'text'; const emu = (px: number) => Math.round((px / k) * 12700);
    return {
      sz: sh.textSize ?? 18 / k, font: sh.font ?? master.bodyFont, color: sh.textColor ?? master.textColor, b: sh.bold, i: sh.italic,
      algn: (sh.textAlign ?? (isT ? 'left' : 'center')) === 'center' ? 'ctr' : sh.textAlign === 'right' ? 'r' : 'l', ptPx: k, anchor: isT ? 't' : 'ctr', ins: [8, 4, 8, 4], lnPct: 1.3 / 1.2,
      bRaw: `<a:bodyPr wrap="square" lIns="${emu(8)}" tIns="${emu(4)}" rIns="${emu(8)}" bIns="${emu(4)}" rtlCol="0" anchor="${isT ? 't' : 'ctr'}">${isT ? '<a:spAutoFit/>' : '<a:normAutofit/>'}</a:bodyPr>`, fit: isT ? 'shape' : 'text',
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
  const liveEl = (t: TTarget) => document.querySelector<HTMLElement>(`${STAGE} .slide ${t.ph ? `[data-ph="${t.ph}"]` : `[data-sh="${t.sh}"]${t.cell ? ` td[data-rc="${t.cell.join(',')}"]` : ''}`}`);
  const editableIn = (host: HTMLElement | null) => (!host ? null : host.matches('[contenteditable="true"]') ? host : host.querySelector<HTMLElement>('.rt[contenteditable="true"], .sl-shape-text[contenteditable="true"]'));
  /** đọc vùng chọn đang có trong khung chữ trên trang (tọa độ mô hình); null nếu không ở trong khung chữ đang sửa */
  const readStageSel = () => {
    const sl = window.getSelection(); if (!sl?.rangeCount) return null;
    const h = editHostOf(sl.anchorNode);
    if (!h || !(h.el === document.activeElement || h.el.contains(document.activeElement) || (h.t.cell && document.activeElement?.contains(h.el)))) return null;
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
    if (t.sh && !t.cell) setEditReq({ id: t.sh, n: Date.now() });
    let tries = 0, done = false;
    const place = () => {
      const box = liveEl(t), rt = box?.querySelector<HTMLElement>(t.cell ? '.rt' : '.rt[contenteditable="true"]');
      if (!rt) return false; const fo0 = t.cell ? box! : rt;
      if (document.activeElement !== fo0) fo0.focus();
      const [an, ao] = rtPoint(rt, a), [fn, fo] = rtPoint(rt, f);
      try { window.getSelection()!.setBaseAndExtent(an, ao, fn, fo); } catch { /* bỏ qua */ }
      return true;
    };
    const go = () => {
      if (place()) {
        if (done) return; done = true;
        if (typing) typingSpan(window.getSelection()!, typing);
        // khung bị vẽ lại lần nữa (mất tiêu điểm) thì đặt lại một lần; đang gõ tiếp thì không động tới con trỏ
        setTimeout(() => { const h = liveEl(t); if (h && !h.contains(document.activeElement) && (document.activeElement === document.body || !document.activeElement)) { place(); if (typing) typingSpan(window.getSelection()!, typing); } }, 40);
        return;
      }
      if (++tries < 15) requestAnimationFrame(go);
    };
    go();
  };
  /** ghi chữ đang gõ trong khung vào tài liệu mà vẫn giữ con trỏ */
  flushRef.current = () => {
    const ae = document.activeElement as HTMLElement | null;
    if (!activeRef.current || !ae?.isContentEditable || !ae.closest(`${STAGE} .slide`)) return;
    const x = readStageSel(), sl = window.getSelection(), at = sl?.rangeCount ? [sl.anchorNode!, sl.anchorOffset, sl.focusNode!, sl.focusOffset] as const : null;
    flushSync(() => ae.blur());
    if (x) restoreSel(x.v.t, x.v.a, x.v.f);
    else if (ae.isConnected) { ae.focus(); if (at && ae.contains(at[0]) && ae.contains(at[2])) try { sl!.setBaseAndExtent(...at); } catch { /* chữ vừa vẽ lại */ } }
  };
  // rời ứng dụng (máy di động có thể đóng ứng dụng bất cứ lúc nào): chữ đang gõ phải nằm trong tài liệu để bản phục hồi có đủ
  useEffect(() => { const f = () => { if (document.hidden) flushRef.current(); }; document.addEventListener('visibilitychange', f); return () => document.removeEventListener('visibilitychange', f); }, []);
  useEffect(() => { const f = (e: Event) => { if ((e as CustomEvent<number[]>).detail.includes(docId ?? -1)) flushRef.current(); }; window.addEventListener('po-commit-typing', f); return () => window.removeEventListener('po-commit-typing', f); }, [docId]);
  const cssOfRun = (r: Rich, x: Run): Partial<CSSStyleDeclaration> => {
    const c = runCss(r, x);
    return { fontSize: `${c.fontSize}px`, color: String(c.color), fontFamily: String(c.fontFamily), fontWeight: String(c.fontWeight), fontStyle: String(c.fontStyle), textDecoration: String(c.textDecoration) };
  };
  const rngOf = (sh: Shape | undefined): CellRng | null => (sh?.rows && cellRng?.id === sh.id && cellRng.r1 < sh.rows.length && cellRng.c1 < sh.rows[0].length ? cellRng : null);
  /** ô có con trỏ (kể cả khi vùng chọn chữ đứng ngoài chữ của ô) */
  const cellHere = (sh: Shape): [number, number] | undefined => { const c = textSelOn() ? stageSel.current!.t.cell : undefined; if (c) return c; const q = (document.activeElement as HTMLElement | null)?.closest<HTMLElement>(`.slide-stage [data-sh="${sh.id}"] td[data-rc]`)?.dataset.rc?.split(',').map(Number); return q && [q[0], q[1]]; };
  /** ô đang tác động: vùng ô đang chọn, hoặc ô chứa con trỏ; null = cả bảng */
  const cellsNow = (sh: Shape): [number, number][] | null => { const g = rngOf(sh); if (g) return cellsOf(sh, g); const c = cellHere(sh); return c && sh.rows?.[c[0]]?.[c[1]] !== undefined ? [c] : null; };
  const paraLen0 = (r: Rich) => r.paras.some((p) => paraLen(p) > 0);
  /** lõi định dạng chữ: kind = run (ký tự), para (đoạn văn), box (cả khung chữ) */
  /** các hình có chữ nằm trong nhóm (kể cả nhóm lồng nhau) */
  const leaves = (l: Shape[]): Shape[] => l.flatMap((k) => (k.kids ? leaves(k.kids) : k.text && !['table', 'image', 'chart', 'keep', 'line'].includes(k.kind) ? [k] : []));
  const textOp = (kind: 'run' | 'para' | 'box', apply: (r: Rich, a: TPos, f: TPos) => Rich | null, opt?: { table?: (sh: Shape) => Partial<Shape> | null; typing?: (r: Rich, a: TPos) => Run | null; /** định dạng cho đoạn trống (ô bảng chưa có chữ) */ empty?: (rs: Rich[]) => (x: Run, p: Para) => Run; all?: (rs: Rich[]) => (r: Rich, a: TPos, f: TPos) => Rich | null }) => {
    if (view !== 'normal') return;
    if ((multiObj || selShapes.some((x) => x.kids)) && !textSelOn()) {
      // nhiều đối tượng: định dạng toàn bộ chữ của mọi đối tượng có chữ, trong một bước
      const ts = selIds.flatMap((id) => {
        if (isPh(id)) { const r = phRichOf(s, id, lay) ?? richOfPlain(s[id], phBase(id)).rich; return [{ id, r }]; }
        const sh = s.shapes.find((x) => x.id === id);
        if (sh?.kids) return leaves(sh.kids).map((k) => ({ id: k.id, r: shapeRichOf(k) ?? richOfPlain(k.text!, shBase(k)).rich })); // nhóm: chữ của mọi hình trong nhóm
        return !sh || ['table', 'image', 'chart', 'keep', 'line'].includes(sh.kind) || !sh.text ? [] : [{ id, r: shapeRichOf(sh) ?? richOfPlain(sh.text, shBase(sh)).rich }];
      });
      if (!ts.length && !selShapes.some((x) => x.kind === 'table')) { notify('Đối tượng đang chọn không có chữ.'); return; }
      const fn = opt?.all?.(ts.map((x) => x.r)) ?? apply; const phs: Partial<SlideT> = {}; const sh: Record<string, Partial<Shape>> = {}; let phRich = s.phRich;
      for (const { id, r } of ts) { const n = fn(r, ...allRange(r)); if (!n) continue; if (isPh(id)) { phs[id] = plainOf(n); phRich = { ...phRich, [id]: n }; } else sh[id] = { rich: n, text: plainOf(n) || undefined }; }
      for (const t of selShapes.filter((x) => x.kind === 'table')) { const p = opt?.table?.(t); if (p) sh[t.id] = p; }
      setSlides((ss) => ss.map((x, i) => (i === cur ? { ...x, ...phs, phRich, shapes: mapShapes(x.shapes, (k) => (sh[k.id] ? applyTo(k, sh[k.id]) : k)) } : x)));
      return;
    }
    const id = objSel;
    if (!id) { notify('Chọn chữ hoặc một hình có chữ để định dạng.'); return; }
    const t: TTarget = isPh(id) ? { ph: id } : { sh: id };
    const sh = t.sh ? s.shapes.find((x) => x.id === t.sh) : undefined;
    if (t.sh && !sh) return;
    const cellAt = sh?.kind === 'table' ? cellHere(sh) : undefined;
    if (sh?.kind === 'table' && (!cellAt || rngOf(sh))) {
      // vùng ô đang chọn (hoặc cả bảng): mọi chữ trong các ô đó, một bước Hoàn tác
      const g = rngOf(sh); if (!g && !sh.cellFmt) { const p = opt?.table?.(sh); if (p) { patchShape(sh.id, p); return; } }
      const l = cellsOf(sh, g), rs = l.map(([r, c]) => cellRich(sh, r, c, shBase(sh))), some = rs.filter((r) => paraLen0(r)), fn = opt?.all?.(some.length ? some : rs) ?? apply, one = opt?.empty?.(some.length ? some : rs);
      let k = 0; patchShape(sh.id, putCells(sh, l, (f) => { const r = rs[k++], n = fn(r, ...allRange(r)) ?? r; return { ...f, rich: one ? emptyToo(one)(n) : n }; })); return;
    }
    if (sh?.kind === 'table') t.cell = cellAt;
    if (sh && (['image', 'chart', 'keep', 'line'].includes(sh.kind) || sh.kids)) { notify('Đối tượng đang chọn không có chữ.'); return; }
    const host = liveEl(t); const ed0 = editableIn(host), ed = t.cell ? host?.querySelector<HTMLElement>('.rt') ?? ed0 : ed0; const focused = !!ed0 && document.activeElement === ed0;
    // đang gõ trong khung: đọc vùng chọn ngay lúc này (sự kiện selectionchange có thể chưa kịp tới khi bấm phím nhanh)
    if (focused) { const x = readStageSel(); if (x && (x.v.t.ph ?? x.v.t.sh) === id) stageSel.current = x.v; }
    const ss = textSelOn() ? stageSel.current : null;
    const r0 = t.ph ? phRichOf(s, t.ph, lay) : t.cell ? (ed?.classList.contains('rt') ? cellRich(sh!, ...t.cell, shBase(sh!)) : undefined) : shapeRichOf(sh!);
    let r: Rich; let cut: number[] | undefined;
    if (r0) r = focused && ed!.classList.contains('rt') ? richFromDom(ed!, r0) : r0;
    else {
      const text = focused && !ed!.classList.contains('rt') ? plainText(ed!).text.replace(/\n$/, '') : t.ph ? s[t.ph] : t.cell ? sh!.rows![t.cell[0]][t.cell[1]] : sh!.text ?? '';
      if (t.cell) { const [y, x] = t.cell; r = cellRich({ ...sh!, rows: sh!.rows!.map((q, i) => (i === y ? q.map((v, j) => (j === x ? text : v)) : q)) }, y, x, shBase(sh!)); }
      else ({ rich: r, cut } = richOfPlain(text, t.ph ? phBase(t.ph) : shBase(sh!)));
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
    // vẽ lại ngay trong lượt này để phím gõ liền sau đó rơi đúng chỗ (gõ nhanh, bộ gõ tiếng Việt)
    flushSync(() => {
      if (focused) ed0!.blur();
      if (t.ph) patch({ [t.ph]: plainOf(nr), phRich: { ...s.phRich, [t.ph]: nr } } as Partial<SlideT>);
      else if (t.cell) putCell(sh!, t.cell[0], t.cell[1], plainOf(nr), nr);
      else patchShape(t.sh!, { rich: nr, text: plainOf(nr) || undefined });
    });
    if (ss) restoreSel(t, keep[0], keep[1], typing);
  };
  /** định dạng ký tự: mk nhận các đoạn chữ trong vùng (để bật/tắt), trả về hàm đổi đoạn chữ */
  const fmtRun = (mk: (runs: Run[]) => (x: Run, p: Para) => Run, table?: (sh: Shape) => Partial<Shape> | null) =>
    textOp('run', (r, a, f) => { const runs = runsIn(r, a, f); return mapRuns(r, a, f, mk(runs.length ? runs : [runAt(r, a)!])); }, {
      table, all: (rs) => { const fn = mk(rs.flatMap((r) => runsIn(r, ...allRange(r)))); return (r, a, f) => mapRuns(r, a, f, fn); }, empty: (rs) => mk(rs.flatMap((r) => { const l = runsIn(r, ...allRange(r)); return l.length ? l : [runAt(r, [0, 0])!].filter(Boolean); })), typing: (r, a) => { const x = runAt(r, a); const p = r.paras[a[0]]; return x && p ? mk([x])(x, p) : null; },
    });
  const fmtPara = (mk: (paras: Para[], r: Rich) => (p: Para, i: number) => Para, table?: (sh: Shape) => Partial<Shape> | null) =>
    textOp('para', (r, a, f) => { const [s0, e0] = order(a, f); return mapParas(r, a, f, mk(r.paras.slice(s0[0], e0[0] + 1), r)); }, { table, all: (rs) => (r, a, f) => mapParas(r, a, f, mk(rs.flatMap((x) => x.paras), r)) });
  const toggleRun = (k: 'b' | 'i' | 'u' | 'strike') => fmtRun((runs) => { const on = !runs.every((x) => !!x[k]); return (x) => ({ ...x, [k]: on || undefined }); },
    k === 'b' || k === 'i' ? (sh) => ({ [k === 'b' ? 'bold' : 'italic']: !sh[k === 'b' ? 'bold' : 'italic'] }) : undefined);
  /** định dạng chữ tại vùng chọn (hoặc đầu khung chữ đang chọn) làm nguồn Chép định dạng */
  const srcTextFmt = (): { run: Run; para: Para } | null => {
    const id = objSel; if (!id) return null;
    const sh = isPh(id) ? undefined : s.shapes.find((x) => x.id === id);
    const cl = sh?.kind === 'table' ? cellsNow(sh)?.[0] : undefined;
    if (!isPh(id) && !cl && (!sh || !sh.text || ['table', 'image', 'chart', 'keep', 'line'].includes(sh.kind))) return null;
    const r0 = isPh(id) ? phRichOf(s, id, lay) : cl ? cellRich(sh!, ...cl, shBase(sh!)) : shapeRichOf(sh!);
    const { rich, cut } = r0 ? { rich: r0, cut: undefined } : richOfPlain(isPh(id) ? s[id] : sh!.text!, isPh(id) ? phBase(id) : shBase(sh!));
    const ss = textSelOn() ? stageSel.current : null;
    let [a] = ss ? order(ss.a, ss.f) : [[0, 0] as TPos];
    if (ss?.plain && cut) a = [a[0], Math.max(0, a[1] - (cut[a[0]] ?? 0))];
    const col = !!ss && !isCollapsed(ss.a, ss.f);
    const run = runAt(rich, col ? [a[0], a[1] + 1] : a); const para = rich.paras[Math.min(a[0], rich.paras.length - 1)];
    return run && para ? { run, para } : null;
  };
  /** áp định dạng đã chép cho chữ vừa bôi đen; cả đoạn được chọn thì kèm căn lề, giãn dòng */
  const pasteTextFmt = () => {
    const f = txtPainter; if (!f || Date.now() - fmtAt.current < 80) return;
    const x = readStageSel(); if (x) stageSel.current = x.v; else if (!objSel) return;
    const { sz, font, color, b, i, u, strike } = f.run;
    textOp('run', (r, a0, f0) => {
      const [a, e] = order(a0, f0); const n = mapRuns(r, a, e, (y) => ({ ...y, sz, font, color, b, i, u, strike }));
      return a[1] === 0 && e[1] >= paraLen(r.paras[e[0]]) && paraLen(r.paras[e[0]]) > 0 ? mapParas(n, a, e, (p) => ({ ...p, algn: f.para.algn, ln: f.para.ln, bef: f.para.bef, aft: f.para.aft })) : n;
    });
    if (!fmtSticky.current) { setTxtPainter(null); notify('Đã chép định dạng.'); }
  };
  const pasteTextRef = useRef(pasteTextFmt); pasteTextRef.current = pasteTextFmt;
  const setFontName = (font: string) => fmtRun(() => (x) => ({ ...x, font }), () => ({ font }));
  const setFontSize = (v: string) => { const pt = parseFloat(v.replace(',', '.')); if (!(pt >= 1 && pt <= 4000)) return notify('Cỡ chữ phải từ 1 đến 4000.'); fmtRun(() => (x) => ({ ...x, sz: pt }), () => ({ textSize: pt })); };
  const growFont = (dir: 1 | -1) => fmtRun(() => (x) => ({ ...x, sz: stepSize(x.sz, dir) }), (sh) => ({ textSize: stepSize(sh.textSize ?? 18, dir) }));
  const setFontColor = (c: string) => fmtRun(() => (x, p) => ({ ...x, color: c || p.color }), (sh) => ({ textColor: c || undefined }));
  const clearCharFmt = () => fmtRun(() => (x, p) => ({ ...x, sz: p.sz, font: p.font, color: p.color, b: p.b, i: p.i, u: p.u, strike: undefined, base: undefined }), () => ({ font: undefined, textSize: undefined, bold: undefined, italic: undefined, textColor: undefined }));
  const alignPara = (al: Para['algn']) => fmtPara(() => (p) => ({ ...p, algn: al }));
  const listLevel = (d: 1 | -1) => fmtPara((_ps, r) => (p) => {
    const lvl = Math.max(0, Math.min(8, p.lvl + d)); if (lvl === p.lvl) return p;
    // chỗ giữ chỗ: cỡ chữ, dấu, thụt lề theo cấp mới của Slide Master; định dạng tự đặt giữ nguyên
    const t = isPh(objSel) ? lay.phRich?.[objSel] : undefined;
    if (t) { const a = levelOf(t)(p.lvl), b = levelOf(t)(lvl); if (a && b) return { ...refollow({ ...r, paras: [p] }, { ...t, paras: [a] }, { ...t, paras: [{ ...b, lvl: a.lvl }] }).paras[0], lvl }; }
    return { ...p, lvl, marL: Math.max(0, p.marL + d * 36 * r.ptPx) };
  });
  const lineSpacing = (pct: number) => fmtPara(() => (p) => ({ ...p, ln: { pct } }));
  const anchorText = (anchor: Rich['anchor']) => { const tb = curShape(); if (tb?.kind === 'table') { patchShape(tb.id, putCells(tb, cellsNow(tb) ?? cellsOf(tb), (f) => ({ ...f, anchor }))); return; } anchorBox(anchor); };
  const anchorBox = (anchor: Rich['anchor']) => textOp('box', (r) => ({ ...r, anchor, bRaw: r.bRaw?.replace(/\sanchor="[^"]*"/, ` anchor="${anchor}"`) ?? r.bRaw }));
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
  const fmtOfRich = (rs: Rich[]): TextFmt | null => {
    // cả vùng cùng một kiểu thì hiện, lẫn lộn thì để trống
    const ps = rs.flatMap((r) => r.paras.filter((p) => paraLen(p) > 0)), use = ps.length ? ps : rs.flatMap((r) => r.paras.slice(0, 1)); if (!use.length) return null;
    const xs = use.flatMap((p) => { const l = p.runs.filter((x) => !x.br && x.t); return l.length ? l : [{ t: '', sz: p.sz, color: p.color, font: p.font, b: p.b, i: p.i, u: p.u } as Run]; }), all = <T,>(l: T[]): T | undefined => (l.every((v) => v === l[0]) ? l[0] : undefined);
    const kind = all(use.map((p) => (!p.bu ? '' : p.bu.auto ? 'ol' : 'ul'))) as TextFmt['bu'];
    return { font: all(xs.map((x) => x.font)) ?? '', sz: all(xs.map((x) => x.sz)) ?? NaN, b: xs.every((x) => !!x.b), i: xs.every((x) => !!x.i), u: xs.every((x) => !!x.u), st: xs.every((x) => !!x.strike), al: all(use.map((p) => (p.algn === 'dist' ? 'just' : p.algn))) ?? '', bu: kind ?? '' };
  };
  const richOfObj = (id: string): Rich[] => {
    if (isPh(id)) return [phRichOf(s, id, lay) ?? richOfPlain(s[id], phBase(id)).rich];
    const sh = s.shapes.find((x) => x.id === id); if (!sh) return [];
    if (sh.kids) return leaves(sh.kids).map((k) => shapeRichOf(k) ?? richOfPlain(k.text!, shBase(k)).rich);
    if (['image', 'chart', 'keep', 'line'].includes(sh.kind)) return [];
    if (sh.kind === 'table') return (cellsNow(sh) ?? cellsOf(sh)).map(([r, c]) => cellRich(sh, r, c, shBase(sh)));
    return [shapeRichOf(sh) ?? richOfPlain(sh.text ?? '', shBase(sh)).rich];
  };
  const objFmt = (): TextFmt | null => (objSel ? fmtOfRich(selIds.flatMap(richOfObj)) : null);
  const curFmt = textSelOn() && tf ? tf : objFmt();
  /* Chữ không tràn khung: sau khi sửa chữ, cỡ chữ, khung hoặc bố cục thì co chữ cho vừa (hộp văn bản: khung cao theo chữ).
     Trang của tệp chưa sửa thì giữ nguyên mức co đã lưu. Gộp vào bước vừa làm, không thêm bước Hoàn tác. */
  const fitPrev = useRef<{ s: SlideT; lay: Layout; size: SlideSize } | null>(null);
  const fitPend = useRef(new Set<string>());
  const runFit = () => {
    const stage = document.querySelector<HTMLElement>(STAGE + ' .slide') ?? document.querySelector<HTMLElement>('.slide-stage .slide');
    if (!activeRef.current || view !== 'normal' || show || !stage || !fitPend.current.size || hist.current.gesture) return;
    const phs: Partial<SlideT> = {}; let phRich = s.phRich; const shs: Record<string, Partial<Shape>> = {};
    for (const id of [...fitPend.current]) {
      const host = liveEl(isPh(id) ? { ph: id } : { sh: id }); if (host?.contains(document.activeElement)) continue; // đang gõ: chờ gõ xong
      fitPend.current.delete(id);
      if (isPh(id)) {
        const box = s.phBox?.[id] ?? lay.ph.find((x) => x.type === id); if (!box || !s[id].trim()) continue;
        const r0 = phRichOf(s, id, lay); const r = r0 ?? richOfPlain(s[id], phBase(id)).rich; if (r.fit !== 'text') continue;
        const n = shrinkToFit(stage, r, box.w, box.h, id === 'title'); if (n === r) continue;
        phs[id] = plainOf(n); phRich = { ...phRich, [id]: n };
      } else {
        const sh = s.shapes.find((x) => x.id === id); if (!sh?.text || ['table', 'image', 'chart', 'keep', 'line'].includes(sh.kind) || sh.kids) continue;
        const r = shapeRichOf(sh) ?? richOfPlain(sh.text, shBase(sh)).rich;
        if (r.fit === 'shape' && !r.vert && r.wrap) { const h = heightForText(stage, r, sh.w); if (h > 4 && Math.abs(h - sh.h) > 1) shs[id] = { h }; }
        else if (r.fit === 'text') { const n = shrinkToFit(stage, r, sh.w, sh.h); if (n !== r) shs[id] = { rich: n, text: plainOf(n) || undefined }; }
      }
    }
    if (phRich === s.phRich && !Object.keys(shs).length) return;
    hist.current.skip = true;
    flushSync(() => setSlides((ss) => ss.map((x) => (x.id === s.id ? { ...x, ...phs, phRich, shapes: x.shapes.map((k) => (shs[k.id] ? applyTo(k, shs[k.id]) : k)) } : x))));
  };
  const runFitRef = useRef(runFit); runFitRef.current = runFit;
  useEffect(() => {
    const p = fitPrev.current; fitPrev.current = { s, lay, size: slideSize };
    if (!p || p.s.id !== s.id || p.size !== slideSize) { fitPend.current.clear(); return; }
    if (p.s === s && p.lay === lay) return;
    for (const k of ['title', 'body', 'body2'] as const) if (p.lay !== lay || p.s[k] !== s[k] || p.s.phRich?.[k] !== s.phRich?.[k] || p.s.phBox?.[k] !== s.phBox?.[k]) fitPend.current.add(k);
    if (p.s.shapes !== s.shapes) { const was = new Map(p.s.shapes.map((x) => [x.id, x])); for (const x of s.shapes) { const w = was.get(x.id); if (w && w !== x && (w.text !== x.text || w.rich !== x.rich || w.w !== x.w || w.h !== x.h || w.textSize !== x.textSize || w.font !== x.font || w.bold !== x.bold)) fitPend.current.add(x.id); } }
    if (fitPend.current.size) { const t = setTimeout(() => runFitRef.current(), 0); return () => clearTimeout(t); }
  }, [s, lay, slideSize]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    const f = () => { if (fitPend.current.size) setTimeout(() => runFitRef.current(), 0); };
    document.addEventListener('focusout', f); window.addEventListener('mouseup', f);
    return () => { document.removeEventListener('focusout', f); window.removeEventListener('mouseup', f); };
  }, []);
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
  /** gõ thẳng vào hình đang chọn: mở sửa chữ rồi chèn các phím đã bấm trong lúc chờ */
  const typeQ = useRef<{ id: string; t: string } | null>(null);
  const typeInto = (sh: Shape, ch: string): boolean => {
    if (['table', 'chart', 'image', 'keep', 'line'].includes(sh.kind) || sh.kids) return false;
    if (typeQ.current?.id === sh.id) { typeQ.current.t += ch; return true; }
    typeQ.current = { id: sh.id, t: ch };
    flushSync(() => setEditReq({ id: sh.id, n: Date.now() }));
    let tries = 0;
    const go = () => {
      const ed = editableIn(liveEl({ sh: sh.id })); const q = typeQ.current;
      if (!ed && ++tries < 15) { requestAnimationFrame(go); return; }
      typeQ.current = null; if (!ed || !q) return;
      if (document.activeElement !== ed) ed.focus();
      const rg = document.createRange(); rg.selectNodeContents(ed.querySelector('.rt-p:last-child') ?? ed); rg.collapse(false); const sl = window.getSelection(); sl?.removeAllRanges(); sl?.addRange(rg);
      document.execCommand('insertText', false, q.t);
    };
    go();
    return true;
  };
  const arrange = (how: 'front' | 'back' | 'fwd' | 'bwd') => {
    if (!selShapes.length) return notify('Chọn một đối tượng.');
    const ids = new Set(selShapes.map((x) => x.id)); const on = (x: Shape) => ids.has(x.id); let a = [...s.shapes];
    if (how === 'front') a = [...a.filter((x) => !on(x)), ...a.filter(on)];
    else if (how === 'back') a = [...a.filter(on), ...a.filter((x) => !on(x))];
    else if (how === 'fwd') { for (let i = a.length - 2; i >= 0; i--) if (on(a[i]) && !on(a[i + 1])) [a[i], a[i + 1]] = [a[i + 1], a[i]]; }
    else for (let i = 1; i < a.length; i++) if (on(a[i]) && !on(a[i - 1])) [a[i], a[i - 1]] = [a[i - 1], a[i]];
    patch({ shapes: a });
  };
  const QUICK: [string, string, string, string][] = [['Nhạt', '#fbeaf1', '#9D174D', '#1e293b'], ['Xanh dương', '#e3f0f9', '#3C81B5', '#1e293b'], ['Ngọc', '#e6f4f1', '#0F766E', '#1e293b'], ['Vàng', '#fef3c7', '#b45309', '#1e293b'], ['Đậm', master.accent, master.accent, '#ffffff'], ['Tối', '#1e293b', '#1e293b', '#ffffff'], ['Viền', 'transparent', master.accent, master.accent], ['Trắng', '#ffffff', '#94a3b8', '#1e293b']];
  const quickStyle = (q: (typeof QUICK)[number]) => { if (!selShapes.length) return notify('Chọn một hình.'); patchSelShapes({ fill: q[1], stroke: q[2], textColor: q[3] }); };
  const insertTable = (r: number, c: number) => {
    const rows = Array.from({ length: r }, (_, i) => Array.from({ length: c }, (_, j) => (i === 0 ? `Cột ${j + 1}` : '')));
    const h = Math.min(slideSize.h - 200, r * 40);
    const sh: Shape = { id: uid(), kind: 'table', x: 80, y: 160, w: slideSize.w - 160, h, fill: master.accent, stroke: '#000000', rows, colW: Array(c).fill(1 / c), hdr: true, textSize: 18, name: `Bảng ${s.shapes.filter((x) => x.kind === 'table').length + 1}` };
    patch({ shapes: [...s.shapes, sh] }); setObjSel(sh.id); setDlg(null);
  };
  const tableOp = (op: TblOp) => {
    const sh = curShape(); if (!sh?.rows) return;
    const g = rngOf(sh), r = cellSel?.id === sh.id ? Math.min(cellSel.r, sh.rows.length - 1) : sh.rows.length - 1, c = cellSel?.id === sh.id ? Math.min(cellSel.c, sh.rows[0].length - 1) : sh.rows[0].length - 1;
    // đang chọn vùng ô: xóa đúng các hàng/cột của vùng; chèn đúng bằng số hàng/cột của vùng
    const row = op === 'rowAbove' || op === 'rowBelow' || op === 'delRow', n = g ? (row ? g.r1 - g.r0 : g.c1 - g.c0) + 1 : 1;
    if (op === 'delRow' && n >= sh.rows.length || op === 'delCol' && n >= sh.rows[0].length) { if (g) { patch({ shapes: s.shapes.filter((x) => x.id !== sh.id) }); setObjSel(null); } return; }
    let cur0 = sh; const far = op === 'rowBelow' || op === 'colRight'; // chèn dưới/phải: sau hàng/cột cuối vùng
    for (let k = 0; k < n; k++) { const p = tableStep(cur0, op, g ? (far ? g.r1 : g.r0) : r, g ? (far ? g.c1 : g.c0) : c); if (!p) return; cur0 = { ...cur0, ...p }; }
    setCellRng(null); patchShape(sh.id, { colW: cur0.colW, h: cur0.h, rowH: cur0.rowH, rows: cur0.rows, span: cur0.span, cellFmt: cur0.cellFmt, ...(cur0.tmap ? { tmap: cur0.tmap } : {}) });
  };
  const tableOpRef = useRef(tableOp); tableOpRef.current = tableOp;
  const putCell = (sh: Shape, r: number, c: number, text: string, rich?: Rich) => { const rows = sh.rows!.map((x) => [...x]); rows[r][c] = text; patchShape(sh.id, { rows, ...(rich ? putCells(sh, [[r, c]], (f) => ({ ...f, rich })) : {}) }); };
  const setCell = (id: string, r: number, c: number, text: string, rich?: Rich) => { const sh = s.shapes.find((x) => x.id === id); if (sh?.rows?.[r]?.[c] !== undefined) putCell(sh, r, c, text, rich); };
  const fillCells = (sh: Shape, c: string) => patchShape(sh.id, putCells(sh, cellsNow(sh) ?? cellsOf(sh), (f) => ({ ...f, fill: c || 'transparent' })));
  const cellFillNow = (sh: Shape) => { const l = (cellsNow(sh) ?? cellsOf(sh)).map(([r, c]) => sh.cellFmt?.[r]?.[c]?.fill ?? ''); return l.every((v) => v === l[0]) ? l[0] : ''; };
  const pickCells = (sh: Shape, how: 'cell' | 'row' | 'col' | 'all') => {
    const g = rngOf(sh) ?? { id: sh.id, r0: cellSel?.id === sh.id ? cellSel.r : 0, c0: cellSel?.id === sh.id ? cellSel.c : 0, r1: cellSel?.id === sh.id ? cellSel.r : 0, c1: cellSel?.id === sh.id ? cellSel.c : 0 }, R = sh.rows!.length - 1, C = sh.rows![0].length - 1;
    (document.activeElement as HTMLElement | null)?.blur?.(); window.getSelection()?.removeAllRanges(); stageSel.current = null; setTf(null);
    setCellRng(growRng(sh, how === 'row' ? { ...g, c0: 0, c1: C } : how === 'col' ? { ...g, r0: 0, r1: R } : how === 'all' ? { id: sh.id, r0: 0, c0: 0, r1: R, c1: C } : g));
  };
  const pickMenu = (sh: Shape): MenuItem[] => [
    { label: 'Chọn ô', icon: I16(Square), onClick: () => pickCells(sh, 'cell') }, { label: 'Chọn hàng', icon: I16(Rows3), onClick: () => pickCells(sh, 'row') },
    { label: 'Chọn cột', icon: I16(Columns3), onClick: () => pickCells(sh, 'col') }, { label: 'Chọn mọi ô', icon: I16(Table), shortcut: 'Ctrl+A', onClick: () => pickCells(sh, 'all') },
  ];
  const insertChart = (spec: ChartSpec) => {
    const sh: Shape = { id: uid(), kind: 'chart', x: 120, y: 130, w: slideSize.w - 240, h: Math.min(slideSize.h - 180, 380), fill: 'transparent', stroke: 'transparent', chart: spec, name: `Biểu đồ ${s.shapes.filter((x) => x.kind === 'chart').length + 1}` };
    patch({ shapes: [...s.shapes, sh] }); setObjSel(sh.id);
  };
  const applySize = (sz: SlideSize, fit: boolean) => {
    if (sameSize(sz, slideSize)) return setDlg(null);
    const n = resizeDeck(slides, layouts, slideSize, sz, fit); setSlides(followAll(slides, n.slides, phBoxRef.current)); setLayouts(n.layouts);
    setSlideSize(sz); setDlg(null);
    notify(`Kích thước trang chiếu: ${SIZE_PRESETS.find((p) => sameSize(p, sz))?.name ?? sizeCm(sz)}`);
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
    const n: SlideT = { ...changeLayout({ id: uid(), layout: '\u0000', title: '', body: '', body2: '', notes: '', shapes: [], anims: [], transition: { ...s.transition } }, undefined, layouts.find((x) => x.id === l) ?? layouts[0], ptPxNow(), emptyRich(layouts.find((x) => x.id === l))) };
    insertSlides([n], slides, cur + 1);
  };
  /** khung nội dung trống của bố cục P.Office: có sẵn dấu đầu dòng như chỗ giữ chỗ nội dung */
  const emptyRich = (l: Layout | undefined) => (k: PhKey) => {
    const ph = l?.ph.find((x) => x.type === k); if (!ph || k === 'title' || !l || !['content', 'two', 'compare', 'custom'].includes(l.kind)) return undefined;
    const z = ptPxNow();
    return richOfPlain('• ', { sz: ph.size / z, font: master.bodyFont, color: master.textColor, algn: 'l', ptPx: z, anchor: 't', ins: [0, 0, 0, 0], lnPct: 1.45 / 1.2, bullets: true }).rich;
  };
  /** chèn trang: trang mới thuộc phần của trang đứng trước, liên kết trong bài vẫn trỏ đúng trang */
  const insertSlides = (added: SlideT[], base: SlideT[], at: number) => {
    setSlides(relink(base, [...base.slice(0, at), ...added, ...base.slice(at)]));
    setCur(at); setMulti(added.length > 1 ? new Set(added.map((_, i) => at + i)) : new Set()); setObjSel(null);
  };
  /** bản sao trong cùng bài: giữ XML gốc (lấy quan hệ từ trang gốc) nên hình, hiệu ứng, chuyển tiếp còn nguyên */
  const dupSlide = (x: SlideT): SlideT => ({ ...x, id: uid(), part: undefined, phFrom: x.phFrom ?? x.part, cmtOrig: undefined, section: undefined });
  const dup = () => {
    const set = [...(multi.size > 1 ? multi : new Set([cur]))].sort((a, b) => a - b);
    insertSlides(set.map((i) => dupSlide(slides[i])), slides, set[set.length - 1] + 1);
  };
  const del = () => {
    const set = multi.size > 1 ? multi : new Set([cur]);
    if (set.size >= slides.length) return notify('Bài trình chiếu cần ít nhất một trang chiếu.');
    const n = removeSlides(slides, set); const first = Math.min(...set);
    setSlides(n); setCur(Math.min(n.length - 1, first)); setMulti(new Set()); setObjSel(null);
  };
  /** kéo trang (hoặc mọi trang đang chọn) tới trước vị trí to; near = trang vừa thả cạnh, trang dời thuộc phần của trang đó */
  const move = (from: number, to: number, near?: number) => {
    const set = multi.size > 1 && multi.has(from) ? multi : new Set([from]);
    if (set.size === 1 && (from === to || from + 1 === to) && (near === undefined || sectionOf(near) === sectionOf(from))) return;
    const n = moveSlides(slides, set, to, near); keepCollapsed(n.slides);
    setSlides(n.slides); setCur(n.at); setMulti(set.size > 1 ? new Set(Array.from({ length: set.size }, (_, i) => n.at + i)) : new Set());
  };
  /** phần đang thu gọn vẫn thu gọn khi trang mở đầu phần đổi */
  const keepCollapsed = (next: SlideT[]) => { const names = new Set(slides.filter((x) => x.section && collapsed.has(x.id)).map((x) => x.section)); if (names.size) setCollapsed(new Set([...collapsed, ...next.filter((x) => x.section && names.has(x.section)).map((x) => x.id)])); };

  /* ---------- phần (section) ---------- */
  function sectionOfIn(arr: SlideT[], i: number) { for (let k = i; k >= 0; k--) if (arr[k].section) return k; return -1; }
  function sectionOf(i: number) { return sectionOfIn(slides, i); }
  const secStart = sectionOf(cur);
  const sectionRange = (start: number) => { let e = start + 1; while (e < slides.length && !slides[e].section) e++; return [start, e] as const; };
  const moveSection = (dir: -1 | 1) => {
    if (secStart < 0) return;
    const [a, b] = sectionRange(secStart);
    const block = slides.slice(a, b);
    if (dir === -1) { const pa = sectionOf(a - 1); if (pa < 0) return; setSlides(relink(slides, [...slides.slice(0, pa), ...block, ...slides.slice(pa, a), ...slides.slice(b)])); setCur(pa); }
    else { if (b >= slides.length) return; const [, nb] = sectionRange(b); setSlides(relink(slides, [...slides.slice(0, a), ...slides.slice(b, nb), ...block, ...slides.slice(nb)])); setCur(a + nb - b); }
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
    notify(`${add ? 'Đã thêm' : 'Đã đặt'} hiệu ứng “${t18(effect)}” cho ${targetName(target)}`);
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
  const pickTarget = (id: string | null, add?: boolean) => {
    if (id && add) { const n = selIds.includes(id) ? selIds.filter((x) => x !== id) : [...selIds, id]; pickObjs(n); return; }
    setObjs([]); setObjSel(id);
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
  /** sửa bố cục: chữ mẫu và chữ trên các trang đang dùng bố cục đổi theo */
  const editLayouts = (fn: (l: Layout) => Layout) => {
    const z = ptPxNow(); const next = layouts.map((l) => { const n = fn(l); return n === l ? l : retemplate(l, n, z); });
    setLayouts(next); setSlides(followLayouts(slides, layouts, next.map((l) => withTemplates(l, master, z))));
  };
  const patchLayout = (id: string, p: Partial<Layout>) => editLayouts((l) => (l.id === id ? { ...l, ...p } : l));
  const onPh = (i: number, p: Partial<Ph>) => {
    if (isMaster) {
      // sửa trên Master: tiêu đề áp dụng cho mọi bố cục có tiêu đề kiểu nội dung, vùng nội dung áp dụng cho bố cục "Tiêu đề và nội dung"
      const t = masterLayout.ph[i];
      editLayouts((l) => {
        const ok = t.type === 'title' ? ['content', 'two', 'compare', 'titleOnly', 'custom'].includes(l.kind) : l.kind === 'content';
        return ok ? { ...l, ph: l.ph.map((x) => (x.type === t.type ? { ...x, ...p } : x)) } : l;
      });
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
    // đặt vào chỗ còn trống dưới tiêu đề, không đè lên chỗ giữ chỗ đã có
    const { w: W, h: H } = slideSize, title = editing.ph.find((x) => x.type === 'title');
    const top = title && title.y + title.h < H * 0.5 ? title.y + title.h + 12 : 110, x0 = title?.x ?? 70, half = (W - 2 * x0 - 20) / 2, hh = (H - top - 60 - 16) / 2;
    const spots = [[x0, top, half, 2 * hh + 16], [x0 + half + 20, top, half, 2 * hh + 16], ...[0, 1, 2, 3].map((k) => [x0 + (k % 2) * (half + 20), top + (k >> 1) * (hh + 16), half, hh])];
    const free = spots.find(([x, y, w, h]) => editing.ph.every((q) => x >= q.x + q.w || q.x >= x + w || y >= q.y + q.h || q.y >= y + h));
    const [x, y, w, h] = (free ?? [300 + editing.ph.length * 16, 200 + editing.ph.length * 16, 360, 200]).map(Math.round);
    patchLayout(editing.id, { ph: [...editing.ph, { type: t, x, y, w, h, size: t === 'pic' ? 18 : 22 }] });
  };
  const toggleTitle = () => {
    if (isMaster) return;
    const has = editing.ph.some((x) => x.type === 'title');
    patchLayout(editing.id, { ph: has ? editing.ph.filter((x) => x.type !== 'title') : [{ type: 'title', x: 70, y: 85, w: 820, h: 80, size: 38 }, ...editing.ph] });
  };
  const enterMaster = () => { setView('master'); setMasterSel(s.layout); setPhSel(null); setRequestTab({ id: 'master', n: Date.now() }); };
  const closeMaster = () => { setView('normal'); setRequestTab({ id: 'home', n: Date.now() }); };
  const applyTheme = (m: Partial<Master>) => {
    const next: Master = { ...master, ...m, ...(m.bg ? { bgCss: undefined } : {}) };
    const n = themeSwap(slides, layouts, master, next);
    if (m.bg && master.bg === m.bg) n.layouts = n.layouts.map((l) => (l.bgCss ? { ...l, bgCss: undefined } : l));
    setMaster(next); setLayouts(n.layouts); setSlides(n.slides);
  };
  /** nền của (các) trang đang chọn; c rỗng = bỏ nền riêng, theo Slide Master */
  const setSlideBg = (c: string) => patchSel(() => ({ bgCss: c || undefined, bgRaw: undefined }));
  const bgToAll = () => { const c = s.bgCss ?? lay.bgCss ?? master.bgCss ?? master.bg; if (!/^#[0-9a-f]{6}$/i.test(c)) return notify('Chỉ áp dụng cho tất cả được với nền một màu.'); setMaster({ ...master, bg: c, bgCss: undefined }); setLayouts(layouts.map((l) => (l.bgCss ? { ...l, bgCss: undefined } : l))); setSlides(slides.map((x) => (x.bgCss || x.bgRaw ? { ...x, bgCss: undefined, bgRaw: undefined } : x))); notify('Đã đặt nền cho mọi trang chiếu.'); };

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
    const r = tt.ph ? phRichOf(s, tt.ph, lay) : sh && tt.cell ? (sh.rows?.[tt.cell[0]]?.[tt.cell[1]] !== undefined ? cellRich(sh, ...tt.cell, shBase(sh)) : undefined) : sh ? shapeRichOf(sh) : undefined;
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
  // Màn cảm ứng: vuốt trên trang chiếu để sang trang (lên hoặc sang trái: trang sau; xuống hoặc sang phải: trang trước), khi hướng đó không còn chỗ cuộn.
  // Ngón đặt trên hình đang chọn, tay nắm, chữ đang gõ là để kéo, bôi đen – không sang trang
  const swipeRef = useRef<{ x: number; y: number; t: number; up: boolean; down: boolean; left: boolean; right: boolean } | null>(null);
  const stageTouch = (e: React.TouchEvent<HTMLDivElement>) => {
    const el = e.currentTarget, tg = e.target as HTMLElement, t = e.touches[0], ed = tg.closest('[contenteditable="true"]');
    swipeRef.current = e.touches.length !== 1 || fromPad() || drawIt || painter || txtPainter || tg.closest('textarea, input, button, video, audio, .sl-shape.sel, .handle, .rot-h, .ln-h, .ph-edge, .tcol-h, .sl-move') || (ed && ed.contains(document.activeElement)) ? null
      : { x: t.clientX, y: t.clientY, t: Date.now(), up: el.scrollTop <= 1, down: el.scrollTop + el.clientHeight >= el.scrollHeight - 1, left: el.scrollLeft <= 1, right: el.scrollLeft + el.clientWidth >= el.scrollWidth - 1 };
  };
  const stageSwipe = (e: React.TouchEvent<HTMLDivElement>) => {
    const a = swipeRef.current, t = e.changedTouches[0]; swipeRef.current = null;
    if (!a || !t || e.nativeEvent.defaultPrevented || Date.now() - a.t > 800) return;
    const dx = t.clientX - a.x, dy = t.clientY - a.y, ax = Math.abs(dx), ay = Math.abs(dy);
    if (Math.max(ax, ay) < 48 || Math.max(ax, ay) < Math.min(ax, ay) * 1.5) return;
    const next = ax > ay ? dx < 0 : dy < 0;
    if (!(ax > ay ? (next ? a.right : a.left) : next ? a.down : a.up)) return;
    const j = cur + (next ? 1 : -1); if (j < 0 || j >= slides.length) return;
    const el = e.currentTarget; select(j);
    if (ay > ax) el.scrollTop = next ? 0 : el.scrollHeight; else el.scrollLeft = next ? 0 : el.scrollWidth;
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
  /** d = 0: bản sao để lại chỗ cũ khi giữ Ctrl kéo hình */
  const dupShapes = (l: Shape[], d: number) => {
    const c = cloneShapes(l, uid, d);
    setSlides((ss) => ss.map((x, i) => (i === cur ? { ...x, shapes: d ? [...x.shapes, ...c] : x.shapes.flatMap((k) => { const n = l.findIndex((q) => q.id === k.id); return n < 0 ? [k] : [c[n], k]; }) } : x)));
    if (d) pickObjs(c.map((x) => x.id));
  };
  /** Tab trong khung chữ: ở đầu đoạn (hoặc chọn nhiều đoạn) thì hạ cấp danh sách, còn lại chèn ký tự tab */
  const tabAtStart = (el: HTMLElement) => {
    // đọc vùng chọn ngay lúc bấm (sự kiện selectionchange có thể chưa kịp tới khi gõ nhanh)
    const now = readStageSel(); if (now) stageSel.current = now.v;
    const ss = stageSel.current; if (!ss) return false;
    if (ss.a[0] !== ss.f[0]) return true;
    if (!isCollapsed(ss.a, ss.f)) return false;
    if (!ss.plain) return ss.a[1] === 0;
    const line = plainText(el).text.split('\n')[ss.a[0]] ?? '';
    return /^\s*([•▪]|\d+[.)])?\s*$/.test(line.slice(0, ss.a[1]));
  };
  useEffect(() => {
    const k = (e: KeyboardEvent) => {
      if (!activeRef.current || show || dlg || shpDlg) return;
      const tg = e.target as HTMLElement;
      const inText = tg.isContentEditable || ['INPUT', 'TEXTAREA', 'SELECT'].includes(tg.tagName);
      const stageEd = inText && tg.isContentEditable && tg.tagName !== 'TD' && !!tg.closest('.slide-stage .slide'), cellEd = tg.tagName === 'TD' && tg.isContentEditable && !!tg.closest('.slide-stage .slide');
      const ctrl = e.ctrlKey || e.metaKey;
      const done = () => { e.preventDefault(); e.stopPropagation(); };
      if (fmtPainter && !['Shift', 'Control', 'Alt', 'Meta', 'CapsLock', 'Fn', 'AltGraph'].includes(e.key)) setFmtPainter(null);
      if (txtPainter && !['Shift', 'Control', 'Alt', 'Meta', 'CapsLock', 'Fn', 'AltGraph'].includes(e.key)) setTxtPainter(null);
      if (e.key === 'F5' && !ctrl && !e.altKey) { done(); setShow({ i: e.shiftKey ? cur : 0, presenter: false }); return; }
      if (ctrl && !e.shiftKey && !e.altKey && e.code === 'KeyM') { done(); newSlide(); return; }
      // Alt+P: Phát/Tạm dừng video, âm thanh đang chọn (như PowerPoint)
      if (e.altKey && !ctrl && e.code === 'KeyP' && objSel && s.shapes.find((x) => x.id === objSel)?.media) { done(); mediaToggle(objSel); return; }
      if (ctrl && !e.altKey && !e.shiftKey && (e.code === 'KeyH' || e.code === 'KeyF') && (!inText || stageEd)) { done(); setDlg('find'); return; }
      // Hoàn tác/Làm lại: đang gõ trên trang thì hoàn tác phần gõ trước, hết thì hoàn tác thao tác trên trang
      if (ctrl && !e.altKey && (!inText || stageEd || (tg.tagName === 'TD' && !!tg.closest('.slide-stage .slide'))) && (e.code === 'KeyZ' || e.code === 'KeyY')) { done(); undoRedo(e.code === 'KeyY' || e.shiftKey); return; }
      // định dạng chữ: khi đang sửa chữ trên trang hoặc đang chọn cả hình/chỗ giữ chỗ
      if (view === 'normal' && (stageEd || cellEd || (!inText && objSel))) {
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
      // Esc khi đang gõ trong ô bảng: thoát ô, chọn cả bảng (gõ dở vẫn được giữ)
      if (e.key === 'Escape' && tg.tagName === 'TD' && tg.closest('.slide-stage .slide')) { done(); tg.blur(); window.getSelection()?.removeAllRanges(); stageSel.current = null; setTf(null); setCellSel((c) => c && { ...c }); const id = tg.closest<HTMLElement>('[data-sh]')?.dataset.sh; if (id) setObjSel(id); return; }
      if (inText) return;
      const tb = objSel && view === 'normal' && paneRef.current === 'stage' ? s.shapes.find((x) => x.id === objSel) : undefined, rg0 = rngOf(tb);
      if (tb && rg0) {
        // đang chọn vùng ô: phím xóa (cả phím delete của Mac = Backspace) xóa nội dung các ô, bảng và định dạng giữ nguyên
        if (!ctrl && !e.altKey && (e.key === 'Delete' || e.key === 'Backspace')) { done(); patchShape(tb.id, clearCells(tb, cellsOf(tb, rg0))); return; }
        if (e.key === 'Escape') { done(); setCellRng(null); return; }
        if (ctrl && !e.altKey && !e.shiftKey && e.code === 'KeyA') { done(); pickCells(tb, 'all'); return; }
        const ar = { ArrowLeft: [0, -1], ArrowRight: [0, 1], ArrowUp: [-1, 0], ArrowDown: [1, 0] }[e.key as 'ArrowLeft'];
        if (ar && !ctrl && !e.altKey && e.shiftKey) { done(); const a = rg0, R = tb.rows!.length - 1, C = tb.rows![0].length - 1; setCellRng(growRng(tb, { ...a, r1: Math.max(a.r0, Math.min(R, a.r1 + ar[0])), c1: Math.max(a.c0, Math.min(C, a.c1 + ar[1])) })); return; }
        const focusCell = (r: number, c: number) => { const td = liveEl({ sh: tb.id, cell: [r, c] }); if (!td) return; setCellRng(null); td.focus(); const k = document.createRange(); k.selectNodeContents(td.querySelector('.rt-p:last-child') ?? td); k.collapse(false); const l = window.getSelection(); l?.removeAllRanges(); l?.addRange(k); };
        if (ar && !ctrl && !e.altKey) { done(); const [a, b] = [rg0.r0 + ar[0], rg0.c0 + ar[1]]; focusCell(Math.max(0, Math.min(tb.rows!.length - 1, a)), Math.max(0, Math.min(tb.rows![0].length - 1, b))); return; }
        if (!ctrl && !e.altKey && (e.key === 'Enter' || e.key === 'F2')) { done(); focusCell(rg0.r0, rg0.c0); return; }
        if (!ctrl && !e.altKey && (e.key.length === 1 || e.keyCode === 229)) { focusCell(rg0.r0, rg0.c0); return; } // gõ: chữ nối vào ô đầu vùng, không mất chữ cũ
      }
      if (ctrl && !e.altKey && !e.shiftKey && e.code === 'KeyC') { done(); copy(); return; }
      if (ctrl && !e.altKey && !e.shiftKey && e.code === 'KeyX') { done(); cut(); return; }
      if (ctrl && !e.altKey && !e.shiftKey && e.code === 'KeyV') { const t0 = Date.now(); setTimeout(() => { if (pasteAt.current < t0) void paste(); }, 150); return; }
      const inStage = view === 'normal' && paneRef.current === 'stage';
      const sh = objSel ? s.shapes.find((x) => x.id === objSel) : undefined;
      if (e.key === 'Escape') {
        if (painter) { setPainter(null); return; }
        if (drawIt) { done(); setDrawIt(null); return; }
        if (inStage && objSel) { done(); setObjSel(null); return; }
      }
      if (inStage && e.key === 'Enter' && objSel && !ctrl && !e.altKey && editObjText(objSel)) { done(); return; }
      // gõ khi đang chọn cả khung: vào sửa chữ, chữ mới nối vào cuối (không mất chữ cũ)
      if (inStage && objSel && !multiObj && !ctrl && !e.altKey && (e.key.length === 1 || e.keyCode === 229)) {
        if (isPh(objSel)) {
          const ed = editableIn(liveEl({ ph: objSel }));
          if (ed) { ed.focus(); const rg = document.createRange(); rg.selectNodeContents(ed.classList.contains('rt') ? ed.querySelector('.rt-p:last-child') ?? ed : ed); rg.collapse(false); const sl = window.getSelection(); sl?.removeAllRanges(); sl?.addRange(rg); return; }
        } else if (sh && e.key.length === 1 && typeInto(sh, e.key)) { done(); return; }
      }
      if (inStage && e.key === 'Tab' && !ctrl && !e.altKey) { done(); cycleObj(e.shiftKey ? -1 : 1); return; }
      if (inStage && ctrl && !e.altKey && !e.shiftKey && e.code === 'KeyA') { done(); pickObjs(objOrder()); return; }
      if (inStage && ctrl && !e.altKey && e.code === 'KeyG') { done(); if (e.shiftKey) ungroupObjs(); else groupObjs(); return; }
      if (inStage && selIds.length) {
        const ar = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key as 'ArrowLeft'];
        if (ar && e.altKey && !ctrl && !e.shiftKey && ar[0]) { done(); rotObjs(15 * ar[0]); return; }
        if (ar && !e.altKey) {
          done(); const d = ctrl ? 1 : 6;
          // Shift+mũi tên: đổi cỡ (phải/lên: lớn hơn); mũi tên: dịch hình (Ctrl: dịch từng điểm ảnh)
          patchBoxes(Object.fromEntries(selBoxes().map((b) => [b.id, e.shiftKey ? (ar[0] ? { w: Math.max(10, b.w + ar[0] * d) } : { h: Math.max(10, b.h - ar[1] * d) }) : { x: b.x + ar[0] * d, y: b.y + ar[1] * d }])));
          return;
        }
        if (e.key === 'Delete' || e.key === 'Backspace') { done(); delObjs(); return; }
      }
      if (inStage && sh) {
        if (ctrl && e.shiftKey && !e.altKey && e.code === 'BracketRight') { done(); arrange('fwd'); return; }
        if (ctrl && e.shiftKey && !e.altKey && e.code === 'BracketLeft') { done(); arrange('bwd'); return; }
        if (ctrl && !e.shiftKey && !e.altKey && e.code === 'KeyD') { done(); dupShapes(selShapes, 20); return; }
        if (ctrl && e.shiftKey && !e.altKey && e.code === 'KeyC') { done(); fmtClip.current = readShapeFmt(sh); notify('Đã sao chép định dạng (Ctrl+Shift+V để dán).'); return; }
        if (ctrl && e.shiftKey && !e.altKey && e.code === 'KeyV') { done(); if (fmtClip.current) patchSelShapes(fmtClip.current); else notify('Chưa sao chép định dạng (Ctrl+Shift+C).'); return; }
        if (ctrl && !e.shiftKey && !e.altKey && e.code === 'KeyK') { done(); setDlg('link'); return; }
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
  const bgMenu = (): MenuItem[] => [...colorItems((c) => { if (c) setSlideBg(c); }, { current: s.bgCss ?? master.bg }), { sep: true },
    { label: 'Áp dụng cho tất cả trang', onClick: bgToAll }, { label: 'Bỏ nền riêng của trang', disabled: !s.bgCss, onClick: () => setSlideBg('') }];
  const thumbMenuItems = (i: number): MenuItem[] => {
    const sl = slides[i]; if (!sl) return [];
    // màn cảm ứng không kéo thả được dải trang chiếu: dời trang (hoặc các trang đang chọn) bằng lệnh
    const mv = multi.size > 1 && multi.has(i) ? [...multi] : [i], mvLo = Math.min(...mv), mvHi = Math.max(...mv);
    return [
      { label: 'Cắt', shortcut: 'Ctrl+X', onClick: cut }, { label: 'Sao chép', shortcut: 'Ctrl+C', onClick: copy }, { label: 'Dán', shortcut: 'Ctrl+V', onClick: () => void paste() },
      { sep: true },
      { label: 'Trang mới', shortcut: 'Ctrl+M', onClick: () => newSlide() }, { label: 'Nhân bản trang chiếu', shortcut: 'Ctrl+D', onClick: dup }, { label: 'Xóa trang chiếu', shortcut: 'Delete', onClick: del },
      { label: 'Dời lên trước', icon: I16(ArrowUp), disabled: mvLo === 0, onClick: () => move(i, mvLo - 1) }, { label: 'Dời ra sau', icon: I16(ArrowDown), disabled: mvHi >= slides.length - 1, onClick: () => move(i, mvHi + 2) },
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
  const alignMenu = (): MenuItem[] => [
    { label: 'Căn trái', icon: I16(AlignHorizontalJustifyStart), onClick: () => alignObjs('left') }, { label: 'Căn giữa', icon: I16(AlignHorizontalJustifyCenter), onClick: () => alignObjs('center') }, { label: 'Căn phải', icon: I16(AlignHorizontalJustifyEnd), onClick: () => alignObjs('right') },
    { sep: true },
    { label: 'Căn trên', icon: I16(AlignVerticalJustifyStart), onClick: () => alignObjs('top') }, { label: 'Căn chính giữa theo chiều dọc', icon: I16(AlignVerticalJustifyCenter), onClick: () => alignObjs('middle') }, { label: 'Căn dưới', icon: I16(AlignVerticalJustifyEnd), onClick: () => alignObjs('bottom') },
    { sep: true },
    { label: 'Dàn đều ngang', icon: I16(AlignHorizontalSpaceAround), onClick: () => alignObjs('dh') }, { label: 'Dàn đều dọc', icon: I16(AlignVerticalSpaceAround), onClick: () => alignObjs('dv') },
    { sep: true },
    { label: 'Căn theo trang chiếu', checked: alignSlide, onClick: () => setAlignSlide(true) }, { label: 'Căn theo các đối tượng đang chọn', checked: !alignSlide, onClick: () => setAlignSlide(false) },
  ];
  const rotMenu = (): MenuItem[] => [
    { label: 'Xoay phải 90°', icon: I16(RotateCw), onClick: () => rotObjs(90) }, { label: 'Xoay trái 90°', icon: I16(RotateCcwSquare), onClick: () => rotObjs(-90) },
    { label: 'Lật dọc', icon: I16(FlipVertical2), onClick: () => flipObjs('flipV') }, { label: 'Lật ngang', icon: I16(FlipHorizontal2), onClick: () => flipObjs('flipH') },
    { label: 'Bỏ xoay và lật', onClick: () => patchSelShapes({ rot: undefined, flipH: undefined, flipV: undefined }) },
  ];
  const arrangeMenu = (): MenuItem[] => [
    { label: 'Đưa lên trên cùng', icon: I16(BringToFront), onClick: () => arrange('front') }, { label: 'Đưa lên một lớp', icon: I16(ArrowUp), onClick: () => arrange('fwd') }, { label: 'Đưa xuống một lớp', icon: I16(ArrowDown), onClick: () => arrange('bwd') }, { label: 'Đưa xuống dưới cùng', icon: I16(SendToBack), onClick: () => arrange('back') },
    { sep: true },
    { label: 'Nhóm', icon: I16(Group), shortcut: 'Ctrl+G', disabled: selShapes.length < 2, onClick: groupObjs }, { label: 'Bỏ nhóm', icon: I16(Ungroup), shortcut: 'Ctrl+Shift+G', disabled: !selShapes.some((x) => x.kids), onClick: ungroupObjs },
    { sep: true },
    { label: 'Căn', icon: I16(AlignHorizontalJustifyStart), sub: alignMenu }, { label: 'Xoay', icon: I16(RotateCw), sub: rotMenu },
    ...(lineSel.length ? [{ sep: true } as MenuItem, ...lineMenu()] : []),
    { sep: true }, { label: 'Ngăn Chọn…', icon: I16(Layers), onClick: () => { setCmtPane(false); setSelPane(true); } },
  ];
  /** hình vẽ đang chọn (không gồm bảng, biểu đồ, ảnh, phương tiện) → thẻ Định dạng hình và bảng chuột phải dùng chung */
  const isDrawn = (x: Shape): boolean => (x.kids ? x.kids.some(isDrawn) : !['table', 'chart', 'image', 'keep'].includes(x.kind) && !x.media && !x.lost);
  const drawn = selShapes.filter(isDrawn);
  const patchDrawn = (fn: (x: Shape) => Partial<Shape> | null) => patchShapes(Object.fromEntries(drawn.flatMap((x) => { const p = fn(x); return p ? [[x.id, p]] : []; })));
  const shpHost = (): ShapeHost | null => {
    const a = drawn.find((x) => x.id === objSel) ?? drawn[0]; if (!a || view !== 'normal') return null;
    const richOf = (x: Shape) => shapeRichOf(x) ?? (x.text ? richOfPlain(x.text, shBase(x)).rich : undefined), H2P = { left: 'l', center: 'ctr', right: 'r', justify: 'just' } as const;
    const h = hostOf([a, ...drawn.filter((x) => x !== a)], (fn) => patchDrawn((x) => { const p = fn(x); return p && 'prst' in p && x.kind === 'text' && !x.rich && x.text ? { ...p, rich: richOf(x) } : p; }), richOf, {
      w: cmOf(a.w), h: cmOf(a.h),
      editText: () => editObjText(a.id), dropText: () => patchDrawn((x) => { const r = !x.kids && richOf(x); return r ? { text: undefined, rich: { ...r, paras: r.paras.slice(0, 1).map((k) => ({ ...k, runs: [] })) } } : null; }),
      textColor: setFontColor, textV: anchorText, textH: (v) => alignPara(H2P[v]),
      smart: selShapes.length === 1 && selShapes[0].kids && smartOf(selShapes[0].name) ? () => setSmart({ sh: selShapes[0] }) : undefined,
      insert: addPrst, textBox: addShape('text'), order: arrange, list: () => { setCmtPane(false); setSelPane(true); }, align: alignMenu, groups: () => arrangeMenu().slice(5, 7), rot: rotMenu,
      setCm, sizeDlg: () => setShpDlg('size'), del: delObjs, cut, copy,
      askPct: (cur, ok) => void askNumber('Độ trong suốt', '%', cur, 100, ok), gradDlg: () => setShpDlg('grad'), pickImage: () => shpImg.current?.click(),
    });
    return selShapes.length > 1 ? { ...h, many: true } : h;
  };
  const stageMenu = (e: React.MouseEvent) => {
    const t = e.target as HTMLElement;
    if (t.closest('textarea, input') && window.getSelection()?.toString()) return; // giữ menu sửa chữ của hệ thống khi đang chọn chữ
    // Android tắt menu nổi của hệ thống, chạm giữ luôn chọn sẵn một từ → trên cảm ứng vẫn mở menu này để có Cắt, Sao chép, Dán
    if (t.closest('[contenteditable="true"]') && window.getSelection()?.toString() && currentFormFactor() === 'desktop') return;
    e.preventDefault();
    const sh = s.shapes.find((x) => x.id === objSel);
    const ph = isPh(objSel) ? objSel : null;
    const h = sh && isDrawn(sh) ? shpHost() : null;
    if (sh && h) {
      const typing = !!t.closest('[contenteditable="true"]');
      return setCtxMenu({ x: e.clientX, y: e.clientY, items: shapeCtx(h, [
        ...(typing ? [{ label: 'Dán', shortcut: 'Ctrl+V', onClick: () => void paste() }] : []),
        ...(h.many ? [] : [{ label: 'Căn hình', icon: I16(AlignHorizontalJustifyStart), sub: alignMenu }]),
        ...(lineSel.length ? [{ sep: true } as MenuItem, ...lineMenu()] : []),
        { sep: true },
        ...(h.line || sh.kids ? [] : [{ label: 'Kiểu nhanh', icon: I16(Palette), sub: QUICK.map((q) => ({ label: q[0], icon: <i className="qs-sw" style={{ background: q[1], borderColor: q[2] }} />, onClick: () => quickStyle(q) })) }]),
        { label: sh.href ? 'Sửa liên kết…' : 'Liên kết…', icon: I16(Link2), shortcut: 'Ctrl+K', onClick: () => setDlg('link') },
        ...(sh.href ? [{ label: 'Bỏ liên kết', onClick: () => patchShape(sh.id, { href: undefined }) }] : []),
        { label: sh.hidden ? 'Hiện hình' : 'Ẩn hình', icon: I16(sh.hidden ? Eye : EyeOff), onClick: () => patchSelShapes({ hidden: !sh.hidden || undefined }) },
        { label: 'Nhận xét mới', onClick: () => { setSelPane(false); setCmtPane(true); setCmtFocus('new'); } }, { sep: true },
      ]) });
    }
    const items: MenuItem[] = [
      ...(sh || ph ? [{ label: 'Cắt', shortcut: 'Ctrl+X', onClick: cut }, { label: 'Sao chép', shortcut: 'Ctrl+C', onClick: copy }] : []), { label: 'Dán', shortcut: 'Ctrl+V', onClick: () => void paste() },
      { sep: true },
    ];
    const comment = { label: 'Nhận xét mới', onClick: () => { setSelPane(false); setCmtPane(true); setCmtFocus('new'); } };
    if (sh?.lost) items.push({ label: sh.lost.type === 'video' ? 'Chọn lại tệp video…' : 'Chọn lại tệp âm thanh…', icon: I16(Film), onClick: () => relinkMedia(sh) }, { sep: true });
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
    if (lineSel.length) items.push(...lineMenu(), { sep: true });
    // chuột phải trong bảng: chỉ lệnh của ô, hàng, cột; bấm vào khung bảng: lệnh của cả bảng
    if (sh?.kind === 'table' && (t.closest('.sl-tbl td') || rngOf(sh))) {
      const at = t.closest<HTMLElement>('td[data-rc]')?.dataset.rc?.split(',').map(Number), n = rngOf(sh); if (at && !n) setCellSel({ id: sh.id, r: at[0], c: at[1] });
      items.push(
        ...(n ? [{ label: 'Xóa nội dung ô', icon: I16(Eraser), shortcut: 'Delete', onClick: () => patchShape(sh.id, clearCells(sh, cellsOf(sh, n))) }] : []),
        { label: 'Tô nền ô', icon: I16(PaintBucket), sub: colorMenu((c) => fillCells(sh, c), cellFillNow(sh), 'Không tô màu'), subCols: 10 },
        { label: 'Căn chữ theo chiều dọc', icon: I16(AlignVerticalJustifyCenter), sub: alignTextMenu },
        { sep: true },
        { label: 'Chèn', icon: I16(Rows3), sub: [{ label: 'Chèn hàng trên', icon: I16(Rows3), onClick: () => tableOpRef.current('rowAbove') }, { label: 'Chèn hàng dưới', icon: I16(Rows3), onClick: () => tableOpRef.current('rowBelow') }, { label: 'Chèn cột trái', icon: I16(Columns3), onClick: () => tableOpRef.current('colLeft') }, { label: 'Chèn cột phải', icon: I16(Columns3), onClick: () => tableOpRef.current('colRight') }] },
        { label: 'Xóa hàng', icon: I16(Trash2), onClick: () => tableOpRef.current('delRow') }, { label: 'Xóa cột', icon: I16(Trash2), onClick: () => tableOpRef.current('delCol') },
        { label: 'Chọn', icon: I16(MousePointer2), sub: () => pickMenu(sh) },
        { sep: true }, { label: 'Xóa bảng', icon: I16(Trash2), onClick: delObjs }, comment,
      );
      return setCtxMenu({ x: e.clientX, y: e.clientY, items });
    }
    if (sh) {
      items.push(
        ...(multiObj || sh.kids ? [{ label: 'Nhóm', icon: I16(Group), shortcut: 'Ctrl+G', disabled: selShapes.length < 2, onClick: groupObjs }, { label: 'Bỏ nhóm', icon: I16(Ungroup), shortcut: 'Ctrl+Shift+G', disabled: !selShapes.some((x) => x.kids), onClick: ungroupObjs }] : []),
        { label: 'Đưa lên trước', icon: I16(BringToFront), sub: [{ label: 'Đưa lên trên cùng', onClick: () => arrange('front') }, { label: 'Đưa lên một lớp', shortcut: 'Ctrl+Shift+]', onClick: () => arrange('fwd') }] },
        { label: 'Đưa ra sau', icon: I16(SendToBack), sub: [{ label: 'Đưa xuống dưới cùng', onClick: () => arrange('back') }, { label: 'Đưa xuống một lớp', shortcut: 'Ctrl+Shift+[', onClick: () => arrange('bwd') }] },
        { sep: true },
        { label: sh.href ? 'Sửa liên kết…' : 'Liên kết…', icon: I16(Link2), shortcut: 'Ctrl+K', onClick: () => setDlg('link') },
        ...(sh.href ? [{ label: 'Bỏ liên kết', onClick: () => patchShape(sh.id, { href: undefined }) }] : []),
        ...(sh.kind === 'table' || sh.kind === 'chart' ? [] : [{ label: 'Xoay', icon: I16(RotateCw), sub: rotMenu }]),
        { label: 'Căn', icon: I16(AlignHorizontalJustifyStart), sub: alignMenu },
        { sep: true },
        { label: sh.hidden ? 'Hiện hình' : 'Ẩn hình', icon: I16(sh.hidden ? Eye : EyeOff), onClick: () => patchSelShapes({ hidden: !sh.hidden || undefined }) },
        { label: sh.media ? (sh.media.type === 'video' ? 'Xóa video' : 'Xóa âm thanh') : 'Xóa hình', icon: I16(Trash2), shortcut: 'Delete', onClick: delObjs },
        comment,
      );
    } else {
      // ô chữ có sẵn của bố cục: chỉ lệnh của ô chữ; chỗ trống của trang: chỉ lệnh của trang
      if (ph) items.push(
        { label: 'Sửa văn bản', icon: I16(TextCursor), shortcut: 'Enter', onClick: () => editObjText(ph) },
        { label: 'Dấu đầu dòng', icon: I16(List), onClick: () => bullets('ul') }, { label: 'Đánh số', icon: I16(ListOrdered), onClick: () => bullets('ol') },
        { sep: true }, comment,
      );
      else items.push(
        { label: 'Bố cục', icon: I16(LayoutTemplate), sub: layoutMenu },
        { label: 'Đặt lại trang chiếu', icon: I16(RotateCcw), onClick: resetSlide },
        { sep: true },
        { label: 'Lưới và đường căn', icon: I16(Grid3x3), sub: () => [{ label: 'Lưới', checked: grid, keepOpen: true, onClick: () => setGrid((v) => !v) }, { label: 'Đường căn', checked: guides, keepOpen: true, onClick: () => setGuides((v) => !v) }] },
        { label: 'Định dạng nền', icon: I16(PaintBucket), sub: bgMenu, subCols: 10 },
        { sep: true },
        { label: 'Trang mới', shortcut: 'Ctrl+M', onClick: () => newSlide() }, { label: 'Nhân bản trang chiếu', shortcut: 'Ctrl+D', onClick: dup }, { label: 'Xóa trang chiếu', onClick: del },
        comment,
      );
    }
    setCtxMenu({ x: e.clientX, y: e.clientY, items });
  };
  const shape = s.shapes.find((x) => x.id === objSel);
  const layoutMenu = (): MenuItem[] => layouts.map((l) => ({ label: l.name, icon: layIcon(l), checked: l.id === s.layout, onClick: () => patchSel((x) => changeLayout(x, layoutOf(x), l, ptPxNow(), emptyRich(l))) }));
  const newMenu = (): MenuItem[] => [{ header: true, label: 'Chọn bố cục' }, ...layouts.map((l) => ({ label: l.name, icon: layIcon(l), onClick: () => newSlide(l.id) }))];
  const sectionMenu = (): MenuItem[] => [
    { label: 'Thêm phần', onClick: () => { setNameInput('Phần không tên'); setDlg('secAdd'); } },
    { label: 'Đổi tên phần', disabled: secStart < 0, onClick: () => { setNameInput(slides[secStart].section ?? ''); setDlg('secRename'); } },
    { label: 'Xóa phần (giữ trang chiếu)', disabled: secStart < 0, onClick: () => patch({ section: undefined }, secStart) },
    { label: 'Xóa phần và trang chiếu', disabled: secStart < 0, onClick: () => { const [a, b] = sectionRange(secStart); if (b - a >= slides.length) return notify('Không thể xóa toàn bộ trang chiếu.'); setSlides(relink(slides, slides.filter((_, k) => k < a || k >= b))); setCur(Math.min(slides.length - (b - a) - 1, a)); } },
    { sep: true },
    { label: 'Di chuyển phần lên', disabled: secStart <= 0, onClick: () => moveSection(-1) },
    { label: 'Di chuyển phần xuống', disabled: secStart < 0, onClick: () => moveSection(1) },
    { sep: true },
    { label: 'Thu gọn tất cả', onClick: () => setCollapsed(new Set(slides.filter((x) => x.section).map((x) => x.id))) },
    { label: 'Mở rộng tất cả', onClick: () => setCollapsed(new Set()) },
  ];
  const colorMenu = (apply: (c: string) => void, current: string, none?: string) => () => colorItems(apply, { current, none });
  const fx = (cls: AnimClass) => EFFECTS[cls].map((e) => ({ label: '★ ' + e, style: { color: CLS_COLOR[cls], fontWeight: 600, padding: '6px 4px', display: 'block' }, active: curAnim?.effect === e && curAnim?.target === target, onClick: () => setEffect(cls, e) }));
  const addFxMenu = (): MenuItem[] => (['in', 'em', 'out'] as AnimClass[]).flatMap((c): MenuItem[] => [{ header: true, label: CLS_LABEL[c] }, ...EFFECTS[c].map((e) => ({ label: e, icon: fxStar(CLS_COLOR[c]), onClick: () => setEffect(c, e, true) }))]);
  const themeGallery = (width: number) => ({ type: 'gallery' as const, width, entries: THEMES.map((t) => ({ label: t.name, active: t.m.bg === master.bg && t.m.accent === master.accent, style: { background: t.m.bg, color: t.m.titleColor, fontFamily: t.m.titleFont, borderBottom: `4px solid ${t.m.accent}`, padding: '10px 6px', display: 'block' }, onClick: () => applyTheme(t.m) })) });

  /* ô phông/cỡ của Ribbon theo định dạng hiện hành; danh sách cỡ chữ như PowerPoint */
  const fontVal = curFmt?.font ?? (objSel ? '' : master.bodyFont);
  const fontOpts = fontList.includes(fontVal) ? fontList : [fontVal, ...fontList];
  const sizeVal = curFmt && curFmt.sz > 0 ? fmtSize(curFmt.sz) : '';
  const sizeOpts = [...(sizeVal && !PPT_SIZES.map(fmtSize).includes(sizeVal) ? [sizeVal] : !sizeVal ? [''] : []), ...PPT_SIZES.map(fmtSize)];
  const curPara = (): Para | undefined => {
    const id = objSel; if (!id) return undefined;
    const sh = isPh(id) ? undefined : s.shapes.find((x) => x.id === id);
    const r = isPh(id) ? phRichOf(s, id, lay) : sh?.kind === 'table' ? richOfObj(id)[0] : sh ? shapeRichOf(sh) : undefined;
    return r?.paras[textSelOn() ? Math.min(stageSel.current!.a[0], r.paras.length - 1) : 0];
  };
  const lineSpacingMenu = (): MenuItem[] => {
    const p = curPara(); const cur = p?.ln?.pct ?? (p?.ln ? 0 : 1);
    return ['1,0', '1,5', '2,0', '2,5', '3,0'].map((v) => ({ label: v, checked: Math.abs(cur - parse(v)) < 0.01, onClick: () => lineSpacing(parse(v)) }));
  };
  const alignTextMenu = (): MenuItem[] => {
    const id = objSel; const sh = id && !isPh(id) ? s.shapes.find((x) => x.id === id) : undefined;
    const r = isPh(id) ? phRichOf(s, id, lay) : sh ? shapeRichOf(sh) : undefined;
    const an = sh?.kind === 'table' ? (cellsNow(sh) ?? cellsOf(sh)).map(([y, x]) => sh.cellFmt?.[y]?.[x]?.anchor ?? (sh.cellFmt && !sh.over ? 't' : 'ctr')) : null;
    const cur = an ? (an.every((v) => v === an[0]) ? an[0] : '') : r?.anchor ?? (sh ? (sh.kind === 'text' ? 't' : 'ctr') : 't');
    return [
      { label: 'Trên', icon: <AlignVerticalJustifyStart size={16} />, checked: cur === 't', onClick: () => anchorText('t') },
      { label: 'Giữa', icon: <AlignVerticalJustifyCenter size={16} />, checked: cur === 'ctr', onClick: () => anchorText('ctr') },
      { label: 'Dưới', icon: <AlignVerticalJustifyEnd size={16} />, checked: cur === 'b', onClick: () => anchorText('b') },
    ];
  };

  /** ô nhập Cao, Rộng (cm) cho mọi hình đang chọn; ảnh giữ tỉ lệ */
  const cmPx = slideSize.w / ((slideSize.cx ?? DEFAULT_CX) / 360000);
  const cmOf = (px: number) => (px / cmPx).toFixed(2).replace('.', ',');
  const setCm = (d: 'w' | 'h', v: string) => { const n = parse(v.replace(/[^\d,.]/g, '')); if (!(n > 0 && n <= 200)) return notify('Nhập số đo từ 0,01 đến 200 cm.'); const px = Math.max(1, +(n * cmPx).toFixed(2)); patchSelShapes((x) => (x.kind === 'image' ? { w: d === 'w' ? px : Math.round((x.w * px) / x.h), h: d === 'h' ? px : Math.round((x.h * px) / x.w) } : { [d]: px })); };
  const sizeGroup = (x: Shape): Tab['groups'][number] => ({ id: 'size', label: 'Kích thước', items: [stack([{ id: 'h', label: 'Cao', size: 'input', width: 58, value: cmOf(x.h), tip: 'Chiều cao (cm)', onChange: (v) => setCm('h', v) }], [{ id: 'w', label: 'Rộng', size: 'input', width: 58, value: cmOf(x.w), tip: 'Chiều rộng (cm)', onChange: (v) => setCm('w', v) }])] });

  const tabs: Tab[] = [];
  if (view === 'master') {
    tabs.push({ id: 'master', label: 'Slide Master', keytip: 'M', contextual: true, groups: [
      { id: 'edit', label: 'Sửa mẫu', items: [big({ id: 'inslayout', label: 'Chèn bố cục', icon: LayoutPanelTop, onClick: insertLayout }), stack(
        [sm({ id: 'duplayout', label: 'Nhân bản bố cục', icon: CopyPlus, disabled: isMaster, onClick: () => { const id = 'custom-' + uid(); setLayouts((ls) => [...ls, { ...structuredClone(editing), id, from: editing.from ?? editing.id, kind: 'custom', name: editing.name + ' (bản sao)' }]); setMasterSel(id); } })],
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
      { id: 'clip', label: 'Bộ nhớ tạm', items: [big({ id: 'paste', label: 'Dán', icon: ClipboardPaste, shortcut: 'Ctrl+V', onClick: () => void paste() }), stack([sm({ id: 'cut', label: 'Cắt', icon: Scissors, shortcut: 'Ctrl+X', onClick: cut })], [sm({ id: 'copy', label: 'Sao chép', icon: Copy, shortcut: 'Ctrl+C', onClick: copy })], [sm({ id: 'fp', label: 'Chép định dạng', icon: Paintbrush, active: !!fmtPainter, tip: 'Chép định dạng hình – bấm một lần: áp dụng một lần; bấm đúp: chép hàng loạt. Bấm lại nút, Esc hoặc phím bất kỳ để dừng', onClick: copyFormat, onDoubleClick: copyFormatSticky })])] },
      { id: 'slides', label: 'Trang chiếu', items: [big({ id: 'new', label: 'Trang mới', icon: Plus, shortcut: 'Ctrl+M', onClick: () => newSlide(), menu: newMenu }), stack(
        [sm({ id: 'layout', label: 'Bố cục', icon: LayoutTemplate, menu: layoutMenu })],
        [sm({ id: 'reset', label: 'Đặt lại', icon: RotateCcw, tip: 'Đặt lại vị trí, cỡ và định dạng chỗ giữ chỗ về mặc định của bố cục', onClick: resetSlide })],
        [sm({ id: 'section', label: 'Phần', icon: FolderPlus, menu: sectionMenu })],
      ), stack([sm({ id: 'dup', label: 'Nhân bản', icon: CopyPlus, shortcut: 'Ctrl+D', onClick: dup })], [sm({ id: 'del', label: 'Xóa trang', icon: Trash2, onClick: del })])] },
      { id: 'font', label: 'Phông chữ', items: [stack(
        [sel({ id: 'fn', label: 'Phông', options: fontOpts, value: fontVal, width: 110, onChange: setFontName }), sel({ id: 'fs', label: 'Cỡ phông', edit: true, tip: 'Cỡ phông – chọn trong danh sách hoặc gõ số rồi Enter', options: sizeOpts, value: sizeVal, width: 56, onChange: setFontSize }),
          ic({ id: 'grow', label: 'Tăng cỡ phông', icon: AArrowUp, shortcut: 'Ctrl+Shift+>', onClick: () => growFont(1) }), ic({ id: 'shrink', label: 'Giảm cỡ phông', icon: AArrowDown, shortcut: 'Ctrl+Shift+<', onClick: () => growFont(-1) })],
        [ic({ id: 'b', label: 'Đậm', icon: Bold, shortcut: 'Ctrl+B', active: !!curFmt?.b, onClick: () => toggleRun('b') }), ic({ id: 'i', label: 'Nghiêng', icon: Italic, shortcut: 'Ctrl+I', active: !!curFmt?.i, onClick: () => toggleRun('i') }),
          ic({ id: 'u', label: 'Gạch chân', icon: Underline, shortcut: 'Ctrl+U', active: !!curFmt?.u, onClick: () => toggleRun('u') }), ic({ id: 'st', label: 'Gạch ngang chữ', icon: Strikethrough, active: !!curFmt?.st, onClick: () => toggleRun('strike') }),
          ic({ id: 'clrf', label: 'Xóa mọi định dạng', icon: RemoveFormatting, shortcut: 'Ctrl+Space', onClick: clearCharFmt }),
          ic({ id: 'fc', label: 'Màu phông', icon: FontColorIcon, swatch: lastFc, onClick: () => setFontColor(lastFc), menu: () => colorItems((c) => { if (c) setLastFc(c); setFontColor(c); }, { current: lastFc }), menuCols: 10 })],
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
      ), stack([sm({ id: 'arr', label: pick('Sắp xếp', 'Arrange'), icon: Layers, menu: arrangeMenu })], [sm({ id: 'qs', label: 'Kiểu nhanh', icon: Palette, menu: QUICK.map((q) => ({ label: q[0], icon: <i className="qs-sw" style={{ background: q[1], borderColor: q[2] }} />, onClick: () => quickStyle(q) })) })])] },
      { id: 'edit', label: 'Chỉnh sửa', items: [stack([sm({ id: 'find', label: 'Tìm', icon: Search, shortcut: 'Ctrl+F', onClick: () => setDlg('find') })], [sm({ id: 'rep', label: 'Thay thế', icon: Replace, shortcut: 'Ctrl+H', onClick: () => setDlg('find') })], [sm({ id: 'sel', label: 'Ngăn Chọn', icon: MousePointer2, active: selPane, onClick: () => { setCmtPane(false); setSelPane((v) => !v); } })])] },
    ] },
    { id: 'insert', label: 'Chèn', keytip: 'N', groups: [
      { id: 'sl', label: 'Trang chiếu', items: [big({ id: 'new2', label: 'Trang mới', icon: Plus, onClick: () => newSlide(), menu: newMenu })] },
      { id: 'tables', label: 'Bảng', items: [big({ id: 'table', label: 'Bảng', icon: Table, onClick: () => setDlg('table'), menu: [{ header: true, label: 'Chèn nhanh' }, ...[[2, 3], [3, 3], [3, 4], [4, 4], [5, 4], [6, 5]].map(([r, c]) => ({ label: `Bảng ${r} × ${c}`, icon: tableIcon(c, r), onClick: () => insertTable(r, c) })), { sep: true }, { label: 'Chèn bảng…', onClick: () => setDlg('table') }] })] },
      { id: 'img', label: 'Hình ảnh', items: [big({ id: 'pic', label: 'Ảnh', icon: Image, onClick: () => { picPh.current = null; picInput.current?.click(); } })] },
      { id: 'ill', label: 'Minh họa', items: [stack([sm({ id: 'shapes', label: 'Hình khối', icon: RectangleHorizontal, tip: 'Chèn hình có sẵn: hình cơ bản, mũi tên, sơ đồ, chú thích, đường kẻ', menuCols: 8, menu: shapeMenu })], [sm({ id: 'chart', label: 'Biểu đồ', icon: ChartColumn, onClick: () => setChartEdit({}) })]), big({ id: 'smart', label: 'SmartArt', icon: Workflow, tip: 'Chèn sơ đồ dựng sẵn: danh sách, quy trình, chu trình, sơ đồ tổ chức, ma trận, dòng thời gian', onClick: () => setSmart({}) }), big({ id: 'shot', label: 'Chụp màn hình', icon: Camera, tip: 'Chèn ảnh của một cửa sổ đang mở hoặc một vùng màn hình', onClick: () => setShot(underButton()) })] },
      { id: 'links', label: 'Liên kết', items: [big({ id: 'link', label: 'Liên kết', icon: Link2, shortcut: 'Ctrl+K', onClick: () => (curShape() ? setDlg('link') : notify('Chọn một hình hoặc ảnh để gắn liên kết.')) })] },
      { id: 'txt', label: 'Văn bản', items: [big({ id: 'tbox', label: 'Hộp văn bản', icon: Type, onClick: addShape('text'), menu: () => textBoxMenu(addPrst) }), big({ id: 'wordart', label: 'Chữ nghệ thuật', icon: WandSparkles, tip: 'Chèn chữ trang trí: viền chữ, tô chuyển sắc, bóng', menuCols: 5, menu: () => wordArtMenu(insertWordArt, slideAcc())() }), stack(
        [sm({ id: 'hf', label: 'Đầu trang và chân trang', icon: Frame, onClick: () => setDlg('hf') })],
        [sm({ id: 'dt', label: 'Ngày và giờ', icon: Calendar, onClick: () => setDlg('hf') })],
        [sm({ id: 'sn', label: 'Số trang chiếu', icon: Hash, onClick: () => setDlg('hf') })],
      )] },
      { id: 'sym', label: 'Ký hiệu', items: [big({ id: 'symbol', label: 'Ký hiệu', icon: Omega, onClick: () => setSymbol(true) })] },
      { id: 'media', label: 'Phương tiện', items: [
        big({ id: 'video', label: 'Video', icon: Film, tip: 'Chèn video vào trang chiếu (MP4, MOV, WebM…)', menu: [{ label: 'Video trên máy tính này…', icon: I16(Film), onClick: () => { relinkId.current = null; videoInput.current?.click(); } }] }),
        big({ id: 'audio', label: 'Âm thanh', icon: Music, tip: 'Chèn âm thanh vào trang chiếu (MP3, M4A, WAV…)', menu: [{ label: 'Âm thanh trên máy tính này…', icon: I16(Music), onClick: () => { relinkId.current = null; audioInput.current?.click(); } }] }),
      ] },
    ] },
    { id: 'design', label: 'Thiết kế', keytip: 'G', groups: [
      { id: 'themes', label: 'Chủ đề', items: [themeGallery(380)] },
      { id: 'cust', label: 'Tùy chỉnh', items: [big({ id: 'size', label: 'Kích thước trang chiếu', icon: Monitor, onClick: () => setDlg('size'), menu: [...SIZE_PRESETS.map((p) => ({ label: p.name, checked: sameSize(p, slideSize), onClick: () => applySize({ w: p.w, h: p.h, cx: p.cx }, true) })), { sep: true }, { label: 'Kích thước tùy chỉnh…', onClick: () => setDlg('size') }] }), big({ id: 'bg', label: 'Định dạng nền', icon: PaintBucket, menu: bgMenu, menuCols: 10 }), big({ id: 'gomaster', label: 'Slide Master', icon: LayoutTemplate, onClick: enterMaster })] },
    ] },
    { id: 'trans', label: 'Chuyển tiếp', keytip: 'K', groups: [
      { id: 'prev', label: 'Xem trước', items: [big({ id: 'trprev', label: 'Xem trước', icon: Play, onClick: () => setTrKey(Date.now()) })] },
      { id: 'tr', label: 'Chuyển tiếp tới trang này', items: [{ type: 'gallery', width: 400, entries: TRANSITIONS.map((t) => ({ label: t, active: s.transition.type === t, onClick: () => { patchSel((x) => ({ transition: { ...x.transition, type: t } })); setTrKey(Date.now()); } })) }, big({ id: 'tropt', label: 'Tùy chọn hiệu ứng', icon: Settings2, menu: () => DIRS.map(([d, l]) => ({ label: l, checked: s.transition.dir === d, onClick: () => { patchSel((x) => ({ transition: { ...x.transition, dir: d } })); setTrKey(Date.now()); } })) })] },
      { id: 'timing', label: 'Thời gian', items: [stack(
        [sel({ id: 'trdur', label: 'Thời lượng (giây)', options: DURS.slice(1), value: num(s.transition.dur), width: 70, onChange: (v) => patchSel((x) => ({ transition: { ...x.transition, dur: parse(v) } })) })],
        [sm({ id: 'all', label: 'Áp dụng cho tất cả', icon: Copy, onClick: () => { setSlides((ss) => ss.map((x) => ({ ...x, transition: { ...s.transition } }))); notify('Đã áp dụng chuyển tiếp cho tất cả trang chiếu'); } })],
      ), stack(
        [sm({ id: 'onclick', label: 'Khi bấm chuột', icon: MousePointerClick, active: s.transition.onClick, onClick: () => patchSel((x) => ({ transition: { ...x.transition, onClick: !x.transition.onClick } })) })],
        [sel({ id: 'after', label: 'Tự chuyển sau (giây)', options: s.transition.after == null || AFTERS.includes(String(s.transition.after)) ? AFTERS : [...AFTERS, String(s.transition.after)], value: s.transition.after == null ? 'Không' : String(s.transition.after), width: 70, onChange: (v) => patchSel((x) => ({ transition: { ...x.transition, after: v === 'Không' ? null : +v } })) })],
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
    { id: 'show', label: pick('Trình chiếu', 'Slide Show'), keytip: 'S', groups: [
      { id: 'start', label: 'Bắt đầu trình chiếu', items: [big({ id: 'begin', label: 'Từ đầu', icon: Play, shortcut: 'F5', onClick: () => setShow({ i: 0, presenter: false }) }), big({ id: 'cur', label: 'Từ trang hiện tại', icon: Presentation, shortcut: 'Shift+F5', onClick: () => setShow({ i: cur, presenter: false }) }), big({ id: 'custom', label: 'Trình chiếu tùy chỉnh', icon: Repeat, tip: 'Chiếu một số trang của bài theo thứ tự riêng, bài gốc giữ nguyên', onClick: () => setDlg('custom'), menu: () => [...shows.map((c) => ({ label: rawA(c.name)!, icon: null, disabled: !orderOf(c, slides).length, onClick: () => playShow(c) })), ...(shows.length ? [{ sep: true } as MenuItem] : []), { label: 'Quản lý các bản trình chiếu…', icon: I16(Repeat), onClick: () => setDlg('custom') }] })] },
      { id: 'setup', label: 'Thiết lập', items: [big({ id: 'setupdlg', label: 'Thiết lập trình chiếu', icon: Settings2, onClick: () => setDlg('setup') }), stack(
        [sm({ id: 'hide', label: s.hidden ? 'Hiện trang' : 'Ẩn trang', icon: Eye, active: !!s.hidden, onClick: () => { const v = !s.hidden; patchSel(() => ({ hidden: v })); } })],
        [sm({ id: 'rehearse', label: 'Diễn tập thời gian', icon: Timer, tip: 'Trình chiếu thử và đo thời gian từng trang, xong có thể lưu để tự chuyển trang', onClick: () => setShow({ i: 0, presenter: false, rehearse: true }) })],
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
      ...(touchUi ? [{ id: 'imm', label: 'Đắm chìm', items: [big({ id: 'focus', label: 'Tập trung', icon: Focus, tip: 'Chỉ còn trang chiếu để xem và trình bày: vuốt để chuyển trang, chụm hai ngón để phóng', disabled: view === 'master', onClick: goZen })] }] : []),
      { id: 'master', label: 'Chế độ xem mẫu', items: [big({ id: 'sm', label: 'Slide Master', icon: LayoutTemplate, active: view === 'master', onClick: () => (view === 'master' ? closeMaster() : enterMaster()) })] },
      { id: 'showg', label: 'Hiển thị', items: [stack([sm({ id: 'grid', label: 'Đường lưới', icon: Grid3x3, active: grid, onClick: () => setGrid((v) => !v) })], [sm({ id: 'guides', label: 'Đường căn', icon: Crosshair, active: guides, onClick: () => setGuides((v) => !v) })]), stack([sm({ id: 'notesp', label: 'Ghi chú', icon: StickyNote, active: notesOn && view === 'normal', onClick: () => { if (view !== 'normal') { setView('normal'); setNotesOn(true); } else setNotesOn((v) => !v); } })], [sm({ id: 'selp', label: 'Ngăn Chọn', icon: Layers, active: selPane, onClick: () => { setCmtPane(false); setSelPane((v) => !v); } })])] },
      { id: 'win', label: 'Cửa sổ', items: [stack([splitCmd(sbsAll, link, splitDir, toggleSplit)], ...sbsRibbon({ ...sbsAll, self: link }).slice(0, 2)), stack(...sbsRibbon(sbsAll).slice(2))] },
    ] },
  );
  if (shape?.kind === 'table' && view !== 'master') {
    tabs.push({ id: 'tdesign', label: 'Thiết kế bảng', keytip: 'JT', contextual: true, groups: [
      { id: 'opt', label: 'Tùy chọn kiểu bảng', items: [stack([sm({ id: 'hdr', label: 'Hàng tiêu đề', icon: Rows3, active: !!shape.hdr, onClick: () => patchShape(shape.id, { hdr: !shape.hdr }) })], [sm({ id: 'tdel', label: 'Xóa bảng', icon: Trash2, onClick: () => { patch({ shapes: s.shapes.filter((x) => x.id !== shape.id) }); setObjSel(null); } })])] },
      { id: 'tstyles', label: 'Kiểu bảng', items: [{ type: 'gallery', width: 320, entries: QUICK.filter((q) => q[1] !== 'transparent').map((q) => ({ label: q[0], active: shape.fill === q[1], style: { background: q[1], color: q[3], border: `1px solid ${q[2]}`, padding: '4px 8px', fontSize: 12 }, onClick: () => patchShape(shape.id, { fill: q[1], stroke: q[2] === shape.stroke ? q[2] : q[2] }) })) }, stack(
        [sm({ id: 'tfill', label: 'Màu tiêu đề', icon: PaintBucket, swatch: shape.fill, menu: colorMenu((c) => patchShape(shape.id, { fill: c || 'transparent' }), shape.fill, 'Không tô màu'), menuCols: 10 })],
        [sm({ id: 'tline', label: 'Màu viền', icon: Frame, swatch: shape.stroke, menu: colorMenu((c) => { const l = cellsNow(shape); patchShape(shape.id, l ? lineCells(shape, l, c || 'transparent') : { stroke: c || 'transparent' }); }, shape.stroke, 'Không viền'), menuCols: 10 })],
        [sm({ id: 'tcell', label: 'Tô nền ô', icon: PaintBucket, swatch: cellFillNow(shape), tip: 'Tô nền các ô đang chọn; không chọn ô nào thì tô cả bảng', menu: colorMenu((c) => fillCells(shape, c), cellFillNow(shape), 'Không tô màu'), menuCols: 10 })],
      ), stack([sel({ id: 'tsz', label: 'Cỡ chữ', options: sizeOpts, value: sizeVal, width: 60, onChange: setFontSize })])] },
    ] }, { id: 'tlayout', label: 'Bố cục bảng', keytip: 'JL', contextual: true, groups: [
      { id: 'rc', label: 'Hàng và cột', items: [big({ id: 'tpick', label: 'Chọn', icon: MousePointer2, tip: 'Chọn ô, hàng, cột hoặc mọi ô của bảng', menu: () => pickMenu(shape) }), big({ id: 'rabove', label: 'Chèn hàng trên', icon: Rows3, onClick: () => tableOp('rowAbove') }), big({ id: 'rbelow', label: 'Chèn hàng dưới', icon: Rows3, onClick: () => tableOp('rowBelow') }), big({ id: 'cleft', label: 'Chèn cột trái', icon: Columns3, onClick: () => tableOp('colLeft') }), big({ id: 'cright', label: 'Chèn cột phải', icon: Columns3, onClick: () => tableOp('colRight') }), stack([sm({ id: 'drow', label: 'Xóa hàng', icon: Trash2, onClick: () => tableOp('delRow') })], [sm({ id: 'dcol', label: 'Xóa cột', icon: Trash2, onClick: () => tableOp('delCol') })])] },
      sizeGroup(shape),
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
      { id: 'marrange', label: pick('Sắp xếp', 'Arrange'), items: [stack([sm({ id: 'mfront', label: 'Đưa lên trước', icon: BringToFront, onClick: () => arrange('front') })], [sm({ id: 'mback', label: 'Đưa ra sau', icon: SendToBack, onClick: () => arrange('back') })], [sm({ id: 'mhide', label: shape.hidden ? 'Hiện hình' : 'Ẩn hình', icon: shape.hidden ? Eye : EyeOff, onClick: () => patchShape(shape.id, { hidden: !shape.hidden || undefined }) })])] },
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
  } else if (shape && isDrawn(shape) && shpHost()) {
    tabs.push(shapeTab(shpHost()!));
  } else if (shape && view !== 'master') {
    tabs.push({ id: 'shapefmt', label: 'Định dạng hình', keytip: 'JD', contextual: true, groups: [
      { id: 'ins', label: 'Chèn hình', items: [stack([ic({ id: 'r2', label: 'Hình chữ nhật', icon: RectangleHorizontal, onClick: addShape('rect') }), ic({ id: 'e2', label: 'Elip', icon: Circle, onClick: addShape('ellipse') }), ic({ id: 'a2', label: 'Mũi tên', icon: ArrowRight, onClick: addShape('arrow') })])] },
      { id: 'styles', label: 'Kiểu hình', items: [{ type: 'gallery', width: 300, entries: [['#fbeaf1', '#9D174D'], ['#e3f0f9', '#3C81B5'], ['#e6f4f1', '#0F766E'], ['#fef3c7', '#b45309'], ['#1e293b', '#1e293b']].map(([f, st]) => ({ label: 'Abc', style: { background: f, color: st, border: `2px solid ${st}`, padding: '8px 6px', display: 'block' }, onClick: () => patchSelShapes({ fill: f, stroke: st }) })) }] },
      { id: 'fill', label: 'Tô và viền', items: [stack([sm({ id: 'fillc', label: 'Màu tô', icon: PaintBucket, swatch: shape.fill, menu: colorMenu((c) => patchSelShapes({ fill: c || 'transparent' }), shape.fill, 'Không tô màu'), menuCols: 10 })], [sm({ id: 'line', label: 'Đường viền', icon: Frame, swatch: shape.stroke, menu: colorMenu((c) => patchSelShapes({ stroke: c || 'transparent' }), shape.stroke, 'Không viền'), menuCols: 10 })])] },
      { id: 'arrange', label: pick('Sắp xếp', 'Arrange'), items: [stack([sm({ id: 'front', label: 'Đưa lên trước', icon: BringToFront, onClick: () => arrange('front') })], [sm({ id: 'back', label: 'Đưa ra sau', icon: SendToBack, onClick: () => arrange('back') })], [sm({ id: 'delshape', label: 'Xóa hình', icon: Trash2, onClick: delObjs })]),
        stack([sm({ id: 'objalign', label: 'Căn', icon: AlignHorizontalJustifyStart, menu: alignMenu })], [sm({ id: 'objgroup', label: 'Nhóm', icon: Group, menu: () => arrangeMenu().slice(5, 7) })], [sm({ id: 'objrot', label: 'Xoay', icon: RotateCw, menu: rotMenu })])] },
      sizeGroup(shape),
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
        <span>{raw(x.section)}</span><small>({b - a})</small>
      </div>
    );
  };
  const dnd = (i: number) => ({
    draggable: true,
    onDragStart: (e: React.DragEvent) => { setDragFrom(i); e.dataTransfer.effectAllowed = 'move'; },
    onDragOver: (e: React.DragEvent) => { e.preventDefault(); },
    onDrop: (e: React.DragEvent) => {
      e.preventDefault();
      if (dragFrom != null) { const r = (e.currentTarget as HTMLElement).getBoundingClientRect(); const after = view === 'sorter' ? e.clientX > r.left + r.width / 2 : e.clientY > r.top + r.height / 2; move(dragFrom, i + (after ? 1 : 0), i); }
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
      <div className="pane-h fx-h">Ngăn Chọn <span><button className="icon-btn" title="Đưa lên một lớp" onClick={() => arrange('fwd')}><ArrowUp size={14} /></button><button className="icon-btn" title="Đưa xuống một lớp" onClick={() => arrange('bwd')}><ArrowDown size={14} /></button> <button className="icon-btn" title="Đóng" onClick={() => setSelPane(false)}><X size={14} /></button></span></div>
      <div className="sel-all"><button className="link-btn" onClick={() => patch({ shapes: s.shapes.map((x) => ({ ...x, hidden: false })) })}>Hiện tất cả</button> <button className="link-btn" onClick={() => patch({ shapes: s.shapes.map((x) => ({ ...x, hidden: true })) })}>Ẩn tất cả</button></div>
      {[...s.shapes].reverse().map((sh) => (
        <div key={sh.id} className={'sel-item' + (selIds.includes(sh.id) ? ' on' : '') + (sh.hidden ? ' off' : '')} draggable onDragStart={(e) => { e.dataTransfer.setData('po-obj', sh.id); e.dataTransfer.effectAllowed = 'move'; }} onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => { e.preventDefault(); const id = e.dataTransfer.getData('po-obj'); const m = s.shapes.find((x) => x.id === id); if (!m || id === sh.id) return; const r = e.currentTarget.getBoundingClientRect(); const a = s.shapes.filter((x) => x.id !== id); a.splice(a.indexOf(sh) + (e.clientY < r.top + r.height / 2 ? 1 : 0), 0, m); patch({ shapes: a }); }}
          onClick={(e) => pickTarget(sh.id, e.ctrlKey || e.metaKey || e.shiftKey)}>
          <input value={sh.name ?? ''} placeholder={sh.kind === 'table' ? 'Bảng' : sh.kind === 'chart' ? 'Biểu đồ' : sh.kind === 'image' ? 'Ảnh' : sh.kind === 'text' ? 'Hộp văn bản' : 'Hình'} onChange={(e) => patchShape(sh.id, { name: e.target.value })} onClick={(e) => { e.stopPropagation(); pickTarget(sh.id, e.ctrlKey || e.metaKey || e.shiftKey); }} />
          <button className="icon-btn" title={sh.hidden ? 'Hiện' : 'Ẩn'} onClick={(e) => { e.stopPropagation(); patchShape(sh.id, { hidden: !sh.hidden }); }}>{sh.hidden ? <EyeOff size={13} /> : <Eye size={13} />}</button>
        </div>
      ))}
      {(['title', 'body', 'body2'] as const).filter((k) => layoutOf(s).ph.some((p) => p.type === k)).map((k) => (
        <div key={k} className={'sel-item ph' + (objSel === k ? ' on' : '')} onClick={() => setObjSel(k)}><span>{k === 'title' ? 'Tiêu đề' : k === 'body' ? 'Nội dung' : 'Nội dung 2'}</span></div>
      ))}
      <div className="muted" style={{ marginTop: 8 }}>Thứ tự từ trên xuống = lớp trên cùng trước; kéo một dòng để đổi lớp, giữ Ctrl để chọn nhiều. Đổi tên trực tiếp; biểu tượng mắt để ẩn/hiện; đối tượng ẩn vẫn được lưu vào PPTX.</div>
    </aside>
  );
  const commentPane = (
    <aside className="pane right cmt-pane">
      <div className="pane-h fx-h">Nhận xét · trang {cur + 1} <button className="icon-btn" title="Đóng" onClick={() => setCmtPane(false)}><X size={14} /></button></div>
      <NewComment key={cmtFocus === 'new' ? 'n' + (s.comments?.length ?? 0) : 'x'} autoFocus={cmtFocus === 'new'} onAdd={addComment} />
      {(s.comments ?? []).map((cm, i) => (
        <div key={cm.id} className={'cmt-item' + (cmtFocus === cm.id ? ' on' : '')} onClick={() => setCmtFocus(cm.id)}>
          <div className="cmt-head"><b>{i + 1}. {raw(cm.author)}</b><small>{new Date(cm.time).toLocaleString('vi-VN')}</small><button className="icon-btn" title="Xóa" onClick={(e) => { e.stopPropagation(); patch({ comments: s.comments!.filter((x) => x.id !== cm.id) }); }}><Trash2 size={12} /></button></div>
          <div className="cmt-text">{raw(cm.text)}</div>
          {cm.replies?.map((r, k) => <div key={k} className="cmt-reply"><Reply size={11} /> <b>{raw(r.author)}</b>: {raw(r.text)}</div>)}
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
      <div className={'slide-stage' + (painter || txtPainter ? ' painter' : '')} onMouseUp={txtPainter ? () => setTimeout(() => pasteTextRef.current(), 0) : undefined} onContextMenu={stageMenu} onWheel={stageWheel} onTouchStart={stageTouch} onTouchEnd={stageSwipe} onTouchCancel={() => { swipeRef.current = null; }}
        onMouseDownCapture={(e) => { paneRef.current = 'stage'; if (!(e.target as HTMLElement).closest('[contenteditable="true"]') && stageSel.current) { stageSel.current = null; setTf(null); } }}>
        {drawIt && <div className="note-float"><div className="master-note">Kéo từ hình này sang hình kia để nối, hoặc kéo ở chỗ trống để vẽ (Esc để hủy)</div></div>}
        {painter && <div className="note-float"><div className="master-note">Chép hiệu ứng: bấm vào đối tượng đích (Esc để hủy)</div></div>}
        <div key={trKey} style={trStyle}>
          {preview && previewTl ? (
            <SlideView key={preview.key} s={s} deck={deck} scale={scale} num={cur + 1} animOf={(t) => animStyle(previewTl.items, t, previewTl.groups, previewTl.groupLen, true)} />
          ) : (
            <SlideView s={s} deck={deck} scale={scale} num={cur + 1} editable={!viewLock} onRelink={relinkMedia} editReq={editReq} drawLine={drawIt} onDrawLine={endLine} onEdit={(p) => patch(p)} selected={objSel} onSelect={pickTarget} onShapeDrag={patchShape} multiSel={multiObj ? selIds : undefined} onMarquee={pickObjs} onBoxes={patchBoxes} onDragCopy={(l) => dupShapes(l, 0)} onPicPh={(ph) => { picPh.current = ph; picInput.current?.click(); }} onGesture={(on) => { hist.current.gesture = on ? 1 : 0; }} badges={animPane && !selPane && !cmtPane ? badges : undefined}
              onCell={setCell} cells={cellRng} onCells={(g) => { setCellRng(g); if (g) { setCellSel({ id: g.id, r: g.r0, c: g.c0 }); stageSel.current = null; setTf(null); } }} onCellFocus={(id, r, c) => { setCellSel({ id, r, c }); setCellRng(null); }} onShapeDblClick={(id) => { const sh = s.shapes.find((x) => x.id === id); if (sh?.kind === 'chart') setChartEdit({ id, spec: sh.chart }); }}
              showHidden={false} grid={grid} guides={guides} showComments={cmtPane} onCommentClick={(id) => { setCmtPane(true); setCmtFocus(id); }} />
          )}
        </div>
        {view === 'notes' && <textarea readOnly={viewLock} className="notes" style={{ width: slideSize.w * scale, height: 220 }} placeholder="Bấm để thêm ghi chú của người thuyết trình" value={s.notes} onChange={(e) => patch({ notes: e.target.value })} />}
      </div>
    );
    // ngăn ghi chú ở dưới vùng trang chiếu: kéo thanh chia để đổi cao, kéo sát xuống để ẩn; nút Ghi chú để ẩn/hiện
    if (view === 'normal') center = (
      <div className="sl-center">
        {center}
        {notesOn ? (
          <div className="notes-pane" style={{ height: notesH }}>
            <div className="notes-split" title="Kéo để đổi chiều cao ngăn ghi chú (kéo hết xuống để ẩn)" onPointerDown={notesDrag} onDoubleClick={() => setNotesOn(false)} />
            <textarea readOnly={viewLock} className="notes" placeholder="Bấm để thêm ghi chú của người thuyết trình" value={s.notes} onChange={(e) => patch({ notes: e.target.value })} />
          </div>
        ) : (
          <div className="notes-split off" title="Kéo lên hoặc bấm để hiện ngăn ghi chú" onPointerDown={notesDrag} />
        )}
      </div>
    );
  }

  const secLabel = secStart >= 0 ? <> · Phần: {raw(slides[secStart].section)}</> : null;
  const ctxAll = !ctxMenu ? [] : ctxMenu.thumb !== undefined ? thumbMenuItems(ctxMenu.thumb) : ctxMenu.items, ctxItems = viewLock ? viewItems(ctxAll) : ctxAll;
  const Outer = (pane ? PaneShell : SplitShell) as (p: ShellProps & { host: SplitHost | null }) => ReactNode;
  return (
    <>
      <Outer
        host={pane ?? split}
        onComments={() => { setCmtPane(!cmtPane || selPane); setSelPane(false); }}
        tabAction={<button className="pill pill-show" title="Trình chiếu từ trang hiện tại (Shift+F5). Từ đầu: F5" onClick={() => setShow({ i: cur, presenter: false })}><Presentation size={14} /><span className="pill-l">Trình chiếu</span></button>}
        meta={APPS.slide}
        fileName={displayName}
        fileProt={fprot.api}
        docInfo={{
          st: dprops, path: fileRef?.path,
          stats: [['Số trang chiếu', String(slides.length)], ['Trang ẩn', String(slides.filter((x) => x.hidden).length)], ['Nhận xét', String(slides.reduce((n, x) => n + (x.comments?.length ?? 0), 0))]],
          onInspect: () => {
            const nc = slides.reduce((n, x) => n + (x.comments?.length ?? 0), 0), nn = slides.filter((x) => x.notes.trim()).length, nh = slides.filter((x) => x.hidden).length;
            return [
              ...(nc ? [{ label: `${nc} nhận xét`, act: 'Xóa', run: () => setSlides((ss) => ss.map((x) => (x.comments?.length ? { ...x, comments: [] } : x))) }] : []),
              ...(nn ? [{ label: `Ghi chú người thuyết trình ở ${nn} trang`, act: 'Xóa', run: () => setSlides((ss) => ss.map((x) => (x.notes ? { ...x, notes: '' } : x))) }] : []),
              ...(nh ? [{ label: `${nh} trang chiếu ẩn`, act: 'Hiện lại', run: () => setSlides((ss) => ss.map((x) => (x.hidden ? { ...x, hidden: undefined } : x))) }] : []),
            ];
          },
        }}
        loading={loading}
        titleNote={view === 'master' ? 'Slide Master' : undefined}
        onOpen={doOpen}
        onSave={() => void userSave(false)}
        onSaveAs={() => void userSave(true)}
        share={{ ext: 'pptx', bytes: async () => fprot.seal(await dprops.apply(await writePptx({ slides, master, layouts, hf, shows, title: docTitle ?? displayName.replace(/\.[^.]+$/, ''), ...(docKeep ?? {}), canvas: slideSize }))) }}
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
        statusLeft={<><span>{view === 'master' ? 'Slide Master' : <>{`Trang chiếu ${cur + 1}/${slides.length}`}{secLabel}</>}</span>{multi.size > 1 && <span>Đã chọn {multi.size} trang</span>}<span>Tiếng Việt</span></>}
        statusRight={<>
          <button className={'st-view st-wide' + (notesOn && view === 'normal' ? ' on' : '')} title="Ghi chú – hiện/ẩn ngăn ghi chú của người thuyết trình" onClick={() => { if (view !== 'normal') setView('normal'); setNotesOn((v) => (view !== 'normal' ? true : !v)); }}><StickyNote size={14} /><span>Ghi chú</span></button>
          <button className={'st-view st-wide' + (cmtPane ? ' on' : '')} title="Nhận xét – hiện/ẩn ngăn nhận xét" onClick={() => { setSelPane(false); setCmtPane((v) => !v); }}><MessageSquare size={14} /><span>Nhận xét</span></button>
          <button className={'st-view' + (view === 'normal' ? ' on' : '')} title="Thường – soạn trang chiếu" onClick={() => setView('normal')}><PanelLeft size={14} /></button>
          <button className={'st-view' + (view === 'sorter' ? ' on' : '')} title="Sắp xếp trang" onClick={() => setView('sorter')}><Grid2x2 size={14} /></button>
          <button className="st-view" title="Chế độ đọc" onClick={() => { setSetup({ ...setup, mode: 'window' }); setShow({ i: cur, presenter: false }); }}><BookOpen size={14} /></button>
          {touchUi && <button className="st-view" title="Tập trung" disabled={view === 'master'} onClick={goZen}><Focus size={14} /></button>}
          <button className="st-view st-wide st-show" title="Trình chiếu từ trang hiện tại (Shift+F5)" onClick={() => setShow({ i: cur, presenter: false })}><Presentation size={14} /><span>Trình chiếu</span></button>
        </>}
        hideChrome={zen}
        zen={zen}
        zenDark
        onZenExit={() => document.querySelector<HTMLElement>('.doc-host.act .slide-focus .focus-bar button')?.click()}
        onZenKey={(e) => zenKeys.current?.(e)}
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
        {split && <SplitView pct={splitPct} setPct={setSplitPct} host={split} dir={splitDir}><Slide theme={uiTheme} setTheme={setTheme} onHome={onHome} fileName={displayName} openExternal={openExternal} pane={split} /></SplitView>}
        {zen && <SlideFocus slides={slides} deck={deck} start={cur} keys={zenKeys} onExit={(i) => { setZen(false); select(i); }} />}
      </Outer>
      {fprot.dialogs}
      <input ref={shpImg} type="file" accept="image/*" hidden onChange={(e) => { const f = e.target.files?.[0]; e.target.value = ''; if (f) void readImage(f).then((src) => shpHost()?.setFill(() => ({ kind: 'img', src })), () => notify('Không đọc được ảnh này.')); }} />
      {shpDlg === 'grad' && shape && (() => { const h = shpHost(), f = h?.fill; return <ShapeGradDialog kinds={['h', 'v', 'up', 'down', 'center']} init={fillToGrad(f)} base={baseColor(f) || '#4472C4'} onClose={() => setShpDlg(null)} onOk={(g) => { setShpDlg(null); h?.setFill((q) => gradWith(q, g)); }} />; })()}
      {shpDlg === 'size' && shape && <ShapeSizeDialog w={cmOf(shape.w)} h={cmOf(shape.h)} rot={shape.rot ?? 0} onClose={() => setShpDlg(null)} onOk={(w, h, rot) => { setShpDlg(null); patchDrawn((x) => ({ w: Math.max(x.kind === 'line' ? 0 : 1, +(w * cmPx).toFixed(2)), h: Math.max(x.kind === 'line' ? 0 : 1, +(h * cmPx).toFixed(2)), rot: rot || undefined })); }} />}
      <input ref={picInput} type="file" accept="image/*" multiple hidden onChange={(e) => { const f = Array.from(e.target.files ?? []); if (f.length) void insertPictures(f, picPh.current ?? freePicPh()); picPh.current = null; e.target.value = ''; }} />
      <input ref={videoInput} type="file" accept="video/*,.mp4,.m4v,.mov,.webm,.ogv,.wmv,.avi,.mkv" hidden aria-label="Chọn video" onChange={(e) => { const f = e.target.files?.[0]; if (f) void pickMedia(f, 'video'); e.target.value = ''; }} />
      <input ref={audioInput} type="file" accept="audio/*,.mp3,.m4a,.wav,.ogg,.oga,.wma,.aac,.flac,.aif,.aiff" hidden aria-label="Chọn âm thanh" onChange={(e) => { const f = e.target.files?.[0]; if (f) void pickMedia(f, 'audio'); e.target.value = ''; }} />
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
      {smart && <SmartDialog look={{ ...slideLook(), accent: slideAcc()[0], accents: slideAcc() }} edit={smart.sh} onClose={() => setSmart(null)} onOk={putSmart} />}
      {shot && <ScreenshotPanel at={shot} onClose={() => setShot(null)} onShot={(u, n) => void insertShot(u, n)} />}
      {dlg === 'table' && <TableDialog onClose={() => setDlg(null)} onInsert={insertTable} />}
      {dlg === 'link' && curShape() && <LinkDialog href={curShape()!.href ?? ''} count={slides.length} onClose={() => setDlg(null)} onApply={(h) => { patchSelShapes({ href: h || undefined }); setDlg(null); }} />}
      {chartEdit && <ChartDialog init={chartEdit.spec} edit={!!chartEdit.id} theme={chartTheme(master)} onClose={() => setChartEdit(null)} onDone={(spec) => { if (chartEdit.id) patchShape(chartEdit.id, { chart: spec }); else insertChart(spec); setChartEdit(null); }} />}
      {dlg === 'custom' && <CustShowDialog shows={shows} slides={slides} onChange={setShows} onPlay={playShow} onClose={() => setDlg(null)} />}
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
      {ctxMenu && (!viewLock || ctxItems.length > 0) && <PopupMenu x={ctxMenu.x} y={ctxMenu.y} items={ctxItems} onClose={() => setCtxMenu(null)} />}
      {show && <SlideShow slides={slides} deck={deck} start={show.i} presenter={show.presenter} setup={setup} order={show.order} rehearse={show.rehearse} onExit={(i, ink, times) => {
        if (times) { setSlides((ss) => ss.map((x, k) => (times[k] ? { ...x, transition: { ...x.transition, after: times[k] } } : x))); setSetup((x) => ({ ...x, useTimings: true })); setView('sorter'); notify('Đã lưu thời gian từng trang. Trình chiếu sẽ tự chuyển trang theo thời gian này.'); }
        if (ink) setSlides((ss) => ss.map((x) => (ink[x.id]?.length ? { ...x, shapes: [...x.shapes, ...ink[x.id].map((k, j) => inkShape(k, uid(), x.shapes.length + j + 1))] } : x)));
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
      <div className="muted">Máy có màn hình thứ hai: trang chiếu hiện ở màn hình đó, bật hoặc tắt ở tab Trình chiếu › Dùng chế độ người thuyết trình.</div>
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
  const [q, setQ] = useState(findShare.text);
  const [rep, setRep] = useState(findShare.rep);
  useEffect(() => { shareFind({ open: true, text: q, rep }); }, [q, rep]);
  const [mc, setMc] = useState(false);
  const [pos, setPos] = useState(-1);
  const [msg, setMsg] = useState('');
  const hits = () => { if (!q) return []; const f = mc ? q : q.toLowerCase(); return p.items().filter((it) => (mc ? it.text : it.text.toLowerCase()).includes(f)); };
  const esc = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const rx = () => new RegExp(esc(q), mc ? 'g' : 'gi');
  const next = () => { rememberFind(q); const h = hits(); if (!h.length) return setMsg('Không tìm thấy “' + q + '”.'); const n = (pos + 1) % h.length; setPos(n); p.onGo(h[n].i, h[n].target); setMsg(`${n + 1}/${h.length}: trang ${h[n].i + 1} · ${h[n].label}`); };
  const replaceOne = () => { rememberFind(q, rep); const h = hits(); if (!h.length) return setMsg('Không tìm thấy.'); const n = pos >= 0 && pos < h.length ? pos : 0; const it = h[n]; let done = false; p.onReplace(it.i, it.target, (t) => t.replace(rx(), (m) => { if (done) return m; done = true; return rep; })); setMsg(`Đã thay 1 chỗ ở trang ${it.i + 1} · ${it.label}`); setPos(n - 1); };
  const pickHist = (f?: string, r?: string) => { if (f !== undefined) { setQ(f); setPos(-1); } if (r !== undefined) setRep(r); };
  const close = () => { if (rep) rememberFind(q, rep); else rememberFind(q); p.onClose(); };
  const replaceAll = () => { rememberFind(q, rep); const h = hits(); let n = 0; h.forEach((it) => p.onReplace(it.i, it.target, (t) => t.replace(rx(), () => { n++; return rep; }))); setMsg(`Đã thay ${n} chỗ trong ${h.length} đối tượng.`); setPos(-1); };
  return (
    <Dialog modeless title="Tìm và Thay thế" width={460} onClose={close} footer={<><button className="btn" onClick={close}>Đóng</button><button className="btn" onClick={replaceOne} disabled={!q}>Thay thế</button><button className="btn" onClick={replaceAll} disabled={!q}>Thay tất cả</button><button className="btn primary" onClick={next} disabled={!q}>Tìm tiếp</button></>}>
      <label className="field">Tìm gì<FindField kind="find" pair onPick={pickHist}><input autoFocus value={q} onChange={(e) => { setQ(e.target.value); setPos(-1); }} onKeyDown={(e) => e.key === 'Enter' && next()} /></FindField></label>
      <label className="field">Thay bằng<FindField kind="replace" onPick={pickHist}><input value={rep} onChange={(e) => setRep(e.target.value)} /></FindField></label>
      <label className="field inline"><input type="checkbox" checked={mc} onChange={(e) => setMc(e.target.checked)} />Phân biệt chữ hoa/thường</label>
      <div className="muted">{msg || 'Tìm trong tiêu đề, nội dung, hộp văn bản, ô bảng và ghi chú của mọi trang chiếu.'}</div>
    </Dialog>
  );
}

const sizeCm = (z: SlideSize) => { const w = (z.cx ?? DEFAULT_CX) / 360000; const f = (v: number) => v.toFixed(2).replace('.', ','); return `${f(w)} × ${f(z.cy ? z.cy / 360000 : (w * z.h) / z.w)} cm`; };
function SizeDialog({ size, onClose, onApply }: { size: SlideSize; onClose: () => void; onApply: (s: SlideSize, fit: boolean) => void }) {
  const preset = SIZE_PRESETS.find((p) => sameSize(p, size));
  const [sel, setSel] = useState(preset ? preset.name : 'custom');
  const [wcm, setWcm] = useState(((size.cx ?? DEFAULT_CX) / 360000).toFixed(3).replace('.', ',')); const [hcm, setHcm] = useState((size.cy ? size.cy / 360000 : ((size.cx ?? DEFAULT_CX) / 360000) * size.h / size.w).toFixed(3).replace('.', ','));
  const [fit, setFit] = useState(true);
  const custom = sel === 'custom';
  const parseCm = (v: string) => parseFloat(v.replace(',', '.')) || 0;
  const target = (): SlideSize => { if (!custom) { const p = SIZE_PRESETS.find((x) => x.name === sel)!; return { w: p.w, h: p.h, cx: p.cx }; } const w = parseCm(wcm), h = parseCm(hcm); return { w: 960, h: Math.round((960 * h) / w) || 540, cx: Math.round(w * 360000), cy: Math.round(h * 360000) }; };
  const ok = !custom || [parseCm(wcm), parseCm(hcm)].every((v) => v >= 2.54 && v <= 142.24);
  return (
    <Dialog title="Kích thước trang chiếu" width={440} onClose={onClose} footer={<><button className="btn" onClick={onClose}>Hủy</button><button className="btn primary" disabled={!ok} onClick={() => onApply(target(), fit)}>OK</button></>}>
      <label className="field">Trang chiếu định cỡ cho<select value={sel} onChange={(e) => setSel(e.target.value)}>{SIZE_PRESETS.map((p) => <option key={p.name} value={p.name}>{raw(p.name)}</option>)}<option value="custom">Tùy chỉnh</option></select></label>
      {custom && <div className="row" style={{ gap: 10 }}><label className="field">Rộng (cm)<input value={wcm} onChange={(e) => setWcm(e.target.value)} /></label><label className="field">Cao (cm)<input value={hcm} onChange={(e) => setHcm(e.target.value)} /></label></div>}
      <b>Khi đổi kích thước, nội dung hiện có</b>
      <label className="field inline"><input type="radio" checked={fit} onChange={() => setFit(true)} />Co giãn cho vừa trang mới</label>
      <label className="field inline"><input type="radio" checked={!fit} onChange={() => setFit(false)} />Phóng to hết cỡ (có thể tràn ra ngoài trang)</label>
      <div className="muted">{ok ? `Khổ mới: ${sizeCm(target())}. Hình và ảnh co giãn đều hai chiều nên không bị méo.` : 'Rộng và cao phải từ 2,54 đến 142,24 cm.'}</div>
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
