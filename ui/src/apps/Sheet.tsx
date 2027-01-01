import { raw, rawA } from '../i18n/raw';
import { progPart, withProgress } from '../shell/save-progress';
import { zoomPoint } from '../shell/zoom-point';
import { lang, t as t18 } from '../i18n/core';
import { useDocProps, userName } from '../shell/docprops';
import { currentFormFactor, useFormFactor } from '../shell/formfactor';
import { FocusExit } from '../shell/focus-read';
import { TouchHandles } from './sheet/touch-handles';
import { fieldClip, fieldPaste } from '../shell/field-clip';
import { clipSheetXml, readClipboard, type ClipData } from '../shell/clipboard';
import { withFormulas } from './sheet/xmlss';
import { askVals, askWho, extHide, extRefText, extShow, fileUrl, joinLinks, sameBook, tellEdit, tellKey, tellName, tellPick, tellPoint, tellVals, urlPath, vkey, wantOf, WIN, type ExtBook, type ExtVals, type Key, type LinkEvents, type Point, type Rng, type Src, type SrcEdit } from './sheet/ext-links';
import { ExtLinksDialog } from './sheet/ext-dialog';
import { OlAutoIcon, OlGroupIcon, OlHideIcon, OlShowIcon, OlSubtotalIcon, OlUngroupIcon, OutlineDialog, RowsColsDialog } from './sheet/outline-ui';
import { useFontList } from '../shell/fonts';
import { Fragment, useContext, useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type ReactElement, type ReactNode } from 'react';
import { lazyPages } from '../shell/page-slices';
import { ActiveDocCtx } from '../shell/docs';
import { useTwin } from '../shell/twin';
import { sbsRibbon, useSbs, useSelfSplit } from '../shell/side-by-side';
import { lockedNow, useViewOnly, viewItems, viewOnly } from '../shell/license';
import { findCame, findShare, shareFind, useDocActivation } from '../shell/find-share';
import {
  ClipboardPaste, Scissors, Copy, Paintbrush, Bold, Italic, Underline, PaintBucket, Baseline, AlignLeft, AlignCenter,
  AlignRight, IndentIncrease, IndentDecrease, WrapText, Percent, DollarSign, Sigma, ArrowDownAZ, ArrowUpZA, Filter, FunnelX, Table, ChartColumn, Image, ImageOff, Omega,
  Printer, FileStack, Grid3x3, Rows3, Scaling, RectangleHorizontal, Frame, Calculator, Eye, Snowflake, ZoomIn,
  Lock, LockOpen, MessageSquarePlus, SpellCheck, LayoutTemplate, ScanLine, FileText, Plus, Search, Columns2, Sparkles,
  BetweenHorizontalStart, BetweenVerticalStart, Trash2, Eraser, ArrowDownToLine, Heading, StickyNote, PaintRoller,
  AlignVerticalJustifyCenter, Rows2, SquareSplitVertical, Maximize2, Link2, Tag, ListChecks, Group, Ungroup, SplitSquareHorizontal,
  Landmark, ToggleLeft, DecimalsArrowLeft, DecimalsArrowRight, CaseSensitive, CalendarClock, BookOpenCheck, Hash as HashIcon, Info, RefreshCw, ArrowRightLeft, ListFilter,
  AArrowUp, AArrowDown, Minus, SquareCheck, Pen, Highlighter, MousePointer2, PenOff, AppWindow, SquareDashedMousePointer, Check,
  ChevronUp, ChevronDown, SquareDashed, RectangleVertical, Proportions, MoveHorizontal, MoveVertical, PanelTop, PanelBottom, Square, CalendarDays, Clock, FolderOpen, FileSpreadsheet, Files, ImagePlus, X as XIcon, EyeOff, TableProperties, Slice, CopyMinus,
  ListTree, DatabaseZap, Move, SquareMousePointer, LayoutPanelLeft, SquareSigma, Grid2x2, SlidersHorizontal, Settings2, Columns3, LayoutList,
  ChartLine, ChartColumnBig, PencilLine, CircleDot, PencilRuler, Workflow, Camera, WandSparkles } from 'lucide-react';
import type { HfPic, Pic, Stroke, CustomView, CvSnap, SheetViewSt } from './sheet/model';
import { CustomViewsDialog } from './sheet/custom-views';
import { SizeRcDialog, type SizeAxis, type SizeOps } from './sheet/size-dialog';
import { fitRowsOf, fitTyped, fmtUnit, fromUnit, loadUnit, minCols, numBad, numNeed, pageWidths, printWidth, putCols, putRows, unhideAt, rowNeeds, sameSize, saveUnit, setLock, showAll, toUnit, type SizeUnit, type TextAt } from './sheet/sizes';
import { CommentsPane, ThreadCard, nowStamp, type ThreadOps } from './sheet/comments';
import { newCmtId, type Thread } from './sheet/model';
import { ChevronLeft, ChevronRight, Focus, MessageSquareReply, MessageSquareShare, MessageSquareX, MessagesSquare } from 'lucide-react';
import { CHART_TYPES, ChartDialog, type ChartSpec, DEFAULT_CHART } from './writer/chart';
import type { ChartRefs } from './ooxml/chart-xml';
import { geomOf, liveChartSpec, shapeOfPic } from './sheet/drawing';
import { Shapes, Type as TypeIcon } from 'lucide-react';
import { POF_SYM, symFf } from '../shell/dingbats';
import { Shell } from '../shell/Shell';
import { APPS, big, ic, inp, sel, sm, stack, type Cmd, type Tab } from '../shell/types';
import { Dialog, SymbolDialog, askChoice, notify, soon } from '../shell/ui';
import { SpellDialog } from '../shell/SpellDialog';
import { FreezeIcon, MI, ThousandsIcon, MergeCenterIcon, CellStylesIcon, WinLossIcon, VTopIcon, VMidIcon, VBotIcon, TextRotIcon, rotIcon } from './sheet-icons';
import { IS_MAC } from '../shell/shortcuts';
import { PopupMenu, type MenuItem } from '../shell/Menu';
import { colorItems, FontColorIcon } from '../shell/colors';
import { flushSync } from 'react-dom';
import { ShapeSizeDialog, askNumber, hostOf, readImage, shapeCtx, shapeGallery, shapeName, shapeTab, textBoxMenu, wordArtMenu, type ShapeHost } from '../shell/shape-fmt';
import { ShapeObj, blankRich, shapePng, type ShapeApi } from './sheet/shape-view';
import { TEXT_BOX, shapeOfLib, wordArt, type Look } from './slide/new-shape';
import { smartOf } from './slide/smart-art';
import { SmartDialog } from '../shell/smart-dialog';
import { ScreenshotPanel, underButton } from '../shell/screenshot';
import { drawByMouse, drawShape, type Drawn } from '../shell/draw-shape';
import { PT96, packShapes, unpackShapes } from './slide/shape-carry';
import { baseColor, fillToGrad, fillNow, gradWith, patchFill } from './slide/shape-style';
import { alignBoxes, groupShapes, scaleKids, ungroupShape, type AlignHow } from './slide/ops';
import { shapeRichOf } from './slide/SlideView';
import { plainOf, richFromDom, richPrint, withAnchor } from './slide/rich';
import { allRange, collapsed as sameTPos, mapParas, mapRuns, order as tOrder, rtPoint, rtPos } from './slide/textfmt';
import { usedShape, type LibShape } from './slide/shape-lib';
import type { Rich, Shape as DShape } from './slide/model';
import { FillEffectsDialog as ShapeGradDialog } from './sheet/gradient-dialog';
import { chartClip, imgClip, specOf, wrapClip } from '../shell/chart-clip';
import { clipHtml, clipText, cssText, readClip, sameText, writeClip } from './sheet/clip';
import { parseDate, mapSheetRefs, addr, carryMemo, defKey, colName, display, getValue, needsArray, inheritFmt, normalizeFormula, parseAddr, renameStructured, moveRefs, rangesOf, shiftFormula, shiftRefs, transposeFormula, XL_COLS, XL_ROWS, FN_CATALOG, FN_CATS, formatCode, ErrV, type Book, type TableRef } from './formula';
import { BAR_COLORS, ICON_SETS, SCALES, cfAt, cfClearRect, cfContext, cfCss, cfPaste, cfSlice, prepareCf, ruleTouches, type CfCtx, type CfStyle } from './sheet/cf';
import { BarPreview, CfManageDialog, CfQuickDialog, CfRuleDialog, IconsPreview, ScalePreview, type QuickKind } from './sheet/cf-dialogs';
import { cloneCell, cowEdit, diffCells, notedCells } from './sheet/cow';
import { DEFAULT_TABLE_STYLE, TABLE_GROUPS, TABLE_STYLE_NAMES, TOTAL_FNS, autoExpand, bakeTableStyle, filterRectOf, nextTableName, ownsFilter, sheetTableCell, styleOf, tableAt, tableNameError, tableOver, tableStyleLabel, tablesOf, totalCodeOf, type TsCell } from './sheet/table-style';
import { DedupDialog, TableCreateDialog, TableResizeDialog, TableThumb, parseOneRect } from './sheet/table-dialogs';
import { goalSeek } from './sheet/goalseek';
import { GoalSeekDialog, GoalSeekStatus } from './sheet/goalseek-dialog';
import { growTotals, deleteSheetRefs, mapDefs, renameSheetRefs, rowSteps, bandOp, bandProblem, pushesOff, shiftBand, mapBookRefs, moveBookRefs, moveDefs, shiftBookRefs, shiftDefs, shiftSheet, type BandMode } from './sheet/shift';
import { applyFill, fillPlan, sourceKinds, touches, type FillMode, type FillPlan } from './sheet/drag-fill';
import { newClipId, lastShared, onMoved, onShared, putShared, tellMoved, type Shared } from '../shell/clip-share';
import { destOf, farFont, pasteInto, spec, toFar, writesValue, type Clip, type PasteOp, type PasteWhat, type PSpec, outClip } from './sheet/paste';
import { isDateCode, stepDecimals } from './numfmt';
import { MAX_OL, collapsedRows, groupAdd, groupRemove, maxLevel, setColGroups, showLevel, summaryRow, toLevels, withLevels } from './sheet/outline';
import { clearListOutline, fillSubtotals, outlineFromFormulas, planSubtotal, subtotalRows, type SubOpts } from './sheet/subtotal';
import { SubtotalDialog } from './sheet/subtotal-dialog';
import { HF_PIC, HfPicDialog, dropHfPic, hasHfPic, hfPicId, pageInner, pickHfPic } from './sheet/hf-pic';
import { pivotOf, sheetChartSvg } from './sheet/pivot-chart';
import { syncPivotCharts, BLANK, PV_MSG, PV_FNS, PV_SHOWS, PV_STYLES, addrRC, fieldItems, itemId, newPivotName, pivotAt, pivotClash, pvStyleOf, removePivot, renderPivot, valName, writePivot, type Pivot, type PvCache, type PvFn, type PvRender, type PvShow } from './sheet/pivot';
import { splitSrc } from './sheet/pivot-xlsx';
import { SPARK_DEFAULT, SPARK_STYLES, SPARK_TYPE_LABEL, groupRange, groupRect, sparkAt, sparkShapes, splitData, type SparkGroup, type SparkPoint, type SparkType } from './sheet/sparkline';
import { SparkAxisDialog, SparkDialog, SparkEmptyDialog } from './sheet/sparkline-dialogs';
import { groupField, groupKind, groupLabel, groupOf, regroup, ungroupField } from './sheet/pivot-group';
import { GroupDialog, InsertSlicerDialog, ItemFilterDialog, PivotFieldPane, PivotOptionsDialog, PivotPlaceDialog, SlicerBox, ValueFieldDialog, type PvArea } from './sheet/pivot-ui';
import { PROT_MSG, WB_PROT_MSG, allows, hasPassword, hashPassword, inEditRange, isLocked, protOf, protViolation, type EditRange, type ProtKey, type SheetProt } from './sheet/protect';
import { AllowRangesDialog, ProtectBookDialog, UnlockRangeDialog } from './sheet/book-protect-dialogs';
import { ProtectDialog, UnprotectDialog } from './sheet/protect-dialogs';
import { PivotThumb, TableStyleDialog } from './sheet/table-style-dialog';
import type { Scenario, TsDef } from './sheet/model';
import { elsOf, tsDefs, tsShared as sharedOf } from './sheet/ts-custom';
import { DataTableDialog, ScenarioDialog } from './sheet/scenario-dialog';
import { cellsOf, refOf as scRef, summarySheet, type SumRow } from './sheet/scenario';
import { DT_PART, dtBroken, dtFormula, dtValue, isDt, whatIf } from './sheet/data-table';
import { MergeStylesDialog } from './sheet/gradient-dialog';
import { setAsking, useOpenBook } from './sheet/open-books';
import { applyNamedStyle, builtinGroups, builtinStyles, customStyles, findStyle, sameNs, styleFromCell, styleLabel, styleNameError, styleTileCss } from './sheet/cell-styles';
import { CellStyleDialog } from './sheet/cell-style-dialog';
import { findAll, fmtMatches, nextHit, parseGoto, refLabel, replaceText, specialCells, wildRegex, type FindCtx, type FindOpts, type GsKind, type GsOpts } from './sheet/find';
import { FindReplaceDialog, GoSpecialDialog, GotoDialog, type FindRow } from './sheet/find-dialogs';
import { touchedKeys } from './sheet/cow';
import { setValid, validAccepts, validClear, validItems, validPaste, validSlice } from './sheet/valid';
import { ValidDialog, ValidErrorDialog } from './sheet/valid-dialog';
import { convertPart, TextColsDialog } from './sheet/text-cols-dialog';
import { REF_COLORS, balanceParens, canPoint, fnAtCaret, namePrefix, paramIndex, refText, refTokens, syntaxParts } from './sheet/fedit';
import type { AppProps } from './Writer';
import { openFiles, saveFile, FT, OPEN_TYPES, withExt, type FileRef, type OpenedFile } from '../shell/files';
import { isCfb } from './ooxml/cfb';
import { useFileProt } from '../shell/FileProtUi';
import { readXlsx, writeXlsx, codeFromFmt, fmtFromCode, type WriteOpts, type XlsxFile } from './sheet/xlsx';
/** căn dọc của ô cho phần vẽ chồng (chữ tràn, bản sao ô gộp): ô chưa đặt căn dọc thì ô bảng canh giữa */
const flexV = (s: CSSProperties) => (s.verticalAlign === 'top' ? 'flex-start' : s.verticalAlign === 'middle' ? 'center' : 'flex-end');
/** đang kéo: r0, c0 là ô lúc bắt đầu; moved = đã sang ô khác */
type Drag = { kind: 'fill' | 'move'; r: number; c: number; r0: number; c0: number; x: number; y: number; copy: boolean; right: boolean; moved: boolean };
type VRow = number | { pad: number; key: string };
type GridWin = { top: number; left: number; h: number; w: number };
/** Thân lưới: chỉ vẽ các hàng quanh khung nhìn. Cuộn dọc thì riêng phần này vẽ lại, hàng đã có dùng lại nguyên phần tử cũ
    (không dựng lại cả trang tính, không so lại hàng nghìn ô); mọi thay đổi khác vẽ lại Sheet → hàm row mới → bỏ các hàng đã nhớ. */
type PaneKey = 'tl' | 'tr' | 'bl' | 'br';
function VRows({ rows, row, span, subs, onDraw }: { rows: () => VRow[]; row: (r: number) => ReactElement; span: number; subs: Set<() => void>; onDraw: () => void }) {
  const [, tick] = useState(0);
  const seen = useRef<{ row: typeof row; m: Map<number, ReactElement> }>({ row, m: new Map() });
  if (seen.current.row !== row) seen.current = { row, m: new Map() };
  useLayoutEffect(() => { const f = () => tick((n) => n + 1); subs.add(f); return () => { subs.delete(f); }; }, [subs]);
  useLayoutEffect(onDraw);
  const old = seen.current.m, m = new Map<number, ReactElement>(); seen.current.m = m;
  return <tbody>{rows().map((r) => { if (typeof r !== 'number') return <tr key={r.key} className="v-spacer" style={{ height: r.pad }} aria-hidden><td colSpan={span} /></tr>; const e = old.get(r) ?? row(r); m.set(r, e); return e; })}</tbody>;
}
/** Tra giá trị lưu sẵn của sổ ngoài: null = tệp không có trang đó (#REF!), undefined = ô trống */
const extLookup = (ext: NonNullable<XlsxFile['ext']>): NonNullable<Book['external']> => (name, a) => {
  const S = ext[name.toLowerCase()]; if (!S) return null;
  const v = S[a]; if (v === undefined) return undefined;
  return typeof v === 'object' ? new ErrV(v.err) : v;
};
import { FormatCellsDialog, type FmtTab, type FormatResult, type BorderInit, type BorderPos, type Line } from './sheet/format-dialog';
import { BORDER_DASH, borderCss, cellBgImage, innerTextCss, textDeco } from './sheet/style-css';
import { catOf, DATE_TYPES } from './sheet/numcats';
import { editText, parseEntry } from './sheet/entry';
import { breakIn, breaksOn, HEAD_H, HEAD_W, layoutPages, pageHtml, parseTitleCols, parseTitleRows, printK, printRanges, sheetPrintPages } from './sheet/print';
import { cellWidthNeed, cellHeightNeed, famOf, setFitFont, textWidth, fitNumber, lineBox, wrapBreaks } from './sheet/fit';
import { fsAdjust } from '../shell/min-font';
import { CELL_IN } from './sheet/spill';
import { wrapLike } from './sheet/print';
import { canSpill, spillOf } from './sheet/spill';
import type { PrintOpts } from '../shell/print-opts';
import { PrintPreview } from '../shell/PrintPreview';
import { SetupDialog, MARGIN_PRESETS, MarginPresetIcon, HF_PRESETS, escHfText, joinHf, presetLabel, type SetupTab } from './sheet/setup-dialog';
import { hfHtml, runPrint, splitHf } from '../shell/print';
import { SESSION_ID, useRecovery } from '../shell/recovery';
import { addRecent } from '../shell/recent';
import { focusWindow, isDesktop, isMobileApp, openAppWindow, openExternalUrl, readPath } from '../shell/desktop';
import { BORDER_KS, indentOf, indentPx, mdwOf, cellOrCol, setColStyles, type BorderK, type Style, type Cell, type Rect, type NamedStyle, type CF, type Outline, type Valid, type SChart, type Slicer, type Setup, type SheetData, type TableDef, MIN_ROWS, MIN_COLS, CW, RH, PAPER_MM, defaultSetup, px2pt, px2w, pt2px, w2px, fontOfSheet, cellsExtent, scaleOf } from './sheet/model';
/** bộ so sánh dùng chung khi sắp xếp (tạo Intl.Collator mỗi lần so sánh làm sắp xếp 20.000 hàng mất nhiều giây) */
const SORT_COLL = new Intl.Collator('vi', { numeric: true });
const VI_SORT = new Intl.Collator('vi');
/** thứ tự giá trị trong danh sách lọc, slicer như Excel: số và ngày theo giá trị, rồi chữ theo tiếng Việt, ô trống cuối cùng */
const orderVals = (m: Map<string, unknown>): string[] => [...m.keys()].sort((a, b) => {
  const x = m.get(a), y = m.get(b), k = (t: string, v: unknown) => (t === '' ? 2 : typeof v === 'number' ? 0 : 1);
  return k(a, x) - k(b, y) || (typeof x === 'number' && typeof y === 'number' ? x - y : 0) || VI_SORT.compare(a, b);
});

type View = 'normal' | 'layout' | 'break';
const FIT_OPTS = ['Tự động', ...Array.from({ length: 9 }, (_, i) => `${i + 1} trang`)];
const PCT_OPTS = ['25%', '50%', '75%', '85%', '90%', '95%', '100%', '110%', '125%', '150%', '200%', '300%', '400%'];
const fitLabel = (n: number) => (n ? `${n} trang` : 'Tự động');
const fitNum = (v: string) => (v === 'Tự động' ? 0 : parseInt(v) || 0);


function monthSheet(name: string, k: number): SheetData {
  const cells: Record<string, Cell> = {};
  const head = ['Hạng mục', 'Đơn vị', 'Số lượng', 'Đơn giá', 'Thành tiền', 'Ghi chú'];
  head.forEach((h, c) => (cells[addr(0, c)] = { v: h, s: { b: true, fill: '#0F766E', color: '#ffffff', align: 'center' } }));
  const items = [['Máy tính', 'bộ'], ['Máy in', 'cái'], ['Màn hình', 'cái'], ['Bàn phím', 'cái'], ['Chuột', 'cái'], ['Bản quyền phần mềm', 'gói'], ['Ổ cứng', 'cái'], ['Bộ lưu điện', 'bộ'], ['Máy chiếu', 'cái'], ['Loa hội nghị', 'bộ'], ['Camera', 'cái'], ['Bộ định tuyến', 'cái']];
  const prices = [15000000, 4500000, 3200000, 450000, 250000, 1200000, 1800000, 2600000, 12500000, 3900000, 2100000, 1650000];
  items.forEach(([it, u], r) => {
    cells[addr(r + 1, 0)] = { v: it };
    cells[addr(r + 1, 1)] = { v: u, s: { align: 'center' } };
    cells[addr(r + 1, 2)] = { v: String(((r * 7) % 5 + 1) * k) };
    cells[addr(r + 1, 3)] = { v: String(prices[r]), s: { fmt: 'currency' } };
    cells[addr(r + 1, 4)] = { v: `=C${r + 2}*D${r + 2}`, s: { fmt: 'currency' } };
    cells[addr(r + 1, 5)] = { v: r % 3 === 0 ? 'Ưu tiên' : '' };
  });
  const last = items.length + 1;
  cells[addr(last, 0)] = { v: 'Tổng', s: { b: true } };
  cells[addr(last, 4)] = { v: `=SUM(E2:E${last})`, s: { b: true, fmt: 'currency', fill: '#e6f4f1' } };
  return { name, cells, setup: defaultSetup(), colW: { 0: 170, 3: 120, 4: 130 } };
}
function initialBook(): SheetData[] {
  const sum: SheetData = { name: 'Tổng hợp', cells: {}, setup: defaultSetup(), color: '#9D174D', colW: { 0: 190, 1: 140 } };
  sum.cells['A1'] = { v: 'Tháng', s: { b: true, fill: '#0F766E', color: '#fff' } };
  sum.cells['B1'] = { v: 'Thành tiền', s: { b: true, fill: '#0F766E', color: '#fff' } };
  ['Tháng 1', 'Tháng 2', 'Tháng 3'].forEach((m, i) => {
    sum.cells[addr(i + 1, 0)] = { v: m };
    sum.cells[addr(i + 1, 1)] = { v: `='${m}'!E14`, s: { fmt: 'currency' } };
  });
  sum.cells['A5'] = { v: 'Cả quý (công thức 3-D)', s: { b: true } };
  sum.cells['B5'] = { v: "=SUM('Tháng 1:Tháng 3'!E14)", s: { b: true, fmt: 'currency', fill: '#e6f4f1' } };
  return [monthSheet('Tháng 1', 1), monthSheet('Tháng 2', 2), monthSheet('Tháng 3', 3), sum];
}
const isNum = (v: string) => v.trim() !== '' && !isNaN(Number(v));
/** Màu chữ dễ đọc trên nền màu tab trang tính (trắng trên nền đậm, đen trên nền nhạt) */
const inkOn = (bg: string) => {
  const m = /^#?([0-9a-f]{6})$/i.exec(bg.trim());
  if (!m) return '#fff';
  const n = parseInt(m[1], 16), lum = (0.299 * (n >> 16) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255)) / 255;
  return lum > 0.6 ? '#111827' : '#fff';
};
const inRect = (r: number, c: number, x: Rect) => r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1;

/** Ô công thức của trang theo thứ tự hàng → cột (bộ tính dùng để tính trước chuỗi phụ thuộc rất sâu) */
function formulaCells(sd: SheetData | undefined): string[] {
  if (!sd) return [];
  const out: [number, number, string][] = [];
  for (const a in sd.cells) { if (sd.cells[a].v?.startsWith('=')) { const p = parseAddr(a); if (p) out.push([p[0], p[1], a]); } }
  return out.sort((x, y) => x[0] - y[0] || x[1] - y[1]).map((x) => x[2]);
}

/** vùng được truy vết: trang tính thứ s */
type TraceBox = { s: number; r0: number; c0: number; r1: number; c1: number };
const SHEET_SIZES = ['8', '9', '10', '11', '12', '13', '14', '16', '18', '20', '22', '24', '26', '28', '36', '48', '72'];
type SheetShare = { far: Clip; own: Clip };
/** vùng đã Cắt và dán đi: bỏ ô, ô gộp, quy tắc dữ liệu; định dạng có điều kiện chuyển hẳn như Excel */
const clearMoved = (S: SheetData, R: Rect) => {
  for (let i = R.r0; i <= R.r1; i++) for (let j = R.c0; j <= R.c1; j++) delete S.cells[addr(i, j)];
  if (S.merges) S.merges = S.merges.filter((m) => !(m.r0 >= R.r0 && m.r1 <= R.r1 && m.c0 >= R.c0 && m.c1 <= R.c1));
  if (S.valid?.length) S.valid = validClear(S.valid, R);
  if (S.cf?.length) S.cf = cfClearRect(S.cf, R);
};
export default function Sheet({ theme, setTheme, onHome, fileName, initialFile, onFileName, onDirty, openExternal, newDoc, docId, sample, startDirty }: AppProps) {
  /* ô chọn phông: mọi phông đã cài trên máy (như Excel) */
  const fontList = useFontList();
  const [book, setBook] = useState<SheetData[]>(() => (initialFile || !sample ? [{ name: 'Trang 1', cells: {}, setup: defaultSetup() }] : initialBook()));
  /* ---------- tệp thật ---------- */
  const [fileRef, setFileRef] = useState<FileRef | null>(null);
  const [keep, setKeep] = useState<ArrayBuffer | undefined>();
  /** giá trị lưu sẵn của sổ ngoài ('[n]Trang'!A1) đọc từ tệp */
  const extRef = useRef<{ list: ExtBook[]; vals: ExtVals; ver: number }>({ list: [], vals: {}, ver: 0 });
  const [extVer, setExtVer] = useState(0);
  const setExt = (list: ExtBook[], vals?: ExtVals) => { extRef.current = { list, vals: vals ?? extRef.current.vals, ver: extRef.current.ver + 1 }; setExtVer(extRef.current.ver); };
  const [unsupported, setUnsupported] = useState<string[]>([]);
  const [loading, setLoading] = useState(!!initialFile);
  const [savedBook, setSavedBook] = useState<SheetData[] | null>(null);
  useEffect(() => { if (savedBook === null && !initialFile) setSavedBook(book); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const [forceDirty, setForceDirty] = useState(!!startDirty);
  // bảo vệ tệp: mật khẩu mở/sửa, chế độ Chỉ đọc (Mục 7.11)
  const fprot = useFileProt('sheet', () => setForceDirty(true));
  const dirty = forceDirty || (savedBook !== null && book !== savedBook);
  const [active, setActive] = useState(0);
  const [group, setGroup] = useState<number[]>([0]);
  const ctxToggleAt = useRef(0);
  const touchFf = useFormFactor().ff !== 'desktop';
  const [anchor, setAnchor] = useState<[number, number]>([0, 0]);
  const [focus, setFocus] = useState<[number, number]>([0, 0]);
  const [stShow, setStShow] = useState<{ avg: boolean; count: boolean; ncount: boolean; min: boolean; max: boolean; sum: boolean }>(() => {
    const d = { avg: true, count: true, ncount: false, min: false, max: false, sum: true };
    try { return { ...d, ...JSON.parse(localStorage.getItem('poffice.sheet.status') ?? '{}') }; } catch { return d; }
  });
  const [stMenu, setStMenu] = useState<{ x: number; y: number } | null>(null);
  const [actIn, setActIn] = useState<{ a: [number, number]; f: [number, number]; s: number; p: [number, number] } | null>(null);
  /** Các vùng chọn thêm bằng Ctrl+bấm/kéo (như Excel); vùng đang thao tác vẫn là anchor–focus */
  const [extra, setExtra] = useState<Rect[]>([]);
  /** Đang kéo đổi độ rộng cột/chiều cao hàng: không đổi vùng chọn khi chuột đi qua tiêu đề/ô */
  const resizing = useRef(false);
  const [editing, setEditing] = useState<string | null>(null);
  const [draft, setDraft] = useState('');
  /* Gõ công thức như Excel: chế độ Nhập (gõ thẳng vào ô – phím mũi tên trỏ ô hoặc kết thúc nhập) / Sửa (F2, bấm đúp,
     thanh công thức – phím mũi tên dời con trỏ chữ); point: tham chiếu vừa đưa vào bằng chuột/phím mũi tên (bấm hoặc
     bấm mũi tên tiếp thì thay tham chiếu đó, Shift mở rộng thành vùng). */
  const [editMode, setEditMode] = useState<'enter' | 'edit'>('enter');
  const [point, setPoint] = useState<{ start: number; end: number; anchor: [number, number]; cur: [number, number] } | null>(null);
  const edRef = useRef<HTMLTextAreaElement | null>(null);
  const pointDrag = useRef(false);
  const caretInit = useRef<number | null>(null);
  const [caret, setCaret] = useState(0);
  /* S33: con trỏ chữ và vùng bôi chọn của ô sửa công thức được VẼ ở lớp chữ màu (không dùng con trỏ của textarea trong suốt) –
     lớp chữ màu và textarea có thể đo chữ lệch nhau (WebKit/Tauri trên macOS), con trỏ thật khi đó lọt vào giữa "1" và "3" của D13 */
  const pendSel = useRef<number | null>(null);
  const [edSel, setEdSel] = useState<{ el: 'cell' | 'fx'; s: number; e: number; back: boolean } | null>(null);
  const fxHl = useRef<HTMLDivElement | null>(null);
  const fxRef = useRef<HTMLTextAreaElement | null>(null);
  /** trang tính của ô đang sửa (khi trỏ sang trang khác để lấy tham chiếu 'Trang 2'!A1) */
  const [editSheet, setEditSheet] = useState(0);
  const [acSel, setAcSel] = useState(0);
  const [acOff, setAcOff] = useState(false);
  // màn trong máy gập / máy tính bảng: ô lớn hơn cho ngón tay (dự thảo 3.20)
  const [zoom, setZoom] = useState(() => (currentFormFactor() === 'tablet' ? 125 : 100));
  // cắm/rút màn hình ngoài: mức mặc định của màn cũ (125 % ở màn trong, 100 % ở máy tính) đổi theo màn mới; mức người dùng tự chọn giữ nguyên
  const ffNow = currentFormFactor(), ffWas = useRef(ffNow);
  useEffect(() => { const o = ffWas.current; ffWas.current = ffNow; if (o === ffNow) return; const def = (f: string) => (f === 'tablet' ? 125 : 100); setZoom((v) => (v === def(o) ? def(ffNow) : v)); }, [ffNow]);
  const zoomRef = useRef(zoom); zoomRef.current = zoom;
  const [view, setView] = useState<View>('normal');
  const [showGrid, setShowGrid] = useState(true);
  const [showHead0, setShowHead] = useState(true);
  /* Chế độ tập trung trên máy cảm ứng (kế hoạch 3.31): chỉ còn nội dung trang tính đang mở, chỉ để xem. Tiêu đề hàng cột ẩn tạm, mức phóng khi xem
     cũng là tạm: thoát ra trở lại như trước, ghi tệp lúc đang xem vẫn theo thiết lập cũ (nguyên tắc: chỉ xem thì không đổi trang tính). */
  const [zen, setZenOn] = useState<{ zoom: number; top: number; left: number } | null>(null);
  const showHead = showHead0 && !zen;
  /** cách xem của các trang tính đã rời đi (trang chưa mở lấy theo tệp) */
  const vws = useRef(new Map<string, SheetViewSt>());
  /** cách xem vừa nạp khi chuyển trang (không phải người dùng đổi) */
  const viewSet = useRef('');
  const viewKey = (v?: SheetViewSt) => JSON.stringify([v?.zoom ?? 100, v?.gridlines !== false, v?.heads !== false, !!v?.formulas, v?.mode ?? 'normal']);
  const viewSnap = useRef<{ i: number; v: SheetViewSt } | null>(null);
  const viewReset = useRef(false);
  const viewOf = (sd: SheetData) => vws.current.get(sd.name) ?? sd.view;
  /* Thiết lập trang: mở đúng thẻ (Lề tùy chỉnh…, In tiêu đề…) như Excel; printReq mở Tệp › In (nút Xem trước khi in) */
  const [setupTab, setSetupTab] = useState<SetupTab>('page');
  const [printReq, setPrintReq] = useState(0);
  const openSetup = (t: SetupTab = 'page') => { setSetupTab(t); setDialog('setup'); };
  /* Bố cục trang: sửa đầu/chân trang tại chỗ theo ba phần trái/giữa/phải như Excel, kèm tab ngữ cảnh "Đầu trang & Chân trang" */
  type HfField = 'header' | 'footer' | 'evenHeader' | 'evenFooter' | 'firstHeader' | 'firstFooter';
  const [hfEdit, setHfEdit] = useState<null | { page: number; part: 'hdr' | 'ftr'; sec: number; key: HfField }>(null);
  const [hfDraft, setHfDraft] = useState('');
  const hfRef = useRef<HTMLTextAreaElement | null>(null);
  const [reqTab, setReqTab] = useState<{ id: string; n: number } | undefined>();
  /* Xem ngắt trang như Excel: kéo đường viền vùng in (t/b/l/r) và đường ngắt trang (row/col); at = hàng/cột mới */
  type PbDrag = { /** vùng in thứ mấy */ ai: number; kind: 't' | 'b' | 'l' | 'r' | 'row' | 'col'; from: number; at: number; idx: number; man: boolean };
  const [pbDrag, setPbDrag] = useState<PbDrag | null>(null);
  const pbRef = useRef<PbDrag | null>(null);
  const [pbSeen, setPbSeen] = useState(false);
  const [showFbar, setShowFbar] = useState(true);
  const [showFormulas, setShowFormulas] = useState(false);
  const [sizeHint, setSizeHint] = useState<string | null>(null);
  const [drawBd, setDrawBd] = useState<null | 'border' | 'grid' | 'erase'>(null);
  /** nút Viền ô nhớ lệnh viền dùng lần cuối (bấm phần trái của nút tách áp lại lệnh đó, như Excel) */
  const [lastBd, setLastBd] = useState<{ k: string; label: string; icon: React.ReactNode }>({ k: 'bottom', label: 'Viền dưới', icon: MI.bBottom });
  const LastBdIcon = useMemo(() => { const El = () => <>{lastBd.icon}</>; return El as unknown as NonNullable<Cmd['icon']>; }, [lastBd]);
  const [bdDrag, setBdDrag] = useState<Rect | null>(null);
  const [bdColor, setBdColor] = useState<string | undefined>(undefined);
  const [bdStyle, setBdStyle] = useState<BorderK>('thin');
  const [fmtInit, setFmtInit] = useState<{ tab: FmtTab; style: Style; borders: BorderInit; used: string[]; sample?: number | string | boolean; merged: boolean } | null>(null);
  const [olAsk, setOlAsk] = useState<null | 'group' | 'ungroup' | 'set'>(null);
  const [dialog, setDialog] = useState<null | 'extlinks' | 'sort' | 'spell' | 'setup' | 'symbol' | 'fn' | 'format' | 'goto' | 'find' | 'note' | 'pspecial' | 'insclip' | 'gspecial' | 'names' | 'defname' | 'ttc' | 'valid' | 'link' | 'chart' | 'colw' | 'rowh' | 'shrename' | 'shmove' | 'shunhide' | 'shdelete' | 'inscells' | 'delcells' | 'stdw' | 'protect' | 'unprotect'>(null);
  const [defs, setDefs] = useState<Record<string, string>>({ Don_gia: "'Tháng 1'!$D$2:$D$13", Thanh_tien_Q1: "'Tháng 1:Tháng 3'!$E$14" });
  const [calcMode, setCalcMode] = useState<'auto' | 'manual'>('auto');
  const [frozen, setFrozen] = useState<SheetData[] | null>(null);
  const [marks, setMarks] = useState<Set<string> | null>(null);
  const [trace, setTrace] = useState<null | { kind: 'pre' | 'dep'; sheet: number; from: string; boxes: TraceBox[] }>(null);
  const [fnCat, setFnCat] = useState<string>('Tất cả');
  const [chartEdit, setChartEdit] = useState<number | null>(null);
  const [selChart, setSelChart] = useState<number | null>(null);
  const [vpop, setVpop] = useState<{ x: number; y: number; list: string[] } | null>(null);
  /** hộp thoại của Bảng: Tạo bảng, Đổi kích thước, Xóa trùng lặp, Chuyển thành vùng dữ liệu */
  const [tblDlg, setTblDlg] = useState<null | { k: 'create'; style: string; rect: Rect; header: boolean } | { k: 'resize'; t: TableDef } | { k: 'dedup'; rect: Rect; header: boolean; t?: TableDef } | { k: 'convert'; t: TableDef }>(null);
  /** kiểu bảng đang rê chuột trên thư viện: hiện thử ngay trên bảng (như Excel) */
  const [tsPreview, setTsPreview] = useState<{ t: TableDef; style: string } | null>(null);
  /** Kiểu ô: xem trước khi rê chuột trên thư viện; hộp thoại Kiểu (mới / sửa; old = tên cũ khi sửa) */
  const [csPreview, setCsPreview] = useState<NamedStyle | null>(null);
  /** Tìm và chọn (S22): hộp Tìm và Thay thế không chặn + tùy chọn nhớ trong phiên như Excel; lịch sử Đi tới */
  const [findDlg, setFindDlg] = useState<null | 'find' | 'replace'>(null);
  const [findOpts, setFindOpts] = useState<FindOpts>({ what: '', within: 'sheet', by: 'rows', look: 'formulas', matchCase: false, whole: false, fmt: null });
  const [replText, setReplText] = useState('');
  const [replFmt, setReplFmt] = useState<Style | null>(null);
  const findScopeRef = useRef<Rect | null>(null);
  const [gotoHist, setGotoHist] = useState<string[]>([]);
  /** nhiều đối tượng đang chọn (Chọn đối tượng, Đi tới đặc biệt › Đối tượng, Ctrl+bấm trong Ngăn Chọn): khóa 'c<chỉ số>' / 'p<id>' */
  const [objMulti, setObjMulti] = useState<string[] | null>(null);
  const [pickObj, setPickObj] = useState(false);
  const [objBox, setObjBox] = useState<{ x0: number; y0: number; x1: number; y1: number } | null>(null);
  const [selPane, setSelPane] = useState(false);
  /** thẻ nhận xét luồng đang mở: pinned = mở bằng lệnh/bấm (giữ tới khi bấm ra ngoài); không pinned = đang rê chuột lên ô */
  const [cmtCard, setCmtCard] = useState<{ a: string; pinned: boolean; reply?: boolean } | null>(null);
  const [cmtPane, setCmtPane] = useState(false);
  /** nhận xét mới đang soạn trong ngăn Nhận xét (ô chưa có nhận xét) */
  const [cmtNew, setCmtNew] = useState<string | null>(null);
  const cmtTimer = useRef(0);
  const [styleDlg, setStyleDlg] = useState<null | { mode: 'new' | 'edit'; init: NamedStyle; old?: string; apply?: boolean }>(null);
  /** hộp thoại Định dạng có điều kiện đang mở; cfPreview: quy tắc xem trước trực tiếp (rê chuột trên thư viện, gõ trong hộp thoại nhanh) */
  const [cfDlg, setCfDlg] = useState<null | { k: 'quick'; q: QuickKind; init: { a?: string; b?: string; text?: string } } | { k: 'rule'; rule?: CF } | { k: 'manage' }>(null);
  const [cfPreview, setCfPreview] = useState<CF | null>(null);
  /** thanh công thức mở rộng nhiều dòng (Ctrl+Shift+U như Excel) */
  const [fxTall, setFxTall] = useState(false);
  const [printScope, setPrintScope] = useState<'selected' | 'book' | 'selection'>('selected');
  /** cell/tab: menu chuột phải dựng lại ở lần vẽ kế tiếp (sau khi vùng chọn / trang tính đã cập nhật) – lệnh tác động đúng chỗ vừa bấm như Excel */
  const [menu, setMenu] = useState<{ x: number; y: number; items: MenuItem[]; cols?: number; cell?: 'cell' | 'row' | 'col'; tab?: number } | null>(null);
  const viewLock = useViewOnly();
  const [lastFill, setLastFill] = useState('#FFE699');
  const [lastColor, setLastColor] = useState('#C00000');
  const [fpop, setFpop] = useState<{ x: number; y: number; c: number } | null>(null);
  const [history, setHistory] = useState<SheetData[][]>([]);
  const [future, setFuture] = useState<SheetData[][]>([]);
  const [clipRaw, setClip] = useState<Clip | null>(null);
  const clip = useMemo(() => { if (!clipRaw || clipRaw.far) return clipRaw; const k = book.findIndex((x) => x.name === clipRaw.name); return k < 0 ? null : k === clipRaw.sheet ? clipRaw : { ...clipRaw, sheet: k }; }, [clipRaw, book]);
  /** đang kéo ô vuông điền (fill) hoặc viền vùng chọn để dời ô (move): ô dưới con trỏ, chỗ con trỏ, có giữ Ctrl, nút chuột */
  const [drag, setDrag] = useState<Drag | null>(null);
  const dragAt = useRef<Drag | null>(null);
  /** thao tác dán/điền vừa xong: nút tùy chọn ở góc dưới phải, chọn cách khác thì làm lại từ sổ trước thao tác (base) */
  const [after, setAfter] = useState<null | { base: SheetData[]; si: number; box: Rect; kind: 'fill' | 'paste'; items: () => MenuItem[] }>(null);
  /** sổ làm gốc cho lần commit kế tiếp khi đổi tùy chọn dán/điền (thay kết quả vừa có, vẫn là một bước Hoàn tác) */
  const redoFrom = useRef<SheetData[] | null>(null);
  /** thời điểm còn phải chặn menu chuột phải của ô (vừa thả kéo bằng nút phải) */
  const noCtx = useRef(0);
  const [askMove, setAskMove] = useState<null | (() => void)>(null);
  const [offs, setOffs] = useState<{ top: number[]; left: number[]; sx?: number }>({ top: [], left: [] });
  const gridRef = useRef<HTMLDivElement>(null);
  /** Chép định dạng như Excel: mẫu định dạng của vùng nguồn (lặp lại theo vùng đích); sticky = bấm đúp, chép hàng loạt */
  /** Chép định dạng: st = kiểu từng ô nguồn; merges = ô gộp trong vùng nguồn (tọa độ tương đối);
      colW/rowH = độ rộng cột/chiều cao hàng khi nguồn là cả cột/cả hàng (như Excel) */
  const [painter, setPainter] = useState<null | { st: (Style | undefined)[][]; sticky: boolean; merges?: Rect[]; colW?: (number | undefined)[]; rowH?: (number | undefined)[]; cf?: CF[]; src?: Rect }>(null);
  const painterAt = useRef(0);
  const tableRef = useRef<HTMLTableElement>(null);
  /* ảnh, nét vẽ, chia cửa sổ, cửa sổ mới, tự lưu */
  const [selPic, setSelPic] = useState<string | null>(null);
  /** hình vẽ đang gõ chữ; hộp Tô chuyển màu, Kích thước của hình đang chọn */
  const [shpEdit, setShpEdit] = useState<string | null>(null), [shpDlg, setShpDlg] = useState<'grad' | 'size' | null>(null);
  const shpImg = useRef<HTMLInputElement>(null);
  // chọn ô khác hoặc đổi trang tính thì thôi chọn ảnh, biểu đồ (Delete, Ctrl+C sau đó tác động vào ô)
  useEffect(() => { setSelChart(null); setSelPic(null); setObjMulti(null); }, [anchor, active]);
  const [drawTool, setDrawTool] = useState<null | 'pen' | 'hl' | 'erase'>(null);
  const [penColor, setPenColor] = useState('#000000');
  const [penW, setPenW] = useState(3);
  const picInput = useRef<HTMLInputElement>(null);
  /* Dạng xem tùy chỉnh (Xem › Dạng xem tùy chỉnh) như Excel – không dùng được khi sổ có bảng */
  const [cviews, setCviews] = useState<CustomView[]>([]);
  const [cvDlg, setCvDlg] = useState(false);
  const selStr = (a: [number, number], f: [number, number]) => { const s0 = addr(Math.min(a[0], f[0]), Math.min(a[1], f[1])), s1 = addr(Math.max(a[0], f[0]), Math.max(a[1], f[1])); return s0 === s1 ? s0 : `${s0}:${s1}`; };
  const addView = (name: string, print: boolean, hidden: boolean) => {
    const sheets: Record<string, CvSnap> = {};
    book.forEach((sd, i) => {
      const act = i === active, vw = views.current.get(sd.name);
      const zeros = (m?: Record<number, number>) => Object.entries(m ?? {}).filter(([, v]) => v === 0).map(([k]) => +k);
      sheets[sd.name] = {
        zoom: act ? zoom : viewOf(sd)?.zoom ?? 100, freeze: sd.freeze && (sd.freeze.r || sd.freeze.c) ? { ...sd.freeze } : null,
        sel: act ? selStr(anchor, focus) : vw ? selStr(vw.anchor, vw.focus) : 'A1', grid: act ? showGrid : viewOf(sd)?.gridlines !== false,
        ...(hidden ? { hidRows: zeros(sd.rowH), hidCols: zeros(sd.colW), filter: sd.filter ? JSON.parse(JSON.stringify(sd.filter)) : null } : {}),
        ...(print ? { setup: JSON.parse(JSON.stringify(sd.setup)), breaks: sd.breaks ? JSON.parse(JSON.stringify(sd.breaks)) : null } : {}),
      };
    });
    const guid = '{' + crypto.randomUUID().toUpperCase() + '}';
    setCviews((vs) => [...vs.filter((v) => v.name !== name), { guid, name, active: book[active].name, print, hidden, sheets, po: true }].sort((a, b) => a.name.localeCompare(b.name, 'vi')));
    setForceDirty(true); setCvDlg(false);
    notify(`Đã thêm dạng xem “${name}”.`);
  };
  const showView = (v: CustomView) => {
    setCvDlg(false); viewReset.current = true;
    commit((b) => {
      b.forEach((sd) => {
        const sn = v.sheets[sd.name]; if (!sn) return;
        if (sn.freeze !== undefined) { if (sn.freeze) sd.freeze = { ...sn.freeze }; else delete sd.freeze; }
        if (v.hidden && sn.hidRows) { const rh = { ...(sd.rowH ?? {}) }; for (const k of Object.keys(rh)) if (rh[+k] === 0) delete rh[+k]; sn.hidRows.forEach((r) => (rh[r] = 0)); sd.rowH = rh; }
        if (v.hidden && sn.hidCols) { const cw = { ...(sd.colW ?? {}) }; for (const k of Object.keys(cw)) if (cw[+k] === 0) delete cw[+k]; sn.hidCols.forEach((c) => (cw[c] = 0)); sd.colW = cw; }
        if (v.hidden && sn.filter !== undefined) { if (sn.filter) sd.filter = JSON.parse(JSON.stringify(sn.filter)); else delete sd.filter; }
        if (v.print && sn.setup) { sd.setup = JSON.parse(JSON.stringify(sn.setup)); if (sn.breaks) sd.breaks = JSON.parse(JSON.stringify(sn.breaks)); else delete sd.breaks; }
        sd.view = { ...(viewOf(sd) ?? {}), zoom: sn.zoom ?? 100, gridlines: sn.grid !== false };
        if (sn.sel) { const [x, y] = sn.sel.split(':'); const p0 = parseAddr(x), p1 = parseAddr(y ?? x); if (p0 && p1) views.current.set(sd.name, { ...(views.current.get(sd.name) ?? { top: 0, left: 0 }), anchor: p0, focus: p1 }); }
      });
      return b;
    });
    Object.keys(v.sheets).forEach((n) => vws.current.delete(n));
    const ai = book.findIndex((x) => x.name === v.active);
    const sn = v.sheets[v.active];
    if (sn) { setZoom(Math.max(25, Math.min(400, sn.zoom ?? 100))); setShowGrid(sn.grid !== false); }
    if (ai >= 0 && ai !== active) { setActive(ai); setGroup([ai]); }
    else if (sn?.sel) { const [x, y] = sn.sel.split(':'); const p0 = parseAddr(x), p1 = parseAddr(y ?? x); if (p0 && p1) { setAnchor(p0); setFocus(p1); } }
    notify(`Đang hiện dạng xem “${v.name}”.`);
  };
  /* Ảnh nền trang tính (Bố cục trang › Nền / Xóa nền) như Excel: lát từ ô A1, chỉ hiện trên màn hình, không in */
  const bgInput = useRef<HTMLInputElement>(null);
  const setBackground = (f: File) => {
    const rd = new FileReader();
    rd.onload = () => {
      const src = String(rd.result); const im = new window.Image();
      im.onload = () => { if (commit((b) => { b[active].bg = { src, w: im.naturalWidth || 64, h: im.naturalHeight || 64 }; return b; }, 'any')) notify('Đã đặt ảnh nền cho trang tính (chỉ hiện trên màn hình, không in). Bố cục trang › Xóa nền để bỏ.'); };
      im.onerror = () => notify('Không đọc được ảnh này.');
      im.src = src;
    };
    rd.readAsDataURL(f);
  };
  const deleteBackground = () => { if (commit((b) => { delete b[active].bg; return b; }, 'any')) notify('Đã xóa ảnh nền trang tính.'); };
  /* Chia cửa sổ như Excel: tối đa bốn ngăn tl, tr, bl, br; hai ngăn cạnh nhau cuộn dọc cùng nhau, hai ngăn trên dưới cuộn ngang cùng nhau.
     Ngăn đang làm việc (chạm vào là đổi) giữ gridRef, tableRef: phím, kéo, tay cầm, cuộn theo ô đều theo ngăn đó. */
  const [paneSt, setActPane] = useState<PaneKey>('br');
  const paneEls = useRef<Partial<Record<PaneKey, HTMLDivElement | null>>>({});
  /** chỗ đang cuộn của từng trang tính đang chia: t, b là hàng ngăn trên, dưới; l, r là cột ngăn trái, phải (điểm ảnh màn hình) */
  const paneAt = useRef(new Map<string, { t: number; b: number; l: number; r: number }>());
  /** khung nhìn của hàng ngăn không làm việc và bộ báo vẽ lại của nó; bề rộng xa nhất ngăn khác đang xem tới */
  const vpOther = useRef<GridWin>({ top: 0, left: 0, h: 800, w: 1200 }), otherSubs = useRef(new Set<() => void>());
  const [otherFar, setOtherFar] = useState({ right: 0, bottom: 0 });
  const [splitDrag, setSplitDrag] = useState<{ x?: number; y?: number } | null>(null);
  const [autoSave, setAutoSave] = useState(false);
  const syncId = useMemo(() => /[;&]sync=([\w-]+)/.exec(location.hash)?.[1] ?? null, []);
  const chanRef = useRef<BroadcastChannel | null>(null);
  const [chanId, setChanId] = useState<string | null>(syncId);
  const fromPeer = useRef(false);

  const sheet = book[active];
  const hasR = !!sheet.split && (sheet.split.y !== undefined ? sheet.split.y > 0 : sheet.split.r > 0), hasC = !!sheet.split && (sheet.split.x !== undefined ? sheet.split.x > 0 : sheet.split.c > 0);
  /** ngăn đang làm việc; trang không có vạch nào thì chỉ còn ngăn br */
  const actPane = ((hasR ? paneSt[0] : 'b') + (hasC ? paneSt[1] : 'r')) as PaneKey;
  /** phông mặc định của sổ (kiểu Normal của tệp) – lưới, tự vừa, thanh công cụ dùng chung */
  const dfont = fontOfSheet(sheet);
  setFitFont(dfont);
  /* ---------- kích thước lưới động: theo vùng có dữ liệu, tối thiểu MIN_ROWS × MIN_COLS, tự mở rộng khi cuộn ---------- */
  const [extraRows, setExtraRows] = useState(0);
  const [extraCols, setExtraCols] = useState(0);
  const ext = useMemo(() => {
    const e = cellsExtent(sheet.cells);
    let mr = Math.max(0, e.all[0]), mc = Math.max(0, e.all[1]);
    sheet.merges?.forEach((m) => { mr = Math.max(mr, m.r1); mc = Math.max(mc, m.c1); });
    /* Độ rộng cột/chiều cao hàng KHÔNG mở rộng lưới (Excel cũng không tính vào vùng đã dùng): tệp đặt độ rộng tới cột 16.147
       hay ẩn mọi cột sau vùng dữ liệu (<col min="22" max="16384" hidden="1"/>) từng làm lưới vẽ 16.000 cột × mỗi hàng → treo, hết bộ nhớ. */
    return { mr, mc };
  }, [sheet]);
  const ROWS = Math.min(1048576, Math.max(MIN_ROWS, ext.mr + 50, extraRows));
  const COLS = Math.min(16384, Math.max(MIN_COLS, ext.mc + 10, extraCols));
  /* vùng nhìn thấy của khung cuộn (để chỉ vẽ các hàng trong tầm nhìn) */
  const [vp, setVpS] = useState<GridWin>({ top: 0, left: 0, h: 800, w: 1200 });
  /** khung nhìn mới nhất; cuộn dọc chỉ báo cho thân lưới (rowSubs), không vẽ lại cả Sheet */
  const vpNow = useRef(vp), rowSubs = useRef(new Set<() => void>());
  const setVp = (v: GridWin) => { vpNow.current = v; setVpS(v); };
  const gridEnd = useRef(0);
  /** chiều cao thật của các hàng cao hơn số đã đặt (chữ to, xuống dòng mà chưa đặt chiều cao): hàng đệm phải tính đúng số này,
      không thì hàng vào/ra khỏi đoạn đang vẽ là cả lưới nhảy lên xuống vài điểm khi cuộn */
  const realH = useRef<{ key: unknown; m: Map<number, number> }>({ key: null, m: new Map() });
  /** đang giữ chuột trên thanh cuộn: chưa nối dài lưới (nối dài lúc này thì con trượt ngắn lại, trang nhảy) */
  const barHeld = useRef(false);
  const lastScroll = useRef({ top: 0, left: 0 });
  /* Mỗi trang tính nhớ vị trí cuộn và vùng chọn riêng (như Excel): sang trang khác rồi quay lại vẫn đúng chỗ cũ;
     trang chưa xem mở ở A1 – trước đây giữ vị trí cuộn của trang trước (Ctrl+End ở trang 20.000 hàng rồi sang trang
     50 hàng thì thấy trang trắng). */
  const views = useRef(new Map<string, { top: number; left: number; anchor: [number, number]; focus: [number, number] }>());
  const curView = (): SheetViewSt => ({ ...(book[active]?.view?.raw ? { raw: book[active].view!.raw } : {}), zoom: zen?.zoom ?? zoom, gridlines: showGrid, heads: showHead0, formulas: showFormulas, mode: view });
  const applyView = (v?: SheetViewSt) => { setZoom(Math.max(25, Math.min(400, v?.zoom ?? 100))); setShowGrid(v?.gridlines !== false); setShowHead(v?.heads !== false); setShowFormulas(!!v?.formulas); setView(v?.mode ?? 'normal'); };
  const setZen = (on: boolean) => {
    const el = () => gridRef.current?.parentElement;
    if (on) { const e = el(); setFpop(null); setMenu(null); setZenOn({ zoom, top: e?.scrollTop ?? 0, left: e?.scrollLeft ?? 0 }); return; }
    if (!zen) return;
    const k = zen; setZoom(k.zoom); setZenOn(null);
    const put = () => { const e = el(); if (e) { e.scrollTop = k.top; e.scrollLeft = k.left; } }; requestAnimationFrame(() => { put(); requestAnimationFrame(put); });
  };
  /** sổ để ghi ra tệp: kèm cách xem hiện tại của từng trang */
  const bookOut = () => book.map((sd0, i) => { const sd = i === active ? splitOut(sd0) : sd0, v = i === active ? curView() : vws.current.get(sd.name); return v ? { ...sd, view: v } : sd; });
  const prevActive = useRef<{ i: number; name: string } | null>(null);
  /** vùng chọn của lần vẽ trước (để nhớ đúng vùng chọn của trang vừa rời) và vùng chọn đích khi nhảy sang trang khác
      (Ô tên/Đi tới tên vùng, Tìm, siêu liên kết) – không thì vùng chọn cũ của trang đích đè lên đích nhảy tới */
  const selSnap = useRef<{ i: number; anchor: [number, number]; focus: [number, number] } | null>(null);
  const jumpSel = useRef<{ anchor: [number, number]; focus: [number, number] } | null>(null);
  useLayoutEffect(() => {
    const prev = prevActive.current, name = book[active]?.name ?? '';
    prevActive.current = { i: active, name };
    if (!prev || prev.name === name) { jumpSel.current = null; return; }
    const snap = selSnap.current?.i === prev.i ? selSnap.current : { anchor, focus };
    views.current.set(prev.name, { ...lastScroll.current, anchor: snap.anchor, focus: snap.focus });
    // mức thu phóng, chế độ xem, đường lưới… riêng từng trang tính như Excel
    if (!viewReset.current && viewSnap.current?.i === prev.i) vws.current.set(prev.name, viewSnap.current.v);
    viewReset.current = false; { const v = viewOf(book[active]); viewSet.current = viewKey(v); applyView(v); }
    const v = views.current.get(name) ?? { top: 0, left: 0, anchor: [0, 0] as [number, number], focus: [0, 0] as [number, number] };
    const j = jumpSel.current; jumpSel.current = null;
    setExtraRows(0); setExtraCols(0);
    setAnchor(j ? j.anchor : v.anchor); setFocus(j ? j.focus : v.focus);
    const el = gridRef.current?.parentElement;
    if (el) { el.scrollTop = v.top; el.scrollLeft = v.left; lastScroll.current = { top: v.top, left: v.left }; setVp({ ...vpNow.current, top: el.scrollTop, left: el.scrollLeft }); requestAnimationFrame(() => { el.scrollTop = v.top; el.scrollLeft = v.left; }); }
  }, [active]); // eslint-disable-line react-hooks/exhaustive-deps
  useLayoutEffect(() => {
    selSnap.current = { i: active, anchor, focus }; const nm = book[active]?.name ?? '', p = prevActive.current;
    if (p && p.i === active && p.name !== nm) prevActive.current = { i: active, name: nm }; // đổi tên trang đang mở
    const now = curView(), was = viewSnap.current; viewSnap.current = { i: active, v: now };
    // đang chọn nhóm trang tính: đổi đường lưới, tiêu đề hàng cột, thu phóng, chế độ xem thì mọi trang trong nhóm đổi theo (như Excel)
    if (group.length > 1 && was?.i === active && viewKey(was.v) !== viewKey(now) && viewKey(now) !== viewSet.current) {
      const ch = Object.fromEntries((['zoom', 'gridlines', 'heads', 'formulas', 'mode'] as const).filter((k) => was.v[k] !== now[k]).map((k) => [k, now[k]])) as Partial<SheetViewSt>;
      for (const i of group) if (i !== active && book[i]) vws.current.set(book[i].name, { ...(viewOf(book[i]) ?? {}), ...ch } as SheetViewSt);
    }
  });
  useEffect(() => {
    const el = gridRef.current?.parentElement;
    if (!el) return;
    let raf = 0, late = 0, seen = { top: -1e9, left: -1e9, h: 0, w: 0 };
    const put = () => { clearTimeout(late); seen = { top: el.scrollTop, left: el.scrollLeft, h: el.clientHeight, w: el.clientWidth };
      const was = vpNow.current, z = (zoomRef.current || 100) / 100;
      if (seen.left === was.left && seen.h === was.h && seen.w === was.w && (seen.top + seen.h) / z <= gridEnd.current - 300) { vpNow.current = seen; rowSubs.current.forEach((f) => f()); } else setVp(seen); };
    const on = () => {
      lastScroll.current = { top: el.scrollTop, left: el.scrollLeft };
      cancelAnimationFrame(raf);
      // lưới đã vẽ sẵn một đoạn ngoài khung nhìn: cuộn trong đoạn đó thì chưa vẽ lại (vẽ mỗi khung hình làm cuộn giật), dừng cuộn mới cập nhật
      if (el.clientHeight === seen.h && el.clientWidth === seen.w && Math.abs(el.scrollTop - seen.top) < 380 && Math.abs(el.scrollLeft - seen.left) < 380) { clearTimeout(late); late = window.setTimeout(put, 140); return; }
      raf = requestAnimationFrame(put); };
    const hold = (e: PointerEvent) => { if (e.target !== el) return; const b = el.getBoundingClientRect(); barHeld.current = e.clientX >= b.left + el.clientWidth || e.clientY >= b.top + el.clientHeight; };
    // Chromium không báo nhả chuột sau khi kéo thanh cuộn: lần rê chuột đầu tiên không còn giữ nút cũng tính là đã nhả
    const free = (e: PointerEvent) => { if (barHeld.current && !(e.type === 'pointermove' && e.buttons)) { barHeld.current = false; setVp({ ...vpNow.current }); } };
    on();
    el.addEventListener('scroll', on, { passive: true });
    el.addEventListener('pointerdown', hold); (['pointerup', 'pointercancel', 'pointermove'] as const).forEach((k) => window.addEventListener(k, free, true));
    const ro = new ResizeObserver(on); ro.observe(el);
    return () => { barHeld.current = false; el.removeEventListener('pointerdown', hold); (['pointerup', 'pointercancel', 'pointermove'] as const).forEach((k) => window.removeEventListener(k, free, true)); cancelAnimationFrame(raf); clearTimeout(late); el.removeEventListener('scroll', on); ro.disconnect(); };
  }, [!!sheet.split, view, actPane]); // eslint-disable-line react-hooks/exhaustive-deps
  /** nút tùy chọn dán/điền: còn hiện khi thao tác đó vẫn là bước sửa mới nhất */
  const afterOn = !!after && after.si === active && !future.length && history[history.length - 1] === after.base && !viewLock;
  const afterRef = useRef<HTMLButtonElement>(null);
  const placeAfter = () => {
    const el = afterRef.current, g = gridRef.current; if (!el || !g || !after) return;
    const { r1: r, c1: c } = after.box, m = mergeOf(r, c), td = g.querySelector<HTMLElement>(`td[data-a="${m ? addr(m.r0, m.c0) : addr(r, c)}"]`);
    if (!td) { el.style.display = 'none'; return; }
    const a = td.getBoundingClientRect(), b = g.getBoundingClientRect(), z = zoom / 100;
    el.style.display = ''; el.style.left = `${(a.right - b.left) / z + 4}px`; el.style.top = `${(a.bottom - b.top) / z + 4}px`;
  };
  useLayoutEffect(placeAfter);
  /* KB-134 (S35): Ctrl + con lăn, chụm hai ngón trên bàn di chuột: ô dưới con trỏ đứng yên khi thu phóng (trước đây giữ góc trái trên nên ô đang chụm trôi khỏi vùng nhìn).
     Thu phóng bằng thanh trượt, nút, phím vẫn giữ góc trái trên như cũ. */
  const zPrev = useRef(zoom), zFloat = useRef<{ l: number; t: number } | null>(null);
  useLayoutEffect(() => {
    const z0 = zPrev.current; zPrev.current = zoom; const a = zoomPoint, el = gridRef.current?.parentElement;
    if (z0 === zoom || !el || performance.now() - a.t > 400) return;
    const b = el.getBoundingClientRect(); if (a.x < b.left || a.x > b.right || a.y < b.top || a.y > b.bottom) return;
    // WebKit làm tròn vị trí cuộn về số nguyên: nhớ vị trí lẻ của lần trước để chụm liên tục không trôi dần
    const k = zoom / z0, ox = a.x - b.left, oy = a.y - b.top, f = zFloat.current, near = (p: number, q: number) => Math.abs(p - q) < 1.5;
    const L0 = f && near(f.l, el.scrollLeft) ? f.l : el.scrollLeft, T0 = f && near(f.t, el.scrollTop) ? f.t : el.scrollTop;
    const l = Math.max(0, (L0 + ox) * k - ox), t = Math.max(0, (T0 + oy) * k - oy); el.scrollLeft = l; el.scrollTop = t; zFloat.current = { l, t };
  }, [zoom]);
  /** sau mỗi lần vẽ thân lưới: nhớ chiều cao thật của hàng; hàng phía trên chỗ đang xem vừa hiện ra cao hơn dự tính thì bù vị trí cuộn */
  const measureRows = () => {
    const t = tableRef.current, el = gridRef.current?.parentElement; if (!t || !el) return;
    const m = realH.current.m, top = el.scrollTop / (zoom / 100); let d = 0, n = 0;
    for (const tr of t.tBodies[0].rows) {
      const k = tr.dataset.r; if (k === undefined) continue;
      const r = +k, was = m.get(r) ?? rowH(r), h = zoom === 100 ? tr.offsetHeight : tr.getBoundingClientRect().height / (zoom / 100); // phóng khác 100 %: hàng cao theo điểm ảnh màn hình, phần lẻ cộng dồn qua nhiều hàng làm khung vùng in lệch (S79)
      if (Math.abs(h - was) < (zoom === 100 ? 1 : 0.05)) continue;
      n++; if (Math.abs(h - rowH(r)) < (zoom === 100 ? 1 : 0.05)) m.delete(r); else m.set(r, h);
      if (r >= fr.r && tr.offsetTop + h <= top) d += h - was;
    }
    if (d && lastScroll.current.top > 0) el.scrollTop += d * (zoom / 100);
    if (n && (view === 'break' || pbSeen)) setPbTick((x) => x + 1);
  };
  const grouped = group.length > 1;
  // Sổ cho bộ tính công thức. Khi chỉ đổi nội dung ô (cùng tên trang, cùng tên vùng), chuyển kết quả đã tính sang sổ mới
  // và chỉ tính lại các ô bị ảnh hưởng (như Excel) – không tính lại cả sổ hàng trăm nghìn công thức sau mỗi lần gõ.
  const prevApi = useRef<{ book: SheetData[]; defs: typeof defs; api: Book; tsig: string; ext: number } | null>(null);
  const bookApi: Book = useMemo(() => {
    // bảng của sổ cho tham chiếu có cấu trúc (BangNhanSu[Lương], [@Lương]) – tên cột lấy từ hàng tiêu đề
    const tbls: TableRef[] = book.flatMap((s, si) => tablesOf(s).map((t) => ({ name: t.name ?? '', si, r0: t.r0, c0: t.c0, r1: t.r1, c1: t.c1, header: !t.noHeader, total: !!t.total,
      cols: Array.from({ length: t.c1 - t.c0 + 1 }, (_, k) => (t.noHeader ? t.hdr?.[k] : s.cells[addr(t.r0, t.c0 + k)]?.v) ?? '') })));
    // hàng ẩn cho SUBTOTAL: 1 = Ẩn/thu gọn nhóm, 2 = bị Lọc ẩn (tính một lần cho mỗi trang có Lọc)
    const filtered = new Map<number, Set<number>>(), closed = new Map<number, Set<number>>(); let filtering = false;
    const rowHidden = (si: number, r: number) => {
      const S = book[si]; if (!S) return 0;
      const f = S.filter;
      if (f && r > f.r0 && r <= f.r1 && !filtering) {
        let set = filtered.get(si);
        if (!set) {
          set = new Set(); filtering = true;
          try { const hide = hideSets(f); for (let rr = f.r0 + 1; rr <= f.r1; rr++) for (const [c, vals] of hide) if (vals.has(display(api, si, addr(rr, c), S.cells[addr(rr, c)]?.s?.fmt).text)) { set.add(rr); break; } }
          finally { filtering = false; }
          filtered.set(si, set);
        }
        if (set.has(r)) return 2;
      }
      if (S.rowH?.[r] === 0) return 1;
      if (!S.groups) return 0;
      let col = closed.get(si); if (!col) closed.set(si, (col = collapsedRows(S.groups)));
      return col.has(r) ? 1 : 0;
    };
    const api: Book = { names: book.map((s) => s.name), raw: (s, a) => book[s]?.cells[a]?.v ?? '', defs, cached: (s, a) => book[s]?.cells[a]?.cv, isArray: (s, a) => !!book[s]?.cells[a]?.arr, formulas: (s) => formulaCells(book[s]), extent: (s) => cellsExtent(book[s]?.cells ?? {}).val, rowHidden, ...(tbls.length ? { tables: tbls } : {}), ...(extRef.current.list.length ? { external: extLookup(extRef.current.vals) } : {}) };
    api.dataTable = (s, a) => dtValue(api, s, a);
    const tsig = JSON.stringify(tbls);
    const prev = prevApi.current;
    if (prev && prev.ext === extVer && prev.defs === defs && prev.tsig === tsig && prev.book.length === book.length && prev.book.every((s, i) => s.name === book[i].name)) {
      const changed: string[] = [];
      let hid = false;
      book.forEach((s, i) => {
        const o = prev.book[i]; if (o === s) return;
        if (o.cells !== s.cells) diffCells(o.cells, s.cells, i, changed);
        if ((o.groups !== s.groups || o.rowH !== s.rowH || o.filter !== s.filter) && JSON.stringify([o.groups, o.rowH, o.filter]) !== JSON.stringify([s.groups, s.rowH, s.filter])) hid = true;
      });
      // ẩn/hiện hàng, nhóm, lọc đổi → SUBTOTAL/AGGREGATE tính lại – ở MỌI trang (ô tổng thường nằm ở trang Tổng hợp riêng)
      if (hid) book.forEach((s, i) => { for (const a of formulaCells(s)) if (/(SUBTOTAL|AGGREGATE)\s*\(/i.test(s.cells[a]?.v ?? '')) changed.push(i + '!' + a); });
      carryMemo(prev.api, api, changed);
    }
    prevApi.current = { book, defs, api, tsig, ext: extVer };
    return api;
  }, [book, defs, extVer]);
  /* ---------- mở / lưu tệp XLSX ---------- */
  const displayName = fileRef?.name ?? fileName ?? 'Du_toan_2026.xlsx';
  /* ---------- liên kết sang sổ khác (sheet/ext-links.ts) ---------- */
  const linkId = useRef(''); if (!linkId.current) linkId.current = WIN + '-' + Math.random().toString(36).slice(2);
  /** số [n] của sổ ngoài tên name; chưa có thì thêm; 0 = chính sổ này */
  const extNo = (name: string, path?: string, live?: string): number => {
    const l = extRef.current.list; if (!path && sameBook(name, displayName) && (!live || live === linkId.current)) return 0;
    let i = l.findIndex((x) => !x.gone && sameBook(x.name, name)); if (i < 0 && /^\d+$/.test(name) && l[+name - 1]) i = +name - 1;
    if (i < 0) { i = l.length; setExt([...l, { name, ...(path ? { target: fileUrl(path + name) } : {}), sheets: [], ...(live ? { live } : {}) }]); askWho(); }
    return i + 1;
  };
  const showExt = (v: string) => extShow(v, extRef.current.list), hideExt = (v: string) => (v.startsWith('=') && v.includes('[') && v.includes('!') ? extHide(v, extNo) : v);
  /** mọi công thức của sổ (kể cả tên vùng) có trỏ sang sổ khác, nhớ theo từng trang */
  const extFs = useRef(new WeakMap<object, string[]>());
  const extFormulas = (): string[] => [...book.flatMap((sd) => { let l = extFs.current.get(sd.cells); if (!l) extFs.current.set(sd.cells, (l = formulaCells(sd).map((a) => sd.cells[a].v).filter((v) => v.includes("'[")))); return l; }), ...Object.values(defs).filter((d) => d.includes("'["))];
  /** giá trị các ô trong vùng được hỏi, theo tên trang chữ thường */
  const readVals = (api: Book, bk: SheetData[], want: Record<string, Rng[]>): ExtVals => {
    const out: ExtVals = {};
    for (const [nm, rs] of Object.entries(want)) {
      const si = bk.findIndex((x) => x.name.toLowerCase() === nm); if (si < 0) continue; const o: ExtVals[string] = (out[nm] = {}), sd = bk[si], [er, ec] = cellsExtent(sd.cells).all;
      const put = (a: string) => { if (!sd.cells[a]?.v) return; try { const v = getValue(api, si, a); if (v !== '') o[a] = typeof v === 'number' || typeof v === 'boolean' ? v : String(v); } catch (e) { o[a] = { err: (e as Error).message }; } };
      for (const [a0, b0, a1, b1] of rs) {
        const R1 = Math.min(a1, er), C1 = Math.min(b1, ec);
        if ((R1 - a0 + 1) * (C1 - b0 + 1) > 20000) { for (const a in sd.cells) { const p = parseAddr(a)!; if (p[0] >= a0 && p[0] <= R1 && p[1] >= b0 && p[1] <= C1) put(a); } }
        else for (let r = a0; r <= R1; r++) for (let c = b0; c <= C1; c++) put(addr(r, c));
      }
    }
    return out;
  };
  /** nhận giá trị của sổ ngoài số n */
  const takeVals = (n: number, sheets: string[], got: ExtVals, more: Partial<ExtBook> = {}) => {
    const cur = extRef.current, x = cur.list[n - 1]; if (!x) return; const want = wantOf(extFormulas()).get(n) ?? {}, vals = { ...cur.vals }; let diff = false;
    for (const k of new Set([...Object.keys(want), ...Object.keys(got)])) { const key = `[${n}]${k}`, old = vals[key]; if (JSON.stringify(old) === JSON.stringify(got[k])) continue; diff = true; if (got[k]) vals[key] = got[k]; else delete vals[key]; }
    const nx = { ...x, sheets, ...more }, meta = JSON.stringify(nx) !== JSON.stringify(x); if (!diff && !meta) return;
    setExt(cur.list.map((q, i) => (i === n - 1 ? { ...nx, fresh: true } : q)), vals);
  };
  const extNos = (id: string) => extRef.current.list.flatMap((x, i) => (x.live === id ? [i + 1] : []));
  const linkEv = useRef<LinkEvents>(null as unknown as LinkEvents), linkSrc = useRef<() => Src>(null as unknown as () => Src);
  linkSrc.current = () => ({ name: displayName, path: fileRef?.path, sheets: book.map((x) => x.name), read: (w) => readVals(bookApi, book, w) });
  useEffect(() => joinLinks(linkId.current, () => linkSrc.current(), () => linkEv.current), []);
  useEffect(() => { tellName(linkId.current); }, [displayName, fileRef?.path]);
  // ô đổi → gửi giá trị mới cho các sổ đang lấy
  const toldVer = useRef(0);
  useEffect(() => { const t = setTimeout(() => { tellVals(linkId.current, toldVer.current === extVer); toldVer.current = extVer; }, 60); return () => clearTimeout(t); }, [bookApi]); // eslint-disable-line react-hooks/exhaustive-deps
  // công thức cần ô nào của sổ đang mở → đăng ký nhận
  const asked = useRef(new Map<string, string>());
  useEffect(() => {
    const l = extRef.current.list; if (!l.length) return; const want = wantOf(extFormulas()), now = new Map<string, Record<string, Rng[]>>();
    l.forEach((x, i) => { const w = want.get(i + 1); if (x.live && w) { const o = now.get(x.live) ?? {}; for (const k in w) o[k] = [...(o[k] ?? []), ...w[k]]; now.set(x.live, o); } });
    asked.current.forEach((_, id) => { if (!now.has(id)) { askVals(linkId.current, id, null); asked.current.delete(id); } });
    now.forEach((w, id) => { const sig = JSON.stringify(w); if (asked.current.get(id) !== sig) { asked.current.set(id, sig); askVals(linkId.current, id, w); } });
  }, [book, defs, extVer]); // eslint-disable-line react-hooks/exhaustive-deps
  /** danh sách sổ ngoài lúc lưu: bỏ sổ không còn công thức nào dùng (sổ mới thêm, sổ đã ngắt), đánh lại số cho liền */
  const packed = (o: WriteOpts): [SheetData[], WriteOpts] => {
    const bk = bookOut(), { list, vals } = extRef.current; if (!list.length) return [bk, o];
    const fs = extFormulas(), dir = fileRef?.path?.replace(/[^\\/]*$/, ''), map = new Map<number, number>(), out: ExtBook[] = [], nv: ExtVals = {};
    list.forEach((x, i) => { if (!fs.some((f) => f.includes(`'[${i + 1}]`)) && (!x.rid || x.gone)) return; out.push(dir && x.target === fileUrl(dir + x.name) && !x.rid ? { ...x, target: undefined } : x); map.set(i + 1, out.length); for (const s of x.sheets) { const v = vals[vkey(i + 1, s)]; if (v) nv[vkey(out.length, s)] = v; } });
    const same = [...map].every(([a, b]) => a === b); if (same) return [bk, { ...o, ext: { list: out, vals: nv } }];
    const re = (f: string) => f.replace(/'\[(\d+)\]/g, (m, n: string) => (map.has(+n) ? `'[${map.get(+n)}]` : m));
    return [bk.map((sd) => { const hit = formulaCells(sd).filter((a) => sd.cells[a].v.includes("'[")); if (!hit.length) return sd; const cells = { ...sd.cells }; hit.forEach((a) => { cells[a] = { ...cells[a], v: re(cells[a].v) }; }); return { ...sd, cells }; }), { ...o, names: Object.fromEntries(Object.entries(defs).map(([k, d]) => [k, re(d)])), ext: { list: out.map((x, i) => ([...map].find((q) => q[1] === i + 1)![0] === i + 1 ? x : { ...x, fresh: true })), vals: nv } }];
  };
  useEffect(() => { onDirty?.(dirty); }, [dirty]); // eslint-disable-line react-hooks/exhaustive-deps
  const dprops = useDocProps();
  const loadFile = async (f: OpenedFile) => {
    setLoading(true);
    try {
      // tệp có mật khẩu: hỏi mật khẩu mở/sửa trước khi đọc
      { const u = await fprot.unlock(f); if (!u) { notify(`Đã hủy mở ${f.name}.`); return; } f = u; }
      // Excel 97–2003 (.xls): dịch sang XLSX khi mở; lưu sẽ ghi ra tệp .xlsx mới cạnh tệp gốc (không ghi đè .xls)
      let legacy: string[] | null = null;
      if (isCfb(new Uint8Array(f.data, 0, Math.min(8, f.data.byteLength)))) {
        const { xlsToXlsx } = await import('./sheet/xls');
        const r = await xlsToXlsx(f.data); legacy = r.notes;
        f = { ...f, data: r.xlsx, name: f.name.replace(/\.xls$/i, '') + '.xlsx', path: f.path?.replace(/\.xls$/i, '.xlsx'), handle: undefined };
      }
      // CSV: đọc thành trang tính; Lưu sẽ hỏi nơi ghi tệp .xlsx mới (xuất lại CSV ở Tệp › Xuất)
      const csv = /\.csv$/i.test(f.name);
      const x: XlsxFile = csv ? { book: [(await import('./sheet/csv')).csvToSheet(f.data, f.name)], names: {}, active: 0, unsupported: [] } : await readXlsx(f.data);
      if (csv) f = { name: f.name.replace(/\.csv$/i, '') + '.xlsx', data: f.data }; else void dprops.load(f.data);
      const b = x.book.length ? x.book : [{ name: 'Trang 1', cells: {}, setup: defaultSetup() }];
      { const ls = x.extBooks ?? [], keepN = (n: string) => (/^\d+$/.test(n) ? +n : 0); // tệp ghi [1]Trang!A1 không nháy: đổi về một cách viết
        if (ls.length) { for (const sd of b) for (const a in sd.cells) { const q = sd.cells[a]; if (q.v.startsWith('=') && q.v.includes('[') && q.v.includes('!')) q.v = extHide(q.v, keepN); } for (const k in x.names) if (x.names[k].includes('[')) x.names[k] = extHide('=' + x.names[k], keepN).slice(1); }
        setExt(ls, x.ext ?? {}); if (ls.length) askWho(); }
      setBook(b); setSavedBook(b);
      setDefs(x.names); setWbProt(x.wbProt ?? null); setCviews(x.views ?? []); unlockedRanges.current.clear(); setActive(Math.min(x.active, b.length - 1)); setGroup([Math.min(x.active, b.length - 1)]);
      setHistory([]); setFuture([]); setAnchor([0, 0]); setFocus([0, 0]);
      views.current.clear(); prevActive.current = null;
      setKeep(x.keep); setUnsupported(x.unsupported);
      const ref = { name: f.name, path: f.path, handle: f.handle }; setFileRef(ref); onFileName?.(f.name); addRecent(f.name, 'sheet', f.path);
      vws.current.clear(); applyView(b[Math.min(x.active, b.length - 1)].view);
      if (legacy) { setUnsupported(legacy.length ? [`Tệp Excel 97–2003 – chưa đọc: ${legacy.join(', ')}`] : []); notify(`Đã mở tệp Excel 97–2003. Khi lưu sẽ ghi thành ${f.name}${legacy.length ? ` (chưa đọc được: ${legacy.join(', ')})` : ''}.`); }
      else if (x.unsupported.length) notify(`Đã mở ${f.name}. Có ${x.unsupported.length} loại thành phần P.Office chưa chỉnh sửa được, sẽ giữ nguyên khi lưu.`); else notify(`Đã mở ${f.name}`);
    } catch (e) {
      notify(`Không đọc được tệp ${f.name}: ${(e as Error).message}`);
    } finally { setLoading(false); }
  };
  useEffect(() => { if (initialFile) void loadFile(initialFile); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  /** Biểu đồ nối với ô nguồn: vẽ theo giá trị hiện hành của ô (sửa số liệu → biểu đồ đổi ngay, công thức chưa có giá trị lưu sẵn vẫn đúng) */
  const liveSpec = (spec: ChartSpec, refs: ChartRefs) => liveChartSpec(spec, refs, (sh, r, c, text) => {
    const i = sh ? book.findIndex((x) => x.name === sh) : active; if (i < 0) return '';
    const a = addr(r, c);
    try { if (text) return display(bookApi, i, a, book[i].cells[a]?.s?.fmt).text; const v = getValue(bookApi, i, a); return typeof v === 'number' ? String(v) : ''; } catch { return ''; }
  });
  const isArrCell = (i: number, a: string) => needsArray(bookApi, i, a);
  /** cách viết tên trong công thức ở trang hiện hành: tên riêng của trang khác phải kèm tên trang */
  const defUse = (k: string) => { const i = k.lastIndexOf('!'); return i < 0 ? k : k.slice(0, i) === book[active]?.name ? k.slice(i + 1) : `${qName(k.slice(0, i))}!${k.slice(i + 1)}`; };
  const cellValue = (i: number, a: string) => { try { const v = getValue(bookApi, i, a); return typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean' ? v : undefined; } catch (e) { return { err: (e as Error).message }; } };
  /** Lưu theo lệnh của người dùng: ô (hoặc đầu/chân trang) đang gõ dở được nhận trước rồi mới ghi, như Excel; công thức sai thì báo và chưa lưu */
  const flushRef = useRef<() => boolean>(() => true);
  const doSaveRef = useRef<(f?: boolean) => Promise<void>>(async () => undefined);
  const userSave = (forceDialog = false) => { let ok = true; flushSync(() => { ok = flushRef.current(); }); return ok ? doSaveRef.current(forceDialog) : Promise.resolve(); };
  const doSave = async (forceDialog = false) => {
    try { await withProgress(displayName, async () => {
      progPart(0.02, 0.7); const made = await writeXlsx(...packed({ names: defs, active, keep, cellValue, needsArray: isArrCell, wbProt, views: cviews, title: displayName.replace(/\.[^.]+$/, '') })); progPart(0.7, 0.86);
      const bytes = await dprops.apply(made); progPart(0.86, 0.93);
      // tệp mở Chỉ đọc: Lưu buộc lưu thành tệp mới như Excel
      const sealed = await fprot.seal(bytes); progPart(0.93, 1);
      const ref = await saveFile(sealed, withExt(displayName, 'xlsx'), [FT.xlsx], fileRef ?? undefined, forceDialog || fprot.readOnly);
      if (!ref) return null;
      fprot.setReadOnly(false);
      setFileRef(ref); setSavedBook(book); setForceDirty(false);
      const kept = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer; setKeep(kept);
      twin.saved({ ...twinFile(), ref, name: ref.name, keep: { keep: kept, wbProt, cviews }, ro: false, dirty: false });
      onFileName?.(ref.name); addRecent(ref.name, 'sheet', ref.path);
      notify(`Đã lưu ${ref.name}`); return ref;
      });
    } catch (e) { notify(`Không lưu được: ${(e as Error).message}`); }
  };
  const exportCsv = async () => {
    try {
      const { gridToCsv } = await import('./sheet/csv'), [mr, mc] = cellsExtent(sheet.cells).val, rows: string[][] = [];
      for (let r = 0; r <= mr; r++) { const row: string[] = []; for (let c = 0; c <= mc; c++) { const a = addr(r, c), x = sheet.cells[a]; row.push(x?.v ? show(active, a, x.s?.fmt).text : ''); } rows.push(row); }
      const ref = await withProgress(displayName, () => saveFile(gridToCsv(rows), withExt(displayName, 'csv'), [FT.csv], undefined, true));
      if (ref) notify(`Đã xuất trang “${sheet.name}” ra ${ref.name}.`);
    } catch (e) { notify(`Không xuất được CSV: ${(e as Error).message}`); }
  };
  const doOpen = async () => { const fs = await openFiles(OPEN_TYPES); if (!fs.length) return; if (openExternal) openExternal(fs); else void loadFile(fs[0]); };
  useRecovery({ docId, app: 'sheet', name: displayName, dirty, tick: book, getBytes: async () => fprot.seal(await writeXlsx(...packed({ names: defs, active, keep, cellValue, needsArray: isArrCell, wbProt, views: cviews, title: displayName.replace(/\.[^.]+$/, '') }))), path: fileRef?.path });
  const canAutoSave = !!(fileRef?.handle || fileRef?.path);
  useEffect(() => {
    if (!autoSave || !dirty || !canAutoSave || editing) return;
    if (autoSaveRef.current) clearTimeout(autoSaveRef.current);
    autoSaveRef.current = setTimeout(() => { void doSave(false); }, 1500);
    return () => { if (autoSaveRef.current) clearTimeout(autoSaveRef.current); };
  }, [autoSave, dirty, book, editing]); // eslint-disable-line react-hooks/exhaustive-deps
  const toggleAutoSave = () => { const v = !autoSave; setAutoSave(v); if (v && !canAutoSave) notify('Tự lưu đã bật: sẽ tự ghi sau khi tệp được lưu lên máy lần đầu (Ctrl+S).'); else notify(v ? 'Tự lưu: Bật' : 'Tự lưu: Tắt'); };

  const frozenApi: Book | null = useMemo(() => (frozen ? { names: frozen.map((s) => s.name), isArray: (s, a) => !!frozen[s]?.cells[a]?.arr, raw: (s, a) => frozen[s]?.cells[a]?.v ?? '', defs, formulas: (s) => formulaCells(frozen[s]), extent: (s) => cellsExtent(frozen[s]?.cells ?? {}).val } : null), [frozen, defs]);
  /** Hiển thị ô: ở chế độ tính thủ công, công thức giữ kết quả lần tính gần nhất (F9 để tính lại) */
  const show = (si: number, a: string, fmt?: string) => {
    const raw = book[si]?.cells[a]?.v ?? '';
    if (frozenApi && raw.startsWith('=') && frozenApi.raw(si, a) === raw) return display(frozenApi, si, a, fmt);
    return display(bookApi, si, a, fmt);
  };
  const calcDirty = calcMode === 'manual' && frozen !== book;
  const r0 = Math.min(anchor[0], focus[0]), r1 = Math.max(anchor[0], focus[0]);
  const c0 = Math.min(anchor[1], focus[1]), c1 = Math.max(anchor[1], focus[1]);
  const selRect: Rect = { r0, c0, r1, c1 };
  /** Mọi vùng đang chọn (vùng chính + các vùng Ctrl) */
  const areas: Rect[] = extra.length ? [selRect, ...extra] : [selRect];
  const inAreas = (r: number, c: number) => inRect(r, c, selRect) || (extra.length > 0 && extra.some((x) => inRect(r, c, x)));
  // sổ dự toán có hàng chục nghìn tên vùng → chỉ dò lại khi vùng chọn/tên đổi (không dò mỗi lần cuộn)
  const nameOfSel = useMemo(() => { const ref = `$${colName(c0)}$${r0 + 1}${r1 > r0 || c1 > c0 ? `:$${colName(c1)}$${r1 + 1}` : ''}`; return Object.keys(defs).find((k) => { const d = defs[k]; return d.endsWith('!' + ref) && d.replace(/'/g, '').startsWith(sheet.name + '!'); }); }, [defs, r0, r1, c0, c1, sheet.name]);
  /** ô hiện hành (ô trắng trong vùng chọn) như Excel: là ô NEO – ô bắt đầu kéo/bấm, không phải đầu đang di chuyển của vùng chọn;
      Enter/Tab trong vùng chọn nhiều ô dời ô hiện hành đi vòng trong vùng mà không bỏ vùng chọn */
  // gắn với đúng lần chọn này (so theo đối tượng anchor/focus): chọn lại – kể cả đúng vùng cũ – thì ô hiện hành về ô neo
  const actOn = !!actIn && actIn.a === anchor && actIn.f === focus && actIn.s === active;
  const act: [number, number] = actOn ? actIn!.p : anchor;
  const curAddr = addr(act[0], act[1]);
  const curCell = sheet.cells[curAddr];
  const hS = homeS();
  const fsVal = String(hS?.size ?? dfont.size).replace('.', ','), fsOpts = SHEET_SIZES.includes(fsVal) ? SHEET_SIZES : [fsVal, ...SHEET_SIZES];
  /** nhận xét luồng của trang tính theo thứ tự hàng rồi cột (Trước/Tiếp, ngăn Nhận xét) */
  const cmtList = useMemo(() => notedCells(sheet.cells).map((a) => [a, sheet.cells[a]] as const).filter(([, c]) => c.cmt && !c.note).map(([a, c]) => ({ a, t: c.cmt!, p: parseAddr(a)! as [number, number] })).sort((x, y) => x.p[0] - y.p[0] || x.p[1] - y.p[1]), [sheet.cells]);
  const noteList = useMemo(() => notedCells(sheet.cells).filter((a) => sheet.cells[a].note).map((a) => parseAddr(a)! as [number, number]).sort((x, y) => x[0] - y[0] || x[1] - y[1]), [sheet.cells]);
  useEffect(() => { setCmtCard(null); setCmtNew(null); }, [active]);
  /** Hiện công thức: cột rộng gấp đôi khi xem (không đổi độ rộng thật), tắt đi thì về như cũ */
  const colK = showFormulas ? 2 : 1;
  const colW = (c: number) => (sheet.colW?.[c] ?? sheet.defColW ?? CW) * colK;
  /** ô trống trong cột có định dạng mặc định (tệp Excel ghi <col style>): hiện theo định dạng của cột */
  const colCells = useMemo(() => {
    if (!sheet.colFmt?.length) return null;
    const m = new Map<number, Cell>();
    sheet.colFmt.forEach((f) => { const cell: Cell = { v: '', s: f.s }; for (let c = f.c0; c <= Math.min(f.c1, f.c0 + 16384); c++) if (!m.has(c)) m.set(c, cell); });
    return m;
  }, [sheet.colFmt]);
  const rowH = (r: number) => sheet.rowH?.[r] ?? sheet.defRowH ?? RH;
  const autoFit = sheet.fitRows === true, fitCols = sheet.fitCols === true, fullShow = sheet.full === true;
  const [sizeU, setSizeU] = useState<SizeUnit>(loadUnit);
  const fr = sheet.freeze ?? { r: 0, c: 0 };

  /* ---------- cập nhật dữ liệu, áp dụng cho nhóm trang tính ---------- */
  /** need: quyền Bảo vệ trang tính mà thao tác cần (chèn/xóa hàng cột…); bỏ trống = sửa ô/định dạng, kiểm tra từng ô như Excel
   *  (ô đã khóa không sửa được, định dạng cần quyền Định dạng ô…); 'any' = thao tác không bị bảo vệ chặn */
  /** đang ghi báo cáo PivotTable (bộ vẽ PivotTable được sửa ô trong vùng báo cáo) */
  const pvBypass = useRef(false);
  const pasting = useRef(false);
  /** đang lập bảng dữ liệu; trang nào có bảng dữ liệu thì mỗi lần sửa phải kiểm tra không đổi một phần của bảng */
  const dtBypass = useRef(false);
  const dtSheets = useMemo(() => new Set(book.filter((s) => { for (const a in s.cells) if (isDt(s.cells[a].v)) return true; return false; }).map((s) => s.cells)), [book]);
  const commit = (mut: (b: SheetData[]) => SheetData[], need?: ProtKey | 'any'): boolean => {
    const from = redoFrom.current; redoFrom.current = null;
    if (lockedNow()) return false;
    return commitOn(from ?? book, !!from, mut, need);
  };
  const commitOn = (book: SheetData[], again: boolean, mut: (b: SheetData[]) => SheetData[], need?: ProtKey | 'any'): boolean => {
    // sửa ô sau khi chép: thôi đường viền chạy và Enter để dán; Ctrl+V vẫn dán được
    const keep = () => { setHistory((h) => [...(h[h.length - 1] === book ? h.slice(0, -1) : h).slice(-50), book]); setFuture([]); if (clipRaw?.live && !clipRaw.cut && !pasting.current) setClip({ ...clipRaw, live: false }); };
    if (!dtBypass.current) {
      const at = (grouped ? group : [active]).filter((i) => dtSheets.has(book[i]?.cells));
      if (at.length) { const next = cowEdit(book, mut); if (next.length === book.length && at.some((i) => next[i] && dtBroken(book[i], next[i]))) { notify(DT_PART); return false; } }
    }
    // ô của báo cáo PivotTable chỉ đọc như Excel: "Không thể thay đổi phần này của báo cáo PivotTable."
    const pvIdx = pvBypass.current ? [] : (grouped ? group : [active]).filter((i) => book[i]?.pivots?.some((q) => q.out));
    if (pvIdx.length) {
      const next = cowEdit(book, mut);
      for (const i of pvIdx) for (const q of book[i].pivots ?? []) {
        const o = q.out; if (!o || !next[i]) continue;
        for (let r = o.r0; r <= o.r1; r++) for (let c = o.c0; c <= o.c1; c++) { const a = addrRC(r, c); if (book[i].cells[a] !== next[i].cells[a]) { notify(PV_MSG); return false; } }
      }
      keep(); setBook(next);
      return true;
    }
    const locked = need === 'any' ? [] : (grouped ? group : [active]).filter((i) => book[i]?.protected);
    if (locked.length) {
      if (need) { if (locked.some((i) => !allows(book[i], need as ProtKey))) { notify(PROT_MSG); return false; } }
      else {
        // trang được bảo vệ: tính thử bản sửa rồi kiểm tra từng ô/thuộc tính bị đổi
        const next = cowEdit(book, mut);
        for (const i of locked) { const msg = protViolation(book[i], next[i], next[i] ? touchedKeys(book[i].cells, next[i].cells) : null, (a) => editableAt(i, a)); if (!msg) continue;
          // mọi ô bị chặn nằm trong một vùng cho phép sửa có mật khẩu: hỏi mật khẩu rồi làm tiếp (gõ, dán, xóa, tích hộp kiểm như nhau)
          const ks = next[i] ? (touchedKeys(book[i].cells, next[i].cells) ?? []).filter((a) => isLocked(book[i].cells[a]) && !editableAt(i, a)) : [];
          const er = ks.length ? ks.map((a) => { const p = parseAddr(a)!; return inEditRange(book[i], p[0], p[1], rangeOpen(i)); }) : [];
          if (er.length && er[0] && er[0] !== 'free' && er.every((x) => x === er[0])) { setUnlockDlg({ range: er[0], si: i, then: () => { commitOn(book, again, mut, need); } }); return false; }
          notify(msg); return false; }
        keep(); setBook(next);
        return true;
      }
    }
    keep();
    if (again) setBook(cowEdit(book, mut)); else setBook((b) => cowEdit(b, mut));
    return true;
  };
  const targets = () => (grouped ? group : [active]);
  /* ---------- thao tác trên tab trang tính (chuột phải) ---------- */
  const uniqueName = (b: SheetData[], base: string) => { let n = base, k = 2; while (b.some((x) => x.name === n)) n = `${base} (${k++})`; return n; };
  const insertSheet = (at = active) => { if (!structOk()) return; commit((b) => { b.splice(at, 0, { name: uniqueName(b, `Trang ${b.length + 1}`), cells: {}, setup: defaultSetup(), ...(b[0]?.defFont ? { defFont: { ...b[0].defFont } } : {}), ...sharedOf(b) }); return b; }); setActive(at); setGroup([at]); };
  const deleteSheets = () => {
    if (!structOk()) return;
    const del = new Set(targets());
    if (book.filter((x) => !x.hidden).length - del.size < 1) return notify('Sổ làm việc cần ít nhất một trang tính hiện.');
    // công thức trỏ tới trang bị xóa thành #REF! như Excel (Hoàn tác trả lại cả trang lẫn công thức)
    editBook((b) => { deleteSheetRefs(book, b, del); return b.filter((_, i) => !del.has(i)); }, mapDefs(defs, book, { gone: del }));
    const n = Math.max(0, Math.min(active, book.length - del.size - 1)); setActive(n); setGroup([n]); setDialog(null);
    if (n === active) { const nx = book.filter((_, i) => !del.has(i))[n]; if (nx) applyView(viewOf(nx)); }
  };
  /** sửa cả sổ kèm bảng tên vùng trong một bước Hoàn tác */
  const editBook = (mut: (b: SheetData[]) => SheetData[], nd: Record<string, string> = defs) => {
    setHistory((h) => [...h.slice(-50), book]); setFuture([]); setBook(cowEdit(book, mut));
    if (nd !== defs) { defsAt.current.set(book, defs); pendingDefs.current = nd; setDefs(nd); }
  };
  const renameSheet = (name: string) => {
    if (!structOk()) return; const n = name.trim(), old = book[active].name; if (!n) return;
    if (/[:\\/?*[\]]/.test(n) || /^'|'$/.test(n) || n.length > 31) return notify('Tên trang tính không hợp lệ: tối đa 31 ký tự, không dùng : \\ / ? * [ ] và không bắt đầu hoặc kết thúc bằng dấu nháy đơn.');
    if (book.some((x, i) => i !== active && x.name.toLowerCase() === n.toLowerCase())) return notify('Đã có trang tính tên này.');
    if (n !== old) setClip((x) => (x?.name === old ? { ...x, name: n } : x));
    if (n !== old) srcEdit([{ sheet: old, name: n }]);
    if (n !== old) editBook((b) => { renameSheetRefs(book, b, old, n); b[active].name = n; return b; }, mapDefs(defs, book, { old, name: n }));
  { const o = book[active].name; if (o !== n) setCviews((vs) => vs.map((v) => { const ren = <T,>(m?: Record<string, T>) => (m && o in m ? Object.fromEntries(Object.entries(m).map(([k, x]) => [k === o ? n : k, x])) : m); return { ...v, active: v.active === o ? n : v.active, sheets: ren(v.sheets)!, raw: ren(v.raw) }; })); }
  setDialog(null); };
  /** bản sao của trang tính: tên bảng phải khác mọi bảng trong sổ (công thức trong bản sao trỏ sang bảng của bản sao), slicer có mã riêng */
  const freshIds = (c: SheetData, b: SheetData[]) => {
    const list = tablesOf(c), ren: [string, string][] = [];
    if (list.length) {
      c.tables = list.map((t) => ({ ...t })); delete c.tableStyle;
      for (const t of c.tables) { const o = t.name; if (!o) continue; t.name = undefined; t.name = nextTableName([...b, c], o.replace(/\d+$/, '') || 'Bảng'); ren.push([o, t.name]); }
      for (const cell of Object.values(c.cells)) if (cell.v.startsWith('=')) for (const [o, n] of ren) if (cell.v.toLowerCase().includes(o.toLowerCase())) cell.v = renameStructured(cell.v, o, { table: o }, n, false);
    }
    c.slicers = c.slicers?.map((q) => ({ ...q, id: `${q.id}-${Math.random().toString(36).slice(2, 7)}`, ...(q.tbl ? { tbl: ren.find(([o]) => o === q.tbl)?.[1] ?? q.tbl } : {}) })); if (!c.slicers) delete c.slicers;
  };
  const moveSheet = (to: number, copy: boolean) => {
    if (!structOk()) return;
    setHistory((h) => [...h.slice(-50), book]); setFuture([]);
    const b = structuredClone(book); const src = b[active];
    if (copy) {
      const c: SheetData = { ...structuredClone(src), name: uniqueName(b, src.name), protected: false, view: curView() };
      freshIds(c, b); b.splice(to, 0, c); setBook(b); setActive(to);
    }
    else { b.splice(active, 1); const t = to > active ? to - 1 : to; b.splice(t, 0, src); setBook(b); setActive(t); }
    setGroup([]); setDialog(null);
  };
  const hideSheets = () => {
    if (!structOk()) return;
    const hs = new Set(targets());
    if (book.filter((x, i) => !x.hidden && !hs.has(i)).length < 1) return notify('Không thể ẩn tất cả trang tính.');
    setBook((b) => b.map((x, i) => (hs.has(i) ? { ...x, hidden: true } : x)));
    const n = book.findIndex((x, i) => !x.hidden && !hs.has(i)); setActive(n); setGroup([n]);
  };
  const unhideSheet = (i: number) => { if (!structOk()) return; setBook((b) => b.map((x, k) => (k === i ? { ...x, hidden: false } : x))); setActive(i); setGroup([i]); setDialog(null); };
  /* ---------- Bảo vệ sổ làm việc (cấu trúc) và Cho phép sửa vùng như Excel ---------- */
  const [wbProt, setWbProt] = useState<SheetProt | null>(null);
  const [bookDlg, setBookDlg] = useState<null | 'protect' | 'unprotect' | 'ranges'>(null);
  const [unlockDlg, setUnlockDlg] = useState<null | { range: EditRange; si: number; then: () => void }>(null);
  /** vùng có mật khẩu đã mở khóa trong phiên (như Excel: hỏi một lần cho tới khi đóng sổ) */
  const unlockedRanges = useRef(new Set<string>());
  const rangeOpen = (si: number) => (t: string) => unlockedRanges.current.has((book[si]?.name ?? '') + '\u0000' + t);
  /** ô đã khóa nhưng nằm trong vùng cho phép sửa (không mật khẩu hoặc đã mở khóa) → sửa được khi trang được bảo vệ */
  const editableAt = (si: number, a: string) => { const q = parseAddr(a); return !!q && !!book[si] && inEditRange(book[si], q[0], q[1], rangeOpen(si)) === 'free'; };
  /** sổ đang bảo vệ cấu trúc: báo như Excel và chặn lệnh thêm/xóa/đổi tên/di chuyển/ẩn/hiện trang tính */
  const structOk = () => { if (wbProt) { notify(WB_PROT_MSG); return false; } return true; };
  const toggleBookProtect = () => {
    if (!wbProt) return setBookDlg('protect');
    if (hasPassword(wbProt)) return setBookDlg('unprotect');
    setWbProt(null); setForceDirty(true); notify('Đã bỏ bảo vệ sổ làm việc.');
  };
  const applyBookProtect = (pw: string) => {
    setWbProt(pw ? { allow: [], hash: hashPassword(pw) } : { allow: [] }); setForceDirty(true); setBookDlg(null);
    notify('Đã bảo vệ cấu trúc sổ làm việc: không thêm, xóa, đổi tên, di chuyển, ẩn/hiện trang tính được nữa.');
  };
  const openEditRanges = () => {
    if (grouped) return notify('Chọn một trang tính (bỏ nhóm trang tính) trước.');
    if (sheet.protected) return notify('Trang tính đang được bảo vệ. Bỏ bảo vệ trang tính trước khi sửa các vùng cho phép sửa.');
    setBookDlg('ranges');
  };
  const applyEditRanges = (rs: EditRange[], protect: boolean) => {
    setBookDlg(null);
    if (JSON.stringify(rs) !== JSON.stringify(sheet.editRanges ?? [])) setSheet((S) => { if (rs.length) S.editRanges = rs; else delete S.editRanges; }, false);
    if (protect) setDialog('protect');
  };
  /* Bảo vệ trang tính như Excel: hộp thoại chọn quyền + mật khẩu; bỏ bảo vệ hỏi mật khẩu nếu có.
     Như Excel, bật/tắt bảo vệ xóa lịch sử Hoàn tác (không Ctrl+Z để gỡ bảo vệ). */
  const setProtection = (prot: SheetProt | null) => {
    setBook((b) => b.map((x, i) => { if (i !== active) return x; const y = { ...x, protected: !!prot }; if (prot) y.prot = prot; else delete y.prot; return y; }));
    setHistory([]); setFuture([]); setDialog(null);
    notify(prot ? 'Đã bảo vệ trang tính: ô đã khóa không sửa được cho đến khi bỏ bảo vệ.' : 'Đã bỏ bảo vệ trang tính.');
  };
  const toggleProtect = () => {
    const s0 = book[active];
    if (!s0.protected) return setDialog('protect');
    if (hasPassword(protOf(s0))) return setDialog('unprotect');
    setProtection(null);
  };
  const tabMenu = (e: React.MouseEvent, i: number) => {
    e.preventDefault();
    // macOS: Ctrl + bấm chuột trái sinh sự kiện chuột phải → coi là Ctrl + bấm (thêm/bớt trang tính vào nhóm) như Excel cho Mac
    if (e.ctrlKey && e.button === 0) { ctxToggleAt.current = Date.now(); clickSheetTab(i, e); return; }
    if (!group.includes(i) || !grouped) { setActive(i); setGroup([i]); }
    setMenu({ x: e.clientX, y: e.clientY - 150, items: [], tab: i });
  };
  /** bảng màu tab cho các trang đang chọn (Màu tab ▸ ở menu tab và Trang đầu › Định dạng) */
  const tabColorItems = (current?: string) => colorItems((c) => structOk() && commit((b) => { targets().forEach((k) => { b[k].color = c || undefined; }); return b; }), { none: 'Không màu', current });
  /** Xóa trang tính: có dữ liệu thì hỏi lại như Excel */
  const deleteSheetCmd = () => { if (!structOk()) return; const has = targets().some((k) => Object.keys(book[k].cells).length); if (has) setDialog('shdelete'); else deleteSheets(); };
  const tabMenuItems = (i: number, x: number, y: number): MenuItem[] => {
    const s0 = book[i]; if (!s0) return [];
    return [
      { label: 'Chèn trang tính', icon: MI.insSheet, shortcut: 'Shift+F11', onClick: () => insertSheet(i) },
      { label: grouped ? `Xóa ${group.length} trang tính` : 'Xóa', icon: MI.del,  onClick: deleteSheetCmd },
      { label: 'Đổi tên', icon: MI.rename, onClick: () => structOk() && setDialog('shrename') },
      { label: 'Di chuyển hoặc sao chép…', icon: MI.move, onClick: () => structOk() && setDialog('shmove') },
      { label: s0.protected ? 'Bỏ bảo vệ trang tính…' : 'Bảo vệ trang tính…', icon: s0.protected ? MI.unprotect : MI.protect, disabled: grouped, onClick: toggleProtect },
      { label: 'Màu tab', icon: MI.tabColor, subCols: 10, sub: () => tabColorItems(s0.color) },
      { sep: true },
      { label: 'Ẩn', icon: MI.hide, onClick: hideSheets },
      { label: 'Hiện…', icon: MI.show, disabled: !book.some((x) => x.hidden), onClick: () => structOk() && setDialog('shunhide') },
      { sep: true },
      { label: 'Chọn tất cả trang tính', icon: MI.selectAll, onClick: () => { setGroup(book.map((_, k) => k).filter((k) => !book[k].hidden)); setActive(i); } },
      { label: 'Bỏ nhóm trang tính', icon: MI.ungroup, disabled: !grouped, onClick: () => setGroup([active]) },
      { sep: true },
      { label: 'Thiết lập trang…', icon: MI.setup, onClick: () => openSetup() },
    ];
  };
  // Nhập công thức vào ô Chung: mang định dạng ngày/giờ, tiền tệ, phần trăm của ô tham chiếu (như Excel)
  const withInherited = (b: SheetData[], si: number, a: string, v: string) => {
    const cell = b[si].cells[a];
    if (!v.startsWith('=') || (cell?.s?.fmt && cell.s.fmt !== 'general')) return;
    const ft = inheritFmt(bookApi, si, v, (s2, a2) => book[s2]?.cells[a2]?.s?.fmt);
    if (ft) b[si].cells[a] = { ...cell, s: { ...(cell?.s ?? {}), fmt: ft } };
  };
  /** sửa mọi công thức của sổ (dò trên bản hiện tại, chỉ chép các ô đổi) – dùng khi đổi tên bảng/tiêu đề cột */
  const rewriteFormulas = (b: SheetData[], test: (v: string) => boolean, fn: (v: string, si: number, r: number, c: number) => string) => {
    book.forEach((S0, si) => { for (const [a, cell] of Object.entries(S0.cells)) {
      if (!cell.v.startsWith('=') || !test(cell.v)) continue;
      const q = parseAddr(a); if (!q) continue;
      const nv = fn(cell.v, si, q[0], q[1]); if (nv !== cell.v) b[si].cells[a] = { ...b[si].cells[a], v: nv };
    } });
  };
  /** gõ vào ô tiêu đề bảng (như Excel): tiêu đề là chữ, không trống, không trùng; tham chiếu có cấu trúc tới tên cột cũ đổi theo */
  const headerEdit = (b: SheetData[], i: number, a: string, v: string): string => {
    const p = parseAddr(a); if (!p || !book[i]) return v;
    const t = tablesOf(book[i]).find((x) => !x.noHeader && x.r0 === p[0] && p[1] >= x.c0 && p[1] <= x.c1); if (!t) return v;
    const old = book[i].cells[a]?.v ?? '';
    let nv = v.startsWith('=') ? display(bookApi, i, a).text : v.replace(/^'/, '');
    if (!nv.trim()) nv = `Cột${p[1] - t.c0 + 1}`;
    const others = new Set(Array.from({ length: t.c1 - t.c0 + 1 }, (_, k) => (t.c0 + k === p[1] ? '' : (book[i].cells[addr(t.r0, t.c0 + k)]?.v ?? '').toLowerCase())));
    let u = nv, k = 2; while (others.has(u.toLowerCase())) u = nv + k++;
    if (old && u !== old && t.name) rewriteFormulas(b, (f) => f.includes('['), (f, si, r, c) => renameStructured(f, t.name!, { col: old }, u, si === i && r >= t.r0 && r <= t.r1 && c >= t.c0 && c <= t.c1));
    return u;
  };
  /** typed = chữ người dùng gõ: đổi số kiểu Việt Nam (0,25 · 1.234,5 · 25% · 1.000 ₫) thành số và gán định dạng ngụ ý như Excel */
  /** Cột tính toán của bảng như Excel: gõ công thức vào một ô của cột còn trống (hoặc sửa công thức của cột đang cùng một công thức) → cả cột có công thức đó */
  const fillCalcCol = (b: SheetData[], i: number, a: string) => {
    const p = parseAddr(a), cell = b[i].cells[a]; if (!p || !cell?.v.startsWith('=')) return;
    const t = tablesOf(b[i]).find((x) => p[1] >= x.c0 && p[1] <= x.c1 && p[0] >= (x.noHeader ? x.r0 : x.r0 + 1) && p[0] <= (x.total ? x.r1 - 1 : x.r1)); if (!t) return;
    const d0 = t.noHeader ? t.r0 : t.r0 + 1, d1 = t.total ? t.r1 - 1 : t.r1, old = book[i].cells[a]?.v ?? '';
    for (let r = d0; r <= d1; r++) { if (r === p[0]) continue; const v = book[i].cells[addr(r, p[1])]?.v ?? ''; if (v !== (old.startsWith('=') ? shiftFormula(old, r - p[0], 0) : '')) return; }
    if (d1 === d0) return;
    for (let r = d0; r <= d1; r++) { if (r === p[0]) continue; const q = addr(r, p[1]), c = cellOrCol(b[i], q, p[1]); b[i].cells[q] = { ...c, v: shiftFormula(cell.v, r - p[0], 0), ...(cell.s ? { s: { ...cell.s, ...(c.s ?? {}), ...(cell.s.fmt ? { fmt: cell.s.fmt } : {}) } } : {}) }; delete b[i].cells[q].cv; }
    notify(`Đã điền công thức cho cả cột của bảng “${t.name}”.`);
  };
  const setCell = (a: string, v0: string, sheets?: number[], typed = false) => { if (typed) watchFull(a, sheets); return commit((b) => { (sheets ?? targets()).forEach((i) => { let v = book[i]?.tables ? headerEdit(b, i, a, v0) : v0; let fe: string | undefined; if (typed && v === v0) { const e = parseEntry(v, b[i].cells[a]?.s?.fmt); v = e.v; fe = e.fmt; } b[i].cells[a] = { ...cellOrCol(b[i], a, parseAddr(a)?.[1] ?? -1), v }; delete b[i].cells[a].arr; if (fe) b[i].cells[a].s = { ...(b[i].cells[a].s ?? {}), fmt: fe }; withInherited(b, i, a, v); if (typed) fillCalcCol(b, i, a); if (v !== '' && (b[i].tables || b[i].tableStyle)) { const p = parseAddr(a); if (p) autoExpand(b[i], p[0], p[1]); } if (typed && !b[i].protected) growEntry(b[i], a); if (v.includes('\n') && !v.startsWith('=')) b[i].cells[a].s = { ...(b[i].cells[a].s ?? {}), wrap: true }; if (b[i].cells[a].s?.wrap && !b[i].protected) { const p = parseAddr(a); if (p) fitTyped(b[i], p[0], a, textAt); } }); return b; }); };
  /** gõ số, ngày dài hơn cột chưa đặt độ rộng: cột tự giãn như Excel */
  const growEntry = (s: SheetData, a: string) => {
    const c = parseAddr(a)?.[1] ?? -1, cell = s.cells[a]; if (c < 0 || !cell?.v || cell.v.startsWith('=') || cell.s?.wrap || cell.s?.shrink || s.colW?.[c] === 0 || (s.colW?.[c] !== undefined && s.full === false) || s.merges?.some((m) => { const p = parseAddr(a)!; return inRect(p[0], p[1], m); })) return;
    const d = display({ names: [''], raw: () => cell.v }, 0, a, cell.s?.fmt), set = s.colW?.[c] !== undefined, w = s.colW?.[c] ?? s.defColW ?? CW;
    if (d.num && (set ? numBad(d.text, w, cell.s) : fitNumber(d.text, w, cell.s) !== d.text)) s.colW = { ...(s.colW ?? {}), [c]: Math.min(800, set ? numNeed(d.text, cell.s) : cellWidthNeed(d.text, cell.s)) };
  };
  /* Luôn hiện đủ nội dung khi gõ: công thức vừa gõ, tổng đổi theo, trang đang bảo vệ… chỉ biết kết quả sau khi tính lại.
     Xem ngay sau lần vẽ kế tiếp: ô nào trước đó hiện đủ mà nay ra #### hoặc thiếu dòng thì nới, chung một bước hoàn tác với lần gõ. Chỗ tệp gốc vốn đã ####, không đụng. */
  const pendFull = useRef<{ si: number; a: string; bad: Set<string> } | null>(null);
  const fxCells = (s: SheetData, si: number) => { const l = formulaCells(s); return l.length > 4000 ? [] : l.filter((a) => { const p = parseAddr(a)!; return s.colW?.[p[1]] !== 0 && !s.cells[a].s?.shrink && !s.cells[a].s?.wrap && !merged(s, p[0], p[1]); }).map((a): [string, boolean] => { const p = parseAddr(a)!, d = display(bookApi, si, a, s.cells[a].s?.fmt); return [a, d.num && numBad(d.text, s.colW?.[p[1]] ?? s.defColW ?? CW, s.cells[a].s)]; }); };
  const watchFull = (a: string, sheets?: number[]) => { const si = (sheets ?? targets())[0]; if (si !== active || sheet.full === false) return; pendFull.current = { si, a, bad: new Set(fxCells(sheet, si).filter((x) => x[1]).map((x) => x[0])) }; };
  useEffect(() => {
    const q = pendFull.current; pendFull.current = null; if (!q || q.si !== active) return; const s = book[q.si]; if (!s || s.full === false) return;
    const wide = new Map<number, number>(), put = (a: string) => { const p = parseAddr(a)!, d = display(bookApi, q.si, a, s.cells[a]?.s?.fmt), w = s.colW?.[p[1]] ?? s.defColW ?? CW; if (d.num && w > 0 && !s.cells[a]?.s?.shrink && !merged(s, p[0], p[1]) && numBad(d.text, w, s.cells[a]?.s)) wide.set(p[1], Math.max(wide.get(p[1]) ?? 0, s.colW?.[p[1]] === undefined ? cellWidthNeed(d.text, s.cells[a]?.s) : numNeed(d.text, s.cells[a]?.s))); };
    if (s.cells[q.a]?.v) put(q.a); fxCells(s, q.si).forEach(([a, bad]) => { if (bad && !q.bad.has(a)) put(a); });
    const n: SheetData = { ...s }; if (wide.size) { n.colW = { ...(s.colW ?? {}) }; wide.forEach((w, c) => { n.colW![c] = Math.min(800, w); }); }
    const p = parseAddr(q.a)!; if (s.cells[q.a]?.v && s.cells[q.a].s?.wrap) fitTyped(n, p[0], q.a, textAt);
    if (wide.size || (n.rowH !== s.rowH && JSON.stringify(n.rowH) !== JSON.stringify(s.rowH ?? {}))) setBook((b) => (b[q.si] === s ? b.map((x, i) => (i === q.si ? n : x)) : b));
  }, [book]);
  const forSel = (b: SheetData[], fn: (s: SheetData, a: string, r: number, c: number, area: Rect) => void) =>
    targets().forEach((i) => {
      if (marks?.size) { marks.forEach((a) => { const p = parseAddr(a)!; fn(b[i], a, p[0], p[1], { r0: p[0], c0: p[1], r1: p[0], c1: p[1] }); }); return; }
      const skip = (r: number) => i === active && filterHidden.has(r); // đang lọc: chỉ tác động hàng đang hiện như Excel
      if (!extra.length) { for (let r = r0; r <= r1; r++) if (!skip(r)) for (let c = c0; c <= c1; c++) fn(b[i], addr(r, c), r, c, selRect); return; }
      const seen = new Set<string>();
      areas.forEach((x) => { for (let r = x.r0; r <= x.r1; r++) if (!skip(r)) for (let c = x.c0; c <= x.c1; c++) { const a = addr(r, c); if (!seen.has(a)) { seen.add(a); fn(b[i], a, r, c, x); } } });
    });
  const styleSel = (patch: Style | ((s: Style, r: number, c: number, area: Rect) => Style), after?: (s: SheetData) => void) =>
    shpHere() ? styleShapes(typeof patch === 'function' ? patch(shpStyle() ?? {}, r0, c0, selRect) : { ...(shpStyle() ?? {}), ...patch }) : commit((b) => {
      const grow = new Map<SheetData, Set<number>>(), tall = new Map<SheetData, Set<number>>(), look = (x?: Style) => (x ? `${x.size}|${x.font}|${x.b}|${x.i}|${x.rot}|${x.indent}` : '');
      const each = (s: SheetData, a: string, r: number, c: number, area: Rect) => {
        const cell = cellOrCol(s, a, c);
        const fmt0 = cell.s?.fmt, look0 = look(cell.s), wrap0 = !!cell.s?.wrap;
        cell.s = typeof patch === 'function' ? patch(cell.s ?? {}, r, c, area) : { ...(cell.s ?? {}), ...patch, ...('fill' in patch ? { pat: undefined, patC: undefined, grad: undefined } : {}) };
        s.cells[a] = cell;
        if (!cell.v || s.protected) return; const bigger = look(cell.s) !== look0, mark = (m: Map<SheetData, Set<number>>, k: number) => { let g = m.get(s); if (!g) m.set(s, (g = new Set())); g.add(k); };
        if (cell.s?.fmt !== fmt0 || (bigger && s.full !== false)) mark(grow, c);
        // chữ to, đậm hơn hoặc vừa bật Xuống dòng: hàng đặt tay cũng cao thêm cho đủ chữ
        if (cell.s?.wrap && s.full !== false && (bigger || !wrap0)) mark(tall, r);
      };
      // chọn cả cột (bấm tên cột) rồi định dạng: như Excel, thành định dạng mặc định của cột (ô gõ sau này ở bất kỳ hàng nào cũng theo),
      // chỉ sửa thêm các ô đang có; không tạo hàng trăm ô trống mang định dạng (KB-206)
      const colMode = wholeColsSel && !wholeRowsSel && !extra.length && !marks?.size;
      if (colMode) targets().forEach((i) => { const s = b[i];
        for (const a of Object.keys(s.cells)) { const p = parseAddr(a); if (p && p[1] >= c0 && p[1] <= c1 && !(i === active && filterHidden.has(p[0]))) each(s, a, p[0], p[1], selRect); }
        setColStyles(s, c0, c1, (old, c) => (typeof patch === 'function' ? patch(old, 0, c, selRect) : { ...old, ...patch, ...('fill' in patch ? { pat: undefined, patC: undefined, grad: undefined } : {}) }));
      });
      else forSel(b, each);
      growFmtCols(grow); tall.forEach((rows, s) => fitRowsOf(s, rows, textAt, false));
      if (after) targets().forEach((k) => after(b[k]));
      return b;
    });
  /** đổi định dạng số (phân cách hàng nghìn, tiền tệ, số lẻ…): cột hẹp hơn số thì tự giãn ra như Excel, không thu hẹp */
  const growFmtCols = (grow: Map<SheetData, Set<number>>) =>
    grow.forEach((cols, s) => {
      for (const a of Object.keys(s.cells)) {
        const p = parseAddr(a); if (!p || !cols.has(p[1]) || s.colW?.[p[1]] === 0) continue;
        if (s.merges?.some((m) => m.c1 > m.c0 && inRect(p[0], p[1], m))) continue;
        const d = display(bookApi, active, a, s.cells[a].s?.fmt);
        if (!d.num) continue;
        const set = s.colW?.[p[1]] !== undefined, cur = s.colW?.[p[1]] ?? s.defColW ?? CW, need = set ? (numBad(d.text, cur, s.cells[a].s) ? cellWidthNeed(d.text, s.cells[a].s) : 0) /* cột đã đặt độ rộng: chỉ nới khi số không hiện đủ */ : numBad(d.text, cur, s.cells[a].s) || s.cells[a].s?.fmt || fitNumber(d.text, cur, s.cells[a].s) !== d.text ? cellWidthNeed(d.text, s.cells[a].s) : 0;
        if (need > cur) s.colW = { ...(s.colW ?? {}), [p[1]]: Math.min(800, need) };
      }
    });
  /** Tăng/Giảm thụt lề của ô như Excel: mỗi lần một bậc; ô căn Chung, giữa… chuyển sang căn trái, căn phải thụt từ bên phải vào; giảm hết thì thôi */
  const indentSel = (d: 1 | -1) => () => styleSel((s) => {
    if (d < 0 && !indentOf(s)) { if (!s.indent) return s; const { indent: _i, ...rest } = s; return rest; } // căn giữa còn dính mức thụt (tệp Excel): chỉ bỏ số thụt, vẫn căn giữa
    const n = Math.max(0, Math.min(250, indentOf(s) + d)), o: Style = { ...s, align: s.align === 'right' || s.align === 'dist' ? s.align : 'left' };
    if (n) o.indent = n; else delete o.indent; return o;
  }, (s) => { // ô Xuống dòng hẹp lại hoặc rộng ra: hàng tự giãn tính lại chiều cao, hàng đặt tay giữ nguyên
    if (!s.autoRows) return;
    const rows = new Set<number>();
    for (const a in s.cells) { if (!s.cells[a].s?.wrap) continue; const p = parseAddr(a); if (p && s.autoRows[p[0]] && inAreas(p[0], p[1]) && !merged(s, p[0], p[1])) rows.add(p[0]); }
    fitRowsOf(s, rows, textAt, true);
  });
  const span = (a: number, b: number) => Array.from({ length: Math.max(0, b - a + 1) }, (_, k) => a + k);
  /** cột, hàng có nội dung và cột, hàng đang chọn (chọn cả hàng thì cỡ cột áp dụng cho các cột có nội dung, và ngược lại) */
  const usedAx = (): Record<SizeAxis, number[]> => { const x = cellsExtent(sheet.cells).val; return { c: span(0, x[1]), r: span(0, x[0]) }; };
  const pickAx = (): Record<SizeAxis, number[]> => {
    const C = new Set<number>(), R = new Set<number>(), u = usedAx(); let wholeR = true, wholeC = true;
    areas.forEach((x) => { const a = x.c0 === 0 && x.c1 >= COLS - 1, b = x.r0 === 0 && x.r1 >= ROWS - 1; wholeR &&= a; wholeC &&= b; span(x.c0, Math.min(x.c1, COLS - 1)).forEach((k) => C.add(k)); span(x.r0, Math.min(x.r1, ROWS - 1)).forEach((k) => R.add(k)); });
    const srt = (q: Set<number>) => [...q].sort((p, q2) => p - q2); return { c: wholeR && !wholeC && u.c.length ? u.c : srt(C), r: wholeC && !wholeR && u.r.length ? u.r : srt(R) };
  };
  /** ô Rộng, Cao và Đơn vị trên Trang đầu › Ô: cỡ của các cột, hàng đang chọn; gõ số rồi Enter để đặt và giữ cỡ đó */
  const sizeBoxes = (): Cmd[][] => {
    const p = pickAx(), M = mdwOf(sheet), N: Record<SizeUnit, string> = { cm: 'cm', mm: 'mm', xl: 'Excel', px: 'điểm ảnh' };
    const box = (axis: SizeAxis, id: string, label: string, tip: string): Cmd => { const x = sameSize(sheet, axis, p[axis]); return inp({ id, label, tip, width: 66, value: x === null ? 'khác nhau' : fmtUnit(toUnit(x, axis, sizeU, M), sizeU), onChange: (t) => {
      const v = Number(t.trim().replace(',', '.')), px = fromUnit(v, axis, sizeU, M), max = fromUnit(axis === 'c' ? 255 : 409, axis, 'xl', M);
      if (!t.trim() || !(v >= 0) || px > max + 1) { notify(`Hãy nhập số từ 0 đến ${fmtUnit(toUnit(max, axis, sizeU, M), sizeU)}.`); return; } sizeOps.set(axis, p[axis], px, true); } }); };
    return [
      [box('c', 'szW', 'Rộng', 'Độ rộng của các cột đang chọn: gõ số rồi Enter')], [box('r', 'szH', 'Cao', 'Chiều cao của các hàng đang chọn: gõ số rồi Enter')],
      [sel({ id: 'szU', label: 'Đơn vị', labeled: true, tip: 'Đơn vị của ô Rộng và Cao; Excel: cột tính theo số ký tự, hàng tính theo điểm', width: 66, options: Object.values(N), value: N[sizeU], onChange: (t) => { const u = (Object.keys(N) as SizeUnit[]).find((k) => N[k] === t) ?? 'cm'; setSizeU(u); saveUnit(u); } })],
    ];
  };
  /** Hướng chữ: chọn lại hướng đang dùng thì về chữ ngang (Excel); hàng tự giãn theo chữ đã xoay */
  const rotMenu = (): MenuItem[] => {
    const now = curCell?.s?.rot ?? 0, set = (d: number) => () => { styleSel((s) => { const { rot: _r, ...n } = s; return d && d !== now ? { ...n, rot: d } : n; }); setTimeout(refitSel, 0); };
    return [
      ...([[45, 'Xoay chéo lên'], [-45, 'Xoay chéo xuống'], [255, 'Chữ xếp dọc'], [90, 'Xoay chữ lên'], [-90, 'Xoay chữ xuống']] as const).map(([d, label]) => ({ label, icon: rotIcon(d), checked: now === d, onClick: set(d) })),
      { sep: true }, { label: 'Chữ nằm ngang', icon: rotIcon(0), disabled: !now, onClick: set(0) }, { label: 'Định dạng căn chỉnh ô…', icon: MI.formatCells, onClick: () => openFormat('align') },
    ];
  };
  /** căn giữa thì không còn thụt lề (Excel) */
  const alignSel = (a: 'left' | 'center' | 'right') => () => styleSel((s) => { const o: Style = { ...s, align: a }; if (a === 'center') delete o.indent; return o; });
  const toggle = (k: 'b' | 'i' | 'u' | 'wrap') => () => { styleSel((s) => ({ ...s, [k]: !homeS()?.[k] })); if (k === 'wrap' && !shpHere() && !curCell?.s?.wrap) setTimeout(refitSel, 0); };
  const setSheet = (patch: (s: SheetData) => void, all = true, need?: ProtKey | 'any') => commit((b) => { (all ? targets() : [active]).forEach((i) => patch(b[i])); return b; }, need);
  const setSetup = (patch: Partial<Setup>) => setSheet((s) => (s.setup = { ...s.setup, ...patch }));
  /** hộp Thiết lập trang khi chọn nhóm trang tính: chỉ mục vừa đổi áp dụng cho cả nhóm (như Excel); vùng in, tiêu đề in… riêng của từng trang giữ nguyên */
  const setupDiff = (s: Setup): Partial<Setup> => (!grouped ? s : Object.fromEntries([...new Set([...Object.keys(s), ...Object.keys(sheet.setup)])].filter((k) => JSON.stringify(s[k as keyof Setup]) !== JSON.stringify(sheet.setup[k as keyof Setup])).map((k) => [k, s[k as keyof Setup]])) as Partial<Setup>);
  const hfKeyOf = (part: 'hdr' | 'ftr', nth: number, pageNo: number): HfField => {
    const st = sheet.setup, H = part === 'hdr';
    if (st.hfFirst && nth === 1) return H ? 'firstHeader' : 'firstFooter';
    if (st.hfOddEven && pageNo % 2 === 0) return H ? 'evenHeader' : 'evenFooter';
    return H ? 'header' : 'footer';
  };
  const commitHf = () => {
    if (!hfEdit) return;
    const cur = splitHf(sheet.setup[hfEdit.key] ?? '');
    cur[hfEdit.sec] = escHfText(hfDraft);
    const v = joinHf(cur);
    if (v !== (sheet.setup[hfEdit.key] ?? '')) setSetup({ [hfEdit.key]: v });
    setHfEdit(null);
  };
  const startHf = (page: number, part: 'hdr' | 'ftr', sec: number, key: HfField) => {
    if (hfEdit) commitHf();
    setHfEdit({ page, part, sec, key });
    setHfDraft(splitHf(sheet.setup[key] ?? '')[sec]);
    setReqTab({ id: 'hfdesign', n: Date.now() });
  };
  /** Chèn mã trường vào phần đầu/chân trang đang sửa, tại con trỏ (nút của tab Đầu trang & Chân trang) */
  const hfInsert = (code: string) => {
    const el = hfRef.current;
    if (!el || !hfEdit) { notify('Bấm vào một phần đầu trang hoặc chân trang trong dạng xem Bố cục trang trước'); return; }
    const a = el.selectionStart, b = el.selectionEnd, nv = hfDraft.slice(0, a) + code + hfDraft.slice(b);
    setHfDraft(nv);
    requestAnimationFrame(() => { if (el.value === nv) { el.focus(); el.setSelectionRange(a + code.length, a + code.length); } });
  };
  /** Ảnh của phần đang sửa: chọn tệp (hộp chọn tệp làm ô nhập mất tiêu điểm nên giữ lại chỗ đang sửa trước) */
  const [hfPicDlg, setHfPicDlg] = useState<{ key: HfField; sec: number } | null>(null);
  const hfPicHere = hfEdit && hasHfPic(hfDraft) ? sheet.setup.hfPics?.[hfPicId(hfEdit.key, hfEdit.sec)] : undefined;
  const hfAddPic = async () => {
    const el = hfRef.current, e = hfEdit; if (!el || !e) { notify('Bấm vào một phần đầu trang hoặc chân trang trong dạng xem Bố cục trang trước'); return; }
    const t = hfDraft, a = el.selectionStart, b = el.selectionEnd, q = await pickHfPic(pageInner(sheet.setup)); if (!q) return;
    const nv = hasHfPic(t) ? t : t.slice(0, a) + HF_PIC + t.slice(b);
    setSheet((s) => { const c = splitHf(s.setup[e.key] ?? ''); c[e.sec] = escHfText(nv); s.setup = { ...s.setup, [e.key]: joinHf(c), hfPics: { ...s.setup.hfPics, [hfPicId(e.key, e.sec)]: q } }; });
    setHfEdit(e); setHfDraft(nv); setReqTab({ id: 'hfdesign', n: Date.now() });
  };
  const hfPicSet = (key: HfField, sec: number, q: HfPic | null) => {
    const id = hfPicId(key, sec);
    setSheet((s) => { const pics = { ...s.setup.hfPics }; if (q) pics[id] = q; else delete pics[id]; const c = splitHf(s.setup[key] ?? ''); if (!q) c[sec] = dropHfPic(c[sec]); s.setup = { ...s.setup, [key]: joinHf(c), hfPics: pics }; });
    if (!q && hfEdit) setHfDraft(dropHfPic(hfDraft));
  };
  /** Chèn › Đầu trang & Chân trang: chuyển sang Bố cục trang và sửa phần giữa đầu trang trang 1 (như Excel) */
  const insertHf = () => { setView('layout'); startHf(0, 'hdr', 1, hfKeyOf('hdr', 1, Number(sheet.setup.firstPage) || 1)); };
  const hfPresetItems = (part: 'hdr' | 'ftr'): MenuItem[] => {
    const H = part === 'hdr', cur = sheet.setup[H ? 'header' : 'footer'];
    return HF_PRESETS.map((x) => ({ label: presetLabel(x, sheet.name, displayName), icon: H ? <PanelTop size={16} strokeWidth={1.3} /> : <PanelBottom size={16} strokeWidth={1.3} />, checked: x === cur, onClick: () => { setHfEdit(null); setSetup(H ? { header: x, evenHeader: x, firstHeader: x } : { footer: x, evenFooter: x, firstFooter: x }); } }));
  };
  /* nhóm Co giãn vừa trang (Bố cục trang) như Excel: Chiều rộng / Chiều cao (tự động, n trang), Tỉ lệ % khi cả hai tự động */
  const curSc = scaleOf(sheet.setup);
  const curFit = curSc.kind === 'fit' ? { w: curSc.w, h: curSc.h } : { w: 0, h: 0 };
  const scaleKey = curSc.kind === 'pct' ? (curSc.pct === 100 ? 'none' : 'custom') : curSc.w === 1 && curSc.h === 1 ? 'fitSheet' : curSc.w === 1 && curSc.h === 0 ? 'fitCols' : curSc.w === 0 && curSc.h === 1 ? 'fitRows' : 'custom';
  const setFit = (w: number, h: number) => setSetup(w || h ? { scale: 'fit', fitW: w, fitH: h } : { scale: 'pct', pct: 100 });
  /** sổ khác đang lấy số liệu ở đây phải trỏ theo khi chèn, xóa hàng cột, đổi tên trang; Hoàn tác thì trỏ ngược lại */
  const srcEdits = useRef(new WeakMap<object, SrcEdit[]>());
  const srcEdit = (l: SrcEdit[]) => { srcEdits.current.set(book, l); l.forEach((e) => tellEdit(linkId.current, e)); };
  const undoEdit = (e: SrcEdit): SrcEdit => { if ('name' in e) return { sheet: e.name, name: e.sheet }; const { del, ins, ...o } = e.op; return { sheet: e.sheet, op: { ...o, delta: -o.delta, ...(del ? { ins: del } : {}), ...(ins ? { del: ins } : {}) } }; };
  const undo = () => {
    if (!history.length || lockedNow()) return;
    const to = history[history.length - 1];
    setFuture((f) => [book, ...f]); [...(srcEdits.current.get(to) ?? [])].reverse().forEach((e) => tellEdit(linkId.current, undoEdit(e)));
    setBook(to);
    setHistory((h) => h.slice(0, -1));
    const d = defsAt.current.get(to); if (d && defsAt.current.has(book)) setDefs(d);
  };
  const redo = () => {
    if (!future.length || lockedNow()) return;
    const to = future[0];
    setHistory((h) => [...h, book]); srcEdits.current.get(book)?.forEach((e) => tellEdit(linkId.current, e));
    setBook(to);
    setFuture((f) => f.slice(1));
    const d = defsAt.current.get(to); if (d) setDefs(d);
  };
  const selectRect = (x: Rect) => { setExtra([]); setAnchor([x.r0, x.c0]); setFocus([x.r1, x.c1]); };
  /** Bấm chọn mới: Ctrl/⌘ giữ các vùng đã chọn (thêm vùng mới), không giữ phím thì bỏ */
  /** trang được bảo vệ có thể không cho chọn ô đã khóa (hoặc mọi ô) – như tùy chọn của Excel */
  const prot = protOf(sheet);
  const canSelect = (r: number, c: number) => !prot || (isLocked(sheet.cells[addr(r, c)]) ? prot.allow.includes('selectLockedCells') : prot.allow.includes('selectUnlockedCells'));
  /** ô chọn được kế tiếp theo thứ tự đọc (Tab/Enter khi trang chỉ cho chọn ô không khóa) */
  const nextSelectable = (from: [number, number], back: boolean): [number, number] | null => {
    const cand = Object.keys(sheet.cells).map((a) => parseAddr(a)!).filter((p) => p && canSelect(p[0], p[1])).sort((p, q) => p[0] - q[0] || p[1] - q[1]);
    if (!cand.length) return null;
    const key = (p: [number, number]) => p[0] * XL_COLS + p[1], k0 = key(from);
    return back ? [...cand].reverse().find((p) => key(p) < k0) ?? cand[cand.length - 1] : cand.find((p) => key(p) > k0) ?? cand[0];
  };
  const beginSel = (e: { ctrlKey: boolean; metaKey: boolean }, a: [number, number], f: [number, number]) => {
    tabCol.current = null;
    if (prot && !canSelect(f[0], f[1])) return;
    if (e.ctrlKey || e.metaKey) setExtra((x) => (x.some((q) => q.r0 === r0 && q.r1 === r1 && q.c0 === c0 && q.c1 === c1) ? x : [...x, selRect]));
    else if (extra.length) setExtra([]);
    setAnchor(a); setFocus(f);
  };

  /* ---------- vùng dữ liệu hiện hành ---------- */
  const has = (r: number, c: number) => !!sheet.cells[addr(r, c)]?.v;
  const currentRegion = (r: number, c: number): Rect => {
    let x: Rect = { r0: r, c0: c, r1: r, c1: c };
    // nới từng phía tới khi không còn ô nào sát cạnh (kể cả chéo góc): không giới hạn số hàng, mỗi hàng/cột chỉ xét một lần cho mỗi lượt nới
    const ring = (rr: number, cc: number) => rr >= 0 && cc >= 0 && rr < ROWS && cc < COLS && has(rr, cc);
    const rowHas = (rr: number) => { for (let cc = x.c0 - 1; cc <= x.c1 + 1; cc++) if (ring(rr, cc)) return true; return false; };
    const colHas = (cc: number) => { for (let rr = x.r0 - 1; rr <= x.r1 + 1; rr++) if (ring(rr, cc)) return true; return false; };
    for (let grew = true; grew;) {
      grew = false;
      while (rowHas(x.r0 - 1)) { x = { ...x, r0: x.r0 - 1 }; grew = true; }
      while (rowHas(x.r1 + 1)) { x = { ...x, r1: x.r1 + 1 }; grew = true; }
      while (colHas(x.c0 - 1)) { x = { ...x, c0: x.c0 - 1 }; grew = true; }
      while (colHas(x.c1 + 1)) { x = { ...x, c1: x.c1 + 1 }; grew = true; }
    }
    return x;
  };
  const dataRect = (): Rect => (r1 > r0 || c1 > c0 ? selRect : currentRegion(act[0], act[1]));
  const hasHeader = (x: Rect) => !!sheet.cells[addr(x.r0, x.c0)]?.s?.b || Array.from({ length: x.c1 - x.c0 + 1 }, (_, k) => sheet.cells[addr(x.r0, x.c0 + k)]?.v ?? '').every((v) => v && !isNum(v));

  /* ---------- cố định ngăn ---------- */
  const freezeAt = (r: number, c: number) => {
    setSheet((s) => { s.freeze = r || c ? { r, c } : undefined; if (r || c) delete s.split; }, false); if (sheet.split && (r || c)) setActPane('br');
    if (r || c) notify(`Đã cố định ${r ? `${r} hàng trên` : ''}${r && c ? ' và ' : ''}${c ? `${c} cột trái` : ''}. Cuộn để thấy hiệu quả.`);
  };
  useLayoutEffect(() => {
    const t = tableRef.current;
    if (!t || (!fr.r && !fr.c)) { setOffs({ top: [], left: [] }); return; }
    const top = Array.from({ length: fr.r }, (_, r) => t.tBodies[0].querySelector<HTMLElement>(`:scope > tr[data-r="${r}"]`)?.offsetTop ?? 0); // tìm theo số hàng: hàng ẩn không được vẽ
    // đang cuộn ngang: offsetLeft của tiêu đề cột dính tính cả phần đã trôi theo cuộn (sửa một ô là cột cố định nhảy sang phải) → tạm bỏ dính khi đo
    const hd = Array.from({ length: fr.c }, (_, c) => t.tHead!.rows[0].cells[c + 1] as HTMLElement | undefined);
    const moved = lastScroll.current.left > 0 ? hd.map((h) => [h?.style.position ?? '', h?.style.left ?? '']) : null;
    if (moved) hd.forEach((h) => { if (h) { h.style.position = 'relative'; h.style.left = 'auto'; } });
    const left = hd.map((h) => h?.offsetLeft ?? 0);
    if (!showHead) { let q = 0; for (let c = 0; c < fr.c; c++) { left[c] = q; q += colW(c); } } // tiêu đề cột đang ẩn: không đo được, mọi cột cố định dồn về mép trái
    if (moved) hd.forEach((h, i) => { if (h) [h.style.position, h.style.left] = moved[i]; });
    // hàng/cột đúng kích thước đã đặt thì lấy tổng kích thước (offsetTop/offsetLeft làm tròn, ngăn cố định lệch một điểm so với lúc chưa cuộn)
    let y = showHead ? HH : 0, x = showHead ? HW : 0;
    for (let r = 0; r < fr.r; r++) { if (Math.abs(top[r] - y) < 1) top[r] = y; if (!hiddenRows.has(r)) y += rowH(r); }
    for (let c = 0; c < fr.c; c++) { if (Math.abs(left[c] - x) < 1) left[c] = x; x += colW(c); }
    // chế độ tập trung trên điện thoại: vùng cố định rộng (cao) quá 60 % màn hình thì phần dư trôi theo tay trước, phần còn lại mới đứng yên – xem được hết cả vùng cố định lẫn dữ liệu
    const z = zoom / 100, sx = zen ? Math.max(0, x - (vp.w / z) * 0.6) : 0, sy = zen ? Math.max(0, y - (vp.h / z) * 0.6) : 0;
    if (sx) left.forEach((v, c) => { left[c] = v - sx; }); if (sy) top.forEach((v, r) => { top[r] = v - sy; });
    setOffs({ top, left, ...(sx ? { sx } : {}) });
  }, [fr.r, fr.c, sheet.colW, sheet.rowH, showHead, active, view, book, !!zen, ...(zen ? [zoom, vp.w, vp.h] : [0, 0, 0])]);

  /* ---------- chèn / xóa hàng, cột, ô như Excel (S18, S19): công thức mọi trang, tên vùng, vùng in, biểu đồ… tự điều chỉnh ---------- */
  // tên vùng không nằm trong lịch sử Hoàn tác của sổ → nhớ tên vùng ứng với từng trạng thái sổ do chèn/xóa tạo ra
  const defsAt = useRef(new WeakMap<SheetData[], Record<string, string>>());
  const pendingDefs = useRef<Record<string, string> | null>(null);
  useEffect(() => { if (pendingDefs.current) { defsAt.current.set(book, pendingDefs.current); pendingDefs.current = null; } }, [book]);
  const OFF_SHEET = 'Để tránh mất dữ liệu, không thể đẩy ô có dữ liệu ra ngoài trang tính. Hãy xóa bớt dữ liệu ở cuối trang tính rồi thử lại.';
  type ShiftStep = { si: number; op: { axis: 'row' | 'col'; at: number; delta: number; band?: [number, number]; del?: number[] }; move: (s: SheetData) => void };
  /** điều chỉnh tham chiếu cả sổ cho mọi bước trước, rồi mới dời ô (địa chỉ cũ còn đúng khi điều chỉnh) */
  const structEdit = (steps: ShiftStep[], after?: (b: SheetData[]) => void, need?: ProtKey) => {
    let nd = defs;
    steps.forEach(({ si, op }) => { nd = shiftDefs(nd, book[si].name, op); });
    const ok = commit((b) => { const memo = new Map<string, string>(); steps.forEach(({ si, op }) => shiftBookRefs(book, b, si, op, memo)); steps.forEach(({ si, move }) => move(b[si])); after?.(b); return b; }, need);
    if (ok && nd !== defs) { defsAt.current.set(book, defs); pendingDefs.current = nd; setDefs(nd); }
    if (ok) srcEdit(steps.map(({ si, op }) => ({ sheet: book[si].name, op })));
    return ok;
  };
  const insertRows = (above: boolean) => {
    const at = above ? r0 : r1 + 1, n = r1 - r0 + 1;
    if (targets().some((i) => pushesOff(book[i], 'row', n))) return notify(OFF_SHEET);
    structEdit(targets().map((si) => ({ si, op: { axis: 'row', at, delta: n }, move: (s) => shiftSheet(s, 'row', at, n) })), undefined, 'insertRows');
  };
  const insertCols = (left: boolean) => {
    const at = left ? c0 : c1 + 1, n = c1 - c0 + 1;
    if (targets().some((i) => pushesOff(book[i], 'col', n))) return notify(OFF_SHEET);
    structEdit(targets().map((si) => ({ si, op: { axis: 'col', at, delta: n }, move: (s) => shiftSheet(s, 'col', at, n) })), undefined, 'insertColumns');
  };
  /** trang được bảo vệ cho phép xóa hàng/cột: như Excel, chỉ xóa được khi mọi ô của hàng/cột đó không khóa */
  const lockedIn = (x: Rect) => targets().some((i) => book[i].protected && Object.entries(book[i].cells).some(([a, cl]) => { const p = parseAddr(a); return !!p && p[0] >= x.r0 && p[0] <= x.r1 && p[1] >= x.c0 && p[1] <= x.c1 && isLocked(cl) && !!cl.v && !editableAt(i, a); }));
  /** các hàng (cột) của mọi vùng đang chọn, tăng dần; đang lọc thì bỏ các hàng bị ẩn */
  const selLines = (axis: 'row' | 'col'): number[] => {
    const out = new Set<number>();
    areas.forEach((x) => { for (let k = axis === 'row' ? x.r0 : x.c0; k <= (axis === 'row' ? x.r1 : x.c1); k++) if (axis === 'col' || !filterHidden.has(k)) out.add(k); });
    return [...out].sort((a, b) => a - b);
  };
  const deleteLines = (axis: 'row' | 'col', need: ProtKey) => {
    const del = selLines(axis), n = del.length; if (!n) return;
    const span = del[n - 1] - del[0] + 1 === n; // liền nhau
    if (areas.some((x) => lockedIn(axis === 'row' ? { r0: x.r0, r1: x.r1, c0: 0, c1: XL_COLS } : { r0: 0, r1: XL_ROWS, c0: x.c0, c1: x.c1 }))) return notify(PROT_MSG);
    const d = span ? undefined : del;
    structEdit(targets().map((si) => ({ si, op: { axis, at: del[0], delta: -n, ...(d ? { del: d } : {}) }, move: (s) => shiftSheet(s, axis, del[0], -n, d) })), undefined, need);
    if (d) { setExtra([]); setAnchor(axis === 'row' ? [del[0], c0] : [r0, del[0]]); setFocus(axis === 'row' ? [del[0], c1] : [r1, del[0]]); }
  };
  const deleteRows = () => deleteLines('row', 'deleteRows');
  const deleteCols = () => deleteLines('col', 'deleteColumns');
  /** Chèn ô… dịch xuống/sang phải, Xóa ô… dịch lên/sang trái: chỉ các ô trong dải cột (hàng) của vùng; công thức tự điều chỉnh như Excel */
  const shiftPartial = (mode: BandMode, x: Rect = selRect, after?: (b: SheetData[]) => void) => {
    // vùng có hàng đang bị lọc ẩn: dịch ô lên/sang trái/xuống/sang phải sẽ làm xáo trộn hàng ẩn
    let del: number[] | undefined;
    if (!grouped) { let hid = 0; for (let r = x.r0; r <= x.r1; r++) if (filterHidden.has(r)) hid++; if (hid && mode === 'up' && sheet.filter && x.c0 <= sheet.filter.c0 && x.c1 >= sheet.filter.c1) { del = []; for (let r = x.r0; r <= x.r1; r++) if (!filterHidden.has(r)) del.push(r); } else if (hid) { notify('Đang lọc dữ liệu nên không thể dịch từng ô. Hãy chèn hoặc xóa cả hàng, hoặc xóa điều kiện lọc.'); return false; } }
    for (const i of targets()) { const p = bandProblem(book[i], mode, x); if (p) { notify(p); return false; } }
    const { axis, delta: d0, band } = bandOp(mode, x), at = del ? del[0] : bandOp(mode, x).at, delta = del ? -del.length : d0;
    if (delta > 0 && targets().some((i) => pushesOff(book[i], axis, delta, band))) { notify(OFF_SHEET); return false; }
    setDialog(null);
    return structEdit(targets().map((si) => ({ si, op: { axis, at, delta, band, ...(del ? { del } : {}) }, move: (s) => shiftBand(s, mode, x, del) })), after);
  };
  const wholeRowsSel = c0 === 0 && c1 >= COLS - 1, wholeColsSel = r0 === 0 && r1 >= ROWS - 1;
  /* hàng/cột của bảng (Excel: Chèn hàng bảng phía trên, Chèn cột bảng bên trái, Xóa hàng/cột bảng) – chỉ dịch ô trong phạm vi bảng */
  const dataRows = (t: TableDef) => [t.noHeader ? t.r0 : t.r0 + 1, t.total ? t.r1 - 1 : t.r1] as const;
  const tableIn = (b: SheetData[], t: TableDef) => tablesOf(b[active]).find((x) => x.name === t.name);
  /** cột tính toán (mọi hàng dữ liệu cùng một công thức, chỉ khác hàng) → công thức mẫu để điền vào hàng mới */
  const calcColumns = (t: TableDef) => {
    const [d0, d1] = dataRows(t); const out: Record<number, { f: string; r: number }> = {};
    for (let c = t.c0; c <= t.c1; c++) {
      const f0 = sheet.cells[addr(d0, c)]?.v ?? '';
      if (!f0.startsWith('=')) continue;
      let ok = true;
      for (let r = d0 + 1; r <= d1 && ok; r++) ok = (sheet.cells[addr(r, c)]?.v ?? '') === shiftFormula(f0, r - d0, 0);
      if (ok) out[c] = { f: f0, r: d0 };
    }
    return out;
  };
  const insertTableRows = (t: TableDef, below = false) => {
    const [d0, d1] = dataRows(t);
    const lo = Math.max(r0, d0), hi = Math.min(Math.max(r1, lo), d1);
    const onTot = !!t.total && r0 > d1; // đang đứng ở hàng tổng: hàng mới thêm vào cuối bảng, ngay trên hàng tổng
    const n = onTot ? r1 - r0 + 1 : hi - lo + 1, at = onTot ? d1 + 1 : below ? hi + 1 : lo;
    const calc = calcColumns(t);
    shiftPartial('down', { r0: at, r1: at + n - 1, c0: t.c0, c1: t.c1 }, (b) => {
      const tb = tableIn(b, t); if (!tb) return;
      tb.r0 = t.r0; tb.r1 = t.r1 + n;
      const S = b[active]; growTotals(S, at, n);
      // cột tính toán: hàng mới tự có công thức như Excel (dời theo hàng)
      Object.entries(calc).forEach(([c, { f, r }]) => {
        const src = r >= at ? r + n : r;
        for (let j = at; j < at + n; j++) { const a = addr(j, +c); S.cells[a] = { ...(S.cells[a] ?? {}), v: shiftFormula(shiftRefs(f, S.name, { sheet: S.name, axis: 'row', at, delta: n, band: [t.c0, t.c1] }), j - src, 0) }; }
      });
    });
    selectRect({ r0: at, r1: at + n - 1, c0: below ? t.c0 : c0, c1: below ? t.c1 : c1 });
  };
  const insertTableCols = (t: TableDef, right = false) => {
    const lo = Math.max(c0, t.c0), hi = Math.min(Math.max(c1, lo), t.c1);
    const n = hi - lo + 1, at = right ? hi + 1 : lo;
    shiftPartial('right', { r0: t.r0, r1: t.r1, c0: at, c1: at + n - 1 }, (b) => {
      const tb = tableIn(b, t); if (!tb) return;
      tb.c0 = t.c0; tb.c1 = t.c1 + n;
      const S = b[active];
      if (tb.noHeader) { const h = [...(t.hdr ?? [])]; h.splice(at - t.c0, 0, ...Array.from({ length: n }, () => '')); tb.hdr = h; return; }
      // tên cột mới không trùng (Cột1, Cột2…) như Excel
      const used = new Set<string>(); for (let c = t.c0; c <= t.c1; c++) used.add((book[active].cells[addr(t.r0, c)]?.v ?? '').toLowerCase());
      let k = 1;
      for (let j = at; j < at + n; j++) { while (used.has(`cột${k}`)) k++; used.add(`cột${k}`); const a = addr(t.r0, j); S.cells[a] = { ...(S.cells[a] ?? {}), v: `Cột${k}` }; }
    });
  };
  const deleteTableRows = (t: TableDef) => {
    const [d0, d1] = dataRows(t);
    const lo = Math.max(r0, d0), hi = Math.min(r1, d1);
    if (hi < lo) return notify('Hãy chọn ô ở hàng dữ liệu của bảng.');
    // xóa hết hàng dữ liệu: bảng giữ lại một hàng trống (như Excel)
    const all = lo === d0 && hi === d1;
    const x = { r0: all ? lo + 1 : lo, r1: hi, c0: t.c0, c1: t.c1 };
    const clearFirst = (b: SheetData[]) => { if (all) for (let c = t.c0; c <= t.c1; c++) { const a = addr(lo, c); if (b[active].cells[a]) b[active].cells[a] = { ...b[active].cells[a], v: '' }; } };
    if (x.r1 < x.r0) { commit((b) => { clearFirst(b); return b; }); return; }
    shiftPartial('up', x, clearFirst);
    setAnchor([lo, act[1]]); setFocus([lo, act[1]]);
  };
  const deleteTableCols = (t: TableDef) => {
    const lo = Math.max(c0, t.c0), hi = Math.min(c1, t.c1);
    if (hi < lo) return;
    shiftPartial('left', { r0: t.r0, r1: t.r1, c0: lo, c1: hi });
  };
  /** nút Chèn (nửa trên) / Ctrl++: cả hàng → chèn hàng, cả cột → chèn cột, trong bảng → hàng bảng, còn lại chèn ô dịch theo hình vùng chọn */
  const insertSmart = (dialog = false) => {
    if (wholeRowsSel) return insertRows(true);
    if (wholeColsSel) return insertCols(true);
    if (dialog) return setDialog('inscells');
    if (tbl && !(r0 === tbl.r0 && !tbl.noHeader)) return insertTableRows(tbl);
    shiftPartial(r1 - r0 > c1 - c0 ? 'right' : 'down');
  };
  const deleteSmart = (dialog = false) => {
    if (wholeRowsSel) return deleteRows();
    if (wholeColsSel) return deleteCols();
    if (dialog) return setDialog('delcells');
    if (!tbl && sheet.filter && filterHidden.size && r0 > sheet.filter.r0 && r1 <= sheet.filter.r1) return deleteRows(); // đang lọc: xóa cả hàng đang hiện như Excel
    if (tbl) return deleteTableRows(tbl);
    shiftPartial(r1 - r0 > c1 - c0 ? 'left' : 'up');
  };
  const openLink = () => { const l = curCell?.link; if (!l) return; if (/^https?:/i.test(l)) openExternalUrl(l); else { const m = /^#?'?([^'!]+)'?!([A-Z]+\d+)/.exec(l); if (m) { const si = book.findIndex((x) => x.name === m[1]); const p = parseAddr(m[2]); if (si >= 0 && p) { if (si !== active) jumpSel.current = { anchor: p, focus: p }; setActive(si); setGroup([si]); setAnchor(p); setFocus(p); return; } } notify('Liên kết: ' + l); } };
  const pickFromList = (e: { clientX: number; clientY: number }) => {
    const c = act[1]; const vals = new Set<string>();
    let a = act[0]; while (a > 0 && sheet.cells[addr(a - 1, c)]?.v) a--;
    let z = act[0]; while (z < ROWS - 1 && sheet.cells[addr(z + 1, c)]?.v) z++;
    for (let r = a; r <= z; r++) { const v = sheet.cells[addr(r, c)]?.v; if (v && !v.startsWith('=')) vals.add(v); }
    if (!vals.size) return notify('Cột này chưa có giá trị để chọn.');
    setMenu({ x: e.clientX, y: e.clientY, items: [...[...vals].sort(VI_SORT.compare).slice(0, PICK_MAX).map((v): MenuItem => ({ label: v, onClick: () => setCell(curAddr, v) })), ...(vals.size > PICK_MAX ? [{ label: `Còn ${(vals.size - PICK_MAX).toLocaleString('vi-VN')} giá trị khác. Gõ trực tiếp vào ô.`, disabled: true } as MenuItem] : [])] });
  };
  const filterByColor = () => {
    const x = sheet.filter ?? { ...dataRect(), hide: {} }; const fill = curCell?.s?.fill;
    const hide = new Set<string>();
    for (let r = x.r0 + 1; r <= x.r1; r++) { const cl = sheet.cells[addr(r, act[1])]; if ((cl?.s?.fill ?? undefined) !== fill) hide.add(display(bookApi, active, addr(r, act[1]), cl?.s?.fmt).text); }
    setSheet((s) => (s.filter = { ...x, hide: { ...x.hide, [act[1]]: [...hide] } }), false);
  };
  const sortByColor = () => {
    const x = dataRect(); const head = hasHeader(x); const from = head ? x.r0 + 1 : x.r0; const col = act[1]; const fill = curCell?.s?.fill;
    commit((b) => {
      const S = b[active];
      const rows = Array.from({ length: x.r1 - from + 1 }, (_, i) => ({ i, row: Array.from({ length: x.c1 - x.c0 + 1 }, (_, j) => S.cells[addr(from + i, x.c0 + j)]) }));
      rows.sort((p, q) => Number((S.cells[addr(from + p.i, col)]?.s?.fill) !== fill) - Number((S.cells[addr(from + q.i, col)]?.s?.fill) !== fill));
      rows.forEach(({ row, i: oi }, i) => row.forEach((cell, j) => { const a = addr(from + i, x.c0 + j); if (cell) S.cells[a] = { ...cell, v: shiftFormula(cell.v, i - oi, 0) }; else delete S.cells[a]; }));
      return b;
    });
    notify('Đã đưa các ô cùng màu lên đầu.');
  };
  const clearSel = (what: 'all' | 'content' | 'format' | 'note') => commit((b) => {
    // Xóa định dạng / Xóa tất cả bỏ luôn định dạng có điều kiện của ô (như Excel)
    if (what === 'all' || what === 'format') targets().forEach((si) => { if (b[si].cf?.length) areas.forEach((x) => (b[si].cf = cfClearRect(b[si].cf!, x))); });
    forSel(b, (s, a) => {
      const cell = s.cells[a];
      if (!cell) return;
      if (what === 'all') delete s.cells[a];
      if (what === 'content') cell.v = '';
      if (what === 'format') delete cell.s;
      if (what === 'note') { delete cell.note; delete cell.cmt; }
    });
    return b;
  });

  /* ---------- sao chép, dán, điền ---------- */
  /** nhiều vùng hoặc nhiều ô rời (Đi tới đặc biệt › Chỉ ô đang hiện): ghép được thành bảng hàng × cột thì chép như một bảng */
  const pickedCells = (): null | 'rời' | { rows: number[]; cols: number[] } => {
    if (!extra.length && !marks?.size) return null;
    const set = marks?.size ? marks : new Set<string>(), rs = new Set<number>(), cs = new Set<number>();
    if (marks?.size) marks.forEach((a) => { const p = parseAddr(a)!; rs.add(p[0]); cs.add(p[1]); });
    else {
      const ex = cellsExtent(sheet.cells).all;
      areas.forEach((x) => { for (let r = x.r0; r <= Math.min(x.r1, x.r1 >= ROWS - 1 ? Math.max(x.r0, ex[0]) : x.r1); r++) if (!filterHidden.has(r)) for (let c = x.c0; c <= Math.min(x.c1, x.c1 >= COLS - 1 ? Math.max(x.c0, ex[1]) : x.c1); c++) { set.add(addr(r, c)); rs.add(r); cs.add(c); } });
    }
    return rs.size * cs.size === set.size ? { rows: [...rs].sort((a, b) => a - b), cols: [...cs].sort((a, b) => a - b) } : 'rời';
  };
  const copySel = (cut: boolean) => {
    if (fieldClip(cut ? 'cut' : 'copy', notify)) return; // đang sửa ô: chữ đang chọn, không phải cả ô
    if (copyObjs(cut)) return;
    objClip.current = null;
    const picked = pickedCells(); if (picked === 'rời' || (picked && cut)) return notify('Không sao chép/cắt được các vùng rời nhau không cùng hàng, cùng cột. Bấm một ô để bỏ chọn nhiều vùng rồi thử lại.');
    // chọn cả cột/cả hàng: chỉ chép tới ô cuối có dữ liệu; đang lọc thì chỉ chép hàng đang hiện như Excel
    const R = picked ? { r0: picked.rows[0], c0: picked.cols[0], r1: picked.rows[picked.rows.length - 1], c1: picked.cols[picked.cols.length - 1] } : { ...selRect }, ex = cellsExtent(sheet.cells).all;
    if (R.r1 >= ROWS - 1 && R.r0 === 0) R.r1 = Math.max(R.r0, ex[0]);
    if (R.c1 >= COLS - 1 && R.c0 === 0) R.c1 = Math.max(R.c0, ex[1]);
    const c = clipOf(R, cut, picked); if (!c) return;
    setClip(c); setAfter(null);
    void toSystem(R, picked?.rows, picked?.cols).then(() => share(c));
    notify(cut ? 'Đã cắt vùng chọn. Chọn ô đích rồi nhấn Enter hoặc Ctrl+V.' : 'Đã sao chép vùng chọn. Chọn ô đích rồi nhấn Enter hoặc Ctrl+V.');
  };
  /** chép vùng R của trang đang mở thành một bản riêng (picked: chỉ lấy các hàng, cột này) */
  const clipOf = (R: Rect, cut: boolean, picked?: { rows: number[]; cols: number[] } | null): Clip | null => {
    const rows: number[] = []; if (picked) rows.push(...picked.rows); else for (let r = R.r0; r <= R.r1; r++) if (cut || !filterHidden.has(r)) rows.push(r);
    if (!rows.length) return null;
    const cols = picked?.cols ?? Array.from({ length: R.c1 - R.c0 + 1 }, (_, j) => R.c0 + j);
    const whole = rows.length === R.r1 - R.r0 + 1 && cols.length === R.c1 - R.c0 + 1;
    // ô gộp: thu lại theo số hàng, cột thật sự được chép (tọa độ tính như vùng chép liền nhau)
    const merges = (sheet.merges ?? []).filter((m) => m.r0 >= R.r0 && m.r1 <= R.r1 && m.c0 >= R.c0 && m.c1 <= R.c1).flatMap((m) => {
      if (whole) return [m];
      const a = rows.findIndex((r) => r >= m.r0), b = cols.findIndex((c) => c >= m.c0), h = rows.filter((r) => r >= m.r0 && r <= m.r1).length, w = cols.filter((c) => c >= m.c0 && c <= m.c1).length;
      return h && w && h * w > 1 ? [{ r0: R.r0 + a, c0: R.c0 + b, r1: R.r0 + a + h - 1, c1: R.c0 + b + w - 1 }] : [];
    });
    return { rect: R, sheet: active, name: sheet.name, cut, rows, cols, cf: whole ? cfSlice(sheet.cf, R) : undefined, valid: whole ? validSlice(sheet.valid, R) : [], merges, live: true, cells: rows.map((r) => cols.map((c) => {
      const cell = sheet.cells[addr(r, c)] ?? undefined; if (whole || cell?.v) return cloneCell(cell);
      const m = mergeOf(r, c); return m && rows.find((x) => x >= m.r0) === r && cols.find((x) => x >= m.c0) === c ? cloneCell(sheet.cells[addr(m.r0, m.c0)]) : cloneCell(cell); // hàng đầu của ô gộp đang ẩn: lấy nội dung ô gộp
    })) };
  };
  /** Biểu đồ, ảnh đang chọn → bộ nhớ tạm: trong cùng sổ giữ liên kết với ô nguồn, sang tệp khác là bản sao kèm số liệu */
  const objClip = useRef<{ mark: string; charts: SChart[]; pics: Pic[] } | null>(null);
  const copyObjs = (cut: boolean): boolean => {
    const keys = objMulti ?? (selChart !== null ? ['c' + selChart] : selPic !== null ? ['p' + selPic] : []); if (!keys.length) return false;
    const own = (t?: string) => (t && !t.includes('!') ? `'${sheet.name.replace(/'/g, "''")}'!${t}` : t);
    const charts = keys.filter((k) => k[0] === 'c').flatMap((k) => { const c = sheet.charts?.[+k.slice(1)]; return c ? [{ spec: c.refs ? liveSpec(c.spec, c.refs) : c.spec, x: c.x, y: c.y, name: c.name, ...(c.refs ? { refs: { ...c.refs, cat: own(c.refs.cat), ser: c.refs.ser.map((s) => ({ ...s, name: own(s.name), vals: own(s.vals)! })) } } : {}) } as SChart] : []; });
    const pics = keys.filter((k) => k[0] === 'p').flatMap((k) => sheet.pics?.filter((p) => p.id === k.slice(1) && (p.shape || (p.src && !p.raw))) ?? []);
    if (!charts.length && !pics.length) { notify('Đối tượng này P.Office chỉ giữ nguyên trong tệp, chưa sao chép được.'); return true; }
    const mark = `po-${Date.now().toString(36)}`; objClip.current = { mark, charts, pics: structuredClone(pics) }; setClip(null); sysCopy.current = null;
    void (async () => {
      const h = await Promise.all(charts.map((c) => chartClip(c.spec, []))); if (objClip.current?.mark !== mark) return;
      const sh = pics.filter((p) => p.shape), im = await Promise.all(pics.map(async (p) => (p.shape ? imgClip(await shapePng(p), p.w, p.h, p.name ?? '') : imgClip(p.src!, p.w, p.h, p.name ?? ''))));
      await writeClip(wrapClip(`<span data-po-objs="${mark}"></span>${sh.length ? packShapes(pics.map((p): DShape => ({ ...(p.shape ? shapeOfPic(p) : { id: p.id, kind: 'image', w: p.w, h: p.h, fill: 'transparent', stroke: 'transparent', src: p.src }), x: p.x, y: p.y, name: p.name })), PT96) : ''}` + h.join('') + im.join('')), sh.map((p) => p.shape!.text ?? '').filter(Boolean).join('\n'));
    })();
    if (cut) { setSheet((S) => { S.charts = S.charts?.filter((_, i) => !keys.includes('c' + i)); S.pics = S.pics?.filter((p) => !pics.some((q) => q.id === p.id)); }, false); setSelChart(null); setSelPic(null); setObjMulti(null); }
    notify(cut ? 'Đã cắt đối tượng. Chọn ô đích rồi Ctrl+V.' : 'Đã sao chép đối tượng. Dán được vào Sheet, Writer, Slide.');
    return true;
  };
  const pasteObjs = (html: string): boolean => {
    if (!/data-po-chart|data-chart|data-po-shapes|<img\b/i.test(html) || /<t[dr]\b/i.test(html)) return false;
    const box = new DOMParser().parseFromString(html, 'text/html').body, o = objClip.current, mark = box.querySelector<HTMLElement>('[data-po-objs]')?.dataset.poObjs;
    const own = o && mark === o.mark ? o : null, x0 = act[1] ? Array.from({ length: act[1] }, (_, c) => colW(c)).reduce((a, b) => a + b, 0) : 0; let y0 = 0; for (let r = 0; r < act[0]; r++) y0 += rowH(r);
    const src = own ? [...own.charts, ...own.pics] : [], mx = Math.min(...src.map((q) => ('spec' in q ? q.x - 40 : q.x))), my = Math.min(...src.map((q) => ('spec' in q ? q.y - 24 : q.y)));
    let k = 0; const id = () => 'p' + Date.now().toString(36) + k++, off = () => 16 * k++;
    const specs = own ? [] : Array.from(box.querySelectorAll('[data-po-chart], [data-chart]')).flatMap((e) => specOf(e) ?? []);
    const charts: SChart[] = own ? own.charts.map((c) => ({ ...structuredClone(c), x: c.x - mx + x0, y: c.y - my + y0 })) : specs.map((spec) => { const d = off(); return { spec, x: 40 + x0 + d, y: 24 + y0 + d }; });
    const shapes = own ? [] : unpackShapes(html, PT96);
    const sx = Math.min(...shapes.map((q) => q.x)), sy = Math.min(...shapes.map((q) => q.y));
    const pics: Pic[] = own ? own.pics.map((p) => ({ ...p, id: id(), x: p.x - mx + x0, y: p.y - my + y0, rid: undefined, ...(p.shape ? { raw: undefined, shape: { ...p.shape, orig: undefined } } : {}) }))
      : shapes.length ? shapes.map((q) => ({ id: id(), x: q.x - sx + x0, y: q.y - sy + y0, w: q.w, h: q.h, place: 'two' as const, name: q.name || shapeName(q), ...(q.kind === 'image' ? { src: q.src } : { shape: { ...q, x: 0, y: 0 } }) })) : Array.from(box.querySelectorAll<HTMLImageElement>('img[src^="data:image/"]:not([data-po-chart])')).map((im) => { const d = off(); return { id: id(), x: x0 + d, y: y0 + d, w: +(im.getAttribute('width') ?? 0) || 320, h: +(im.getAttribute('height') ?? 0) || 240, src: im.src, name: im.alt || 'Ảnh dán' }; });
    if (!charts.length && !pics.length) return false;
    const n0 = sheet.charts?.length ?? 0;
    setSheet((S) => { if (charts.length) S.charts = [...(S.charts ?? []), ...charts]; if (pics.length) S.pics = [...(S.pics ?? []), ...pics]; }, false);
    setObjMulti(null); setSelChart(charts.length ? n0 : null); setSelPic(charts.length || pics.length > 1 ? null : pics[0].id); if (!charts.length && pics.length > 1) setObjMulti(pics.map((p) => 'p' + p.id));
    return true;
  };
  const copyRef = useRef(copyObjs); copyRef.current = copyObjs;
  /** chữ vùng vừa đưa ra bộ nhớ tạm hệ thống; null = không ghi được (dán luôn dùng bản chép trong Sheet) */
  const sysCopy = useRef<string | null>(null);
  /** đưa vùng chọn ra bộ nhớ tạm hệ thống để dán sang Writer, Slide, Word, Excel… (bỏ hàng/cột đang ẩn như Excel) */
  const toSystem = async (R0: Rect = selRect, pr?: number[], pc?: number[]) => {
    const R = { ...R0 };
    // chọn cả cột/cả trang: chỉ lấy phần có dữ liệu
    if (R.r1 - R.r0 > 200 || R.c1 - R.c0 > 60) { let mr = R.r0, mc = R.c0; for (const a of Object.keys(sheet.cells)) { const p = parseAddr(a); if (p && inRect(p[0], p[1], R)) { mr = Math.max(mr, p[0]); mc = Math.max(mc, p[1]); } } R.r1 = Math.min(R.r1, mr); R.c1 = Math.min(R.c1, mc); }
    const rs = (pr ?? Array.from({ length: R.r1 - R.r0 + 1 }, (_, i) => R.r0 + i)).filter((r) => !hiddenRows.has(r) && rowH(r) > 0), cs = (pc ?? Array.from({ length: R.c1 - R.c0 + 1 }, (_, j) => R.c0 + j)).filter((c) => colW(c) > 0);
    // chữ của ô dùng cho cả bản chữ thường lẫn HTML: tính một lần
    const none = { text: '', num: false, err: false } as ReturnType<typeof show>, seen = new Map<string, ReturnType<typeof show>>();
    const txt = (r: number, c: number) => { const a = addr(r, c), x = sheet.cells[a]; if (!x?.v) return none; let d = seen.get(a); if (!d) seen.set(a, d = show(active, a, x.s?.fmt)); return d; };
    let text = '';
    const make = () => {
      text = clipText(rs.map((r) => cs.map((c) => { const m = mergeOf(r, c); return m && (m.r0 !== r || m.c0 !== c) ? '' : txt(r, c).text; })));
      const html = clipHtml(cs.map(colW), rs.map((r) => ({ h: rowH(r), cells: cs.map((c) => {
        const m = mergeOf(r, c); const r2 = m ? Math.max(m.r0, R.r0) : r, c2 = m ? Math.max(m.c0, R.c0) : c;
        if (m && (rs.find((x) => x >= r2) !== r || cs.find((x) => x >= c2) !== c)) return null;
        const x = sheet.cells[addr(m ? m.r0 : r, m ? m.c0 : c)] ?? colCells?.get(c), d = txt(m ? m.r0 : r, m ? m.c0 : c), cf = cfCell(r, c), ts = hasTables ? sheetTableCell(sheet, r, c, undefined) : null;
        const { background, ...st } = { ...underTable(ts, { ...cellStyle(x?.s), ...sharedEdges(r, c, x?.s, m) }), ...hAlign(x?.s, d, spanW(c, m)), ...(d.color ? { color: d.color } : null), ...(cf ? cfOver(cf, x?.s, ts?.fill) : null) };
        return { text: d.text, css: cssText({ ...st, whiteSpace: st.whiteSpace ? 'normal' : 'nowrap', ...(background && !('backgroundColor' in st) ? { background } : {}) }), rs: m ? rs.filter((k) => k >= r && k <= m.r1 && k <= R.r1).length : 1, cs: m ? cs.filter((k) => k >= c && k <= m.c1 && k <= R.c1).length : 1, link: x?.link };
      }) })), `'${dfont.name}'`, dfont.size);
      return { html, text };
    };
    sysCopy.current = null;
    if (await writeClip(make)) sysCopy.current = text;
  };
  /* ---------- bản chép đi giữa các sổ: tab khác, cửa sổ khác (shell/clip-share.ts) ---------- */
  const bookKey = chanId ?? `${SESSION_ID}:${docId}`;
  const shared = useRef<{ id: string; c: Clip } | null>(null);
  const share = (c: Clip) => {
    if (c.cells.length * c.cells[0].length > 300_000) return; // vùng quá lớn: dán qua bộ nhớ tạm của máy
    const id = newClipId(), val = (i: number, j: number) => { const a = addr(c.rows[i], c.cols[j]); try { return getValue(bookApi, c.sheet, a); } catch (e) { return (e as Error).message; } };
    shared.current = { id, c };
    putShared({ app: 'sheet', id, text: sysCopy.current, data: { far: toFar(c, { id, book: bookKey, link: { name: displayName, id: linkId.current, path: fileRef?.path, sheet: book[c.sheet].name }, colW: c.cols.map((x) => sheet.colW?.[x]), font: dfont }, val, Object.keys(defs)), own: c } satisfies SheetShare });
  };
  const gotShare = (s: Shared) => {
    if (s.id === shared.current?.id) return;
    if (s.app !== 'sheet') { setClip(null); sysCopy.current = null; return; }
    const d = s.data as SheetShare; objClip.current = null; sysCopy.current = s.text; setAfter(null);
    // cửa sổ khác của chính sổ này: dán như trong cùng một cửa sổ (đủ công thức sang trang khác, Cắt thì dời ô)
    setClip(d.far.far!.book === bookKey ? d.own : farFont(d.far, dfont));
  };
  /** vùng đã Cắt ở đây vừa dán sang sổ khác: xóa vùng gốc */
  const goneShare = (id: string) => {
    const s = shared.current; if (s?.id !== id) return; shared.current = null; if (!s.c.cut) return;
    const i = book.findIndex((x) => x.name === s.c.name); setClip(null); if (i < 0) return;
    commit((b) => { clearMoved(b[i], s.c.rect); return b; });
  };
  const shareRef = useRef({ gotShare, goneShare }); shareRef.current = { gotShare, goneShare };
  useEffect(() => {
    const s = lastShared('sheet'); if (s) shareRef.current.gotShare(s);
    const a = onShared((x) => shareRef.current.gotShare(x)), b = onMoved((id) => shareRef.current.goneShare(id)); return () => { a(); b(); };
  }, []);
  /** các ô vừa dán không thỏa quy tắc Xác thực dữ liệu của ô đích */
  const invalidIn = (b: SheetData[], si: number, box: Rect): string[] => {
    const S = b[si], out: string[] = []; if (!S.valid?.length) return out;
    const api: Book = { ...bookApi, raw: (i, a) => b[i]?.cells[a]?.v ?? '', cached: undefined };
    for (const v of S.valid) {
      if (v.noError || (v.type ?? 'list') === 'none') continue;
      for (let r = Math.max(v.r0, box.r0); r <= Math.min(v.r1, box.r1) && out.length < 500; r++) for (let c = Math.max(v.c0, box.c0); c <= Math.min(v.c1, box.c1); c++) {
        const a = addr(r, c), t = S.cells[a]?.v ?? ''; if (!t) continue;
        try { if (!validAccepts(v, api, si, r, c, isNum(t) ? t.replace('.', ',') : t, S.cells[a]?.s?.fmt)) out.push(a); } catch { /* quy tắc không tính được: bỏ qua */ }
      }
    }
    return out;
  };
  const warnInvalid = (bad: string[]) => { if (bad.length) notify(`${bad.length} ô vừa dán không đúng quy tắc Xác thực dữ liệu (${bad.slice(0, 5).join('; ')}${bad.length > 5 ? '…' : ''}). Quy tắc vẫn giữ; nhấn Ctrl+Z nếu dán nhầm.`); };
  /** Ctrl+V: vùng vừa chép trong Sheet thì dán đủ công thức, định dạng; nội dung từ chương trình khác thì chuyển thành ô */
  const pasteEvent = (html: string, text: string, files: File[] = []) => {
    if (html && pasteObjs(html)) return;
    if (files.length && !text && !/<t[dr]\b/i.test(html)) { files.forEach(insertPicture); return; }
    if (clip && (sysCopy.current === null || (!html && !text) || sameText(text, sysCopy.current))) return paste();
    const x = html || text ? readClip(html, text, dfont) : null;
    if (!x) return clip ? paste() : notify('Bộ nhớ tạm chưa có nội dung dán được vào ô.');
    const H = x.cells.length, Wd = x.cells[0]?.length ?? 0; if (!Wd) return;
    if (r0 + H > ROWS || c0 + Wd > COLS) return notify('Vùng dán vượt quá phạm vi trang tính.');
    // chọn sẵn vùng đích là bội số của vùng dán (dán một ô vào nhiều ô): lặp cho đầy như khi chép trong Sheet
    const d = destOf(selRect, H, Wd, pasteLimit()), { box } = d;
    setClip(null); let bad: string[] = [];
    commit((b) => {
      targets().forEach((si) => {
        const S = b[si], hit = (m: Rect) => touches(m, box);
        if (S.merges?.some(hit) || x.merges.length) S.merges = [...(S.merges ?? []).filter((m) => !hit(m)), ...x.merges.flatMap((m) => d.rows.filter((_, i) => i % H === 0).flatMap((y) => d.cols.filter((_, j) => j % Wd === 0).map((z) => ({ r0: m.r0 + y, c0: m.c0 + z, r1: m.r1 + y, c1: m.c1 + z }))))];
        d.rows.forEach((r, i) => d.cols.forEach((c, j) => { const cell = x.cells[i % H][j % Wd], a = addr(r, c); if (!cell) { delete S.cells[a]; return; } if (html) S.cells[a] = cell; else S.cells[a] = { ...(S.cells[a] ?? {}), ...cell, s: { ...(S.cells[a]?.s ?? {}), ...(cell.s ?? {}) } }; }));
        if (!S.protected) { const wr = d.rows.filter((_r, i) => x.cells[i % H].some((q) => q?.s?.wrap)); if (wr.length) fitRowsOf(S, wr, textAt); }
        if (si === active) bad = invalidIn(b, si, box);
      });
      return b;
    });
    setTimeout(() => warnInvalid(bad), 30);
    setAnchor([r0, c0]); setFocus([box.r1, box.c1]);
    // nút tùy chọn dán: đổi lần dán vừa xong sang chỉ số, chỉ định dạng, chuyển vị…
    if (html) { const bk = book, c = outClip(x, dfont), to = areas; setAfter({ base: bk, si: active, box, kind: 'paste', items: () => pasteMenu((n) => void outRun(c, n, (k) => pasteTo(k, n, to, { base: bk, quiet: true })), spec('all'), true) }); }
  };
  /** Dán công thức của vùng chép từ Excel: hỏi vỏ ứng dụng phần công thức trong bộ nhớ tạm rồi mới dán */
  const outRun = async (c: Clip, o: PSpec, go: (c: Clip) => unknown) => {
    if (c.far?.id !== 'out' || (o.what !== 'formulas' && o.what !== 'fnum')) return go(c);
    const f = withFormulas(c, await clipSheetXml());
    if (go(f ?? c) && !f) notify('Nội dung vừa chép không kèm công thức nên đã dán giá trị.');
  };
  /** vùng đang chờ dán: bản chép trong Sheet, hoặc vùng ô chép từ chương trình khác đang ở bộ nhớ tạm của máy */
  const grabClip = async (): Promise<Clip | null> => {
    let d: ClipData; try { d = await readClipboard(); } catch { if (!clip) notify('Bấm vào ô đích rồi nhấn Ctrl+V để dán nội dung chép từ phần mềm khác, sau đó chọn kiểu dán ở nút cạnh vùng vừa dán.'); return clip; }
    if (clip && (sysCopy.current === null || (!d.html && !d.text) || sameText(d.text, sysCopy.current))) return clip;
    const x = d.html || d.text ? readClip(d.html, d.text, dfont) : null;
    if (x?.cells[0]?.length) return outClip(x, dfont);
    if (!clip) notify('Chưa có vùng sao chép. Chọn vùng rồi Ctrl+C trước.');
    return clip;
  };
  const pasteEvRef = useRef(pasteEvent); pasteEvRef.current = pasteEvent;
  const pasteWait = useRef(0), insClip = useRef<Clip>();
  useEffect(() => {
    const on = (e: ClipboardEvent) => {
      const g = gridRef.current, t = e.target as HTMLElement | null; if (!g || !g.getClientRects().length || e.defaultPrevented) return;
      if (t?.closest?.('input, textarea, [contenteditable="true"]') || (t && t !== document.body && !g.contains(t) && !t.contains(g))) return;
      if (!pasteWait.current) return;
      clearTimeout(pasteWait.current); pasteWait.current = 0; e.preventDefault();
      pasteEvRef.current(e.clipboardData?.getData('text/html') ?? '', e.clipboardData?.getData('text/plain') ?? '', Array.from(e.clipboardData?.files ?? []).filter((f) => f.type.startsWith('image/')));
    };
    document.addEventListener('paste', on); return () => document.removeEventListener('paste', on);
  }, []);
  /** Ctrl+V chờ sự kiện dán của trình duyệt (mang nội dung bộ nhớ tạm); không có thì dán bản chép trong Sheet */
  const awaitPaste = () => { clearTimeout(pasteWait.current); pasteWait.current = window.setTimeout(() => { pasteWait.current = 0; pasteEvRef.current('', ''); }, 150); };
  /** nút Dán: đọc bộ nhớ tạm của máy để nhận được cả nội dung chép từ Writer, Slide, phần mềm khác */
  const pasteBtn = async () => {
    let html = '', text = '', files: File[] = [];
    const into = fieldPaste();
    try {
      ({ html, text, files } = await readClipboard());
    } catch { if (into || !clip) return notify('Bấm vào ô đích rồi nhấn Ctrl+V để dán nội dung chép từ phần mềm khác.'); return paste(); }
    if (into) return into(text);
    pasteEvRef.current(html, text, files);
  };
  /** chọn cả cột, cả hàng làm đích: chỉ lặp tới hàng, cột cuối có dữ liệu */
  const pasteLimit = () => { const ex = cellsExtent(sheet.cells).all; return { rows: ROWS, cols: COLS, lastR: Math.max(0, ex[0]), lastC: Math.max(0, ex[1]) }; };
  /** Dán bản chép c vào các vùng đích theo kiểu o; mọi lệnh dán trong Sheet đều qua đây.
      base: đang đổi tùy chọn của lần dán vừa xong – làm lại từ sổ trước khi dán */
  const pasteTo = (c: Clip, o: PSpec, to: Rect[], opt: { base?: SheetData[]; val?: (i: number, j: number) => unknown; quiet?: boolean } = {}): boolean => {
    if (c.far && o.what === 'link') { // sang sổ khác: công thức trỏ về ô nguồn, sổ nguồn đổi thì ô này đổi theo
      const k = c.far.link; if (!k) { notify('Vùng chép từ chương trình khác không dán liên kết được. Hãy mở tệp đó bằng P.Office rồi chép lại.'); return false; }
      const n = extNo(k.name, k.path ? k.path.replace(/[^\\/]*$/, '') : undefined, k.id); c = { ...c, name: n ? `[${n}]${k.sheet}` : k.sheet }; if (n && !extRef.current.list[n - 1].live) setExt(extRef.current.list.map((x, i) => (i === n - 1 ? { ...x, live: k.id } : x)));
    }
    const bk = opt.base ?? book, H = c.cells.length, Wd = c.cells[0].length, [h, w] = o.transpose ? [Wd, H] : [H, Wd];
    // Cắt: chuyển ô đi (chỉ khi dán thường, giá trị, định dạng); kiểu khác thì coi như chép
    const move = c.cut && !c.far && o.op === 'none' && !o.transpose && (o.what === 'all' || o.what === 'values' || o.what === 'formats');
    const lim = pasteLimit(), hid = filterHidden.size ? (r: number) => filterHidden.has(r) : undefined;
    const ds = (move ? to.slice(0, 1).map((x) => ({ ...x, r1: x.r0, c1: x.c0 })) : to).map((x) => destOf(x, h, w, lim, hid));
    if (ds.some((d) => d.box.r1 >= XL_ROWS || d.box.c1 >= XL_COLS)) { notify('Vùng dán vượt quá phạm vi trang tính.'); return false; }
    const src = c.far ? null : bk[c.sheet], mv = move && src ? { sheet: src.name, rect: c.rect, dr: ds[0].box.r0 - c.rect.r0, dc: ds[0].box.c0 - c.rect.c0, to: bk[active].name } : null;
    const nd = mv ? moveDefs(defs, mv) : defs;
    const val = opt.val ?? ((i: number, j: number) => { if (c.far) return c.far.vals[i][j]; const a = addr(c.rows[i], c.cols[j]); try { return getValue(bookApi, c.sheet, a); } catch { return display(bookApi, c.sheet, a).text; } });
    let bad: string[] = [];
    if (opt.base) redoFrom.current = opt.base;
    pasting.current = true;
    const ok = commit((b) => {
      if (mv) {
        moveBookRefs(bk, b, c.sheet, mv);
        clearMoved(b[c.sheet], c.rect);
      }
      targets().forEach((si) => {
        ds.forEach((d) => pasteInto(b[si], c, d, o, { val, mv, width: (j) => (src ? src.colW?.[c.cols[j]] : c.far?.colW[j]), thread: freshThread }));
        if (si === active && writesValue(o.what)) bad = ds.flatMap((d) => invalidIn(b, si, d.box));
      });
      return b;
    });
    pasting.current = false;
    if (!ok) return false;
    setTimeout(() => warnInvalid(bad), 30); // sổ mới được tính ở lần vẽ kế tiếp
    if (nd !== defs) { defsAt.current.set(book, defs); pendingDefs.current = nd; setDefs(nd); }
    if (to.length === 1) selectRect(ds[0].box);
    if (c.far && c.cut && !opt.base) { tellMoved(c.far.id); setClip(null); setAfter(null); return true; }
    if (move) { setClip((x) => (x === c || x?.cut ? null : x)); setAfter(null); return true; }
    // nút tùy chọn dán ở góc vùng vừa dán (không có với phép tính, độ rộng cột…)
    const again = (n: PSpec) => () => { pasteTo(c, n, to, { base: bk, val, quiet: true }); };
    setAfter(o.op !== 'none' || opt.quiet === false ? null : { base: bk, si: active, box: ds[0].box, kind: 'paste', items: () => pasteMenu((n) => again(n)(), o) });
    return true;
  };
  /** các kiểu dán cho menu Dán, menu chuột phải và nút tùy chọn dán; cur: kiểu đang áp dụng */
  const pasteMenu = (run: (o: PSpec) => void, cur?: PSpec, out = false): MenuItem[] => {
    const it = (label: string, icon: React.ReactNode, what: PasteWhat, transpose = false): MenuItem => ({ label, icon, ...(cur ? { checked: cur.what === what && cur.transpose === transpose } : {}), onClick: () => run(spec(what, { transpose })) });
    return [
      ...(cur ? [{ header: true, label: 'Dán' }, it('Dán tất cả', MI.paste, 'all')] : []),
      it('Dán công thức', MI.pasteFormulas, 'formulas'), it('Công thức và định dạng số', MI.pasteFNum, 'fnum'), it('Không kèm viền', MI.pasteNoBorder, 'noborder'),
      it('Giữ độ rộng cột nguồn', MI.colW, 'keepw'), it('Chuyển vị (hàng ↔ cột)', MI.transpose, 'all', true),
      ...(cur ? [{ header: true, label: 'Dán giá trị' }] : [{ sep: true }]),
      it('Dán giá trị', MI.pasteValues, 'values'), it('Giá trị và định dạng số', MI.pasteVNum, 'vnum'), it('Giá trị và định dạng nguồn', MI.pasteVFmt, 'vfmt'),
      ...(cur ? [{ header: true, label: 'Tùy chọn dán khác' }] : [{ sep: true }]),
      it('Dán định dạng', MI.pasteFormats, 'formats'), ...(out ? [] : [it('Dán liên kết', MI.link, 'link')]),
    ];
  };
  /** hàng nút Tùy chọn dán ở đầu bảng chuột phải: dán, chỉ giá trị, chỉ công thức, chuyển vị, chỉ định dạng, liên kết */
  const pasteBar = (): MenuItem[] => {
    const b = (label: string, glyph: React.ReactNode, onClick: () => void) => ({ label, glyph, close: true, onClick }), sp = (w: PasteWhat, transpose = false) => () => void pasteSpecial(spec(w, { transpose }));
    return [{ header: true, label: 'Tùy chọn dán' }, { label: 'Tùy chọn dán', bar: [b('Dán', MI.paste, () => void pasteBtn()), b('Dán giá trị', MI.pasteValues, sp('values')), b('Dán công thức', MI.pasteFormulas, sp('formulas')),
      b('Chuyển vị (hàng ↔ cột)', MI.transpose, sp('all', true)), b('Dán định dạng', MI.pasteFormats, sp('formats')), b('Dán liên kết', MI.link, sp('link'))] }];
  };
  /** Sửa liên kết: đọc lại giá trị từ tệp nguồn; pick: chọn tệp nguồn khác */
  const extUpdate = async (n: number, pick = false) => {
    const x = extRef.current.list[n - 1]; if (!x) return; if (x.live && !pick) { askVals(linkId.current, x.live, wantOf(extFormulas()).get(n) ?? {}); return notify(`${x.name} đang mở, giá trị luôn theo tệp đó.`); }
    let f: OpenedFile | null = null; const path = !pick && x.target ? urlPath(x.target, fileRef?.path) : '';
    if (path && isDesktop()) try { f = { name: x.name, data: await readPath(path), path }; } catch { /* tệp đã dời: hỏi */ }
    if (!f) { if (!pick) notify(`Chọn tệp ${x.name} để đọc giá trị mới.`); f = (await openFiles(OPEN_TYPES))[0] ?? null; } if (!f) return;
    try {
      const data = /\.xls$/i.test(f.name) ? (await (await import('./sheet/xls')).xlsToXlsx(f.data)).xlsx : f.data, y = await readXlsx(data);
      const api: Book = { names: y.book.map((s) => s.name), raw: (s, a) => y.book[s]?.cells[a]?.v ?? '', defs: y.names, cached: (s, a) => y.book[s]?.cells[a]?.cv, formulas: (s) => formulaCells(y.book[s]), extent: (s) => cellsExtent(y.book[s]?.cells ?? {}).val, ...(y.ext ? { external: extLookup(y.ext) } : {}) };
      takeVals(n, y.book.map((s) => s.name), readVals(api, y.book, wantOf(extFormulas()).get(n) ?? {}), { name: f.name, live: undefined, ...(f.path ? { target: fileUrl(f.path) } : pick ? { target: encodeURI(f.name) } : {}) }); askWho(); notify(`Đã cập nhật giá trị từ ${f.name}.`);
    } catch (e) { notify(`Không đọc được tệp ${f.name}: ${(e as Error).message}`); }
  };
  /** Ngắt liên kết: công thức trỏ sang sổ đó thành giá trị đang hiện */
  const extBreak = (n: number) => {
    const ok = commit((b) => { book.forEach((sd, si) => formulaCells(sd).forEach((a) => { if (!sd.cells[a].v.includes(`'[${n}]`)) return; const v = cellValue(si, a), q = b[si].cells[a]; q.v = v === undefined ? '' : typeof v === 'object' ? v.err : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'number' ? String(v) : v !== '' && (!isNaN(Number(v)) || v.startsWith('=')) ? "'" + v : v; delete q.cv; delete q.arr; })); return b; });
    if (ok) { setExt(extRef.current.list.map((x, i) => (i === n - 1 ? { ...x, gone: true } : x))); notify('Đã ngắt liên kết: các ô giữ giá trị đang hiện.'); }
  };
  /** Chèn ô đã chép: đẩy ô cũ đi rồi đặt vùng vừa chép vào chỗ trống; mode bỏ trống thì tự biết khi chép cả hàng, cả cột */
  const insertCopied = async (kind: 'cell' | 'row' | 'col', mode?: 'down' | 'right' | 'row' | 'col', got?: Clip) => {
    const c = got ?? await grabClip(); if (!c) return;
    if (c.cut) return notify('Vùng đang chờ dán là vùng đã Cắt. Hãy Sao chép rồi chèn.');
    const H = c.cells.length, W = c.cells[0].length, fullR = !c.far && c.rect.c0 === 0 && c.rect.c1 >= COLS - 1, fullC = !c.far && c.rect.r0 === 0 && c.rect.r1 >= ROWS - 1;
    const m = mode ?? (fullR || kind === 'row' ? 'row' : fullC || kind === 'col' ? 'col' : undefined); if (!m) { insClip.current = c; return setDialog('insclip'); }
    setDialog(null);
    const at: Rect = { r0: m === 'col' && fullC ? 0 : r0, c0: m === 'row' && fullR ? 0 : c0, r1: 0, c1: 0 }; at.r1 = at.r0 + H - 1; at.c1 = at.c0 + W - 1;
    const val = (i: number, j: number) => { if (c.far) return c.far.vals[i][j]; try { return getValue(bookApi, c.sheet, addr(c.rows[i], c.cols[j])); } catch { return display(bookApi, c.sheet, addr(c.rows[i], c.cols[j])).text; } };
    // ô nguồn ở cùng trang cũng bị đẩy đi: lấy lại nội dung ở chỗ mới để tham chiếu theo đúng
    const moved = (r: number, k: number): [number, number] => (m === 'row' ? (r >= at.r0 ? [r + H, k] : [r, k]) : m === 'col' ? (k >= at.c0 ? [r, k + W] : [r, k]) : m === 'down' ? (r >= at.r0 && k >= at.c0 && k <= at.c1 ? [r + H, k] : [r, k]) : k >= at.c0 && r >= at.r0 && r <= at.r1 ? [r, k + W] : [r, k]);
    const put = (b: SheetData[]) => targets().forEach((si) => {
      let k = c; if (!c.far && targets().includes(c.sheet)) { const pos = c.rows.map((r) => c.cols.map((q) => moved(r, q))); if (pos.every((q, i) => q.every((z, j) => z[0] === pos[i][0][0] && z[1] === pos[0][j][1]))) k = { ...c, rows: pos.map((q) => q[0][0]), cols: pos[0].map((z) => z[1]), rect: { r0: pos[0][0][0], c0: pos[0][0][1], r1: pos[H - 1][0][0], c1: pos[0][W - 1][1] }, merges: c.merges.map((z) => { const p = moved(z.r0, z.c0); return { r0: p[0], c0: p[1], r1: p[0] + z.r1 - z.r0, c1: p[1] + z.c1 - z.c0 }; }), cells: pos.map((q) => q.map((z) => b[c.sheet].cells[addr(z[0], z[1])])) }; }
      pasteInto(b[si], k, destOf({ ...at, r1: at.r0, c1: at.c0 }, H, W), spec('all'), { val, width: () => undefined, thread: freshThread });
    });
    const step = (axis: 'row' | 'col', p: number, n: number) => { if (targets().some((i) => pushesOff(book[i], axis, n))) { notify(OFF_SHEET); return false; } return structEdit(targets().map((si) => ({ si, op: { axis, at: p, delta: n }, move: (s) => shiftSheet(s, axis, p, n) })), put, axis === 'row' ? 'insertRows' : 'insertColumns'); };
    if (m === 'row' ? step('row', at.r0, H) : m === 'col' ? step('col', at.c0, W) : shiftPartial(m, at, put)) selectRect(at);
  };
  const paste = (mode: 'all' | 'values' | 'formats' = 'all') => { if (!clip) return notify('Chưa có vùng sao chép.'); pasteTo(clip, spec(mode), areas); };
  /** Dán đặc biệt: chọn phần cần dán, phép tính, bỏ qua ô trống, chuyển vị hàng ↔ cột */
  const pasteSpecial = async (o: PSpec) => {
    const c = await grabClip(); if (!c) return;
    let ok = false; await outRun(c, o, (k) => (ok = pasteTo(k, o, areas))); if (!ok) return;
    if (o.what === 'widths') return notify(`Đã dán độ rộng ${c.cols.length} cột.`);
    notify(`Đã dán đặc biệt${o.transpose ? ' (chuyển vị hàng ↔ cột)' : ''}${o.op !== 'none' ? ' kèm phép tính' : ''}.`);
  };
  /* ---------- kéo ô vuông điền, kéo viền vùng chọn ---------- */
  const planOf = (d: Drag): FillPlan | null => fillPlan(selRect, d.r, d.c, rowH(r1), colW(c1));
  /** Điền theo kế hoạch kéo; xong hiện nút Tùy chọn điền ở góc vùng để đổi cách điền */
  const fillRun = (plan: FillPlan, mode: FillMode | 'auto', sel: Rect = selRect, base?: SheetData[]) => {
    if (plan.dir === 'clear') { commit((b) => { targets().forEach((si) => { for (let r = plan.tgt.r0; r <= plan.tgt.r1; r++) if (si !== active || !filterHidden.has(r)) for (let c = plan.tgt.c0; c <= plan.tgt.c1; c++) { const x = b[si].cells[addr(r, c)]; if (x) { x.v = ''; delete x.cv; delete x.arr; } } }); return b; }); return; }
    const bk = base ?? book, by = plan.dir === 'down' || plan.dir === 'up', kinds = sourceKinds(bk[active], sel, by);
    if (base) redoFrom.current = base;
    const ok = commit((b) => { targets().forEach((si) => applyFill(b[si], sel, plan, mode, si === active ? (r) => filterHidden.has(r) : undefined)); return b; });
    if (!ok) return;
    selectRect(plan.all);
    const cur: FillMode = mode === 'auto' ? (kinds.auto ? 'series' : 'copy') : mode;
    setAfter({ base: bk, si: active, box: plan.all, kind: 'fill', items: () => fillMenu((m) => fillRun(plan, m, sel, bk), kinds, cur) });
  };
  const fillMenu = (run: (m: FillMode) => void, k: { series: boolean; dates: boolean }, cur?: FillMode): MenuItem[] => {
    const it = (label: string, icon: React.ReactNode, m: FillMode): MenuItem => ({ label, icon, ...(cur ? { checked: cur === m } : {}), onClick: () => run(m) });
    return [it('Sao chép ô', MI.copy, 'copy'), ...(k.series ? [it('Điền chuỗi', MI.fillSeries, 'series')] : []), it('Chỉ điền định dạng', MI.pasteFormats, 'formats'), it('Điền không kèm định dạng', MI.pasteValues, 'noformats'),
      ...(k.dates ? [{ sep: true }, it('Điền theo ngày làm việc', MI.cfDate, 'wday'), it('Điền theo tháng', MI.cfDate, 'month'), it('Điền theo năm', MI.cfDate, 'year')] : [])];
  };
  /** bấm đúp ô vuông điền: điền xuống tới hết khối dữ liệu liền kề (cột bên trái, không có thì bên phải) */
  const fillToEnd = () => {
    const ref = [c0 - 1, c1 + 1].find((c) => c >= 0 && has(r1, c) && has(r1 + 1, c)); let end = r1;
    if (ref !== undefined) while (end + 1 < ROWS && has(end + 1, ref)) end++;
    if (end > r1) fillRun({ dir: 'down', all: { ...selRect, r1: end }, tgt: { ...selRect, r0: r1 + 1, r1: end } }, 'auto'); else notify('Không có cột dữ liệu liền kề để xác định điểm dừng.');
  };
  /** vùng đích khi đang kéo viền vùng chọn */
  const moveBox = (d: Drag): Rect => { const y = Math.max(-r0, d.r - d.r0), x = Math.max(-c0, d.c - d.c0); return { r0: r0 + y, r1: r1 + y, c0: c0 + x, c1: c1 + x }; };
  /** Kéo viền vùng chọn: dời ô (giữ Ctrl: chép) tới to; kéo bằng nút phải thì hỏi cách đặt */
  const dropCells = (to: Rect, o: PSpec, cut: boolean) => {
    const c = clipOf(selRect, cut); if (!c) return;
    const go = () => { pasteTo(c, o, [{ ...to, r1: to.r0, c1: to.c0 }], { quiet: false }); };
    const src = selRect; let busy = false;
    if (cut) for (let r = to.r0; r <= to.r1 && !busy; r++) for (let x = to.c0; x <= to.c1; x++) if (!inRect(r, x, src) && has(r, x)) { busy = true; break; }
    if (busy) setAskMove(() => go); else go();
  };
  /** con trỏ ở sát viền ngoài vùng chọn (chỉ với chuột): kéo được để dời ô */
  const onSelEdge = (e: { clientX: number; clientY: number }, td: HTMLElement, r: number, c: number, m: Rect | undefined | null): boolean => {
    if (editing || extra.length || painter || drawBd || marks?.size || pickObj || point || !inRect(r, c, selRect) || r1 - r0 >= ROWS - 1 || c1 - c0 >= COLS - 1 || matchMedia('(pointer: coarse)').matches) return false;
    const q = td.getBoundingClientRect(), n = Math.min(3, q.height * 0.15);
    return (r <= r0 && e.clientY - q.top < n) || ((m ? m.r1 : r) >= r1 && q.bottom - e.clientY <= n) || (c <= c0 && e.clientX - q.left < n) || ((m ? m.c1 : c) >= c1 && q.right - e.clientX <= n);
  };
  const beginDrag = (kind: Drag['kind'], e: React.MouseEvent, r: number, c: number) => {
    e.preventDefault(); e.stopPropagation(); gridRef.current?.focus({ preventScroll: true }); setMenu(null);
    const d: Drag = { kind, r, c, r0: r, c0: c, x: e.clientX, y: e.clientY, copy: e.ctrlKey || e.altKey, right: e.button === 2, moved: false };
    dragAt.current = d; setDrag(d);
  };
  /** ô dưới con trỏ; con trỏ ra ngoài khung thì lấy ô sát mép */
  const dragTo = (x: number, y: number, copy: boolean) => {
    const d = dragAt.current, el = gridRef.current?.parentElement; if (!d || !el) return;
    const b = el.getBoundingClientRect(), z = zoom / 100, X = Math.min(b.left + el.clientWidth - 3, Math.max(b.left + (showHead ? HW * z : 0) + 3, x)), Y = Math.min(b.top + el.clientHeight - 3, Math.max(b.top + (showHead ? HH * z : 0) + 3, y));
    const td = document.elementsFromPoint(X, Y).map((q) => q.closest<HTMLElement>('td[data-a]')).find((q) => q && gridRef.current!.contains(q)), p = td ? parseAddr(td.dataset.a!) : null;
    const m = p && mergeOf(p[0], p[1]), n: Drag = { ...d, x, y, copy };
    // ô gộp to: kéo ra ngoài xuống dưới/sang phải thì tính cả ô gộp
    if (p) { n.r = m && d.kind === 'fill' && m.r1 > r1 ? m.r1 : p[0]; n.c = m && d.kind === 'fill' && m.c1 > c1 ? m.c1 : p[1]; }
    // con trỏ còn trong ô góc của vùng chọn là ô gộp: chưa kéo đi đâu
    if (d.kind === 'fill' && m && m.r1 === r1 && m.c1 === c1) { n.r = r1; n.c = c1; }
    n.moved = d.moved || n.r !== d.r || n.c !== d.c;
    dragAt.current = n; setDrag(n);
  };
  const dragToRef = useRef(dragTo); dragToRef.current = dragTo;
  const dragEnd = (d: Drag) => {
    dragAt.current = null; setDrag(null);
    if (d.right) noCtx.current = Date.now() + 400;
    const ask = (items: MenuItem[]) => setTimeout(() => setMenu({ x: d.x + 2, y: d.y + 2, items }), 40);
    if (d.kind === 'fill') {
      const plan = d.moved ? planOf(d) : null; if (!plan) return;
      const by = plan.dir === 'down' || plan.dir === 'up', k = sourceKinds(sheet, selRect, by);
      if (d.right && plan.dir !== 'clear') return void ask(fillMenu((m) => fillRun(plan, m), k));
      return fillRun(plan, d.copy && plan.dir !== 'clear' ? (k.auto ? 'copy' : 'series') : 'auto');
    }
    if (!d.moved) { if (!d.right) { const m = mergeOf(d.r, d.c); beginSel({ ctrlKey: false, metaKey: false }, m ? [m.r0, m.c0] : [d.r, d.c], m ? [m.r1, m.c1] : [d.r, d.c]); } else cellMenu({ preventDefault() { /* đã chặn */ }, clientX: d.x, clientY: d.y } as React.MouseEvent, 'cell'); return; }
    const to = moveBox(d); if (to.r0 === r0 && to.c0 === c0) return;
    if (d.right) return void ask([
      { label: 'Chuyển tới đây', icon: MI.cut, onClick: () => dropCells(to, spec('all'), true) }, { label: 'Sao chép tới đây', icon: MI.copy, onClick: () => dropCells(to, spec('all'), false) },
      { label: 'Chỉ sao chép giá trị', icon: MI.pasteValues, onClick: () => dropCells(to, spec('values'), false) }, { label: 'Chỉ sao chép định dạng', icon: MI.pasteFormats, onClick: () => dropCells(to, spec('formats'), false) },
      { label: 'Tạo liên kết tới đây', icon: MI.link, onClick: () => dropCells(to, spec('link'), false) }, { sep: true }, { label: 'Hủy', icon: MI.del },
    ]);
    dropCells(to, spec('all'), !d.copy);
  };
  /** chữ nhỏ cạnh con trỏ khi kéo: giá trị ô cuối sẽ điền, hoặc địa chỉ vùng đích khi dời ô */
  const dragTip = (): string => {
    if (!drag?.moved) return '';
    if (drag.kind === 'move') { const x = moveBox(drag); return addr(x.r0, x.c0) + (x.r1 > x.r0 || x.c1 > x.c0 ? ':' + addr(x.r1, x.c1) : ''); }
    const p = planOf(drag); if (!p || p.dir === 'clear') return p ? 'Xóa nội dung' : '';
    const S = { ...sheet, cells: {} } as SheetData, by = p.dir === 'down' || p.dir === 'up', one = by ? { ...selRect, c1: c0 } : { ...selRect, r1: r0 }, pt = by ? { ...p.tgt, c1: c0 } : { ...p.tgt, r1: r0 };
    for (let r = one.r0; r <= one.r1; r++) for (let c = one.c0; c <= one.c1; c++) { const x = sheet.cells[addr(r, c)]; if (x) S.cells[addr(r, c)] = x; }
    const k = sourceKinds(S, one, by); applyFill(S, one, { ...p, tgt: pt }, drag.copy ? (k.auto ? 'copy' : 'series') : 'auto', (r) => filterHidden.has(r));
    const last = S.cells[p.dir === 'down' ? addr(p.tgt.r1, c0) : p.dir === 'up' ? addr(p.tgt.r0, c0) : p.dir === 'right' ? addr(r0, p.tgt.c1) : addr(r0, p.tgt.c0)];
    if (!last?.v || last.v.startsWith('=')) return '';
    try { return display({ ...bookApi, raw: () => last.v, cached: undefined }, active, 'A1', last.s?.fmt).text; } catch { return last.v; }
  };
  useEffect(() => {
    if (!drag) return;
    const mv = (e: MouseEvent) => { e.preventDefault(); dragToRef.current(e.clientX, e.clientY, e.ctrlKey || e.altKey); };
    const up = (e: MouseEvent) => { const d = dragAt.current; if (!d) return; dragEnd({ ...d, copy: e.ctrlKey || e.altKey }); };
    const key = (e: KeyboardEvent) => {
      const d = dragAt.current; if (!d) return;
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); if (d.right) noCtx.current = Date.now() + 5000; dragAt.current = null; setDrag(null); return; }
      if (e.key === 'Control' || e.key === 'Alt') { e.preventDefault(); dragToRef.current(d.x, d.y, e.type === 'keydown'); }
    };
    window.addEventListener('mousemove', mv); window.addEventListener('mouseup', up); window.addEventListener('keydown', key, true); window.addEventListener('keyup', key, true);
    return () => { window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); window.removeEventListener('keydown', key, true); window.removeEventListener('keyup', key, true); };
  });
  // kéo tới sát hoặc ra ngoài mép khung lưới: tự cuộn, vùng kéo nới theo
  useEffect(() => {
    if (!drag) return;
    const t = window.setInterval(() => {
      const d = dragAt.current, el = gridRef.current?.parentElement; if (!d?.moved || !el) return;
      const b = el.getBoundingClientRect(), z = zoom / 100, far = (n: number) => Math.min(120, 20 + Math.abs(n));
      const bottom = b.top + el.clientHeight - 6, right = b.left + el.clientWidth - 6, top = b.top + (showHead ? HH * z : 0), left = b.left + (showHead ? HW * z : 0);
      const dy = d.y > bottom ? far(d.y - bottom) : d.y < top ? -far(d.y - top) : 0, dx = d.x > right ? far(d.x - right) : d.x < left ? -far(d.x - left) : 0;
      if (!dx && !dy) return; el.scrollTop += dy; el.scrollLeft += dx; dragToRef.current(d.x, d.y, d.copy);
    }, 60);
    return () => clearInterval(t);
  }, [!drag]); // eslint-disable-line react-hooks/exhaustive-deps
  /** Ctrl+D, Ctrl+R và menu Điền: chép hàng đầu (cột đầu) của vùng xuống (sang phải), back thì chép hàng cuối (cột cuối) ngược lên (sang trái);
      chỉ chọn một hàng (cột) thì lấy ô sát bên ngoài như Excel */
  const fillCopy = (byRow: boolean, back = false) => {
    const one = byRow ? r1 === r0 : c1 === c0, f = byRow ? (back ? r1 + +one : r0 - +one) : back ? c1 + +one : c0 - +one;
    if (f < 0) return notify(byRow ? 'Không có ô phía trên để điền xuống.' : 'Không có ô bên trái để điền sang phải.');
    commit((b) => { targets().forEach((si) => { for (let r = r0; r <= r1; r++) if ((!byRow || r !== f) && (si !== active || !filterHidden.has(r))) for (let c = c0; c <= c1; c++) if (byRow || c !== f) { const s = b[si].cells[byRow ? addr(f, c) : addr(r, f)]; b[si].cells[addr(r, c)] = { v: shiftFormula(s?.v ?? '', byRow ? r - f : 0, byRow ? 0 : c - f), s: s?.s }; } }); return b; });
  };
  const fillDown = () => fillCopy(true), fillRight = () => fillCopy(false);
  const startPainter = () => {
    if (painter && Date.now() - painterAt.current > 450) { setPainter(null); return notify('Đã tắt chép định dạng.'); }
    painterAt.current = Date.now();
    setPainter({ ...capturePainter(), sticky: false });
    notify('Chép định dạng: chọn (kéo chuột) vùng cần áp dụng – ô, cả cột, cả hàng; giữ Ctrl để chọn nhiều vùng. Bấm đúp nút để chép hàng loạt.');
  };
  const stickyPainter = () => {
    painterAt.current = Date.now();
    setPainter((p) => ({ ...(p ?? capturePainter()), sticky: true }));
    notify('Chép định dạng hàng loạt: chọn vùng nào (ô, cột, hàng, giữ Ctrl để chọn nhiều vùng) áp dụng ngay vùng đó. Bấm lại nút, Esc hoặc phím bất kỳ để dừng.');
  };
  /** Phạm vi dữ liệu đã dùng (hàng/cột cuối có nội dung hoặc định dạng) */
  const usedMax = (S: SheetData) => { let mr = 0, mc = 0; for (const a of Object.keys(S.cells)) { const p = parseAddr(a); if (p) { mr = Math.max(mr, p[0]); mc = Math.max(mc, p[1]); } } return { mr, mc }; };
  /** Lấy định dạng vùng nguồn (vùng đang thao tác); cả cột/cả hàng chỉ lấy tới phần đã dùng */
  const capturePainter = () => {
    const wholeCols = r0 === 0 && r1 >= ROWS - 1, wholeRows = c0 === 0 && c1 >= COLS - 1;
    const u = usedMax(sheet);
    const R1 = wholeCols ? Math.max(0, u.mr) : r1, C1 = wholeRows ? Math.max(0, u.mc) : c1;
    const merges = (sheet.merges ?? []).filter((m) => m.r0 >= r0 && m.r1 <= R1 && m.c0 >= c0 && m.c1 <= C1).map((m) => ({ r0: m.r0 - r0, r1: m.r1 - r0, c0: m.c0 - c0, c1: m.c1 - c0 }));
    return {
      st: Array.from({ length: R1 - r0 + 1 }, (_, i) => Array.from({ length: C1 - c0 + 1 }, (_, j) => structuredClone(sheet.cells[addr(r0 + i, c0 + j)]?.s))),
      merges: merges.length ? merges : undefined,
      cf: cfSlice(sheet.cf, { r0, c0, r1: R1, c1: C1 }), src: { r0, c0, r1: R1, c1: C1 },
      colW: wholeCols && !wholeRows ? Array.from({ length: c1 - c0 + 1 }, (_, j) => sheet.colW?.[c0 + j]) : undefined,
      rowH: wholeRows && !wholeCols ? Array.from({ length: r1 - r0 + 1 }, (_, i) => sheet.rowH?.[r0 + i]) : undefined,
    };
  };
  /* Áp dụng chép định dạng cho MỌI vùng đang chọn (kể cả các vùng Ctrl): kiểu ô lặp theo khuôn vùng nguồn,
     ô gộp, độ rộng cột/chiều cao hàng khi nguồn và đích đều là cả cột/cả hàng */
  const applyPainter = () => {
    if (!painter) return;
    const H = painter.st.length, Wd = painter.st[0].length;
    // vùng chính là một ô → mở rộng vùng chọn theo kích thước nguồn sau khi dán
    const grow: [number, number] | null = r0 === r1 && c0 === c1 ? [r0 + H - 1, c0 + Wd - 1] : null;
    commit((b) => {
      targets().forEach((si) => {
        const S = b[si];
        const u = usedMax(S);
        areas.forEach((x) => {
          const single = x.r0 === x.r1 && x.c0 === x.c1;
          const wholeCols = x.r0 === 0 && x.r1 >= ROWS - 1, wholeRows = x.c0 === 0 && x.c1 >= COLS - 1;
          // chọn một ô → dán đúng kích thước vùng nguồn (như Excel); cả cột/hàng → tới phần đã dùng
          const R1 = single ? x.r0 + H - 1 : wholeCols ? Math.max(u.mr, H - 1) : x.r1;
          const C1 = single ? x.c0 + Wd - 1 : wholeRows ? Math.max(u.mc, Wd - 1) : x.c1;
          for (let r = x.r0; r <= R1; r++) for (let c = x.c0; c <= C1; c++) {
            const a = addr(r, c);
            const st = painter.st[(r - x.r0) % H][(c - x.c0) % Wd];
            const cur = S.cells[a];
            if (!st) { if (cur) { delete cur.s; if (!cur.v && !cur.note && !cur.link) delete S.cells[a]; } continue; }
            S.cells[a] = { ...(cur ?? { v: '' }), s: structuredClone(st) };
          }
          // ô gộp: bỏ ô gộp cũ nằm trong vùng đích, gộp lại theo khuôn nguồn
          const tgt: Rect = { r0: x.r0, c0: x.c0, r1: R1, c1: C1 };
          if (S.merges?.length || painter.merges) {
            S.merges = (S.merges ?? []).filter((m) => !(m.r0 >= tgt.r0 && m.r1 <= tgt.r1 && m.c0 >= tgt.c0 && m.c1 <= tgt.c1));
            painter.merges?.forEach((m) => {
              for (let tr = tgt.r0; tr + m.r1 <= tgt.r1; tr += H) for (let tc = tgt.c0; tc + m.c1 <= tgt.c1; tc += Wd) {
                const n = { r0: tr + m.r0, r1: tr + m.r1, c0: tc + m.c0, c1: tc + m.c1 };
                S.merges = S.merges!.filter((q) => q.r1 < n.r0 || q.r0 > n.r1 || q.c1 < n.c0 || q.c0 > n.c1);
                S.merges!.push(n);
              }
            });
          }
          if (painter.cf && painter.src && (painter.cf.length || S.cf?.length)) S.cf = cfPaste(S.cf, painter.cf, painter.src, tgt);
          if (painter.colW && wholeCols) { S.colW = { ...(S.colW ?? {}) }; for (let c = x.c0; c <= x.c1; c++) { const w = painter.colW[(c - x.c0) % painter.colW.length]; if (w === undefined) delete S.colW[c]; else S.colW[c] = w; } }
          if (painter.rowH && wholeRows) { S.rowH = { ...(S.rowH ?? {}) }; for (let r = x.r0; r <= x.r1; r++) { const h = painter.rowH[(r - x.r0) % painter.rowH.length]; if (h === undefined) delete S.rowH[r]; else S.rowH[r] = h; } }
        });
      });
      return b;
    });
    if (grow && (grow[0] !== r1 || grow[1] !== c1)) setFocus(grow);
    if (!painter.sticky) setPainter(null);
  };
  useEffect(() => {
    if (!painter) return;
    // áp dụng khi thả chuột trên ô hoặc trên tiêu đề cột/hàng (chọn cả cột/hàng), trừ tay kéo đổi cỡ và nút nhóm
    const up = (e: MouseEvent) => { const t = e.target as Element | null; if (t?.closest?.('td[data-a], table.cells th') && !t.closest('.col-rsz, .row-rsz, .col-rs2, .row-rs2, .ol-btn') && t.closest('.grid')) setTimeout(() => applyRef.current(), 0); };
    const key = (e: KeyboardEvent) => { if (['Shift', 'Control', 'Alt', 'Meta', 'CapsLock', 'Fn', 'AltGraph'].includes(e.key)) return; setPainter(null); notify('Đã tắt chép định dạng.'); };
    window.addEventListener('mouseup', up);
    window.addEventListener('keydown', key, true);
    return () => { window.removeEventListener('mouseup', up); window.removeEventListener('keydown', key, true); };
  }, [painter]);
  const applyRef = useRef(applyPainter);
  applyRef.current = applyPainter;

  /* ---------- tự tính, sắp xếp, lọc ---------- */
  const autoFn = (fn: string) => () => {
    // ô đơn: tìm khối số phía trên; vùng chọn: đặt kết quả dưới mỗi cột
    if (r0 === r1 && c0 === c1) {
      let top = r0 - 1;
      while (top >= 0 && isNum(String(safeVal(top, c0)))) top--;
      if (top === r0 - 1) return startEdit(`=${fn}()`, 'enter', fn.length + 2);
      setCell(curAddr, `=${fn}(${addr(top + 1, c0)}:${addr(r0 - 1, c0)})`);
      return;
    }
    commit((b) => { targets().forEach((si) => { for (let c = c0; c <= c1; c++) b[si].cells[addr(r1 + 1, c)] = { v: `=${fn}(${addr(r0, c)}:${addr(r1, c)})`, s: { b: true, fmt: b[si].cells[addr(r1, c)]?.s?.fmt } }; }); return b; });
  };
  const safeVal = (r: number, c: number) => { try { return getValue(bookApi, active, addr(r, c)); } catch { return ''; } };
  /** Sắp xếp vùng dữ liệu theo nhiều cấp (ổn định); head: giữ hàng tiêu đề */
  const sortRows = (levels: { col: number; desc: boolean }[], x: Rect, head: boolean) => {
    const from = head ? x.r0 + 1 : x.r0;
    commit((b) => {
      const S = b[active];
      const rows = Array.from({ length: x.r1 - from + 1 }, (_, i) => Array.from({ length: x.c1 - x.c0 + 1 }, (_, j) => S.cells[addr(from + i, x.c0 + j)]));
      const keyed = rows.map((row, i) => ({ row, ks: levels.map((l) => safeVal(from + i, l.col)), i }));
      keyed.sort((a, b2) => {
        for (let k = 0; k < levels.length; k++) {
          const A = a.ks[k], B = b2.ks[k];
          const ea = A === '' || A === undefined, eb = B === '' || B === undefined;
          if (ea && eb) continue; if (ea) return 1; if (eb) return -1; // ô trống luôn xuống cuối
          const cmp = typeof A === 'number' && typeof B === 'number' ? A - B : SORT_COLL.compare(String(A), String(B));
          if (cmp) return levels[k].desc ? -cmp : cmp;
        }
        return a.i - b2.i;
      });
      keyed.forEach(({ row, i: oi }, i) => row.forEach((cell, j) => {
        const a = addr(from + i, x.c0 + j);
        if (cell) S.cells[a] = { ...cell, v: shiftFormula(cell.v, i - oi, 0) }; else delete S.cells[a];
      }));
      return b;
    });
  };
  const sortBy = (desc: boolean, col = act[1]) => {
    const x = dataRect(); const head = hasHeader(x);
    sortRows([{ col, desc }], x, head);
    notify(`Đã sắp xếp ${desc ? 'Z → A' : 'A → Z'} theo cột ${colName(col)}${head ? ' (giữ hàng tiêu đề)' : ''}.`);
  };
  const toggleFilter = () => {
    if (sheet.filter) { setSheet((s) => delete s.filter, false); return notify('Đã tắt Lọc.'); }
    const x = dataRect();
    setSheet((s) => (s.filter = { ...x, hide: {} }), false);
    notify('Đã bật Lọc: bấm mũi tên ở hàng tiêu đề để lọc hoặc sắp xếp.');
  };
  /* Hàng bị Lọc ẩn (đếm riêng cho thanh trạng thái) */
  const filterHidden = useMemo(() => {
    const set = new Set<number>();
    const f = sheet.filter;
    if (!f) return set;
    const hide = hideSets(f);
    if (hide.length) for (let r = f.r0 + 1; r <= f.r1; r++)
      for (const [c, vals] of hide) {
        if (vals.has(display(bookApi, active, addr(r, c), sheet.cells[addr(r, c)]?.s?.fmt).text)) { set.add(r); break; }
      }
    return set;
  }, [sheet, bookApi, active]);
  /* Mọi hàng không vẽ: Lọc, nhóm đang thu gọn và hàng ẩn (chiều cao 0 – lệnh Ẩn hàng, hidden="1" trong XLSX).
     Hàng ẩn phải bỏ khỏi lưới: hàng bảng HTML không co được dưới chiều cao chữ trong ô nên đặt cao 0 vẫn còn ~17 px. */
  /* phân cấp hàng nhiều mức: vùng nút ở bên trái số hàng rộng theo số mức (mỗi mức 12 px) như Excel */
  const olLv = useMemo(() => withLevels(sheet.groups), [sheet.groups]);
  /** nhóm vẽ ở tiêu đề từng hàng (nút +/− hoặc thanh nhóm): danh sách có thể tới hàng chục nghìn nhóm nên không dò hết ở mỗi hàng */
  const olAt = useMemo(() => {
    const m = new Map<number, typeof olLv>(), put = (r: number, x: (typeof olLv)[number]) => { const l = m.get(r); if (l) l.push(x); else m.set(r, [x]); };
    for (const x of olLv) { put(summaryRow(x.g, sheet.olAbove), x); for (let r = x.g.r0; r <= x.g.r1; r++) put(r, x); }
    return m;
  }, [olLv, sheet.olAbove]);
  const olN = olLv.reduce((m, x) => Math.max(m, x.lvl), 0);
  const olW = showHead && olN ? (olN + 1) * 12 + 2 : 0;
  const HW = 40 + olW;
  /* phân cấp cột: dải nút nằm trên chữ A, B, C… cao theo số mức */
  const olCLv = useMemo(() => withLevels(sheet.colGroups), [sheet.colGroups]), olCN = olCLv.reduce((m, x) => Math.max(m, x.lvl), 0), olH = showHead && olCN ? (olCN + 1) * 12 + 2 : 0, HH = HEAD_H + olH;
  const hiddenRows = useMemo(() => {
    const set = new Set<number>(filterHidden);
    sheet.groups?.forEach((g) => { if (g.collapsed) for (let r = g.r0; r <= g.r1; r++) set.add(r); });
    for (const [k, h] of Object.entries(sheet.rowH ?? {})) if (h === 0) set.add(+k);
    return set;
  }, [filterHidden, sheet.groups, sheet.rowH]);
  /* ---------- Tổng phụ (Dữ liệu › Phân cấp) như Excel ---------- */
  const [subDlg, setSubDlg] = useState<null | { x: Rect; heads: { c: number; name: string }[]; init: SubOpts; hasSubs: boolean }>(null);
  const subLast = useRef<Partial<SubOpts>>({});
  /** nhiều thao tác chèn/xóa hàng nối tiếp trên trang hiện hành trong một bước Hoàn tác (công thức cả sổ, tên vùng tự điều chỉnh) */
  const rowOps = (del: number[], ins: number[], after: (s: SheetData) => void, need: ProtKey) => {
    const si = active; let nd = defs;
    const ops = rowSteps(sheet, del, ins);
    ops.forEach((op) => { nd = shiftDefs(nd, book[si].name, op); });
    const ok = commit((b) => { ops.forEach((op) => { shiftBookRefs(b, b, si, op); shiftSheet(b[si], 'row', op.at, op.delta, op.del, op.ins); }); after(b[si]); return b; }, need);
    if (ok && nd !== defs) { defsAt.current.set(book, defs); pendingDefs.current = nd; setDefs(nd); }
    return ok;
  };
  const openSubtotal = () => {
    if (grouped) return notify('Tổng phụ chỉ dùng trên một trang tính – bỏ nhóm trang tính trước.');
    const x = dataRect();
    if (tablesOf(sheet).some((t) => t.r0 <= x.r1 && t.r1 >= x.r0 && t.c0 <= x.c1 && t.c1 >= x.c0)) return notify('Không dùng Tổng phụ trong Bảng. Hãy chuyển bảng thành vùng thường (Thiết kế bảng › Chuyển thành vùng) rồi thử lại.');
    if (x.r1 <= x.r0) return notify('Chọn một ô trong danh sách có hàng tiêu đề và ít nhất một hàng dữ liệu.');
    const heads = Array.from({ length: x.c1 - x.c0 + 1 }, (_, k) => { const c = x.c0 + k; const t = display(bookApi, active, addr(x.r0, c), sheet.cells[addr(x.r0, c)]?.s?.fmt).text; return { c, name: t || `Cột ${colName(c)}` }; });
    const L = subLast.current; const inX = (c: number) => c >= x.c0 && c <= x.c1;
    const init: SubOpts = { by: L.by !== undefined && inX(L.by) ? L.by : x.c0, code: L.code ?? 9, cols: L.cols?.filter(inX).length ? L.cols.filter(inX) : [x.c1], replace: L.replace ?? true, pageBreak: L.pageBreak ?? false, below: L.below ?? !sheet.olAbove };
    selectRect(x);
    setSubDlg({ x, heads, init, hasSubs: subtotalRows(sheet, x).length > 0 });
  };
  const doSubtotal = (x: Rect, o: SubOpts) => {
    setSubDlg(null); subLast.current = o;
    const removed = o.replace ? subtotalRows(sheet, x) : [];
    const rmSet = new Set(removed);
    const keyOrig = new Map<number, string>();
    for (let r = x.r0 + 1; r <= x.r1; r++) if (!rmSet.has(r)) keyOrig.set(r, display(bookApi, active, addr(r, o.by), sheet.cells[addr(r, o.by)]?.s?.fmt).text);
    const all = Array.from({ length: x.r1 - x.r0 }, (_, k) => x.r0 + 1 + k).filter((r) => !rmSet.has(r)); // hàng còn lại sau khi bỏ tổng phụ cũ
    const keyAfter = (r: number) => keyOrig.get(all[r - x.r0 - 1]) ?? '';
    const x2 = { ...x, r1: x.r1 - removed.length };
    const plan = planSubtotal(o.replace ? { ...sheet, cells: {} } : sheet, x2, o, keyAfter);
    if (!plan.inserts.length) return notify('Danh sách chưa có dữ liệu để tính tổng phụ.');
    const ok = rowOps(removed, plan.inserts.map((i) => i.at), (S) => { if (o.replace) clearListOutline(S, { ...x2, r1: plan.r1 }); fillSubtotals(S, x2, o, plan); }, 'insertRows');
    if (ok) selectRect({ ...x, r1: plan.r1 });
  };
  const removeSubtotals = (x: Rect) => {
    setSubDlg(null);
    const rows = subtotalRows(sheet, x);
    const x2 = { ...x, r1: x.r1 - rows.length };
    const ok = rowOps(rows, [], (S) => clearListOutline(S, x2), 'deleteRows');
    if (ok) selectRect(x2);
  };
  /* ---------- Tìm mục tiêu (Goal Seek) như Excel ---------- */
  const [gsDlg, setGsDlg] = useState<null | { err?: string; init: string }>(null);
  const [gsRes, setGsRes] = useState<null | { cell: string; ok: boolean; target: string; current: string }>(null);
  const openGoalSeek = () => {
    if (grouped) return notify('Tìm mục tiêu chỉ dùng trên một trang tính – bỏ nhóm trang tính trước.');
    setGsDlg({ init: '$' + colName(act[1]) + '$' + (act[0] + 1) });
  };
  const doGoalSeek = (setRef: string, to: string, byRef: string) => {
    const one = (t: string) => { const x = parseOneRect(t.trim().replace(/^=/, '')); return x && x.r0 === x.r1 && x.c0 === x.c1 && !/!/.test(t) ? addr(x.r0, x.c0) : null; };
    const setA = one(setRef), byA = one(byRef);
    if (!setA) return setGsDlg((d) => d && { ...d, err: 'Đặt ô: tham chiếu phải là một ô trên trang tính này.' });
    if (!byA) return setGsDlg((d) => d && { ...d, err: 'Bằng cách đổi ô: tham chiếu phải là một ô trên trang tính này.' });
    if (!(sheet.cells[setA]?.v ?? '').startsWith('=')) return setGsDlg((d) => d && { ...d, err: 'Ô ở mục Đặt ô phải chứa công thức.' });
    if ((sheet.cells[byA]?.v ?? '').startsWith('=')) return setGsDlg((d) => d && { ...d, err: 'Ô ở mục Bằng cách đổi ô phải chứa giá trị, không phải công thức.' });
    const tv = to.trim() ? parseEntry(to.trim()).v : '';
    const target = Number(tv);
    if (tv === '' || !Number.isFinite(target)) return setGsDlg((d) => d && { ...d, err: 'Giá trị nhập ở mục Tới giá trị không hợp lệ.' });
    const raw0 = sheet.cells[byA]?.v ?? '';
    const x0 = Number(raw0) || 0;
    const apiAt = (x: number): Book => ({ ...bookApi, raw: (s, a) => (s === active && a === byA ? String(x) : bookApi.raw(s, a)) });
    const f = (x: number) => { try { const v = getValue(apiAt(x), active, setA); return typeof v === 'number' ? v : typeof v === 'boolean' ? +v : NaN; } catch { return NaN; } };
    const res = goalSeek(f, x0, target);
    setGsDlg(null);
    const ok = commit((b) => { const c = b[active].cells[byA]; b[active].cells[byA] = { ...(c ?? {}), v: String(res.x) }; delete b[active].cells[byA].cv; return b; });
    if (!ok) return;
    const fmt = sheet.cells[setA]?.s?.fmt;
    const show = (v: number) => (fmt ? display(apiAt(res.x), active, setA, fmt).text : v.toLocaleString('vi-VN', { maximumFractionDigits: 10 }));
    setGsRes({ cell: setA, ok: res.ok, target: target.toLocaleString('vi-VN', { maximumFractionDigits: 10 }), current: show(res.fx) });
  };
  /* ---------- Bảng dữ liệu (Phân tích giả định) ---------- */
  const [dtDlg, setDtDlg] = useState<null | { err?: string; x: Rect }>(null);
  const openDataTable = () => {
    if (grouped) return notify('Bảng dữ liệu chỉ dùng trên một trang tính, hãy bỏ nhóm trang tính trước.');
    const x = r1 > r0 && c1 > c0 ? selRect : currentRegion(act[0], act[1]);
    if (x.r1 <= x.r0 || x.c1 <= x.c0) return notify('Hãy chọn vùng gồm công thức ở góc và các giá trị thử ở hàng trên cùng, cột đầu.');
    selectRect(x); setDtDlg({ x });
  };
  const doDataTable = (rowRef: string, colRef: string) => {
    const x = dtDlg!.x, fail = (err: string) => setDtDlg((d) => d && { ...d, err });
    const one = (t: string) => { if (!t) return undefined; const q = parseOneRect(t.replace(/^=/, '')); return q && q.r0 === q.r1 && q.c0 === q.c1 && !/!/.test(t) && !(q.r0 >= x.r0 && q.r0 <= x.r1 && q.c0 >= x.c0 && q.c0 <= x.c1) ? addr(q.r0, q.c0) : null; };
    const row = one(rowRef), col = one(colRef);
    if (row === null || col === null) return fail('Ô nhập phải là một ô trên trang tính này và nằm ngoài vùng đang chọn.');
    if (!row && !col) return fail('Hãy điền ít nhất một ô nhập.');
    dtBypass.current = true;
    try { if (!commit((b) => { const S = b[active]; for (let r = x.r0 + 1; r <= x.r1; r++) for (let c = x.c0 + 1; c <= x.c1; c++) { const a = addr(r, c), q = S.cells[a], n: Cell = { ...(q ?? {}), v: dtFormula(row, col) }; delete n.cv; delete n.arr; S.cells[a] = n; } return b; })) return; } finally { dtBypass.current = false; }
    setDtDlg(null);
  };
  /* ---------- Trình quản lý kịch bản ---------- */
  const [scOn, setScOn] = useState(false);
  const scLabel = (a: string) => { const p = parseAddr(a)!, full = `${sheet.name}!${a}`.toLowerCase(), nm = Object.keys(defs).find((k) => defs[k].replace(/[$'=]/g, '').toLowerCase() === full), left = p[1] ? sheet.cells[addr(p[0], p[1] - 1)]?.v ?? '' : '', ab = scRef([a]); return nm ? defUse(nm) : left && !left.startsWith('=') && isNaN(Number(left)) ? `${left.replace(/^'/, '')} (${ab})` : ab; };
  const scSave = (l: Scenario[], shown?: number) => commit((b) => { const S = b[active]; if (l.length) { S.scen = l; S.scenAt = { ...S.scenAt, ...(shown !== undefined ? { shown } : {}) }; } else { delete S.scen; delete S.scenAt; } return b; }, sheet.protected ? 'scenarios' : 'any');
  const scShow = (s: Scenario, i: number) => { if (commit((b) => { const S = b[active]; for (const c of s.cells) { const n: Cell = { ...(S.cells[c.a] ?? {}), v: c.v }; delete n.cv; delete n.arr; S.cells[c.a] = n; } S.scenAt = { ...S.scenAt, shown: i }; return b; })) notify(`Đã hiện kịch bản “${s.name}”.`); };
  /** ô kết quả gợi ý: ô công thức đổi giá trị theo các kịch bản mà không ô công thức nào khác dùng tới */
  const scResult = () => {
    if (sheet.scenAt?.ref) return sheet.scenAt.ref;
    const l = sheet.scen ?? [], fs = formulaCells(sheet).filter((a) => !isDt(sheet.cells[a].v)).slice(0, 4000), hit: string[] = [], val = (b: Book, a: string) => { try { return getValue(b, active, a); } catch (e) { return (e as Error).message; } };
    const bs = l.slice(0, 6).map((s) => whatIf(bookApi, new Map(s.cells.map((c) => [`${active}!${c.a}`, c.v]))));
    for (const a of fs) { const v = val(bookApi, a), vs = bs.map((b) => val(b, a)); if (vs.some((q) => q !== v) || new Set(vs).size > 1) hit.push(a); }
    const used = hit.filter((a) => !hit.some((q) => q !== a && new RegExp(`(?<![A-Z$])\\$?${a.replace(/\d+$/, '')}\\$?${a.replace(/^[A-Z]+/, '')}(?!\\d)`, 'i').test(sheet.cells[q].v)));
    return scRef((used.length ? used : hit).slice(0, 8));
  };
  const scSummary = (res: string[], ref: string): string | null => {
    const l = sheet.scen ?? []; if (!l.length) return 'Chưa có kịch bản nào.';
    if (res.length > 50) return 'Bản tóm tắt nhận tối đa 50 ô kết quả.';
    if (!structOk()) return ' ';
    const ch = [...new Set(l.flatMap((s) => s.cells.map((c) => c.a)))], bs = l.map((s) => whatIf(bookApi, new Map(s.cells.map((c) => [`${active}!${c.a}`, c.v]))));
    const val = (b: Book, a: string) => { try { const v = getValue(b, active, a); return typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'number' ? String(v) : v === '' ? '' : `'${v}`; } catch (e) { return `'${(e as Error).message}`; } };
    const line = (a: string): SumRow => ({ label: scLabel(a), now: val(bookApi, a), vals: bs.map((b) => val(b, a)), s: sheet.cells[a]?.s?.fmt ? { fmt: sheet.cells[a].s!.fmt } : undefined });
    const change = ch.map((a) => ({ ...line(a), changed: l.map((s) => s.cells.some((c) => c.a === a)) }));
    const name = uniqueName(book, 'Tóm tắt kịch bản'), at = active;
    const S = summarySheet(name, { title: 'Tóm tắt kịch bản', now: 'Giá trị hiện tại', change: 'Ô thay đổi', result: 'Ô kết quả', note: 'Cột Giá trị hiện tại là giá trị các ô lúc lập bản tóm tắt. Ô thay đổi của từng kịch bản có nền xám.' }, l.map((s) => s.name), change, res.map(line));
    if (!commit((b) => { b[at].scenAt = { ...b[at].scenAt, ref }; b.splice(at, 0, { ...S, ...(b[0]?.defFont ? { defFont: { ...b[0].defFont } } : {}), ...(b[0]?.theme ? { theme: b[0].theme } : {}), ...sharedOf(b) }); return b; })) return ' ';
    setScOn(false); setActive(at); setGroup([at]); setTimeout(() => selectRect({ r0: 1, c0: 1, r1: 1, c1: 1 }), 0);
    return null;
  };
  /** Hủy ở Trạng thái tìm mục tiêu: trả ô về giá trị cũ, không để lại bước Làm lại (như Excel) */
  const revertLast = () => { if (!history.length) return; const to = history[history.length - 1]; setBook(to); setHistory((h) => h.slice(0, -1)); };
  /* ---------- nhóm hàng (Outline) ---------- */
  const groupRows = () => {
    if (r0 === 0 && r1 === ROWS - 1) return notify('Chọn các hàng chi tiết cần nhóm.');
    const had = toLevels(sheet.groups);
    if (Array.from({ length: r1 - r0 + 1 }, (_, k) => had.get(r0 + k) ?? 0).some((l) => l >= MAX_OL)) return notify('Phân cấp đã đủ 7 mức (tối đa 7 mức).');
    setSheet((S) => (S.groups = groupAdd(S.groups, r0, r1)), false);
    notify(`Đã nhóm hàng ${r0 + 1}–${r1 + 1}. Bấm nút − ở hàng ${(sheet.olAbove ? r0 : r1 + 2)} hoặc nút mức 1, 2… ở góc để thu gọn.`);
  };
  const ungroupRows = () => {
    const ng = groupRemove(sheet.groups, r0, r1);
    if (!ng) return notify('Các hàng đang chọn không nằm trong nhóm nào.');
    setSheet((S) => { S.groups = ng; if (!ng.length) delete S.groups; }, false);
  };
  const toggleGroup = (k: number, v?: boolean) => setSheet((S) => { if (S.groups?.[k]) S.groups[k].collapsed = v ?? !S.groups[k].collapsed; }, false);
  /** Nút mức 1, 2, 3… ở góc trên trái (như Excel) */
  const showOlLevel = (n: number) => setSheet((S) => { if (S.groups) S.groups = showLevel(S.groups, n); }, false);
  /** Hiện chi tiết / Ẩn chi tiết (Dữ liệu › Phân cấp): theo nhóm của vùng đang chọn như Excel */
  const olDetail = (show: boolean) => {
    if (r0 === 0 && r1 === ROWS - 1) { // đang chọn cột: hiện, ẩn chi tiết của nhóm cột
      const sm = (g: Outline) => summaryRow(g, sheet.olLeft), l = olCLv.filter(({ g }) => (show ? g.collapsed : !g.collapsed) && ((sm(g) >= c0 && sm(g) <= c1) || (show ? g.r0 <= c1 && g.r1 >= c0 : g.r0 <= c0 && g.r1 >= c1)));
      if (!l.length) return notify(show ? 'Chọn cột tổng (cột có nút +) của nhóm đang thu gọn.' : 'Vùng chọn không thuộc nhóm nào để ẩn chi tiết.');
      const ids = new Set(show ? l.map((x) => x.i) : [l.reduce((a, b) => (b.lvl > a.lvl ? b : a)).i]); return setSheet((S) => setColGroups(S, (S.colGroups ?? []).map((g, i) => (ids.has(i) ? { ...g, collapsed: show ? undefined : true } : g))), false);
    }
    const sum = (g: Outline) => summaryRow(g, sheet.olAbove);
    const lv = withLevels(sheet.groups);
    if (show) {
      const hit = lv.filter(({ g }) => g.collapsed && ((sum(g) >= r0 && sum(g) <= r1) || (g.r0 <= r1 && g.r1 >= r0)));
      if (!hit.length) return notify('Chọn hàng tổng (hàng có nút +) của nhóm đang thu gọn.');
      // nhóm ngoài cùng của mỗi hàng tổng được mở
      setSheet((S) => hit.forEach(({ i }) => { if (S.groups?.[i]) S.groups[i].collapsed = undefined; }), false);
    } else {
      const hit = lv.filter(({ g }) => !g.collapsed && ((g.r0 <= r0 && g.r1 >= r1) || (sum(g) >= r0 && sum(g) <= r1)));
      if (!hit.length) return notify('Vùng chọn không thuộc nhóm nào để ẩn chi tiết.');
      const inner = hit.reduce((a, b) => (b.lvl > a.lvl ? b : a));
      setSheet((S) => { if (S.groups?.[inner.i]) S.groups[inner.i].collapsed = true; }, false);
    }
  };
  /** Xóa phân cấp (Bỏ nhóm › Xóa phân cấp): bỏ mọi nhóm hàng và cột, hiện lại hàng/cột đã thu gọn */
  const clearOutline = () => {
    if (!sheet.groups?.length && !sheet.colGroups?.length) return notify('Trang tính chưa có phân cấp.');
    setSheet((S) => {
      setColGroups(S, []); delete S.groups;
    }, false);
  };
  /** Thiết lập phân cấp: hàng tổng ở dưới hay ở trên, cột tổng ở bên phải hay bên trái chi tiết */
  const olSet = (above: boolean, left: boolean, auto = false) => {
    const ng = auto ? outlineFromFormulas(sheet, above) : []; if (auto && !ng.length) notify('Không tạo được phân cấp: không thấy hàng tổng có công thức SUM/SUBTOTAL tham chiếu các hàng liền kề.');
    setSheet((S) => { if (above) S.olAbove = true; else delete S.olAbove; if (left) S.olLeft = true; else delete S.olLeft; if (ng.length) S.groups = ng; }, false);
  };
  /** Tự động phân cấp: nhóm các hàng mà công thức SUM/SUBTOTAL ở hàng tổng ngay dưới (trên) tham chiếu tới */
  const autoOutline = () => {
    const ng = outlineFromFormulas(sheet, sheet.olAbove);
    if (!ng.length) return notify('Không tạo được phân cấp: không thấy hàng tổng có công thức SUM/SUBTOTAL tham chiếu các hàng liền kề.');
    setSheet((S) => { S.groups = ng; }, false);
  };
  /* ---------- nhóm cột (Outline cột): thu gọn = độ rộng 0, nhớ độ rộng cũ để mở lại ---------- */
  const wholeCols = r0 === 0 && r1 === ROWS - 1;
  const groupCols = () => {
    const had = toLevels(sheet.colGroups); if (Array.from({ length: c1 - c0 + 1 }, (_, k) => had.get(c0 + k) ?? 0).some((l) => l >= MAX_OL)) return notify('Phân cấp đã đủ 7 mức (tối đa 7 mức).');
    setSheet((S) => setColGroups(S, groupAdd(S.colGroups, c0, c1)), false);
    notify(`Đã nhóm cột ${colName(c0)}–${colName(c1)}. Bấm nút − phía trên tên cột ${colName(sheet.olLeft ? Math.max(0, c0 - 1) : c1 + 1)} hoặc nút mức 1, 2… ở góc để thu gọn.`);
  };
  const ungroupCols = () => { const ng = groupRemove(sheet.colGroups, c0, c1); if (!ng) return notify('Các cột đang chọn không nằm trong nhóm nào.'); setSheet((S) => setColGroups(S, ng), false); };
  const toggleColGroup = (k: number) => setSheet((S) => setColGroups(S, (S.colGroups ?? []).map((g, i) => (i === k ? { ...g, collapsed: !g.collapsed || undefined } : g))), false);
  const wholeRowsAll = c0 === 0 && c1 >= COLS - 1;
  // chọn cả hàng thì nhóm hàng, cả cột thì nhóm cột; chọn một vùng ô thì hỏi như Excel
  const groupSel = () => (wholeCols ? groupCols() : wholeRowsAll ? groupRows() : setOlAsk('group'));
  const ungroupSel = () => (wholeCols ? ungroupCols() : wholeRowsAll ? ungroupRows() : setOlAsk('ungroup'));
  /* ---------- ảnh và đối tượng vẽ ---------- */
  const insertCheckbox = () => commit((b) => { targets().forEach((si) => { for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) { const a = addr(r, c); const cell = b[si].cells[a] ?? (b[si].cells[a] = { v: 'FALSE' }); if (cell.s?.fmt === 'checkbox') { cell.s = { ...cell.s, fmt: undefined }; continue; } if (!/^(TRUE|FALSE)$/i.test(cell.v)) cell.v = cell.v && cell.v !== '0' ? 'TRUE' : 'FALSE'; cell.s = { ...(cell.s ?? {}), fmt: 'checkbox', align: cell.s?.align ?? 'center' }; } }); return b; });
  /** Gỡ những gì đã chèn vào ô của vùng rc: liên kết, ghi chú, hộp kiểm (giữ nội dung ô) */
  const stripCells = (what: 'link' | 'note' | 'checkbox', rc: { r0: number; c0: number; r1: number; c1: number }) => commit((b) => {
    targets().forEach((si) => {
      for (let r = rc.r0; r <= rc.r1; r++) for (let c = rc.c0; c <= rc.c1; c++) {
        const a = addr(r, c), cell = b[si].cells[a]; if (!cell) continue;
        if (what === 'link') delete cell.link;
        if (what === 'note') delete cell.note;
        if (what === 'checkbox' && cell.s?.fmt === 'checkbox') { cell.s = { ...cell.s, fmt: undefined }; if (/^(TRUE|FALSE)$/i.test(cell.v)) cell.v = ''; }
      }
    });
    return b;
  });

  /* ---------- nhận xét luồng (như Excel 365: Nhận xét mới, trả lời, giải quyết; ghi chú là thứ riêng) ---------- */
  const cmtOps = (a: string): ThreadOps => {
    const si = active;
    const upd = (fn: (c: Cell) => void) => commit((b) => { const c = b[si].cells[a] ?? { v: '' }; fn(c); b[si].cells[a] = c; return b; }, 'objects');
    const post = (text: string) => ({ id: newCmtId(), author: userName(), time: nowStamp(), text });
    return {
      onStart: (text) => { if (upd((c) => { c.cmt = { ...post(text), replies: [] }; })) { setCmtNew(null); setCmtCard((k) => (k?.a === a ? { a, pinned: true } : k)); } },
      onReply: (text) => { upd((c) => { if (c.cmt) c.cmt = { ...c.cmt, replies: [...c.cmt.replies, post(text)] }; }); },
      onEdit: (id, text) => { upd((c) => { const t = c.cmt; if (t) c.cmt = t.id === id ? { ...t, text } : { ...t, replies: t.replies.map((r) => (r.id === id ? { ...r, text } : r)) }; }); },
      onDeleteReply: (id) => { upd((c) => { if (c.cmt) c.cmt = { ...c.cmt, replies: c.cmt.replies.filter((r) => r.id !== id) }; }); },
      onDeleteThread: () => { if (upd((c) => { delete c.cmt; })) setCmtCard((k) => (k?.a === a ? null : k)); },
      onResolve: (done) => { upd((c) => { if (c.cmt) { c.cmt = { ...c.cmt }; if (done) c.cmt.done = true; else delete c.cmt.done; } }); },
    };
  };
  /** Nhận xét mới (Ctrl+Alt+M): ô đã có nhận xét thì mở ô trả lời như Excel; ô có ghi chú thì không thêm được (một ô chỉ chứa một trong hai) */
  const newComment = (a = curAddr) => {
    const c = sheet.cells[a];
    if (c?.note) return notify('Ô này đã có ghi chú. Một ô chỉ chứa ghi chú hoặc nhận xét – dùng Xem lại › Ghi chú › Chuyển thành nhận xét để đổi ghi chú thành nhận xét.');
    if (sheet.protected && !allows(sheet, 'objects')) return notify(PROT_MSG);
    if (cmtPane && !c?.cmt) { setCmtCard(null); setCmtNew(a); return; }
    setCmtCard({ a, pinned: true, reply: true });
  };
  /** rê chuột lên ô có nhận xét: hiện thẻ sau một chút, rời ô thì ẩn (thẻ đã ghim thì giữ) */
  const cmtHover = (a: string, on: boolean) => {
    clearTimeout(cmtTimer.current);
    cmtTimer.current = window.setTimeout(() => setCmtCard((k) => (k?.pinned ? k : on ? { a, pinned: false } : null)), on ? 300 : 250);
  };
  const freshThread = (t: Thread): Thread => ({ ...t, id: newCmtId(), replies: t.replies.map((r) => ({ ...r, id: newCmtId() })) });
  const inSelP = (p: [number, number]) => areas.some((x) => p[0] >= x.r0 && p[0] <= x.r1 && p[1] >= x.c0 && p[1] <= x.c1);
  const selHasCmt = cmtList.some((x) => inSelP(x.p));
  const selHasNote = noteList.some(inSelP);
  /** Xem lại › Xóa nhận xét: bỏ mọi luồng nhận xét trong vùng chọn */
  const deleteComments = () => {
    const n = cmtList.filter((x) => inSelP(x.p)).length;
    if (!n) return;
    if (commit((b) => { targets().forEach((si) => { for (const [a, c] of Object.entries(book[si].cells)) if (c.cmt && inSelP(parseAddr(a)! as [number, number])) delete b[si].cells[a]!.cmt; }); return b; }, 'objects')) {
      setCmtCard(null); notify(n === 1 ? 'Đã xóa luồng nhận xét.' : `Đã xóa ${n} luồng nhận xét.`);
    }
  };
  /** Trước/Tiếp: đi tới ô có nhận xét (hoặc ghi chú) kế tiếp theo hàng rồi cột, hết thì quay vòng như Excel */
  const stepTo = (list: [number, number][], dir: 1 | -1) => {
    if (!list.length) return null;
    const k = act[0] * 1e5 + act[1], keys = list.map((x) => x[0] * 1e5 + x[1]);
    let i = -1;
    if (dir > 0) i = keys.findIndex((x) => x > k); else for (let j = keys.length - 1; j >= 0; j--) if (keys[j] < k) { i = j; break; }
    if (i < 0) i = dir > 0 ? 0 : list.length - 1;
    goTo(list[i][0], list[i][1]);
    return list[i];
  };
  const goComment = (dir: 1 | -1) => {
    const p = stepTo(cmtList.map((x) => x.p), dir);
    if (!p) return notify('Trang tính này chưa có nhận xét.');
    setCmtCard({ a: addr(p[0], p[1]), pinned: true });
  };
  const goNote = (dir: 1 | -1) => { if (!stepTo(noteList, dir)) notify('Trang tính này chưa có ghi chú.'); };
  /** Ghi chú › Chuyển thành nhận xét: đổi mọi ghi chú của sổ thành luồng nhận xét (như Excel: Convert to Comments) */
  const convertNotes = async () => {
    const n = book.reduce((s2, S) => s2 + Object.values(S.cells).filter((c) => c.note).length, 0);
    if (!n) return notify('Sổ làm việc chưa có ghi chú nào.');
    if (await askChoice(`Chuyển tất cả ${n} ghi chú của sổ làm việc thành nhận xét? Nội dung ghi chú thành bài đầu của mỗi luồng nhận xét; sau đó có thể trả lời trong luồng.`, [{ id: 'ok', label: 'Chuyển tất cả ghi chú', primary: true }, { id: 'cancel', label: 'Hủy' }], 'Chuyển thành nhận xét') !== 'ok') return;
    const me = userName(), at = nowStamp();
    if (commit((b) => { book.forEach((S, si) => { for (const [a, c] of Object.entries(S.cells)) if (c.note) { const cell = b[si].cells[a]!; cell.cmt = { id: newCmtId(), author: me, time: at, text: cell.note!, replies: [] }; delete cell.note; } }); return b; }, 'objects')) notify(`Đã chuyển ${n} ghi chú thành nhận xét.`);
  };
  const toggleCheck = (r: number, c: number) => { const a = addr(r, c); commit((b) => { targets().forEach((si) => { const cell = b[si].cells[a] ?? (b[si].cells[a] = { v: 'FALSE' }); cell.v = cell.v.toUpperCase() === 'TRUE' ? 'FALSE' : 'TRUE'; }); return b; }); };
  /** phím cách trên các ô hộp kiểm đang chọn: tích hoặc bỏ tích cả vùng theo ô đầu */
  const spaceCheck = () => {
    const rs = [...extra, selRect].flatMap((x) => { const o: string[] = []; for (let r = x.r0; r <= x.r1 && o.length <= 20000; r++) for (let c = x.c0; c <= x.c1; c++) o.push(addr(r, c)); return o; });
    if (!rs.length || rs.length > 20000 || rs.some((a) => sheet.cells[a]?.s?.fmt !== 'checkbox' || sheet.cells[a].v.startsWith('='))) return false;
    const v = sheet.cells[rs[0]].v.toUpperCase() === 'TRUE' ? 'FALSE' : 'TRUE';
    commit((b) => { targets().forEach((si) => rs.forEach((a) => { b[si].cells[a] = { ...(b[si].cells[a] ?? { s: { fmt: 'checkbox' } }), v }; })); return b; });
    return true;
  };
  const insertPicture = (file: File) => {
    const r = new FileReader();
    r.onload = () => {
      const src = String(r.result); const img = new window.Image();
      img.onload = () => {
        const k = Math.min(1, 480 / img.naturalWidth, 360 / img.naturalHeight);
        const w = Math.round(img.naturalWidth * k), h = Math.round(img.naturalHeight * k);
        let x = 0; for (let c = 0; c < act[1]; c++) x += colW(c); let y = 0; for (let rr = 0; rr < act[0]; rr++) y += rowH(rr);
        const pic: Pic = { id: 'p' + Date.now().toString(36), x, y, w, h, src, name: file.name };
        setSheet((S) => (S.pics = [...(S.pics ?? []), pic]), false); setSelPic(pic.id);
        notify(`Đã chèn ảnh ${file.name}. Kéo để di chuyển, kéo góc để đổi cỡ, Delete để xóa.`);
      };
      img.src = src;
    };
    r.readAsDataURL(file);
  };
  const dragPic = (id: string, e: React.MouseEvent, mode: 'move' | 'size') => {
    e.stopPropagation(); e.preventDefault(); setSelPic(id); setSelChart(null);
    const z = zoom / 100, x0 = e.clientX, y0 = e.clientY; const p = sheet.pics!.find((q) => q.id === id)!;
    let nx = p.x, ny = p.y, nw = p.w, nh = p.h;
    const mm = (ev: MouseEvent) => { const dx = (ev.clientX - x0) / z, dy = (ev.clientY - y0) / z; if (mode === 'move') { nx = Math.max(0, p.x + dx); ny = Math.max(0, p.y + dy); } else { nw = Math.max(12, p.w + dx); nh = ev.shiftKey ? Math.max(12, p.h + dy) : Math.max(12, (nw * p.h) / p.w); } const el = document.querySelector<HTMLElement>(`.doc-host.act [data-pic="${id}"]`); if (el) { el.style.left = nx + 'px'; el.style.top = ny + 'px'; el.style.width = nw + 'px'; el.style.height = nh + 'px'; } };
    document.documentElement.classList.add('obj-drag');
    const up = () => { document.documentElement.classList.remove('obj-drag'); window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up); if (nx !== p.x || ny !== p.y || nw !== p.w || nh !== p.h) setSheet((S) => { S.pics = S.pics!.map((q) => (q.id === id ? { ...q, x: Math.round(nx), y: Math.round(ny), w: Math.round(nw), h: Math.round(nh) } : q)); }, false); gridRef.current?.focus(); };
    window.addEventListener('mousemove', mm); window.addEventListener('mouseup', up);
  };
  /* ---------- hình vẽ (Chèn › Hình khối, Hộp văn bản) ---------- */
  function shpKeys(): string[] { return objMulti ?? (selPic !== null ? ['p' + selPic] : []); }
  /** mọi ảnh, hình đang chọn; trong đó các hình vẽ */
  function picsSel(): Pic[] { const k = shpKeys(); return k.length ? (sheet.pics ?? []).filter((p) => k.includes('p' + p.id)) : []; }
  function shpHere(): boolean { return picsSel().some((p) => p.shape); }
  const updPics = (ids: string[], fn: (p: Pic) => Partial<Pic> | null) => {
    setSheet((S) => { S.pics = S.pics?.map((p) => { if (!ids.includes(p.id)) return p; const n = fn(p); return n ? { ...p, ...n } : p; }); }, false, 'objects');
    // chọn tệp ảnh, hộp thoại xong bàn phím phải về lại trang tính (Ctrl+Z, Delete, mũi tên)
    setTimeout(() => { if (document.activeElement === document.body) gridRef.current?.focus({ preventScroll: true }); });
  };
  const updShapes = (fn: (sh: DShape) => Partial<DShape> | null, ids = picsSel().filter((p) => p.shape).map((p) => p.id)) => updPics(ids, (p) => { const n = p.shape && fn({ ...p.shape, w: p.w, h: p.h }); return n ? { shape: { ...p.shape!, ...n } } : null; });
  function canType(sh?: DShape): boolean { return !!sh && !sh.kids && sh.kind !== 'line' && sh.kind !== 'image'; }
  function richNow(sh: DShape): Rich { return shapeRichOf(sh) ?? blankRich(sh, dfont.name, dfont.size); }
  /** sửa chữ của hình: đang gõ và có bôi đen thì chỉ phần bôi đen, còn lại là cả hình */
  function shpText(fn: (r: Rich, a: [number, number], f: [number, number]) => Rich) {
    const live = shpEdit ? document.querySelector<HTMLElement>(`.doc-host.act [data-pic="${shpEdit}"] .rt[contenteditable="true"]`) : null, sl = window.getSelection();
    const pt = live && sl?.anchorNode && live.contains(sl.anchorNode) ? [rtPos(live, sl.anchorNode, sl.anchorOffset), rtPos(live, sl.focusNode, sl.focusOffset)] : null;
    const run = () => updPics(picsSel().filter((p) => canType(p.shape)).map((p) => p.id), (p) => {
      let q = richNow(p.shape!); const mine = live && p.id === shpEdit; if (mine) q = richFromDom(live, q);
      const [a, f] = mine && pt?.[0] && pt[1] && !sameTPos(pt[0], pt[1]) ? tOrder(pt[0], pt[1]) : allRange(q), n = fn(q, a, f);
      return { shape: { ...p.shape!, rich: n, text: plainOf(n) || undefined } };
    });
    if (!live) return run();
    flushSync(() => { run(); });
    const el = document.querySelector<HTMLElement>(`.doc-host.act [data-pic="${shpEdit}"] .rt[contenteditable="true"]`); if (!el) return;
    el.focus({ preventScroll: true }); if (pt?.[0] && pt[1] && sl) { const [n1, o1] = rtPoint(el, pt[0]), [n2, o2] = rtPoint(el, pt[1]); sl.setBaseAndExtent(n1, o1, n2, o2); }
  }
  const H2P = { left: 'l', center: 'ctr', right: 'r', justify: 'just' } as const, V2A = { top: 't', middle: 'ctr', bottom: 'b' } as const;
  /** định dạng chữ của hình đang chọn, theo tên thuộc tính của ô */
  function shpStyle(): Style | undefined {
    const p = picsSel().find((q) => canType(q.shape)); if (!p) return undefined;
    const q = richNow(p.shape!), x = q.paras.flatMap((k) => k.runs)[0] ?? q.paras[0], al = q.paras[0]?.algn;
    return { b: !!x?.b, i: !!x?.i, u: !!x?.u, size: x?.sz, font: x?.font, color: x?.color, align: al === 'ctr' ? 'center' : al === 'r' ? 'right' : al === 'just' ? 'justify' : 'left', valign: q.anchor === 't' ? 'top' : q.anchor === 'b' ? 'bottom' : 'middle' };
  }
  function homeS(): Style | undefined { return shpHere() ? shpStyle() : curCell?.s; }
  /** lệnh của Trang đầu khi đang chọn hình: đổi chữ, màu tô của hình thay vì của ô */
  function styleShapes(n: Style): boolean {
    const o = shpStyle() ?? {}, ch = (k: keyof Style) => k in n && n[k] !== o[k];
    if ('fill' in n) updShapes((sh) => (canType(sh) ? patchFill(n.fill ? { kind: 'solid', c: n.fill } : { kind: 'none' }) : null));
    const run = { ...(ch('b') ? { b: n.b || undefined } : {}), ...(ch('i') ? { i: n.i || undefined } : {}), ...(ch('u') ? { u: n.u || undefined } : {}), ...(ch('size') && n.size ? { sz: n.size } : {}), ...(ch('font') && n.font ? { font: n.font } : {}), ...(ch('color') && n.color ? { color: n.color } : {}) };
    if (Object.keys(run).length) shpText((q, a, f) => { const t = mapRuns(q, a, f, (x) => ({ ...x, ...run })); return { ...t, paras: t.paras.map((k) => (k.runs.length ? k : { ...k, ...run })) }; });
    if (ch('align') && n.align && n.align in H2P) shpText((q, a, f) => mapParas(q, a, f, (k) => ({ ...k, algn: H2P[n.align as keyof typeof H2P] })));
    if (ch('valign') && n.valign && n.valign in V2A) shpText((q) => withAnchor(q, V2A[n.valign as keyof typeof V2A]));
    return true;
  }
  const shpAccents = sheet.theme?.length ? sheet.theme.slice(4, 10).map((h) => (h.startsWith('#') ? h : '#' + h)) : undefined;
  /** điểm trên màn hình → tọa độ trang tính (px ở 100 %) */
  const sheetPt = (X: number, Y: number): [number, number] => {
    const td = document.elementsFromPoint(X, Y).map((q) => q.closest<HTMLElement>('td[data-a]')).find((q) => q && gridRef.current?.contains(q)), p = td ? parseAddr(td.dataset.a!) : null; if (!td || !p) return actPt();
    const b = td.getBoundingClientRect(), z = zoom / 100; let x = (X - b.left) / z, y = (Y - b.top) / z; for (let c = 0; c < p[1]; c++) x += colW(c); for (let k = 0; k < p[0]; k++) y += rowH(k); return [x, y];
  };
  const actPt = (): [number, number] => { let x = 0, y = 0; for (let c = 0; c < act[1]; c++) x += colW(c); for (let k = 0; k < act[0]; k++) y += rowH(k); return [x, y]; };
  /** đặt hình mới vào trang tính: theo khung vừa kéo, chỗ vừa bấm hoặc ô đang chọn */
  const putShape = (sh: DShape, d: Drawn | null, edit = false) => {
    const z = zoom / 100; let [x, y] = d && !d.home ? sheetPt(d.sx, d.sy) : actPt();
    if (d && !d.click) { x += (d.x - d.sx) / z; y += (d.y - d.sy) / z; sh = { ...sh, w: d.w / z, h: d.h / z, ...(d.flipH ? { flipH: true } : {}), ...(d.flipV ? { flipV: true } : {}) }; if (sh.kind !== 'line') sh = { ...sh, w: Math.max(4, sh.w), h: Math.max(4, sh.h) }; }
    x = Math.max(0, Math.round(x)); y = Math.max(0, Math.round(y)); if (!d || d.home) while (sheet.pics?.some((p) => p.x === x && p.y === y)) { x += 18; y += 18; }
    const n = (sheet.pics ?? []).filter((p) => p.shape).length + 1, id = 'p' + sh.id;
    setSheet((S) => { S.pics = [...(S.pics ?? []), { id, x, y, w: Math.round(sh.w), h: Math.round(sh.h), place: 'two', name: `${sh.name ?? 'Hình'} ${n}`, shape: { ...sh, x: 0, y: 0, w: Math.round(sh.w), h: Math.round(sh.h) } }]; }, false, 'objects');
    setObjMulti(null); setSelChart(null); setSelPic(id); setReqTab({ id: 'shapefmt', n: Date.now() });
    if (edit) setTimeout(() => setShpEdit(id), 30); else gridRef.current?.focus({ preventScroll: true });
  };
  const shpLook = (): Look => ({ accent: shpAccents?.[0] ?? '#4472C4', font: dfont.name, sz: dfont.size, ptPx: 4 / 3, accents: shpAccents });
  const putShapeRef = useRef(putShape); putShapeRef.current = putShape;
  /** Hình khối, Hộp văn bản: chọn xong kéo trên trang tính để vẽ (cảm ứng: đặt ngay, trừ nét tự vẽ) */
  const insertShape = async (it0: LibShape | 'text') => {
    const it = it0 === 'text' ? TEXT_BOX : it0; if (sheet.protected && !allows(sheet, 'objects')) return notify(PROT_MSG);
    let d: Drawn | null = null; if (drawByMouse() || it.free) { d = await drawShape(() => gridRef.current?.parentElement ?? null, it); if (!d) return; } else usedShape(it);
    putShapeRef.current(shapeOfLib(it, shpLook(), d), d, !!it.text);
  };
  const selAllSoon = () => setTimeout(() => { const ed = document.activeElement as HTMLElement | null; if (ed?.isContentEditable) window.getSelection()?.selectAllChildren(ed); }, 90);
  /** Chữ nghệ thuật, SmartArt, ảnh chụp màn hình: đặt tại ô đang chọn */
  const insertWordArt = (i: number) => { if (sheet.protected && !allows(sheet, 'objects')) return notify(PROT_MSG); putShape(wordArt(i, shpLook(), t18('Nhập chữ ở đây'), 40), null, true); selAllSoon(); };
  const [smart, setSmart] = useState<null | { id?: string; sh?: DShape }>(null), [shot, setShot] = useState<{ x: number; y: number } | null>(null);
  const putSmart = (sh: DShape) => {
    const id = smart?.id; setSmart(null); if (!id) return putShape(sh, null);
    updPics([id], (p) => ({ shape: { ...scaleKids(sh, p.w, p.h), x: 0, y: 0, rot: p.shape?.rot } , raw: undefined, name: `${sh.name} ${/\d+$/.exec(p.name ?? '')?.[0] ?? 1}` }));
  };
  const insertShot = async (url: string, name: string) => { if (sheet.protected && !allows(sheet, 'objects')) return notify(PROT_MSG); const b = await (await fetch(url)).blob(); insertPicture(new File([b], name.replace(/[\\/:*?"<>|]/g, ' ').trim() + '.png', { type: 'image/png' })); };
  const editShape = (id: string, ch = '') => {
    const p = sheet.pics?.find((q) => q.id === id); if (!p || !canType(p.shape)) return;
    if (sheet.protected && !allows(sheet, 'objects')) return notify(PROT_MSG);
    flushSync(() => { setObjMulti(null); setSelPic(id); setShpEdit(id); }); if (ch) document.execCommand('insertText', false, ch);
  };
  const orderPics = (how: 'front' | 'fwd' | 'bwd' | 'back') => { const ids = new Set(picsSel().map((p) => p.id)); setSheet((S) => {
    const l = [...(S.pics ?? [])], on = (p: Pic) => ids.has(p.id);
    if (how === 'front') S.pics = [...l.filter((p) => !on(p)), ...l.filter(on)]; else if (how === 'back') S.pics = [...l.filter(on), ...l.filter((p) => !on(p))];
    else { if (how === 'fwd') { for (let i = l.length - 2; i >= 0; i--) if (on(l[i]) && !on(l[i + 1])) [l[i], l[i + 1]] = [l[i + 1], l[i]]; } else for (let i = 1; i < l.length; i++) if (on(l[i]) && !on(l[i - 1])) [l[i], l[i - 1]] = [l[i - 1], l[i]]; S.pics = l; }
  }, false, 'objects'); };
  const asShape = (p: Pic): DShape => (p.shape ? { ...p.shape, id: p.id, x: p.x, y: p.y, w: p.w, h: p.h, name: p.name } : { id: p.id, kind: 'image', x: p.x, y: p.y, w: p.w, h: p.h, fill: 'transparent', stroke: 'transparent', src: p.src, name: p.name });
  const groupPics = () => {
    const l = picsSel().filter((p) => p.shape || p.src); if (l.length < 2) return notify('Chọn từ hai hình trở lên: giữ Ctrl rồi bấm từng hình.');
    const id = 'pg' + Date.now().toString(36), g = groupShapes(l.map((p) => ({ ...asShape(p), orig: undefined })), id, 'Nhóm hình'), ids = new Set(l.map((p) => p.id));
    setSheet((S) => { S.pics = [...(S.pics ?? []).filter((p) => !ids.has(p.id)), { id, x: g.x, y: g.y, w: g.w, h: g.h, place: 'two', name: `Nhóm hình ${(S.pics ?? []).filter((p) => p.shape?.kids).length + 1}`, shape: { ...g, x: 0, y: 0 } }]; }, false, 'objects');
    setObjMulti(null); setSelPic(id);
  };
  const ungroupPics = () => {
    const made: string[] = [], t = Date.now().toString(36), parts = new Map(picsSel().filter((p) => p.shape?.kids).map((p) => [p.id, ungroupShape({ ...shapeOfPic(p), x: p.x, y: p.y }, true).map((k, i): Pic => { const id = `pu${t}${made.length}`; made.push(id); return { id, x: k.x, y: k.y, w: k.w, h: k.h, place: p.place, name: k.name || `${shapeName(k)} ${i + 1}`, ...(k.kind === 'image' && !k.rot && !k.flipH && !k.flipV && !k.crop && k.src ? { src: k.src } : { shape: { ...k, x: 0, y: 0, orig: undefined } }) }; })]));
    if (!parts.size) return;
    setSheet((S) => { S.pics = (S.pics ?? []).flatMap((p) => parts.get(p.id) ?? [p]); }, false, 'objects');
    selectObjs(made.map((id) => 'p' + id));
  };
  const alignPics = (how: AlignHow) => { const l = picsSel(); if (l.length < 2) return; const at = alignBoxes(l.map((p) => ({ x: p.x, y: p.y, w: p.w, h: p.h, rot: p.shape?.rot })), how, { w: 0, h: 0 }, false); updPics(l.map((p) => p.id), (p) => { const q = at[l.findIndex((x) => x.id === p.id)]; return { x: Math.max(0, q.x), y: Math.max(0, q.y) }; }); };
  const turnPics = (d: number) => updShapes((sh) => ({ rot: (((((sh.rot ?? 0) + d) % 360) + 360) % 360) || undefined }));
  const PX_CM = 96 / 2.54, cmStr = (v: number) => (v / PX_CM).toFixed(2).replace('.', ',');
  const scaleTo = (p: Pic, w: number, h: number): Partial<Pic> => ({ w: Math.max(p.shape?.kind === 'line' ? 0 : 4, Math.round(w)), h: Math.max(p.shape?.kind === 'line' ? 0 : 4, Math.round(h)) });
  const delPics = () => { deleteObjs(shpKeys()); setObjMulti(null); setSelPic(null); };
  /** trạng thái và lệnh của hình đang chọn cho thẻ Định dạng hình, bảng chuột phải */
  const shpHost = (): ShapeHost | null => {
    const all = picsSel(), l = all.filter((p) => p.shape); if (!l.length) return null; const a = l[0], many = all.length > 1;
    const h = hostOf(l.map((p) => ({ ...p.shape!, w: p.w, h: p.h })), (fn) => updShapes(fn), (sh) => shapeRichOf(sh), {
      theme: shpAccents, w: cmStr(a.w), h: cmStr(a.h),
      editText: () => editShape(a.id), dropText: () => updShapes((sh) => (canType(sh) ? { text: undefined, rich: { ...richNow(sh), paras: richNow(sh).paras.slice(0, 1).map((k) => ({ ...k, runs: [] })) } } : null)),
      textColor: (c) => shpText((q, x, f) => mapRuns(q, x, f, (z) => ({ ...z, color: c }))), textV: (v) => shpText((q) => withAnchor(q, v)), textH: (v) => shpText((q, x, f) => mapParas(q, x, f, (k) => ({ ...k, algn: H2P[v] }))),
      smart: l.length === 1 && smartOf(l[0].name) && l[0].shape?.kids ? () => setSmart({ id: l[0].id, sh: { ...l[0].shape!, name: l[0].name } }) : undefined,
      insert: insertShape, textBox: () => insertShape('text'), order: orderPics, list: () => setSelPane(true),
      align: () => ([['left', 'Căn mép trái'], ['center', 'Căn giữa theo chiều ngang'], ['right', 'Căn mép phải'], null, ['top', 'Căn mép trên'], ['middle', 'Căn giữa theo chiều dọc'], ['bottom', 'Căn mép dưới'], null, ['dh', 'Cách đều theo chiều ngang'], ['dv', 'Cách đều theo chiều dọc']] as ([AlignHow, string] | null)[]).map((x) => (x ? { label: x[1], disabled: all.length < (x[0][0] === 'd' ? 3 : 2), onClick: () => alignPics(x[0]) } : { sep: true })),
      groups: () => [{ label: 'Nhóm các hình đang chọn', shortcut: 'Ctrl+G', disabled: all.length < 2, onClick: groupPics }, { label: 'Tách nhóm', shortcut: 'Ctrl+Shift+G', disabled: !l.some((p) => p.shape!.kids), onClick: ungroupPics }],
      rot: () => [{ label: 'Xoay phải 90°', onClick: () => turnPics(90) }, { label: 'Xoay trái 90°', onClick: () => turnPics(-90) }, { label: 'Lật dọc', onClick: () => updShapes((sh) => ({ flipV: !sh.flipV || undefined })) }, { label: 'Lật ngang', onClick: () => updShapes((sh) => ({ flipH: !sh.flipH || undefined })) }, { sep: true }, { label: 'Bỏ xoay và lật', onClick: () => updShapes(() => ({ rot: undefined, flipH: undefined, flipV: undefined })) }],
      setCm: (d, v) => { const n = parseFloat(v.replace(/[^\d,.]/g, '').replace(',', '.')); if (!(n >= 0 && n <= 200)) return notify('Nhập số đo từ 0 đến 200 cm.'); updPics(all.map((p) => p.id), (p) => scaleTo(p, d === 'w' ? n * PX_CM : p.w, d === 'h' ? n * PX_CM : p.h)); },
      sizeDlg: () => setShpDlg('size'), del: delPics, cut: () => copyRef.current(true), copy: () => copyRef.current(false),
      place: { cur: a.place ?? 'one', set: (k) => updPics(all.map((p) => p.id), () => ({ place: k })) },
      askPct: (cur, ok) => void askNumber('Độ trong suốt', '%', cur, 100, ok), gradDlg: () => setShpDlg('grad'), pickImage: () => shpImg.current?.click(),
    });
    return many ? { ...h, many: true } : { ...h, name: a.name ? h.name : h.name };
  };
  const shpApi = useRef<ShapeApi>(null as unknown as ShapeApi);
  shpApi.current = {
    press: (id, e) => {
      const key = 'p' + id;
      if ((e.ctrlKey || e.metaKey || e.shiftKey) && (pickObj || objMulti || selChart !== null || selPic !== null)) { toggleObj(key); return false; }
      if (!objMulti?.includes(key)) { setObjMulti(null); setSelChart(null); setSelPic(id); } gridRef.current?.focus({ preventScroll: true }); return true;
    },
    move: (id, dx, dy) => { const ids = objMulti?.includes('p' + id) ? picsSel().map((p) => p.id) : [id]; const mx = Math.min(...(sheet.pics ?? []).filter((p) => ids.includes(p.id)).map((p) => p.x)), my = Math.min(...(sheet.pics ?? []).filter((p) => ids.includes(p.id)).map((p) => p.y)); updPics(ids, (p) => ({ x: p.x + Math.max(dx, -mx), y: p.y + Math.max(dy, -my) })); },
    geo: (id, g) => updPics([id], (p) => ({ x: Math.max(0, g.x), y: Math.max(0, g.y), w: g.w, h: g.h, shape: { ...p.shape!, rot: g.rot, flipH: g.flipH, flipV: g.flipV } })),
    edit: (id) => (id ? editShape(id) : setShpEdit(null)),
    text: (id, q, t) => updPics([id], (p) => (richPrint(q) === richPrint(p.shape!.rich) && t === p.shape!.text ? null : { shape: { ...p.shape!, rich: q, text: t } })),
    mates: (id) => (objMulti?.includes('p' + id) ? objMulti.filter((k) => k[0] === 'p' && k !== 'p' + id).flatMap((k) => Array.from(document.querySelectorAll<HTMLElement>(`.doc-host.act [data-pic="${k.slice(1)}"]`))) : []),
    menu: (id, e) => { const { clientX: x, clientY: y } = e; if (!objMulti?.includes('p' + id)) flushSync(() => { setObjMulti(null); setSelChart(null); setSelPic(id); }); setTimeout(() => shpMenu.current(x, y)); },
  };
  const shpMenu = useRef((_x: number, _y: number) => {}); shpMenu.current = (x, y) => { const h = shpHost(); if (h) setMenu({ x, y, items: shapeCtx(h) }); };
  /** phím khi đang chọn hình vẽ (không gõ chữ): mũi tên dời, Enter và F2 sửa chữ, gõ chữ là gõ vào hình */
  const shpKey = (e: React.KeyboardEvent): boolean => {
    if (!shpHere()) return false; const k = e.key, c = e.ctrlKey || e.metaKey, one = selPic !== null ? sheet.pics?.find((p) => p.id === selPic) : undefined;
    const AR: Record<string, [number, number]> = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] };
    if (AR[k] && !e.altKey) { e.preventDefault(); const n = c ? 1 : 8; shpApi.current.move(picsSel()[0].id, AR[k][0] * n, AR[k][1] * n); return true; }
    if (c && !e.altKey && e.code === 'KeyG') { e.preventDefault(); if (e.shiftKey) ungroupPics(); else groupPics(); return true; }
    if (k === 'Escape') { setSelPic(null); setObjMulti(null); return true; }
    if (k === 'Tab') { e.preventDefault(); const ks = objKeys(); if (ks.length) { const i = ks.indexOf(shpKeys()[0]); selectObjs([ks[(i + (e.shiftKey ? -1 : 1) + ks.length) % ks.length]]); } return true; }
    if (one && canType(one.shape) && !c && !e.altKey && (k === 'Enter' || k === 'F2' || k.length === 1)) { e.preventDefault(); editShape(one.id, k.length === 1 ? k : ''); return true; }
    return false;
  };
  /* ---------- nét vẽ tay (tab Vẽ) ---------- */
  const inkStart = (e: React.PointerEvent<SVGSVGElement>) => {
    if (!drawTool) return;
    e.preventDefault(); (e.currentTarget as SVGSVGElement).setPointerCapture(e.pointerId);
    const svg = e.currentTarget; const z = zoom / 100; const box = svg.getBoundingClientRect();
    const pt = (ev: { clientX: number; clientY: number }): [number, number] => [Math.round((ev.clientX - box.left) / z), Math.round((ev.clientY - box.top) / z)];
    if (drawTool === 'erase') {
      const erase = (ev: { clientX: number; clientY: number }) => { const [x, y] = pt(ev); setSheet((S) => { S.ink = (S.ink ?? []).filter((st) => !st.pts.some(([px, py]) => Math.hypot(px - x, py - y) < 10)); }, false); };
      erase(e); const mv = (ev: PointerEvent) => erase(ev); const up = () => { svg.removeEventListener('pointermove', mv); svg.removeEventListener('pointerup', up); };
      svg.addEventListener('pointermove', mv); svg.addEventListener('pointerup', up); return;
    }
    const stroke: Stroke = { tool: drawTool, color: penColor, width: drawTool === 'hl' ? 18 : penW, pts: [pt(e)] };
    const tmp = document.createElementNS('http://www.w3.org/2000/svg', 'polyline');
    tmp.setAttribute('fill', 'none'); tmp.setAttribute('stroke', stroke.color); tmp.setAttribute('stroke-width', String(stroke.width)); tmp.setAttribute('stroke-linecap', 'round'); tmp.setAttribute('stroke-linejoin', 'round'); if (drawTool === 'hl') tmp.setAttribute('stroke-opacity', '0.4');
    svg.appendChild(tmp);
    const mv = (ev: PointerEvent) => { stroke.pts.push(pt(ev)); tmp.setAttribute('points', stroke.pts.map((q) => q.join(',')).join(' ')); };
    const up = () => { svg.removeEventListener('pointermove', mv); svg.removeEventListener('pointerup', up); tmp.remove(); if (stroke.pts.length > 1) setSheet((S) => (S.ink = [...(S.ink ?? []), stroke]), false); };
    svg.addEventListener('pointermove', mv); svg.addEventListener('pointerup', up);
  };
  /* ---------- chia cửa sổ ---------- */
  const headPx = { h: showHead ? HH : 0, w: showHead ? HW : 0 };
  const realRowH = (r: number) => (hiddenRows.has(r) ? 0 : realH.current.m.get(r) ?? rowH(r));
  /** khoảng từ đầu lưới tới hàng (cột) đó, ở mức 100 % */
  const topOf = (r: number) => { let x = 0; for (let i = 0; i < r; i++) x += realRowH(i); return x; }, leftOf = (c: number) => { let x = 0; for (let i = 0; i < c; i++) x += colW(i); return x; };
  /** hàng (cột) đầu tiên nằm trọn từ vị trí cuộn đó trở đi */
  const rowAt = (px: number) => { let r = 0, x = 0; while (r < ROWS - 1 && x < px - 1) x += realRowH(r++); return r; }, colAt = (px: number) => { let c = 0, x = 0; while (c < COLS - 1 && x < px - 1) x += colW(c++); return c; };
  const splitOut = (sd: SheetData): SheetData => {
    const m = paneAt.current.get(sd.name), z = zoom / 100; if (!sd.split || !m) return sd;
    return { ...sd, split: { ...sd.split, r: hasR ? rowAt(m.b / z) : 0, c: hasC ? colAt(m.r / z) : 0, t: rowAt(m.t / z), l: colAt(m.l / z) } };
  };
  /** bỏ vạch ngang (r), vạch dọc (c) hoặc cả hai; giữ chỗ đang xem của ngăn trên, ngăn trái như Excel */
  const unsplit = (rowBar: boolean, colBar: boolean) => {
    const m = paneAt.current.get(sheet.name); if (m) { if (rowBar && hasR) m.b = m.t; if (colBar && hasC) m.r = m.l; }
    const keepR = hasR && !rowBar, keepC = hasC && !colBar;
    setActPane((k) => ((keepR ? k[0] : 'b') + (keepC ? k[1] : 'r')) as PaneKey);
    setSheet((S) => { if (!S.split || (!keepR && !keepC)) delete S.split; else S.split = { ...S.split, ...(keepR ? null : { r: 0, y: 0, t: 0 }), ...(keepC ? null : { c: 0, x: 0, l: 0 }) }; }, false);
  };
  /** dir: chỉ chia dọc (lr) hoặc chia ngang (tb) ở giữa cửa sổ, dùng cho bảng Chia màn hình; bỏ trống thì chia theo ô đang chọn như nút Chia của Excel */
  const startSplit = (dir?: 'lr' | 'tb') => {
    if (view === 'layout') return notify('Không chia được cửa sổ ở cách xem Bố cục trang. Chuyển sang Thường rồi bấm Chia.');
    const el = gridRef.current?.parentElement; if (!el) return;
    /* như Excel: vạch chia nằm ngay trên và bên trái ô đang chọn, tính theo phần đang nhìn thấy; ô ở góc trên trái hoặc ngoài tầm nhìn thì chia giữa cửa sổ */
    const z = zoom / 100, t0 = fr.r ? 0 : el.scrollTop / z, l0 = fr.c ? 0 : el.scrollLeft / z, H = el.clientHeight / z - headPx.h, W = el.clientWidth / z - headPx.w;
    let r = act[0], c = act[1], y = topOf(r) - t0, x = leftOf(c) - l0;
    const out = y < -1 || x < -1 || y > H - 40 || x > W - 40, small = (n: number) => n < 8;
    /* chia giữa: lấy vạch hàng, vạch cột gần giữa nhất (cột rộng thì vạch kế tiếp có thể lệch gần trọn một cột) */
    const near = (px: number, at: (p: number) => number, of: (i: number) => number) => { const i = at(px); return i > 0 && px - of(i - 1) < of(i) - px ? i - 1 : i; };
    if (dir || out || (small(y) && small(x))) { r = near(t0 + H / 2, rowAt, topOf); c = near(l0 + W / 2, colAt, leftOf); y = topOf(r) - t0; x = leftOf(c) - l0; }
    if (small(y) || dir === 'lr') { y = 0; r = 0; } if (small(x) || dir === 'tb') { x = 0; c = 0; }
    paneAt.current.set(sheet.name, { t: t0 * z, l: l0 * z, b: y ? topOf(r) * z : t0 * z, r: x ? leftOf(c) * z : l0 * z });
    setActPane('br');
    setSheet((S) => { delete S.freeze; S.split = { r, c, y, x, t: rowAt(t0), l: colAt(l0) }; }, false);
    notify('Đã chia cửa sổ. Chạm ngăn nào thì cuộn và làm việc ở ngăn đó; kéo vạch để đổi cỡ, bấm đúp vạch hoặc bấm Chia lần nữa để bỏ.');
  };
  // bảng Chia màn hình › Cùng tệp này
  useSelfSplit(docId, { stop: () => { if (sheet.split) unsplit(true, true); }, start: startSplit });
  const toggleSplit = () => { if (sheet.split) { unsplit(true, true); notify('Đã bỏ chia cửa sổ.'); } else startSplit(); };
  const winOf = (el: HTMLElement): GridWin => ({ top: el.scrollTop, left: el.scrollLeft, h: el.clientHeight, w: el.clientWidth });
  const pickPane = (k: PaneKey) => {
    const el = paneEls.current[k]; if (k === actPane || editing || dragAt.current || !el) return;
    if (k[0] !== actPane[0]) vpOther.current = { ...vpNow.current };
    setVp(winOf(el)); setActPane(k);
  };
  useLayoutEffect(() => {
    if (view === 'layout') return;
    const mem = paneAt.current, z = zoom / 100, one = !sheet.split;
    let m = mem.get(sheet.name);
    if (one) {
      if (!m) return; mem.delete(sheet.name);
      const el = gridRef.current?.parentElement; if (el) { el.scrollTop = m.t; el.scrollLeft = m.l; lastScroll.current = { top: m.t, left: m.l }; }
      return;
    }
    const sp = sheet.split!;
    if (!m) { m = { t: topOf(sp.t ?? 0) * z, l: leftOf(sp.l ?? 0) * z, b: topOf(hasR ? sp.r : sp.t ?? 0) * z, r: leftOf(hasC ? sp.c : sp.l ?? 0) * z }; mem.set(sheet.name, m); }
    const at = m, els = (Object.entries(paneEls.current) as [PaneKey, HTMLDivElement | null][]).filter((x): x is [PaneKey, HTMLDivElement] => !!x[1]);
    const actEl = () => gridRef.current?.parentElement;
    /* chỗ cuộn do chính mã này đặt: sự kiện cuộn trễ của ngăn bạn không được kéo ngược ngăn đang cuộn */
    const put = new Map<HTMLElement, { top: number; left: number }>();
    const set = (k: PaneKey, el: HTMLElement) => {
      const top = at[k[0] as 't' | 'b'], left = at[k[1] as 'l' | 'r'];
      if (Math.abs(el.scrollTop - top) > 0.5) el.scrollTop = top; if (Math.abs(el.scrollLeft - left) > 0.5) el.scrollLeft = left;
      put.set(el, { top: el.scrollTop, left: el.scrollLeft });
    };
    const place = () => els.forEach(([k, el]) => set(k, el));
    const others = () => {
      const a = actEl(); let right = 0, bottom = 0;
      for (const [k, el] of els) { if (el === a) continue; if (k[0] !== actPane[0]) { vpOther.current = winOf(el); bottom = (el.scrollTop + el.clientHeight) / z; } right = Math.max(right, (el.scrollLeft + el.clientWidth) / z); }
      otherSubs.current.forEach((f) => f());
      right = Math.ceil(right / 300) * 300; bottom = Math.ceil(bottom / 300) * 300;
      setOtherFar((o) => (o.right === right && o.bottom === bottom ? o : { right, bottom }));
    };
    let raf = 0;
    const on = (e: Event) => {
      const el = e.currentTarget as HTMLElement, me = els.find((x) => x[1] === el); if (!me) return;
      const k = me[0], was = put.get(el) ?? { top: -1, left: -1 };
      const dv = Math.abs(el.scrollTop - was.top) > 0.6, dh = Math.abs(el.scrollLeft - was.left) > 0.6; if (!dv && !dh) return;
      put.set(el, { top: el.scrollTop, left: el.scrollLeft });
      if (dv) at[k[0] as 't' | 'b'] = el.scrollTop; if (dh) at[k[1] as 'l' | 'r'] = el.scrollLeft;
      for (const [q, o] of els) if (o !== el && ((dv && q[0] === k[0]) || (dh && q[1] === k[1]))) set(q, o);
      cancelAnimationFrame(raf); raf = requestAnimationFrame(others);
    };
    place(); others(); const r2 = requestAnimationFrame(() => { place(); others(); });
    const ro = new ResizeObserver(() => { cancelAnimationFrame(raf); raf = requestAnimationFrame(others); });
    els.forEach(([, el]) => { el.addEventListener('scroll', on, { passive: true }); ro.observe(el); });
    return () => { cancelAnimationFrame(raf); cancelAnimationFrame(r2); ro.disconnect(); els.forEach(([, el]) => el.removeEventListener('scroll', on)); };
  }, [active, hasR, hasC, view, actPane, zoom]); // eslint-disable-line react-hooks/exhaustive-deps
  const dragSplit = (rowBar: boolean, colBar: boolean, e: React.PointerEvent) => {
    if (e.button !== 0) return; e.preventDefault(); e.stopPropagation();
    const bar = e.currentTarget as HTMLElement, box = bar.parentElement!.getBoundingClientRect(), z = zoom / 100; bar.setPointerCapture(e.pointerId);
    const at = (ev: PointerEvent) => ({ ...(rowBar ? { y: Math.max(0, Math.min(box.height, ev.clientY - box.top)) } : {}), ...(colBar ? { x: Math.max(0, Math.min(box.width, ev.clientX - box.left)) } : {}) });
    let last: { x?: number; y?: number } | null = null;
    const mv = (ev: PointerEvent) => { if (!last && Math.hypot(ev.clientX - e.clientX, ev.clientY - e.clientY) < 3) return; last = at(ev); setSplitDrag(last); };
    const end = () => { bar.removeEventListener('pointermove', mv); bar.removeEventListener('pointerup', up); bar.removeEventListener('pointercancel', end); setSplitDrag(null); };
    const up = () => {
      end(); if (!last) return;
      // kéo vạch ra sát mép là bỏ vạch đó như Excel
      const dropR = last.y !== undefined && (last.y < headPx.h * z + 12 || last.y > box.height - 30), dropC = last.x !== undefined && (last.x < headPx.w * z + 12 || last.x > box.width - 30);
      const q = last; setSheet((S) => { if (S.split) S.split = { ...S.split, ...(q.y !== undefined && !dropR ? { y: q.y / z - headPx.h } : {}), ...(q.x !== undefined && !dropC ? { x: q.x / z - headPx.w } : {}) }; }, false);
      if (dropR || dropC) unsplit(dropR, dropC);
    };
    bar.addEventListener('pointermove', mv); bar.addEventListener('pointerup', up); bar.addEventListener('pointercancel', end);
  };
  /* ---------- cửa sổ mới: cùng sổ làm việc, đồng bộ hai chiều qua BroadcastChannel ---------- */
  const openNewWindow = () => {
    const id = chanId ?? Math.random().toString(36).slice(2, 10); setChanId(id);
    if (!chanRef.current) { chanRef.current = new BroadcastChannel('poffice-sheet-' + id); setChanOn((x) => x + 1); }
    const url = `${location.pathname}${location.search}#sheet:${encodeURIComponent(displayName)};sync=${id}`;
    const w = openAppWindow(url, displayName + ' – P.Office Sheet', 1200, 800);
    if (!w) return isMobileApp() ? undefined : notify('Trình duyệt chặn cửa sổ bật lên. Cho phép cửa sổ bật lên rồi thử lại.');
    notify('Đã mở cửa sổ thứ hai của sổ này. Thay đổi ở cửa sổ nào cũng hiện ở cửa sổ kia.');
  };
  const [chanOn, setChanOn] = useState(0);
  /* phần gắn với tệp (nơi lưu, gói gốc, mật khẩu, đã lưu hay chưa) của các cửa sổ cùng sổ */
  const twinFile = () => ({ ref: fileRef, name: displayName, keep: { keep, wbProt, cviews }, prot: fprot.api.prot, ro: fprot.readOnly, props: dprops.props, dirty });
  const twin = useTwin<{ keep: ArrayBuffer | undefined; wbProt: SheetProt | null; cviews: CustomView[] }>({ app: 'sheet', docId, id: chanId, file: twinFile, adopt: (f) => {
    setKeep(f.keep.keep); setWbProt(f.keep.wbProt); setCviews(f.keep.cviews); setFileRef(f.ref); onFileName?.(f.name); fprot.adopt(f.prot, f.ro); dprops.setProps(f.props);
    if (f.dirty) setForceDirty(true); else { setSavedBook(syncNow.current.book); setForceDirty(false); }
  } });
  const syncNow = useRef({ book, defs, history, future, active }); syncNow.current = { book, defs, history, future, active };
  useEffect(() => {
    if (!syncId && !chanRef.current) return;
    const ch = chanRef.current ?? (chanRef.current = new BroadcastChannel('poffice-sheet-' + syncId));
    const onMsg = (ev: MessageEvent) => {
      const m = ev.data as { t: 'hello' } | { t: 'book'; op: 'init' | 'edit' | 'undo' | 'redo'; book: SheetData[]; defs: Record<string, string> }, me = syncNow.current;
      if (m.t === 'hello') { ch.postMessage({ t: 'book', op: 'init', book: me.book, defs: me.defs }); return; }
      if (m.t !== 'book') return;
      if (m.op === 'init' && syncReady.current) return; // đã có sổ rồi: câu trả lời cho cửa sổ khác
      if (!syncReady.current && m.op !== 'init') return;
      if (!syncReady.current) setTimeout(() => twin.ask(), 0);
      syncReady.current = true; fromPeer.current = true;
      // cố định ngăn, chia ngăn là của riêng từng cửa sổ (như Excel); dữ liệu và chuỗi hoàn tác thì dùng chung
      const mine = new Map(me.book.map((x) => [x.name, x]));
      const next = m.op === 'init' ? m.book : m.book.map((x) => { const o = mine.get(x.name); if (!o) return x; const y = { ...x }; if (o.freeze) y.freeze = o.freeze; else delete y.freeze; if (o.split) y.split = o.split; else delete y.split; return y; });
      if (m.op === 'edit') { setHistory((h) => [...h.slice(-50), me.book]); setFuture([]); }
      else if (m.op === 'undo') { setHistory((h) => h.slice(0, -1)); setFuture((q) => [me.book, ...q]); }
      else if (m.op === 'redo') { setHistory((h) => [...h, me.book]); setFuture((q) => q.slice(1)); }
      if (me.defs !== m.defs) { defsAt.current.set(me.book, me.defs); defsAt.current.set(next, m.defs); }
      setBook(next); setDefs(m.defs);
      setClip((x) => (x?.cut ? null : x)); // vùng đã Cắt có thể vừa dán ở cửa sổ kia
      const k = next.findIndex((x) => x.name === me.book[me.active]?.name), to = k >= 0 ? k : Math.min(me.active, next.length - 1); if (to !== me.active) { setActive(to); setGroup([to]); }
    };
    ch.addEventListener('message', onMsg);
    if (syncId) ch.postMessage({ t: 'hello' });
    return () => ch.removeEventListener('message', onMsg);
  }, [syncId, chanOn]);
  /** cửa sổ mới chỉ gửi đi sau khi đã nhận sổ từ cửa sổ gốc, nếu không sổ trống của nó sẽ đè lên sổ đang mở */
  const syncReady = useRef(!syncId);
  const syncPrev = useRef({ h: history.length, f: future.length });
  useEffect(() => {
    const p = syncPrev.current; syncPrev.current = { h: history.length, f: future.length };
    if (!chanRef.current) return; if (fromPeer.current) { fromPeer.current = false; return; }
    if (!syncReady.current) return;
    const op = future.length > p.f ? 'undo' : future.length && future.length < p.f ? 'redo' : 'edit';
    chanRef.current.postMessage({ t: 'book', op, book, defs });
  }, [book, defs]); // eslint-disable-line react-hooks/exhaustive-deps
  /* ---------- tự lưu: chỉ khi đã có tệp trên máy (handle/đường dẫn) ---------- */
  const autoSaveRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  /* ---------- tên vùng ---------- */
  const qName = (n: string) => (/^[A-Za-z_][\w]*$/.test(n) && !/^([A-Za-z]{1,3}\d+|[Rr]\d*([Cc]\d*)?|[Cc]\d*)$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
  const selRef = () => `${qName(sheet.name)}!$${colName(c0)}$${r0 + 1}${r1 > r0 || c1 > c0 ? `:$${colName(c1)}$${r1 + 1}` : ''}`;
  const goRef = (ref: string) => {
    const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(ref.replace(/^=/, ''));
    const sh = m ? (m[1] ?? m[2]).replace(/''/g, "'") : sheet.name;
    const rng = (m ? m[3] : ref).replace(/\$/g, '').split(':')[0] + ':' + (m ? m[3] : ref).replace(/\$/g, '').split(':').slice(-1)[0];
    const k = book.findIndex((x) => x.name === sh);
    const [x, y] = rng.split(':');
    const a = parseAddr(x), b2 = parseAddr(y);
    if (k < 0 || !a || !b2) return notify('Tên tham chiếu tới vùng không hợp lệ hoặc nhiều trang tính.');
    if (k !== active) jumpSel.current = { anchor: a, focus: b2 };
    setActive(k); setGroup([k]); setExtra([]); setMarks(null); setAnchor(a); setFocus(b2);
    setTimeout(() => document.querySelector('.doc-host.act .cells td.focus')?.scrollIntoView({ block: 'center' }), 40);
  };
  const followLink = (link: string) => {
    if (/^(https?:|mailto:)/i.test(link)) { openExternalUrl(link); return; }
    goRef(link.replace(/^#/, ''));
  };
  const nameBoxEnter = (raw: string) => {
    const t = raw.trim();
    const v = t.toUpperCase().replace(/\$/g, '').split(':');
    // cả hàng 4:4, cả cột A:C
    const whole = /^\d+$/.test(v[0]) && /^\d+$/.test(v[1] ?? '') ? [+v[0] - 1, 0, +v[1] - 1, COLS - 1] : /^[A-Z]{1,3}$/.test(v[0]) && /^[A-Z]{1,3}$/.test(v[1] ?? '') ? [0, parseAddr(v[0] + 1)?.[1] ?? -1, ROWS - 1, parseAddr(v[1] + 1)?.[1] ?? -1] : null;
    if (whole && Math.min(...whole) >= 0) {
      const x: Rect = { r0: Math.min(whole[0], whole[2]), c0: Math.min(whole[1], whole[3]), r1: Math.max(whole[0], whole[2]), c1: Math.max(whole[1], whole[3]) };
      revealAt.current = [x.r0, x.c0]; reveal.current = true; setRevealTick((n) => n + 1); selectRect(x); gridRef.current?.focus({ preventScroll: true }); return;
    }
    if (t.includes('!')) return goRef(t);
    const a = parseAddr(v[0]), b2 = parseAddr(v[1] ?? v[0]);
    if (a && b2) { // cuộn tới ô ĐẦU vùng, kể cả khi ô đó đang được chọn sẵn mà khung nhìn đã cuộn đi chỗ khác
      revealAt.current = a; reveal.current = true; setRevealTick((n) => n + 1); setExtra([]); setMarks(null); setAnchor(a); setFocus(b2); gridRef.current?.focus({ preventScroll: true }); return;
    }
    const key = defKey({ defs, names: book.map((x) => x.name) }, t, active);
    if (key) return goRef(defs[key]);
    if (!/^[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*$/.test(t) || /^[A-Za-z]{1,3}\d+$/.test(t)) return notify('Tên không hợp lệ: bắt đầu bằng chữ hoặc _, không có khoảng trắng, không trùng địa chỉ ô.');
    if (lockedNow()) return;
    setDefs((d) => ({ ...d, [t]: selRef() }));
    notify(`Đã đặt tên “${t}” cho ${selRef()}. Dùng trong công thức, ví dụ =SUM(${t}).`);
    gridRef.current?.focus();
  };
  /* ---------- Tìm và chọn (S22): Tìm/Thay thế, Đi tới, Đi tới đặc biệt, Chọn đối tượng ---------- */
  const jumpTo = (si: number, r: number, c: number) => {
    if (si !== active) { jumpSel.current = { anchor: [r, c], focus: [r, c] }; setActive(si); setGroup([si]); }
    reveal.current = true; setMarks(null); setExtra([]); setAnchor([r, c]); setFocus([r, c]);
    setTimeout(() => document.querySelector('.doc-host.act .cells td.focus')?.scrollIntoView({ block: 'nearest', inline: 'nearest' }), 40);
  };
  const findCtx = (): FindCtx => ({
    book,
    text: (si, a) => display(bookApi, si, a, book[si]?.cells[a]?.s?.fmt).text,
    hiddenRow: (si, r) => (si === active ? hiddenRows.has(r) : book[si]?.rowH?.[r] === 0),
    hiddenCol: (si, c) => book[si]?.colW?.[c] === 0,
  });
  /** như Excel: chọn nhiều ô rồi Tìm thì chỉ tìm trong vùng chọn (nhớ vùng này suốt lượt tìm dù ô hiện hành đã dời) */
  const findScope = () => {
    if (findOpts.within === 'book') return null;
    if (r1 > r0 || c1 > c0) findScopeRef.current = selRect;
    return findScopeRef.current;
  };
  const findHits = (o: FindOpts = findOpts) => findAll(findCtx(), o, active, findScope());
  const findNext = (back = false, o: FindOpts = findOpts): boolean => {
    const h = nextHit(findHits(o), { si: active, r: act[0], c: act[1] }, o.by, back, o.within === 'book' ? book.length : 1);
    if (!h) { notify('Không tìm thấy nội dung bạn đang tìm.'); return false; }
    jumpTo(h.si, h.r, h.c);
    return true;
  };
  const findRows = (): FindRow[] => findHits().map((h) => {
    const cell = book[h.si].cells[h.a];
    return { ...h, sheet: book[h.si].name, ref: refLabel({ r0: h.r, c0: h.c, r1: h.r, c1: h.c }), value: display(bookApi, h.si, h.a, cell?.s?.fmt).text, formula: cell?.v.startsWith('=') ? cell.v : '' };
  });
  const selectRows = (rows: FindRow[]) => {
    const si = rows.some((x) => x.si === active) ? active : rows[0].si;
    const mine = rows.filter((x) => x.si === si);
    jumpTo(si, mine[0].r, mine[0].c);
    if (mine.length > 1) setMarks(new Set(mine.map((x) => x.a)));
  };
  const lockedAt = (si: number, a: string) => !!book[si]?.protected && isLocked(book[si].cells[a]) && !editableAt(si, a);
  const replO = (): FindOpts => ({ ...findOpts, look: 'formulas' });
  const replaceCur = () => {
    const o = replO(), cell = sheet.cells[curAddr];
    const scope = findScope();
    const hit = !!cell && (!scope || inRect(act[0], act[1], scope)) && fmtMatches(cell.s, o.fmt) && (!o.what || wildRegex(o.what, o.matchCase, o.whole).test(cell.v));
    if (hit) {
      if (lockedAt(active, curAddr)) { notify(PROT_MSG); return; }
      const out = o.what ? replaceText(cell!.v, o, replText).out : cell!.v;
      commit((b) => { const c = b[active].cells[curAddr]; if (c) { c.v = out; if (replFmt) c.s = { ...(c.s ?? {}), ...replFmt }; } return b; }, 'any');
    }
    findNext(false, o);
  };
  const replaceAll = (): number => {
    const o = replO();
    const hits = findHits(o);
    const ok = hits.filter((h) => !lockedAt(h.si, h.a));
    if (ok.length) commit((b) => {
      for (const h of ok) {
        const c = b[h.si].cells[h.a]; if (!c) continue;
        if (o.what) c.v = replaceText(c.v, o, replText).out;
        if (replFmt) c.s = { ...(c.s ?? {}), ...replFmt };
      }
      return b;
    }, 'any');
    if (hits.length > ok.length) notify(`Bỏ qua ${hits.length - ok.length} ô đã khóa trên trang tính được bảo vệ.`);
    return ok.length;
  };
  const openFind = (t: 'find' | 'replace') => { findCame.quiet = false; findScopeRef.current = r1 > r0 || c1 > c0 ? selRect : null; setFindOpts((o) => ({ ...o, what: findShare.text })); setReplText(findShare.rep); shareFind({ open: true, tab: t }); setFindDlg(t); };
  // W54: hộp Tìm và Thay thế dùng chung giữa các tab tệp (chuyển sang sổ này thì hộp mở lại với cùng chữ tìm/thay)
  const isActiveDoc = useContext(ActiveDocCtx), sbsAll = useSbs();
  useDocActivation((act) => {
    if (!act) { if (findDlg) setFindDlg(null); return; }
    if (findShare.open && !findDlg) { findScopeRef.current = null; setFindOpts((o) => ({ ...o, what: findShare.text })); setReplText(findShare.rep); setFindDlg(findShare.tab === 'replace' ? 'replace' : 'find'); }
  });
  useEffect(() => { if (findDlg && isActiveDoc) shareFind({ text: findOpts.what, rep: replText }); }, [findOpts.what, replText, findDlg, isActiveDoc]);
  /** Đi tới (F5/Ctrl+G): ô, vùng, cả cột/hàng, nhiều vùng, tên trang, tên vùng, tên bảng; nhớ chỗ vừa rời để quay lại */
  const gotoRef = (raw: string): boolean => {
    const t = raw.trim();
    const key = defKey({ defs, names: book.map((x) => x.name) }, t, active);
    let target = parseGoto(key ? defs[key] : t);
    if (!target && !key) {
      for (const [si, sd] of book.entries()) { const tb = tablesOf(sd).find((x) => x.name?.toLowerCase() === t.toLowerCase()); if (tb) { target = { sheet: book[si].name, rects: [{ r0: tb.r0, c0: tb.c0, r1: tb.r1, c1: tb.c1 }] }; break; } }
    }
    if (!target) return false;
    const si = target.sheet ? book.findIndex((x) => x.name.toLowerCase() === target!.sheet!.toLowerCase()) : active;
    if (si < 0) return false;
    const here = refLabel(selRect, sheet.name);
    setGotoHist((h) => [here, ...h.filter((x) => x !== here)].slice(0, 4));
    const [first, ...rest] = target.rects;
    if (si !== active) { jumpSel.current = { anchor: [first.r0, first.c0], focus: [first.r1, first.c1] }; setActive(si); setGroup([si]); }
    reveal.current = true; setMarks(null); setExtra(rest);
    // ô hiện hành ở góc trên trái của vùng như Excel
    setAnchor([first.r0, first.c0]); setFocus([first.r1, first.c1]);
    setDialog(null);
    setTimeout(() => document.querySelector('.doc-host.act .cells td.focus')?.scrollIntoView({ block: 'center', inline: 'nearest' }), 40);
    gridRef.current?.focus();
    return true;
  };
  const objKeys = () => [...(sheet.charts ?? []).map((ch, i) => (ch.hidden ? '' : 'c' + i)), ...(sheet.pics ?? []).map((p) => (p.hidden ? '' : 'p' + p.id))].filter(Boolean);
  const selectObjs = (keys: string[]) => {
    setSelChart(null); setSelPic(null);
    if (keys.length === 1) { const k = keys[0]; if (k[0] === 'c') setSelChart(+k.slice(1)); else setSelPic(k.slice(1)); setObjMulti(null); }
    else setObjMulti(keys.length ? keys : null);
  };
  const deleteObjs = (keys: string[]) => setSheet((S) => {
    const set = new Set(keys);
    S.charts = S.charts?.filter((_, i) => !set.has('c' + i));
    S.pics = S.pics?.filter((p) => !set.has('p' + p.id));
  }, false);
  /** Ctrl/Shift+bấm đối tượng: thêm/bớt khỏi nhóm đang chọn */
  const toggleObj = (key: string) => {
    const cur = objMulti ?? (selChart !== null ? ['c' + selChart] : selPic !== null ? ['p' + selPic] : []);
    selectObjs(cur.includes(key) ? cur.filter((x) => x !== key) : [...cur, key]);
  };
  /** khung chữ nhật của đối tượng theo tọa độ lưới (gồm tiêu đề hàng/cột) */
  const objRect = (key: string) => {
    const ox = showHead ? 0 : HW, oy = showHead ? 0 : 24; // ẩn tiêu đề hàng cột: đối tượng dời theo ô (.nohead trong styles.css)
    if (key[0] === 'c') { const ch = sheet.charts?.[+key.slice(1)]; return ch ? { x: ch.x + olW - ox, y: ch.y + olH - oy, w: ch.spec.w, h: ch.spec.h } : null; }
    const p = sheet.pics?.find((q) => q.id === key.slice(1)); return p ? { x: HW + p.x - ox, y: HH + p.y - oy, w: p.w, h: p.h } : null;
  };
  /** Chọn đối tượng: kéo khung chọn mọi đối tượng chạm khung (như con trỏ chọn đối tượng của Excel) */
  const pickStart = (e: React.MouseEvent<HTMLDivElement>) => {
    if (e.button !== 0) return;
    e.preventDefault(); e.stopPropagation();
    const host = e.currentTarget.parentElement as HTMLElement; const z = zoom / 100;
    const pt = (ev: { clientX: number; clientY: number }) => { const b = host.getBoundingClientRect(); return { x: (ev.clientX - b.left) / z, y: (ev.clientY - b.top) / z }; };
    const p0 = pt(e); let box = { x0: p0.x, y0: p0.y, x1: p0.x, y1: p0.y };
    setObjBox(box);
    const mm = (ev: MouseEvent) => { const q = pt(ev); box = { ...box, x1: q.x, y1: q.y }; setObjBox(box); };
    const up = () => {
      window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up);
      setObjBox(null);
      const L = Math.min(box.x0, box.x1), R = Math.max(box.x0, box.x1), T = Math.min(box.y0, box.y1), B = Math.max(box.y0, box.y1);
      const hit = objKeys().filter((k) => { const r = objRect(k); return !!r && (R - L < 3 && B - T < 3 ? L >= r.x && L <= r.x + r.w && T >= r.y && T <= r.y + r.h : r.x < R && r.x + r.w > L && r.y < B && r.y + r.h > T); });
      selectObjs(hit);
      gridRef.current?.focus({ preventScroll: true });
    };
    window.addEventListener('mousemove', mm); window.addEventListener('mouseup', up);
  };
  // Esc thoát chế độ Chọn đối tượng dù tiêu điểm đang ở đâu (như Excel)
  useEffect(() => {
    if (!pickObj) return;
    const k = (e: KeyboardEvent) => { if (e.key === 'Escape' && !document.querySelector('.pop-menu, .dlg')) { setPickObj(false); setObjMulti(null); } };
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  }, [pickObj]);
  const objName = (key: string, i: number): string => key[0] === 'c' ? sheet.charts?.[+key.slice(1)]?.name || sheet.charts?.[+key.slice(1)]?.spec.title || `Biểu đồ ${i}` : (() => { const p = sheet.pics?.find((q) => q.id === key.slice(1)); return p?.name || (p?.raw ? p.label : '') || `Ảnh ${i}`; })();
  const setObjProp = (key: string, patch: { name?: string; hidden?: boolean }) => setSheet((S) => {
    if (key[0] === 'c') { const i = +key.slice(1); if (S.charts?.[i]) S.charts = S.charts.map((ch, k) => (k === i ? { ...ch, ...patch } : ch)); }
    else S.pics = S.pics?.map((q) => (q.id === key.slice(1) ? { ...q, ...patch } : q));
  }, false);
  /** Đưa lên/xuống một lớp trong Ngăn Chọn (trong cùng loại: ảnh/hình nằm trên biểu đồ) */
  const moveLayer = (key: string, dir: 1 | -1) => setSheet((S) => {
    const arr = (key[0] === 'c' ? S.charts : S.pics) as unknown[] | undefined; if (!arr) return;
    const i = key[0] === 'c' ? +key.slice(1) : S.pics!.findIndex((q) => q.id === key.slice(1)); const j = i + dir;
    if (i < 0 || j < 0 || j >= arr.length) return;
    const next = arr.slice(); [next[i], next[j]] = [next[j], next[i]];
    if (key[0] === 'c') { S.charts = next as typeof S.charts; setSelChart(j); } else S.pics = next as typeof S.pics;
  }, false);
  const commentsPane = cmtPane ? (
    <CommentsPane items={cmtList} cur={curAddr} canNew={!curCell?.note && !curCell?.cmt} opsOf={cmtOps} newAt={cmtNew}
      onGo={(a) => { const q = parseAddr(a)!; goTo(q[0], q[1]); }} onNew={() => newComment()} onClose={() => { setCmtPane(false); setCmtNew(null); }} onCancelNew={() => setCmtNew(null)} />
  ) : null;
  const selectionPane = (() => {
    if (!selPane) return null;
    // lớp trên cùng trước: ảnh/hình (vẽ sau) rồi biểu đồ
    const keys = [...(sheet.pics ?? []).map((p) => 'p' + p.id).reverse(), ...(sheet.charts ?? []).map((_, i) => 'c' + i).reverse()];
    const isOn = (k: string) => objMulti?.includes(k) || (k[0] === 'c' ? selChart === +k.slice(1) : selPic === k.slice(1));
    const hiddenOf = (k: string) => (k[0] === 'c' ? sheet.charts?.[+k.slice(1)]?.hidden : sheet.pics?.find((q) => q.id === k.slice(1))?.hidden);
    const all = (hidden: boolean) => setSheet((S) => { S.charts = S.charts?.map((ch) => ({ ...ch, hidden })); S.pics = S.pics?.map((q) => ({ ...q, hidden })); }, false);
    const one = keys.length === 1 || (!objMulti && keys.some(isOn)) ? keys.find(isOn) : undefined;
    return (
      <aside className="pane right sel-pane" aria-label="Ngăn Chọn">
        <div className="pane-h fx-h">Ngăn Chọn <span>
          <button className="link-btn" onClick={() => all(false)}>Hiện tất cả</button> <button className="link-btn" onClick={() => all(true)}>Ẩn tất cả</button>
          <button className="icon-btn" title="Đưa lên một lớp" disabled={!one} onClick={() => one && moveLayer(one, 1)}><ChevronUp size={14} /></button>
          <button className="icon-btn" title="Đưa xuống một lớp" disabled={!one} onClick={() => one && moveLayer(one, -1)}><ChevronDown size={14} /></button>
          <button className="icon-btn" title="Đóng" onClick={() => setSelPane(false)}><XIcon size={14} /></button></span></div>
        <div className="muted small" style={{ margin: '2px 0 6px' }}>Hình trên trang tính này</div>
        {keys.map((k, i) => (
          <div key={k} className={'sel-item' + (isOn(k) ? ' on' : '') + (hiddenOf(k) ? ' off' : '')} onClick={(e) => { if (e.ctrlKey || e.metaKey || e.shiftKey) toggleObj(k); else selectObjs([k]); }}>
            <input value={objName(k, keys.length - i)} aria-label="Tên đối tượng" onChange={(e) => setObjProp(k, { name: e.target.value })} onClick={(e) => e.stopPropagation()} />
            <button className="icon-btn" title={hiddenOf(k) ? 'Hiện' : 'Ẩn'} aria-label={(hiddenOf(k) ? 'Hiện ' : 'Ẩn ') + objName(k, keys.length - i)} onClick={(e) => { e.stopPropagation(); setObjProp(k, { hidden: !hiddenOf(k) }); }}>{hiddenOf(k) ? <EyeOff size={13} /> : <Eye size={13} />}</button>
          </div>
        ))}
        {!keys.length && <div className="muted small">Trang tính này chưa có ảnh, biểu đồ hay hình vẽ.</div>}
        <div className="muted small" style={{ marginTop: 8 }}>Bấm để chọn, Ctrl+bấm để chọn thêm; đổi tên trực tiếp; biểu tượng mắt để ẩn/hiện (đối tượng ẩn không in, vẫn lưu vào XLSX).</div>
      </aside>
    );
  })();
  const goSpecial = (kind: GsKind, o: GsOpts = {}) => {
    setDialog(null);
    if (kind === 'region') return selectRect(currentRegion(act[0], act[1]));
    if (kind === 'last') { const x = cellsExtent(sheet.cells).all; const p: [number, number] = [Math.max(0, x[0]), Math.max(0, x[1])]; reveal.current = true; setMarks(null); setExtra([]); setAnchor(p); setFocus(p); return; }
    if (kind === 'objects') { const keys = objKeys(); if (!keys.length) return notify('Không tìm thấy đối tượng nào.'); selectObjs(keys); return notify(`Đã chọn ${keys.length} đối tượng. Delete để xóa, Esc để bỏ chọn.`); }
    if (kind === 'array') {
      // công thức mảng {=…} chứa ô đang chọn: chọn trọn vùng kết quả như Ctrl+/ của Excel
      for (const a in sheet.cells) { const m = sheet.cells[a].arr, q = m && parseAddr(a); if (m && q && act[0] >= q[0] && act[0] < q[0] + m.r && act[1] >= q[1] && act[1] < q[1] + m.c) { setExtra([]); return selectRect({ r0: q[0], c0: q[1], r1: q[0] + m.r - 1, c1: q[1] + m.c - 1 }); } }
      return notify('Không tìm thấy ô nào.');
    }
    const multi = r1 > r0 || c1 > c0 || extra.length > 0;
    const usedR: Rect = { r0: 0, c0: 0, r1: Math.max(0, used.rows - 1), c1: Math.max(0, used.cols - 1) };
    let scope: Rect = multi ? { r0: selRect.r0, c0: selRect.c0, r1: Math.min(selRect.r1, usedR.r1), c1: Math.min(selRect.c1, usedR.c1) } : usedR;
    if ((kind === 'rowdiff' || kind === 'coldiff') && !multi) scope = currentRegion(act[0], act[1]);
    const value = (a: string) => { try { return getValue(bookApi, active, a); } catch (err) { return { err: String((err as Error).message || '#VALUE!') }; } };
    const res = specialCells(kind, o, { sd: sheet, scope, active: act, sel: [selRect, ...extra], value, hiddenRow: (r) => hiddenRows.has(r), hiddenCol: (c) => colW(c) === 0 });
    if (!res.length) { setMarks(null); return notify('Không tìm thấy ô nào.'); }
    const p0 = parseAddr(res[0])!;
    reveal.current = true; setExtra([]); setAnchor(p0); setFocus(p0); setMarks(res.length > 1 ? new Set(res) : null);
    notify(`Đã chọn ${res.length.toLocaleString('vi-VN')} ô. Gõ giá trị rồi Ctrl+Enter để điền vào tất cả, hoặc định dạng/xóa như vùng chọn thường.`);
  };
  /* ---------- truy vết công thức ---------- */
  /** nhãn ngắn của vùng: ô, dải ô; trang khác thì kèm tên trang */
  const boxRef = (x: TraceBox) => (x.s === active ? '' : qName(book[x.s].name) + '!') + addr(x.r0, x.c0) + (x.r1 > x.r0 || x.c1 > x.c0 ? ':' + addr(x.r1, x.c1) : '');
  const tracePre = () => {
    const f = curCell?.v ?? '';
    if (!f.startsWith('=')) return notify('Ô đang chọn không chứa công thức.');
    const boxes = rangesOf(f, bookApi, active, curAddr), far = boxes.filter((x) => x.s !== active);
    if (!boxes.length) { setTrace(null); return notify('Công thức không tham chiếu ô nào.'); }
    setTrace({ kind: 'pre', sheet: active, from: curAddr, boxes });
    notify(`${curAddr} lấy dữ liệu từ ${boxes.slice(0, 6).map(boxRef).join('; ')}${boxes.length > 6 ? '…' : ''}.${far.length ? ' Biểu tượng bảng là ô ở trang tính khác: bấm vào để đi tới.' : ''}`);
  };
  const traceDep = () => {
    const [r, c] = act, boxes: TraceBox[] = [];
    // công thức chép dọc cột có cùng nội dung vẫn phải xét từng ô, nhưng chỉ tách từ tố khi có nhắc tới trang này hoặc dùng tên vùng
    book.forEach((S, si) => {
      for (const a in S.cells) {
        const v = S.cells[a].v; if (!v.startsWith('=')) continue;
        if (rangesOf(v, bookApi, si, a).some((x) => x.s === active && r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1)) { const p = parseAddr(a)!; boxes.push({ s: si, r0: p[0], c0: p[1], r1: p[0], c1: p[1] }); }
      }
    });
    if (!boxes.length) { setTrace(null); return notify(`Không có ô nào dùng ${curAddr}.`); }
    setTrace({ kind: 'dep', sheet: active, from: curAddr, boxes });
    notify(`${boxes.length.toLocaleString('vi-VN')} ô đang dùng ${curAddr}: ${boxes.slice(0, 6).map(boxRef).join('; ')}${boxes.length > 6 ? '…' : ''}.${boxes.some((x) => x.s !== active) ? ' Bấm biểu tượng bảng để đi tới ô ở trang tính khác.' : ''}`);
  };

  /* ---------- gộp ô, viền ---------- */
  const mergeOf = (r: number, c: number) => sheet.merges?.find((m) => inRect(r, c, m));
  /** Như Excel: vùng chọn nằm trong một ô gộp → nút Gộp & căn giữa sáng (đang bật), bấm lại là bỏ gộp */
  const selInMerge = (sheet.merges ?? []).some((m) => r0 >= m.r0 && r1 <= m.r1 && c0 >= m.c0 && c1 <= m.c1);
  /* Gộp, bỏ gộp không đổi chiều cao hàng (Excel): ô Xuống dòng vừa tách ra nằm trong một cột hẹp, hàng chưa đặt chiều cao sẽ tự
     cao vọt lên theo chữ và đẩy cả bảng. Giữ đúng chiều cao đang thấy; hàng vẫn là hàng tự giãn (autoRows) nên sửa chữ thì tính lại. */
  const seenRowH = (ms: Rect[]): Map<number, number> => {
    const out = new Map<number, number>(), z = zoom / 100;
    for (const m of ms) for (let r = m.r0; r <= Math.min(m.r1, m.r0 + 2000); r++) {
      if (out.has(r) || sheet.rowH?.[r] !== undefined || hiddenRows.has(r)) continue;
      let grow = false; for (let c = m.c0; c <= Math.min(m.c1, m.c0 + 60) && !grow; c++) { const s = sheet.cells[addr(r, c)]?.s; grow = !!(s?.wrap || s?.rot || s?.align === 'justify' || s?.align === 'dist'); }
      if (!grow) continue;
      const tr = tableRef.current?.querySelector(`tr[data-r="${r}"]`);
      // đang phóng khác 100 %: chiều cao trên màn hình tròn theo điểm ảnh của mức phóng, ghi vào tệp thì hàng đổi thật → tính theo số dòng ở 100 %
      if (z !== 1) { let h = rowH(r); for (let c = 0; c < COLS && c < 400; c++) { const a = addr(r, c), q = sheet.cells[a], mg = mergeOf(r, c); if (!q?.v || (mg && (mg.r0 !== r || mg.c0 !== c || mg.r1 !== r))) continue; const d = show(active, a, q.s?.fmt); if (d.text) h = Math.max(h, q.s?.rot ? 0 : Math.ceil(zCount(q.s, d, c, mg) * lineBox(q.s, dfont) + 1)); } out.set(r, h); continue; }
      out.set(r, tr ? Math.max(rowH(r), Math.round(tr.getBoundingClientRect().height / z)) : rowH(r));
    }
    return out;
  };
  const keepRowH = (s: SheetData, hs: Map<number, number>) => { if (!hs.size) return; s.rowH = { ...(s.rowH ?? {}) }; hs.forEach((h, r) => { if (s.rowH![r] === undefined) { s.rowH![r] = h; markAuto(s, r); } }); };
  const doMerge = (kind: 'center' | 'across' | 'merge' | 'unmerge') => () => {
    if (kind === 'unmerge') {
      const gone = (m: Rect) => (m.r0 >= r0 && m.r1 <= r1 && m.c0 >= c0 && m.c1 <= c1) || inRect(act[0], act[1], m);
      const hs = seenRowH((sheet.merges ?? []).filter(gone));
      return setSheet((s) => { keepRowH(s, hs); s.merges = (s.merges ?? []).filter((m) => !gone(m)); });
    }
    if (r0 === r1 && c0 === c1) return notify('Chọn từ 2 ô trở lên để gộp.');
    const hs = seenRowH([selRect]);
    const rects: Rect[] = kind === 'across' ? Array.from({ length: r1 - r0 + 1 }, (_, i) => ({ r0: r0 + i, r1: r0 + i, c0, c1 })) : [selRect];
    commit((b) => {
      targets().forEach((si) => {
        const S = b[si];
        keepRowH(S, hs);
        S.merges = (S.merges ?? []).filter((m) => !rects.some((x) => !(m.r1 < x.r0 || m.r0 > x.r1 || m.c1 < x.c0 || m.c0 > x.c1)));
        rects.forEach((x) => {
          for (let r = x.r0; r <= x.r1; r++) for (let c = x.c0; c <= x.c1; c++) if ((r !== x.r0 || c !== x.c0) && S.cells[addr(r, c)]) S.cells[addr(r, c)].v = '';
          S.merges!.push(x);
          if (kind === 'center') { const a = addr(x.r0, x.c0); S.cells[a] = { ...(S.cells[a] ?? { v: '' }), s: { ...(S.cells[a]?.s ?? {}), align: 'center', valign: 'middle' } }; }
        });
      });
      return b;
    });
  };
  /* Menu Viền như Excel: viền đặt từ menu dùng màu đường đang chọn (Màu đường ▸; mặc định Tự động = đen);
     "Viền ngoài đậm"/"Viền dưới đậm" là nét vừa (medium) như Excel */
  type BKind = 'all' | 'outside' | 'thick' | 'none' | 'bottom' | 'top' | 'left' | 'right' | 'dbottom' | 'thickBottom' | 'topBottom' | 'topThickBottom' | 'topDoubleBottom';
  const borders = (kind: BKind) => () =>
    styleSel((s, r, c, { r0, r1, c0, c1 }) => {
      const n = { ...s };
      const put = (side: 'bt' | 'bb' | 'bl' | 'br', k: BorderK) => { n[side] = k; const ck = (side + 'C') as 'btC'; if (bdColor) n[ck] = bdColor; else delete n[ck]; };
      if (kind === 'none') { delete n.bt; delete n.bb; delete n.bl; delete n.br; delete n.btC; delete n.bbC; delete n.blC; delete n.brC; return n; }
      if (kind === 'all') { put('bt', 'thin'); put('bb', 'thin'); put('bl', 'thin'); put('br', 'thin'); return n; }
      const top = r === r0, bot = r === r1, lef = c === c0, rig = c === c1;
      const box = (k: BorderK) => { if (top) put('bt', k); if (bot) put('bb', k); if (lef) put('bl', k); if (rig) put('br', k); };
      switch (kind) {
        case 'outside': box('thin'); break;
        case 'thick': box('medium'); break;
        case 'top': if (top) put('bt', 'thin'); break;
        case 'bottom': if (bot) put('bb', 'thin'); break;
        case 'left': if (lef) put('bl', 'thin'); break;
        case 'right': if (rig) put('br', 'thin'); break;
        case 'dbottom': if (bot) put('bb', 'double'); break;
        case 'thickBottom': if (bot) put('bb', 'medium'); break;
        case 'topBottom': if (top) put('bt', 'thin'); if (bot) put('bb', 'thin'); break;
        case 'topThickBottom': if (top) put('bt', 'thin'); if (bot) put('bb', 'medium'); break;
        case 'topDoubleBottom': if (top) put('bt', 'thin'); if (bot) put('bb', 'double'); break;
      }
      return n;
    });
  /** Vẽ viền / Vẽ lưới viền / Xóa viền (như Excel): kéo qua vùng ô hoặc bấm gần cạnh một ô */
  const drawBorderRect = (rc: Rect, mode: 'border' | 'grid' | 'erase', edge?: 'bt' | 'bb' | 'bl' | 'br') => {
    const ln: BorderK = bdStyle;
    commit((b) => {
      const S = b[active];
      const edit = (r: number, c: number, fn: (st: Style) => void) => { if (r < 0 || c < 0) return; const a = addr(r, c); const x = S.cells[a] ?? { v: '' }; const st = { ...(x.s ?? {}) }; fn(st); if (!S.cells[a] && !Object.keys(st).length) return; x.s = st; if (!Object.keys(st).length) delete x.s; S.cells[a] = x; };
      const put = (st: Style, side: 'bt' | 'bb' | 'bl' | 'br') => { st[side] = ln; const ck = (side + 'C') as 'btC'; if (bdColor) st[ck] = bdColor; else delete st[ck]; };
      const del = (st: Style, side: 'bt' | 'bb' | 'bl' | 'br') => { delete st[side]; delete st[(side + 'C') as 'btC']; };
      const opp = { bt: 'bb', bb: 'bt', bl: 'br', br: 'bl' } as const;
      const nb = (r: number, c: number, side: 'bt' | 'bb' | 'bl' | 'br') => (side === 'bt' ? [r - 1, c] : side === 'bb' ? [r + 1, c] : side === 'bl' ? [r, c - 1] : [r, c + 1]) as [number, number];
      if (edge) {
        const [r, c] = [rc.r0, rc.c0];
        if (mode === 'erase') { edit(r, c, (st) => del(st, edge)); const [nr, nc] = nb(r, c, edge); edit(nr, nc, (st) => del(st, opp[edge])); }
        else { edit(r, c, (st) => put(st, edge)); const [nr, nc] = nb(r, c, edge); edit(nr, nc, (st) => del(st, opp[edge])); }
        return b;
      }
      for (let r = rc.r0; r <= rc.r1; r++) for (let c = rc.c0; c <= rc.c1; c++) edit(r, c, (st) => {
        if (mode === 'erase') { del(st, 'bt'); del(st, 'bb'); del(st, 'bl'); del(st, 'br'); delete st.dgU; delete st.dgD; delete st.dgC; return; }
        if (mode === 'grid' || r === rc.r0) put(st, 'bt'); if (mode === 'grid' || r === rc.r1) put(st, 'bb');
        if (mode === 'grid' || c === rc.c0) put(st, 'bl'); if (mode === 'grid' || c === rc.c1) put(st, 'br');
      });
      // cạnh chung với ô bên ngoài vùng: bỏ viền đối diện của ô kề (để thấy đúng viền vừa vẽ / đã xóa)
      for (let c = rc.c0; c <= rc.c1; c++) { edit(rc.r0 - 1, c, (st) => del(st, 'bb')); edit(rc.r1 + 1, c, (st) => del(st, 'bt')); }
      for (let r = rc.r0; r <= rc.r1; r++) { edit(r, rc.c0 - 1, (st) => del(st, 'br')); edit(r, rc.c1 + 1, (st) => del(st, 'bl')); }
      return b;
    });
  };
  const bdDown = (e: React.MouseEvent, r: number, c: number) => {
    if (!drawBd) return false;
    e.preventDefault(); e.stopPropagation();
    const x0 = e.clientX, y0 = e.clientY, td = e.currentTarget as HTMLElement;
    let end: [number, number] = [r, c];
    setBdDrag({ r0: r, c0: c, r1: r, c1: c });
    const mm = (ev: MouseEvent) => {
      const el = (document.elementFromPoint(ev.clientX, ev.clientY) as HTMLElement | null)?.closest('td[data-a]') as HTMLElement | null;
      const p = el ? parseAddr(el.dataset.a!) : null; if (!p) return;
      end = [p[0], p[1]];
      setBdDrag({ r0: Math.min(r, p[0]), c0: Math.min(c, p[1]), r1: Math.max(r, p[0]), c1: Math.max(c, p[1]) });
    };
    const up = (ev: MouseEvent) => {
      window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up);
      setBdDrag(null);
      const moved = Math.abs(ev.clientX - x0) > 4 || Math.abs(ev.clientY - y0) > 4;
      if (!moved || (end[0] === r && end[1] === c && drawBd !== 'grid' && drawBd !== 'erase')) {
        // bấm: cạnh gần nhất của ô (Vẽ lưới viền: cả 4 cạnh)
        if (drawBd === 'grid' && !moved) return drawBorderRect({ r0: r, c0: c, r1: r, c1: c }, 'grid');
        const bx = td.getBoundingClientRect();
        const d = [['bt', y0 - bx.top], ['bb', bx.bottom - y0], ['bl', x0 - bx.left], ['br', bx.right - x0]] as const;
        const near = [...d].sort((a2, b2) => a2[1] - b2[1])[0][0];
        return drawBorderRect({ r0: r, c0: c, r1: r, c1: c }, drawBd, near);
      }
      drawBorderRect({ r0: Math.min(r, end[0]), c0: Math.min(c, end[1]), r1: Math.max(r, end[0]), c1: Math.max(c, end[1]) }, drawBd);
    };
    window.addEventListener('mousemove', mm); window.addEventListener('mouseup', up);
    return true;
  };

  /* ---------- hộp thoại Định dạng ô (Ctrl+1) ---------- */
  /** trạng thái viền của vùng chọn: ngoài/trong/chéo – đồng nhất thì là đường đó, khác nhau thì 'mixed' (xám như Excel) */
  const selBorders = (): BorderInit => {
    const at = (r: number, c: number) => (r < 0 || c < 0 ? undefined : sheet.cells[addr(r, c)]?.s);
    const ln = (k?: BorderK, col?: string): Line => (k ? { k, ...(col ? { c: col } : {}) } : null);
    const same = (a: Line, b: Line) => (!a && !b) || (!!a && !!b && a.k === b.k && (a.c ?? '') === (b.c ?? ''));
    const agg = (list: Line[]): Line | 'mixed' => { if (!list.length) return null; for (const x of list) if (!same(x, list[0])) return 'mixed'; return list[0]; };
    if ((r1 - r0 + 1) * (c1 - c0 + 1) > 20000) {
      const any = Object.entries(sheet.cells).some(([a, x]) => { const p = parseAddr(a); const st = x.s; return !!p && inRect(p[0], p[1], selRect) && !!(st?.bt || st?.bb || st?.bl || st?.br || st?.dgU || st?.dgD); });
      const v = any ? ('mixed' as const) : null;
      return { top: v, bottom: v, left: v, right: v, insideH: v, insideV: v, diagUp: v, diagDown: v };
    }
    const own = (r: number, c: number, k: 'bt' | 'bb' | 'bl' | 'br', nr: number, nc: number, nk: 'bt' | 'bb' | 'bl' | 'br'): Line => {
      const s0 = at(r, c), s1 = at(nr, nc);
      return s0?.[k] ? ln(s0[k], s0[(k + 'C') as 'btC']) : s1?.[nk] ? ln(s1[nk], s1[(nk + 'C') as 'btC']) : null;
    };
    const top: Line[] = [], bottom: Line[] = [], left: Line[] = [], right: Line[] = [], inH: Line[] = [], inV: Line[] = [], dU: Line[] = [], dD: Line[] = [];
    for (let c = c0; c <= c1; c++) { top.push(own(r0, c, 'bt', r0 - 1, c, 'bb')); bottom.push(own(r1, c, 'bb', r1 + 1, c, 'bt')); }
    for (let r = r0; r <= r1; r++) { left.push(own(r, c0, 'bl', r, c0 - 1, 'br')); right.push(own(r, c1, 'br', r, c1 + 1, 'bl')); }
    for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) {
      if (r < r1) inH.push(own(r, c, 'bb', r + 1, c, 'bt'));
      if (c < c1) inV.push(own(r, c, 'br', r, c + 1, 'bl'));
      const st = at(r, c); dU.push(ln(st?.dgU, st?.dgC)); dD.push(ln(st?.dgD, st?.dgC));
    }
    return { top: agg(top), bottom: agg(bottom), left: agg(left), right: agg(right), insideH: agg(inH), insideV: agg(inV), diagUp: agg(dU), diagDown: agg(dD) };
  };
  /** mã định dạng tùy chỉnh đang dùng trong sổ (danh sách Tùy chỉnh) */
  const usedNumCodes = (): string[] => {
    const out = new Set<string>();
    for (const S of book) { let n = 0; for (const a in S.cells) { const f = S.cells[a].s?.fmt; if (f) out.add(codeFromFmt(f)); if (++n > 300000) break; } }
    out.delete('General');
    return Array.from(out);
  };
  const lastFmtTab = useRef<FmtTab>('num');
  const openFormat = (t?: FmtTab) => {
    const tab = t ?? lastFmtTab.current;
    lastFmtTab.current = tab;
    // ô hiện hành của Excel = ô bắt đầu vùng chọn (anchor): hộp thoại hiện định dạng và giá trị mẫu của ô đó
    const mg = mergeOf(anchor[0], anchor[1]);
    const ar = mg ? mg.r0 : anchor[0], ac = mg ? mg.c0 : anchor[1];
    const v = sheet.cells[addr(ar, ac)]?.v ? safeVal(ar, ac) : undefined;
    setFmtInit({ tab, style: sheet.cells[addr(ar, ac)]?.s ?? {}, borders: selBorders(), used: usedNumCodes(), sample: v, merged: !!mg || !!sheet.merges?.some((m) => m.r0 >= r0 && m.r1 <= r1 && m.c0 >= c0 && m.c1 <= c1) });
    setDialog('format');
  };
  /** áp kết quả hộp thoại lên vùng chọn trong MỘT bước Hoàn tác: thuộc tính đã đổi, viền ngoài/trong/chéo, gộp ô */
  const applyFormat = (res: FormatResult) => {
    const keys = res.dirty, bd = res.borders, bpos = Object.keys(bd) as BorderPos[];
    if (!keys.length && !bpos.length && res.merge === undefined) return;
    type Side = 'bt' | 'bb' | 'bl' | 'br';
    const setSide = (st: Style, side: Side, l: Line) => { const ck = (side + 'C') as 'btC'; if (l) { st[side] = l.k; if (l.c) st[ck] = l.c; else delete st[ck]; } else { delete st[side]; delete st[ck]; } };
    const clearSide = (S: SheetData, r: number, c: number, side: Side) => {
      if (r < 0 || c < 0) return;
      const a = addr(r, c), x = S.cells[a]; if (!x?.s?.[side]) return;
      const ns = { ...x.s }; delete ns[side]; delete ns[(side + 'C') as 'btC']; x.s = ns; S.cells[a] = x;
    };
    const opp: Record<Side, Side> = { bt: 'bb', bb: 'bt', bl: 'br', br: 'bl' };
    commit((b) => {
      const grow = new Map<SheetData, Set<number>>();
      forSel(b, (S, a, r, c, area) => {
        const cell = S.cells[a] ?? { v: '' };
        const fmt0 = cell.s?.fmt;
        const ns: Style = { ...(cell.s ?? {}) };
        for (const k of keys) { const v = res.style[k]; if (v === undefined) delete ns[k]; else (ns as Record<string, unknown>)[k] = v; }
        const edge = (side: Side, l: Line, nr: number, nc: number, outer: boolean) => { setSide(ns, side, l); if (outer) clearSide(S, nr, nc, opp[side]); };
        for (const pos of bpos) {
          const l = bd[pos] ?? null;
          if (pos === 'top' && r === area.r0) edge('bt', l, r - 1, c, true);
          if (pos === 'bottom' && r === area.r1) edge('bb', l, r + 1, c, true);
          if (pos === 'left' && c === area.c0) edge('bl', l, r, c - 1, true);
          if (pos === 'right' && c === area.c1) edge('br', l, r, c + 1, true);
          if (pos === 'insideH') { if (r < area.r1) setSide(ns, 'bb', l); if (r > area.r0) setSide(ns, 'bt', l); }
          if (pos === 'insideV') { if (c < area.c1) setSide(ns, 'br', l); if (c > area.c0) setSide(ns, 'bl', l); }
          if (pos === 'diagUp' || pos === 'diagDown') { const k = pos === 'diagUp' ? 'dgU' : 'dgD'; if (l) { ns[k] = l.k; if (l.c) ns.dgC = l.c; else delete ns.dgC; } else delete ns[k]; }
        }
        if (!ns.dgU && !ns.dgD) delete ns.dgC;
        if (!S.cells[a] && !Object.keys(ns).length) return;
        cell.s = ns; if (!Object.keys(ns).length) delete cell.s;
        S.cells[a] = cell;
        if (cell.v && cell.s?.fmt !== fmt0) { let g = grow.get(S); if (!g) grow.set(S, (g = new Set())); g.add(c); }
      });
      if (res.merge !== undefined) targets().forEach((si) => {
        const S = b[si];
        const hit = (m: Rect) => !(m.r1 < r0 || m.r0 > r1 || m.c1 < c0 || m.c0 > c1);
        S.merges = (S.merges ?? []).filter((m) => !hit(m));
        if (res.merge && (r1 > r0 || c1 > c0)) {
          for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) if ((r !== r0 || c !== c0) && S.cells[addr(r, c)]?.v) { const x = S.cells[addr(r, c)]; x.v = ''; S.cells[addr(r, c)] = x; }
          S.merges.push({ r0, c0, r1, c1 });
        }
      });
      growFmtCols(grow);
      return b;
    });
    // đổi xuống dòng, cỡ/phông chữ, hướng chữ: chiều cao hàng tự vừa như Excel
    if (keys.some((k) => k === 'wrap' || k === 'rot' || k === 'size' || k === 'font' || k === 'va')) setTimeout(refitSel, 0);
  };
  /** Xóa mã tùy chỉnh (nút Xóa ở nhóm Tùy chỉnh): các ô dùng mã đó trở về Chung như Excel */
  const deleteNumCode = (code: string) => {
    const f = fmtFromCode(code); if (!f) return;
    commit((b) => { b.forEach((S) => { for (const a of Object.keys(S.cells)) { const x = S.cells[a]; if (x.s?.fmt === f) { const { fmt: _f, ...rest } = x.s; x.s = rest; S.cells[a] = x; } } }); return b; }, 'any');
  };

  /* ---------- định dạng có điều kiện (như Excel: quy tắc đầu danh sách ưu tiên cao nhất) ---------- */
  const cfCtx: CfCtx = useMemo(() => cfContext(bookApi, active, sheet.cells), [sheet.cells, bookApi, active]);
  const cfRules = useMemo(() => (cfPreview ? [cfPreview, ...(sheet.cf ?? [])] : sheet.cf ?? []), [sheet.cf, cfPreview]);
  const cfPrep = useMemo(() => (cfRules.length ? prepareCf(cfRules, cfCtx) : []), [cfRules, cfCtx]);
  const cfCell = (r: number, c: number) => (cfPrep.length ? cfAt(cfPrep, r, c, cfCtx) : null);
  /** vùng áp dụng: vùng đang chọn (như Excel) */
  const cfArea = (): Rect => ({ ...selRect });
  /** thêm quy tắc lên đầu danh sách (ưu tiên cao nhất, như Excel) */
  const addCfRule = (x: Partial<CF> & { type: CF['type'] }) => { setSheet((s) => (s.cf = [{ ...cfArea(), ...x } as CF, ...(s.cf ?? [])])); setCfPreview(null); };
  const previewCf = (x: (Partial<CF> & { type: CF['type'] }) | null) => setCfPreview(x ? ({ ...cfArea(), ...x } as CF) : null);
  const openCfQuick = (q: QuickKind) => {
    // giá trị gợi ý như Excel: trung bình vùng chọn (Lớn hơn/Nhỏ hơn), khoảng 25%–75% (Nằm giữa), giá trị ô hiện hành (Bằng/Văn bản)
    const nums: number[] = [];
    const ex = cfCtx.extent;
    for (let r = r0; r <= Math.min(r1, ex[0]) && nums.length < 100000; r++) for (let c = c0; c <= Math.min(c1, ex[1]); c++) { const v = safeVal(r, c); if (typeof v === 'number') nums.push(v); }
    nums.sort((a, b) => a - b);
    const round = (v: number) => String(Math.round(v * 100) / 100);
    const pct = (t: number) => (nums.length ? round(nums[Math.floor((nums.length - 1) * t)]) : '');
    const cur = safeVal(act[0], act[1]);
    const init = q === 'gt' || q === 'lt' ? { a: nums.length ? round(nums.reduce((x, y) => x + y, 0) / nums.length) : '' }
      : q === 'between' ? { a: pct(0.25), b: pct(0.75) }
        : q === 'eq' ? { a: cur === '' ? '' : String(cur) } : q === 'text' ? { text: typeof cur === 'string' ? cur : '' } : {};
    setCfDlg({ k: 'quick', q, init });
  };
  /** menu Định dạng có điều kiện như Excel (Trang đầu › Kiểu): menu con, thư viện có xem trước trực tiếp khi rê chuột */
  const cfMenu = (): MenuItem[] => {
    const gal = (label: string, preview: JSX.Element, rule: Partial<CF> & { type: CF['type'] }): MenuItem => ({ label, compact: true, preview, hover: (on) => previewCf(on ? rule : null), onClick: () => addCfRule(rule) });
    const touchSel = (sheet.cf ?? []).some((x) => ruleTouches(x, selRect));
    const tbl = tableOver(sheet, selRect);
    const pvBox = sheet.pivots?.find((q) => q.out && act[0] >= q.out.r0 && act[0] <= q.out.r1 && act[1] >= q.out.c0 && act[1] <= q.out.c1)?.out;
    return [
      { label: 'Quy tắc tô sáng ô', icon: MI.cfGt, sub: () => [
        { label: 'Lớn hơn…', icon: MI.cfGt, onClick: () => openCfQuick('gt') },
        { label: 'Nhỏ hơn…', icon: MI.cfLt, onClick: () => openCfQuick('lt') },
        { label: 'Nằm giữa…', icon: MI.cfBetween, onClick: () => openCfQuick('between') },
        { label: 'Bằng…', icon: MI.cfEq, onClick: () => openCfQuick('eq') },
        { label: 'Văn bản có chứa…', icon: MI.cfText, onClick: () => openCfQuick('text') },
        { label: 'Ngày xảy ra…', icon: MI.cfDate, onClick: () => openCfQuick('date') },
        { label: 'Giá trị trùng lặp…', icon: MI.cfDup, onClick: () => openCfQuick('dup') },
        { sep: true },
        { label: 'Quy tắc khác…', icon: MI.cfMore, onClick: () => setCfDlg({ k: 'rule', rule: { ...cfArea(), type: 'between', a: '', b: '', fmt: undefined } }) },
      ] },
      { label: 'Quy tắc trên/dưới', icon: MI.cfTopBottom, sub: () => [
        { label: '10 mục đầu…', icon: MI.cfTop10, onClick: () => openCfQuick('top') },
        { label: '10% đầu…', icon: MI.cfTopPct, onClick: () => openCfQuick('topPct') },
        { label: '10 mục cuối…', icon: MI.cfBot10, onClick: () => openCfQuick('bottom') },
        { label: '10% cuối…', icon: MI.cfBotPct, onClick: () => openCfQuick('bottomPct') },
        { label: 'Trên trung bình…', icon: MI.cfAbove, onClick: () => openCfQuick('above') },
        { label: 'Dưới trung bình…', icon: MI.cfBelow, onClick: () => openCfQuick('below') },
        { sep: true },
        { label: 'Quy tắc khác…', icon: MI.cfMore, onClick: () => setCfDlg({ k: 'rule', rule: { ...cfArea(), type: 'top', rank: 10 } }) },
      ] },
      { sep: true },
      { label: 'Thanh dữ liệu', icon: MI.cfBar, subCols: 3, sub: () => [
        { header: true, label: 'Tô chuyển sắc' },
        ...BAR_COLORS.map(([c, n]) => gal(`Thanh dữ liệu ${n.toLowerCase()} – tô chuyển sắc`, <BarPreview color={c} solid={false} />, { type: 'bar', barColor: c })),
        { header: true, label: 'Tô đặc' },
        ...BAR_COLORS.map(([c, n]) => gal(`Thanh dữ liệu ${n.toLowerCase()} – tô đặc`, <BarPreview color={c} solid />, { type: 'bar', barColor: c, barSolid: true })),
        { sep: true },
        { label: 'Quy tắc khác…', icon: MI.cfMore, onClick: () => setCfDlg({ k: 'rule', rule: { ...cfArea(), type: 'bar', barColor: BAR_COLORS[0][0] } }) },
      ] },
      { label: 'Thang màu', icon: MI.cfScale, subCols: 4, sub: () => [
        ...SCALES.map((x) => gal(`Thang màu ${x.name}`, <ScalePreview colors={x.colors} />, { type: 'scale', colors: [...x.colors] })),
        { sep: true },
        { label: 'Quy tắc khác…', icon: MI.cfMore, onClick: () => setCfDlg({ k: 'rule', rule: { ...cfArea(), type: 'scale', colors: [...SCALES[0].colors] } }) },
      ] },
      { label: 'Bộ biểu tượng', icon: MI.cfIcons, subCols: 2, sub: () => [
        ...ICON_SETS.flatMap((g): MenuItem[] => [{ header: true, label: g.group }, ...g.sets.map((x) => gal(x.name, <IconsPreview set={x.id} />, { type: 'icons', iconSet: x.id }))]),
        { sep: true },
        { label: 'Quy tắc khác…', icon: MI.cfMore, onClick: () => setCfDlg({ k: 'rule', rule: { ...cfArea(), type: 'icons', iconSet: '3TrafficLights1' } }) },
      ] },
      { sep: true },
      { label: 'Quy tắc mới…', icon: MI.cfNew, onClick: () => setCfDlg({ k: 'rule' }) },
      { label: 'Xóa quy tắc', icon: MI.cfClear, sub: () => [
        { label: 'Xóa quy tắc khỏi ô đã chọn', icon: MI.cfClear, disabled: !touchSel, onClick: () => setSheet((s) => (s.cf = cfClearRect(s.cf ?? [], selRect))) },
        { label: 'Xóa quy tắc khỏi toàn bộ trang tính', icon: MI.cfClear, disabled: !sheet.cf?.length, onClick: () => setSheet((s) => (s.cf = [])) },
        { label: 'Xóa quy tắc khỏi bảng này', icon: MI.cfClear, disabled: !tbl || !(sheet.cf ?? []).some((x) => ruleTouches(x, tbl)), onClick: () => tbl && setSheet((s) => (s.cf = cfClearRect(s.cf ?? [], tbl))) },
        { label: 'Xóa quy tắc khỏi PivotTable này', icon: MI.cfClear, disabled: !pvBox || !(sheet.cf ?? []).some((x) => ruleTouches(x, pvBox)), onClick: () => pvBox && setSheet((s) => (s.cf = cfClearRect(s.cf ?? [], pvBox))) },
      ] },
      { label: 'Quản lý quy tắc…', icon: MI.cfManage, onClick: () => setCfDlg({ k: 'manage' }) },
    ];
  };

  /* ---------- bàn phím ---------- */
  /** lần đổi ô hiện hành kế tiếp do bàn phím/Đi tới → cuộn ô vào tầm nhìn (bấm tiêu đề cột/hàng thì không cuộn, như Excel) */
  const reveal = useRef(false);
  const revealAt = useRef<[number, number] | null>(null); // ô cần đưa vào tầm nhìn khi khác đầu di chuyển của vùng chọn (gõ vùng ở ô Tên)
  const [revealTick, setRevealTick] = useState(0);
  /** cột bắt đầu của chuỗi Tab: gõ xong một hàng bằng Tab rồi Enter thì về cột đầu của hàng dưới (như Excel) */
  const tabCol = useRef<number | null>(null);
  const move = (dr: number, dc: number, extend = false, keepTab = false) => {
    if (!keepTab) tabCol.current = null;
    reveal.current = true;
    // không giữ Shift: đi từ ô hiện hành (như Excel); giữ Shift: dời đầu di chuyển của vùng chọn
    let [r, c] = extend ? focus : act;
    if (prot && !prot.allow.includes('selectLockedCells')) {
      // chỉ chọn được ô không khóa: di chuyển tới ô không khóa kế tiếp (như biểu mẫu Excel được bảo vệ)
      const n = nextSelectable(act, dr < 0 || dc < 0); if (n) { setFocus(n); setAnchor(n); } return;
    }
    do { r = Math.max(0, Math.min(ROWS - 1, r + dr)); } while (dr && hiddenRows.has(r) && r > 0 && r < ROWS - 1);
    c = Math.max(0, Math.min(COLS - 1, c + dc));
    const n: [number, number] = [r, c];
    setFocus(n);
    if (!extend) { setAnchor(n); if (extra.length) setExtra([]); }
  };
  const goTo = (r: number, c: number, extend = false) => {
    reveal.current = true;
    const n: [number, number] = [Math.max(0, Math.min(ROWS - 1, r)), Math.max(0, Math.min(COLS - 1, c))];
    setFocus(n);
    if (!extend) { setAnchor(n); if (extra.length) setExtra([]); }
  };
  const jump = (dr: number, dc: number, extend: boolean) => {
    reveal.current = true;
    // Ctrl+mũi tên: tới mép vùng dữ liệu
    let [r, c] = extend ? focus : act;
    const filled = (rr: number, cc: number) => rr >= 0 && cc >= 0 && rr < ROWS && cc < COLS && has(rr, cc);
    const startFilled = filled(r, c) && filled(r + dr, c + dc);
    if (startFilled) while (filled(r + dr, c + dc)) { r += dr; c += dc; }
    else { do { r += dr; c += dc; } while (r > 0 && c > 0 && r < ROWS - 1 && c < COLS - 1 && !filled(r, c)); }
    r = Math.max(0, Math.min(ROWS - 1, r)); c = Math.max(0, Math.min(COLS - 1, c));
    setFocus([r, c]);
    if (!extend) { setAnchor([r, c]); if (extra.length) setExtra([]); }
  };
  const recalc = () => { if (calcMode === 'manual') { setFrozen(book); notify('Đã tính lại toàn bộ sổ làm việc (F9).'); } else notify('Đang ở chế độ tính tự động: kết quả luôn được cập nhật.'); };
  const openValid = (list: string[]) => {
    const td = document.querySelector('.doc-host.act .cells td.focus') as HTMLElement | null;
    const b = td?.getBoundingClientRect();
    setVpop({ x: b ? b.left : 200, y: b ? b.bottom : 200, list });
  };
  /** Alt+Enter (Windows), Option+Enter hoặc Ctrl+Option+Enter (Mac): xuống dòng trong ô như Excel */
  const insertLineBreak = (el: HTMLTextAreaElement) => {
    const a = el.selectionStart, z = el.selectionEnd;
    const v = el.value.slice(0, a) + '\n' + el.value.slice(z);
    if (!editing) startEdit(v); else setDraft(v);
    requestAnimationFrame(() => { if (el.value === v) el.selectionStart = el.selectionEnd = a + 1; });
  };
  /* ---------- Tự hoàn thành giá trị ô như Excel: chữ gõ khớp DUY NHẤT một mục chữ trong cùng cột (vùng dữ liệu liền kề trên/dưới)
     thì điền nốt phần còn lại và bôi chọn phần đó – gõ tiếp đè lên, Backspace bỏ, Enter nhận (viết hoa/thường theo mục có sẵn) ---------- */
  const acPend = useRef<[number, number] | null>(null);
  const acFull = useRef<string | null>(null);
  const cellComplete = (typed: string, r: number, c: number): string | null => {
    if (!typed.trim() || typed.startsWith('=') || /^[-+(]?[\d\s.,%₫$:/()]*$/.test(typed)) return null;
    const low = typed.toLowerCase(), found = new Map<string, string>();
    const look = (rr: number) => {
      const v = sheet.cells[addr(rr, c)]?.v;
      if (!v) return false;
      if (!v.startsWith('=') && isNaN(Number(v)) && v.toLowerCase().startsWith(low) && v.length > typed.length) found.set(v.toLowerCase(), v);
      return true;
    };
    for (let rr = r - 1, k = 0; rr >= 0 && k < 5000 && look(rr); rr--, k++);
    for (let rr = r + 1, k = 0; rr < ROWS && k < 5000 && look(rr); rr++, k++);
    return found.size === 1 ? [...found.values()][0] : null;
  };
  /** nhận gợi ý tự hoàn thành cho chữ vừa gõ (con trỏ ở cuối): trả về nội dung mới của ô đang sửa */
  const withComplete = (v: string, r: number, c: number): string => {
    acFull.current = null;
    const m = cellComplete(v, r, c);
    if (!m) return v;
    acPend.current = [v.length, m.length]; acFull.current = m;
    return v + m.slice(v.length);
  };
  const startEdit = (initial?: string, mode: 'enter' | 'edit' = initial !== undefined ? 'enter' : 'edit', caretPos?: number) => {
    if (viewOnly()) { lockedNow(); fxRef.current?.blur(); return; }
    if (pivotAt(sheet, act[0], act[1])) { fxRef.current?.blur(); notify(PV_MSG); return; }
    // trang được bảo vệ: ô đã khóa không vào chế độ sửa (Excel báo ngay khi gõ)
    if (sheet.protected && isLocked(curCell) && !editableAt(active, curAddr)) {
      fxRef.current?.blur();
      const er = inEditRange(sheet, act[0], act[1], rangeOpen(active));
      // ô thuộc vùng cho phép sửa có mật khẩu: hỏi mật khẩu một lần như Excel rồi sửa tiếp
      if (er && er !== 'free') { setUnlockDlg({ range: er, si: active, then: () => startEdit(initial, mode, caretPos) }); return; }
      notify(PROT_MSG); return;
    }
    const v = initial ?? showExt(editText(curCell?.v ?? '', curCell?.s?.fmt));
    setEditing(curAddr); setEditSheet(active); setDraft(v); setEditMode(mode); setPoint(null); setAcOff(false); setAcSel(0);
    caretInit.current = caretPos ?? null; setCaret(caretPos ?? v.length);
  };
  /* ---------- chế độ Trỏ: đưa ô/vùng vào công thức bằng chuột hoặc phím mũi tên ---------- */
  const pointable = () => editing !== null && draft.startsWith('=') && (point !== null || canPoint(draft, edRef.current?.selectionStart ?? draft.length));
  const pointTo = (a: [number, number], b: [number, number]) => {
    const ed = edRef.current;
    const ref = refText(a, b, colName, active !== editSheet ? book[active]?.name : undefined);
    const start = point ? point.start : (ed?.selectionStart ?? draft.length);
    const end = point ? point.end : (ed?.selectionEnd ?? draft.length);
    const nd = draft.slice(0, start) + ref + draft.slice(end);
    const pos = start + ref.length;
    pendSel.current = pos;
    setDraft(nd); setPoint({ start, end: pos, anchor: a, cur: b }); setCaret(pos); setAcOff(true);
    requestAnimationFrame(() => { const el = edRef.current; if (el) { if (document.activeElement !== el) el.focus(); if (el.value === nd) el.setSelectionRange(pos, pos); } }); // đã gõ tiếp thì không kéo con trỏ về chỗ cũ
  };
  /* trỏ sang sổ khác: đang gõ công thức ở đây mà bấm ô ở cửa sổ, tab kia thì tham chiếu '[Tệp]Trang'!$A$1 vào công thức; bấm chỗ khác thì thay */
  const [remote, setRemote] = useState<Point | null>(null);
  const pointExt = (bk: string, sh: string, a: string, b: string) => {
    if (editing === null || !draft.startsWith('=')) return; const start = point ? point.start : caret, end = point ? point.end : caret, own = sameBook(bk, displayName), ref = own ? extRefText(bk, sh, a, b).replace(`[${bk}]`, '').replace(/\$/g, '') : extRefText(bk, sh, a, b), pos = start + ref.length;
    if (own && !chanId) return notify('Hai tệp đang mở trùng tên nên chưa liên kết được. Hãy lưu một tệp với tên khác rồi chọn lại ô.');
    setDraft(draft.slice(0, start) + ref + draft.slice(end)); setCaret(pos); setAcOff(true); setPoint({ start, end: pos, anchor: act, cur: act }); if (document.hasFocus() && gridRef.current?.getClientRects().length) pendSel.current = pos;
  };
  const typed = useRef({ draft, caret }); typed.current = { draft, caret };
  const farKey = (k: Key) => {
    if (editing === null) return; const { draft, caret } = typed.current; // phím tới dồn dập, chưa kịp vẽ lại
    if (k.k === 'type' || k.k === 'back') { const at = k.k === 'type' ? caret : Math.max(0, caret - 1), t = k.k === 'type' ? k.ch : ''; typed.current = { draft: draft.slice(0, at) + t + draft.slice(caret), caret: at + t.length }; flushSync(() => { setDraft(typed.current.draft); setCaret(typed.current.caret); setPoint(null); setAcOff(true); }); return; }
    if (k.k === 'esc') { setEditing(null); setPoint(null); } else finishRef.current();
    window.dispatchEvent(new CustomEvent('po-show-doc', { detail: docId })); if (!document.hasFocus()) focusWindow();
  };
  doSaveRef.current = doSave;
  flushRef.current = () => { if (hfEdit) commitHf(); return !editing || finishEdit(0, 0); };
  useEffect(() => { const f = (e: Event) => { if ((e as CustomEvent<number[]>).detail.includes(docId ?? -1)) flushSync(() => { flushRef.current(); }); }; window.addEventListener('po-commit-typing', f); return () => window.removeEventListener('po-commit-typing', f); }, [docId]);
  const finishRef = useRef(() => { /* gán ở dưới */ }); finishRef.current = () => { finishEdit(1, 0); };
  const remoteAt = useRef<Point | null>(null);
  useEffect(() => {
    const p = editing !== null && draft.startsWith('=') ? { id: linkId.current, win: WIN, name: displayName, text: draft, ready: point !== null || canPoint(draft, caret) } : null;
    if (p || remoteAt.current) tellPoint(linkId.current, p); remoteAt.current = p;
  }, [editing, draft, caret, point]); // eslint-disable-line react-hooks/exhaustive-deps
  // phía sổ được trỏ tới: chọn ô như thường, vùng chọn được gửi sang công thức; phím gõ chuyển sang công thức
  const farTouch = useRef(false), [farTick, setFarTick] = useState(0);
  const farOn = !!remote && editing === null;
  useEffect(() => {
    if (!farOn || !farTouch.current || !remote.ready) return;
    const w = c0 === 0 && c1 >= COLS - 1 ? [String(r0 + 1), String(r1 + 1)] : r0 === 0 && r1 >= ROWS - 1 ? [colName(c0), colName(c1)] : [addr(r0, c0), addr(r1, c1)], mg = sheet.merges?.find((m) => m.r0 === r0 && m.c0 === c0 && m.r1 === r1 && m.c1 === c1);
    tellPick(remote.id, displayName, sheet.name, w[0], mg ? w[0] : w[1]);
  }, [farOn, farTick, r0, c0, r1, c1, active]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    farTouch.current = false; if (!farOn) return; const id = remote.id, here = (t: EventTarget | null) => { const g = gridRef.current; return !!g?.getClientRects().length && t instanceof Node && (g.contains(t) || t === document.body); };
    const down = (e: MouseEvent) => { if (e.button === 0 && here(e.target) && (e.target as Element).closest?.('td, th')) farTouch.current = true; }, up = () => { if (farTouch.current) setFarTick((n) => n + 1); };
    const key = (e: KeyboardEvent) => {
      if (!here(e.target) || !farTouch.current || e.ctrlKey || e.metaKey || e.altKey || e.isComposing) return; const k = e.key;
      const m: Key | null = k === 'Enter' || k === 'Tab' ? { k: 'enter' } : k === 'Escape' ? { k: 'esc' } : k === 'Backspace' ? { k: 'back' } : k.length === 1 ? { k: 'type', ch: k } : null; if (!m) return;
      e.preventDefault(); e.stopImmediatePropagation(); tellKey(id, m);
    };
    const dbl = (e: MouseEvent) => { if (here(e.target)) { e.preventDefault(); e.stopPropagation(); } };
    window.addEventListener('mousedown', down, true); window.addEventListener('mouseup', up); window.addEventListener('keydown', key, true); window.addEventListener('dblclick', dbl, true);
    return () => { window.removeEventListener('mousedown', down, true); window.removeEventListener('mouseup', up); window.removeEventListener('keydown', key, true); window.removeEventListener('dblclick', dbl, true); };
  }, [farOn, remote?.id]);
  linkEv.current = {
    open: (id, name, path, sheets) => { const l = extRef.current.list; if (!l.some((x) => (x.live ? x.live === id : sameBook(x.name, name)))) return; setExt(l.map((x) => (x.live === id || (!x.live && sameBook(x.name, name)) ? { ...x, live: id, name, sheets: sheets.length ? sheets : x.sheets, ...(path && !x.rid ? { target: fileUrl(path) } : {}), ...(x.live === id && x.name !== name && path ? { target: fileUrl(path), fresh: true } : {}) } : x))); },
    gone: (id) => { asked.current.delete(id); if (remote?.id === id) setRemote(null); if (extNos(id).length) { setExt(extRef.current.list.map((x) => (x.live === id ? { ...x, live: undefined } : x))); askWho(); } },
    vals: (id, name, path, sheets, vals) => extNos(id).forEach((n) => takeVals(n, sheets, vals, { name, ...(path ? { target: fileUrl(path) } : {}) })),
    point: setRemote, pick: (...x) => flushSync(() => pointExt(...x)), key: farKey,
    edit: (id, e) => { const ns = extNos(id).filter((n) => extFormulas().some((f) => f.includes(`'[${n}]`))); if (ns.length && !viewOnly()) commit((b) => { ns.forEach((n) => mapBookRefs(book, b, -1, (v, home) => ('name' in e ? mapSheetRefs(v, (q) => q.map((x) => (x.toLowerCase() === `[${n}]${e.sheet}`.toLowerCase() ? `[${n}]${e.name}` : x))) : shiftRefs(v, home, { ...e.op, sheet: `[${n}]${e.sheet}` })))); return b; }); },
  };
  useEffect(() => { const up = () => { pointDrag.current = false; }; window.addEventListener('mouseup', up); return () => window.removeEventListener('mouseup', up); }, []);
  /* gợi ý hàm/tên vùng theo chữ đang gõ và chú thích cú pháp hàm đang nhập tham số */
  const acPre = editing && !acOff ? namePrefix(draft, caret) : null;
  const acList = useMemo(() => {
    if (!acPre) return [] as { name: string; desc: string; kind: 'fn' | 'name' }[];
    const q = acPre.text.toUpperCase();
    const fns = FN_CATALOG.filter((f) => f[0].startsWith(q)).map((f) => ({ name: f[0], desc: f[3], kind: 'fn' as const }));
    const nms = Object.keys(defs).filter((n) => defUse(n).toUpperCase().startsWith(q)).map((n) => ({ name: defUse(n), desc: `Tên vùng: ${defs[n]}`, kind: 'name' as const }));
    return [...nms, ...fns].sort((x, y) => x.name.localeCompare(y.name)).slice(0, 14);
  }, [acPre?.text, defs]); // eslint-disable-line react-hooks/exhaustive-deps
  const acceptAc = (i = acSel) => {
    const it = acList[i]; if (!it || !acPre) return;
    const ins = it.kind === 'fn' ? it.name + '(' : it.name;
    const nd = draft.slice(0, acPre.start) + ins + draft.slice(caret);
    const pos = acPre.start + ins.length;
    pendSel.current = pos;
    setDraft(nd); setCaret(pos); setPoint(null); setAcSel(0);
    requestAnimationFrame(() => { const el = edRef.current; if (el) { el.focus(); if (el.value === nd) el.setSelectionRange(pos, pos); } });
  };
  const fnTip = editing && draft.startsWith('=') ? fnAtCaret(draft, caret) : null;
  const fnTipDef = fnTip ? FN_CATALOG.find((f) => f[0] === fnTip.name) : undefined;
  const fRefs = useMemo(() => (editing && draft.startsWith('=') ? refTokens(draft) : []), [editing, draft]);
  const refsHere = fRefs.filter((t) => (t.sheet ? t.sheet.toLowerCase() === (book[active]?.name ?? '').toLowerCase() : active === editSheet));
  /** khung màu quanh ô được tham chiếu trong công thức đang gõ (Range Finder) */
  const rfBox = (r: number, c: number): CSSProperties | undefined => {
    if (!refsHere.length) return undefined;
    const sh: string[] = [];
    for (const t of refsHere) {
      if (r < t.r0 || r > t.r1 || c < t.c0 || c > t.c1) continue;
      const col = REF_COLORS[t.color];
      if (r === t.r0) sh.push(`inset 0 2px 0 ${col}`); if (r === t.r1) sh.push(`inset 0 -2px 0 ${col}`);
      if (c === t.c0) sh.push(`inset 2px 0 0 ${col}`); if (c === t.c1) sh.push(`inset -2px 0 0 ${col}`);
    }
    return sh.length ? { boxShadow: sh.join(', ') } : undefined;
  };
  /** công thức tô màu từng tham chiếu (lớp nằm dưới ô sửa trong suốt) */
  const coloredFormula = (text: string, where: 'cell' | 'fx') => {
    const sel = edSel && edSel.el === where ? { s: Math.min(edSel.s, text.length), e: Math.min(edSel.e, text.length) } : null;
    const cut = new Set<number>([0, text.length]);
    fRefs.forEach((t) => { cut.add(t.start); cut.add(t.end); });
    if (sel) { cut.add(sel.s); cut.add(sel.e); }
    const pts = [...cut].filter((x) => x >= 0 && x <= text.length).sort((a, b) => a - b);
    const caretAt = sel && sel.s === sel.e ? sel.s : -1;
    const out: React.ReactNode[] = [];
    const caretEl = <span key={`c${caretAt}`} className="ed-caret" />;
    for (let k = 0; k < pts.length - 1; k++) {
      const a = pts[k], b = pts[k + 1];
      if (a === caretAt) out.push(caretEl);
      const ref = fRefs.find((t) => t.start <= a && b <= t.end);
      const on = sel && sel.s < sel.e && sel.s <= a && b <= sel.e;
      const piece = text.slice(a, b);
      out.push(ref || on ? <span key={k} className={on ? 'ed-sel' : undefined} style={ref ? { color: REF_COLORS[ref.color] } : undefined}>{piece}</span> : piece);
    }
    if (caretAt === text.length) out.push(caretEl);
    out.push('\u200b');
    return out;
  };
  /** đọc lại con trỏ/vùng chọn của ô sửa đang có tiêu điểm (mọi cách dời: gõ, phím mũi tên, chuột, đặt bằng mã) */
  const syncEdSel = () => {
    const el = document.activeElement;
    if (!(el instanceof HTMLTextAreaElement) || !(el.classList.contains('cell-input') || el.classList.contains('fx-input'))) { setEdSel((o) => (o ? null : o)); return; }
    const w = el.classList.contains('fx-input') ? 'fx' : 'cell', st = el.selectionStart, en = el.selectionEnd, back = el.selectionDirection === 'backward';
    setEdSel((o) => (o && o.el === w && o.s === st && o.e === en && o.back === back ? o : { el: w, s: st, e: en, back }));
  };
  useEffect(() => {
    if (!editing) { setEdSel(null); return; }
    const on = () => syncEdSel();
    document.addEventListener('selectionchange', on); document.addEventListener('focusin', on); document.addEventListener('focusout', on);
    on();
    return () => { document.removeEventListener('selectionchange', on); document.removeEventListener('focusin', on); document.removeEventListener('focusout', on); };
  }, [editing]); // eslint-disable-line react-hooks/exhaustive-deps
  // nội dung vừa đổi (trỏ ô, nhận gợi ý…): đọc lại ngay sau khi vẽ, trước khi trình duyệt tô màn hình
  useLayoutEffect(() => {
    if (!editing) return;
    const want = pendSel.current; pendSel.current = null;
    const el = edRef.current;
    if (want !== null && el && el.isConnected && el.value === draft) { if (document.activeElement !== el) el.focus(); el.setSelectionRange(want, want); }
    syncEdSel();
  }, [draft, caret]); // eslint-disable-line react-hooks/exhaustive-deps
  /** phím trong ô sửa / thanh công thức */
  const editorKey = (e: React.KeyboardEvent<HTMLTextAreaElement>, where: 'cell' | 'fx') => {
    const k = e.key;
    if (acList.length && acPre) {
      if (k === 'ArrowDown' || k === 'ArrowUp') { e.preventDefault(); setAcSel((i) => (i + (k === 'ArrowDown' ? 1 : acList.length - 1)) % acList.length); return; }
      if (k === 'Tab') { e.preventDefault(); acceptAc(); return; }
      if (k === 'Escape') { e.preventDefault(); setAcOff(true); return; }
    }
    if (k === 'Enter' && e.altKey) { e.preventDefault(); insertLineBreak(e.currentTarget); return; }
    if (k === 'Enter') { e.preventDefault(); if (e.ctrlKey || e.metaKey) finishEdit(0, 0, true); else finishEdit(where === 'fx' ? 1 : e.shiftKey ? -1 : 1, 0); return; }
    if (k === 'Tab') { e.preventDefault(); finishEdit(0, e.shiftKey ? -1 : 1); return; }
    if (k === 'F4') { e.preventDefault(); toggleAbs(); return; }
    if (k === 'F2') { e.preventDefault(); setEditMode((m) => (m === 'enter' ? 'edit' : 'enter')); setPoint(null); return; }
    if (k === 'Escape') { setEditing(null); setPoint(null); if (editSheet !== active) { setActive(editSheet); setGroup([editSheet]); } gridRef.current?.focus(); return; }
    if (k.startsWith('Arrow') && !e.altKey && !e.ctrlKey && !e.metaKey && where === 'cell' && editMode === 'enter') {
      const dr = k === 'ArrowUp' ? -1 : k === 'ArrowDown' ? 1 : 0, dc = k === 'ArrowLeft' ? -1 : k === 'ArrowRight' ? 1 : 0;
      e.preventDefault();
      if (pointable()) {
        const base = point ? point.cur : (parseAddr(editing!) as [number, number]);
        const nx: [number, number] = [Math.max(0, base[0] + dr), Math.max(0, base[1] + dc)];
        if (e.shiftKey) pointTo(point ? point.anchor : base, nx); else pointTo(nx, nx);
      } else finishEdit(dr, dc);
      return;
    }
  };

  const validOf = (r: number, c: number) => sheet.valid?.find((x) => inRect(r, c, x));
  /** ghi chữ gõ vào một ô (Ctrl+Enter điền cả vùng): số kiểu Việt Nam → số + định dạng ngụ ý, công thức mang định dạng ô nguồn */
  const entryAt = (b: SheetData[], si: number, a: string, v0: string) => {
    const e = parseEntry(v0, b[si].cells[a]?.s?.fmt);
    b[si].cells[a] = { ...cellOrCol(b[si], a, parseAddr(a)?.[1] ?? -1), v: e.v };
    if (e.fmt) b[si].cells[a].s = { ...(b[si].cells[a].s ?? {}), fmt: e.fmt };
    withInherited(b, si, a, e.v);
  };
  const [vErr, setVErr] = useState<null | { v: Valid; args: [number, number, boolean] }>(null);
  const validSkip = useRef(false), validRect = useRef<Rect | null>(null), ttcVals = useRef<string[]>([]);
  const openTextCols = () => {
    const last = Math.min(r1, cellsExtent(sheet.cells).all[0]), vals: string[] = [];
    for (let r = r0; r <= last; r++) { const v = sheet.cells[addr(r, c0)]?.v ?? ''; vals.push(v.startsWith('=') ? '' : v); }
    if (!vals.some(Boolean)) return notify('Chọn cột có chữ cần tách rồi thử lại.');
    ttcVals.current = vals; setDialog('ttc');
  };
  /* công thức vừa nhập tạo tham chiếu vòng: báo ngay như Excel */
  const circAt = useRef<[number, string] | null>(null);
  useEffect(() => {
    const p = circAt.current; if (!p) return; circAt.current = null;
    let bad = false; try { getValue(bookApi, p[0], p[1]); } catch (e) { bad = (e as Error).message === '#CIRC!'; }
    if (bad) notify(`Tham chiếu vòng: công thức ở ô ${p[1]} trực tiếp hoặc gián tiếp dùng chính kết quả của nó nên không tính được. Hãy sửa tham chiếu (Công thức › Kiểm tra lỗi).`);
  }, [bookApi]); // eslint-disable-line react-hooks/exhaustive-deps
  /** ghi nội dung đang gõ; trả về false khi giá trị bị xác thực dữ liệu chặn (vẫn ở chế độ sửa) */
  const finishEdit = (dr = 1, dc = 0, all = false): boolean => {
    if (editing !== null) {
      const nd = acFull.current && draft.toLowerCase() === acFull.current.toLowerCase() ? acFull.current : normalizeFormula(hideExt(balanceParens(draft).f)); // thiếu/thừa ngoặc đóng: tự cân như Excel
      acFull.current = null;
      const p = parseAddr(editing)!;
      const vd = (book[editSheet]?.valid ?? []).find((x) => inRect(p[0], p[1], x));
      if (vd && !vd.noError && !validSkip.current && !validAccepts(vd, bookApi, editSheet, p[0], p[1], nd, book[editSheet].cells[editing]?.s?.fmt)) { setVErr({ v: vd, args: [dr, dc, all] }); return false; }
      if (all && marks?.size && editSheet === active) {
        commit((b) => { targets().forEach((si) => marks.forEach((a) => { const q = parseAddr(a)!; entryAt(b, si, a, shiftFormula(nd, q[0] - p[0], q[1] - p[1])); })); return b; });
        notify(`Đã điền vào ${marks.size} ô.`);
        setEditing(null); gridRef.current?.focus(); return true;
      }
      if (all && (r1 > r0 || c1 > c0) && editSheet === active) {
        commit((b) => { targets().forEach((si) => { for (let r = r0; r <= r1; r++) if (si !== active || !filterHidden.has(r)) for (let c = c0; c <= c1; c++) { entryAt(b, si, addr(r, c), shiftFormula(nd, r - p[0], c - p[1])); } }); return b; });
        setEditing(null); gridRef.current?.focus(); return true;
      }
      if (editSheet !== active) {
        // nhập xong khi đang ở trang khác (vừa trỏ lấy tham chiếu): ghi vào ô gốc và quay về trang của ô đó như Excel
        setCell(editing, nd, [editSheet], true);
        const nf: [number, number] = [Math.max(0, p[0] + dr), Math.max(0, p[1] + dc)];
        const nm = book[editSheet]?.name ?? '';
        views.current.set(nm, { ...(views.current.get(nm) ?? { top: 0, left: 0 }), anchor: nf, focus: nf });
        setEditing(null); setPoint(null); setActive(editSheet); setGroup([editSheet]);
        gridRef.current?.focus();
        return true;
      }
      setCell(editing, nd, undefined, true);
      if (nd.startsWith('=')) circAt.current = [active, editing];
    }
    setEditing(null); setPoint(null);
    nextAfterEntry(dr, dc);
    gridRef.current?.focus();
    return true;
  };
  /** ô kế tiếp sau Enter/Tab: Tab nhớ cột bắt đầu; Enter sau chuỗi Tab về cột đó ở hàng dưới (như Excel) */
  const nextAfterEntry = (dr: number, dc: number) => {
    // vùng chọn nhiều ô: Enter đi xuống rồi sang cột kế, Tab sang phải rồi xuống hàng kế; tới cuối vùng thì quay về đầu (như Excel)
    if ((r1 > r0 || c1 > c0) && !extra.length && !marks?.size && (dr || dc)) {
      const H = r1 - r0 + 1, W = c1 - c0 + 1;
      const down = !!dr, step = (dr || dc) > 0 ? 1 : -1;
      let i = down ? (act[1] - c0) * H + (act[0] - r0) : (act[0] - r0) * W + (act[1] - c0);
      const N = H * W;
      for (let k = 0; k < N; k++) {
        i = (i + step + N) % N;
        const p: [number, number] = down ? [r0 + (i % H), c0 + Math.floor(i / H)] : [r0 + Math.floor(i / W), c0 + (i % W)];
        if (hiddenRows.has(p[0]) || colW(p[1]) === 0) continue;
        reveal.current = true; tabCol.current = null; setActIn({ a: anchor, f: focus, s: active, p }); return;
      }
      return;
    }
    if (dc && !dr) { if (tabCol.current === null) tabCol.current = act[1]; move(0, dc, false, true); return; }
    if (dr === 1 && !dc && tabCol.current !== null) { const tc = tabCol.current; tabCol.current = null; goTo(act[0] + 1, tc); return; }
    move(dr, dc);
  };
  const toggleAbs = () => {
    // F4: đổi tham chiếu cuối cùng A1 → $A$1 → A$1 → $A1 → A1
    setDraft((d) => d.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?!.*[A-Z]{1,3}\$?\d)/, (_, a: string, col: string, b: string, row: string) => {
      const st = (a ? 2 : 0) + (b ? 1 : 0);
      const nx = { 0: 3, 3: 1, 1: 2, 2: 0 }[st]!;
      return (nx & 2 ? '$' : '') + col + (nx & 1 ? '$' : '') + row;
    }));
  };
  const onGridKey = (e: React.KeyboardEvent) => {
    if (editing) return;
    if (shpKey(e)) return;
    const k = e.key;
    if (k === 'F9') { e.preventDefault(); recalc(); return; }
    // F5 Đi tới; Shift+F5 Tìm; Shift+F4 tìm tiếp, Ctrl+Shift+F4 tìm ngược (lặp lần tìm trước, không mở hộp thoại) – như Excel
    // Làm mới PivotTable (Alt+F5), Làm mới tất cả (Ctrl+Alt+F5) như Excel
    if (k === 'F5' && e.altKey) { e.preventDefault(); if (e.ctrlKey || e.metaKey) pvRefreshAllRef.current(); else if (pvHereRef.current) void pvApplyRef.current(active, pvHereRef.current.name, () => undefined, true).then((ok) => ok && notify('Đã làm mới PivotTable.')); return; }
    if (k === 'F5' && !e.ctrlKey && !e.metaKey && !e.altKey) { e.preventDefault(); if (e.shiftKey) openFind('find'); else setDialog('goto'); return; }
    if (k === 'F4' && e.shiftKey && !e.altKey) { e.preventDefault(); if (!findOpts.what && !findOpts.fmt) openFind('find'); else findNext(e.ctrlKey || e.metaKey); return; }
    if (k === 'F10' && e.altKey) { e.preventDefault(); setSelPane((v) => !v); return; }
    // Shift+Alt+→ Nhóm, Shift+Alt+← Bỏ nhóm (như Excel)
    if ((k === 'ArrowRight' || k === 'ArrowLeft') && e.altKey && e.shiftKey && !e.ctrlKey && !e.metaKey) { e.preventDefault(); if (pvHere) pvGroupKey(k === 'ArrowRight'); else if (k === 'ArrowRight') groupSel(); else ungroupSel(); return; }
    if (k === 'Escape' && (objMulti || pickObj)) { setObjMulti(null); setPickObj(false); return; }
    if (k === 'Escape' && drawBd) { setDrawBd(null); return; }
    if ((k === 'Delete' || k === 'Backspace') && objMulti) { e.preventDefault(); deleteObjs(objMulti); setObjMulti(null); return; }
    if (k === 'F3' && e.shiftKey) { e.preventDefault(); setDialog('fn'); return; }
    // Ctrl+F3 Quản lý tên; Shift+F2 thêm/sửa ghi chú của ô (như Excel)
    if (k === 'F3' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); setDialog('names'); return; }
    if (k === 'F2' && e.shiftKey) { e.preventDefault(); if (curCell?.cmt && !curCell.note) setCmtCard({ a: curAddr, pinned: true, reply: true }); else setDialog('note'); return; }
    // Ctrl+Alt+M: Nhận xét mới / trả lời nhận xét của ô (như Excel 365)
    if ((e.ctrlKey || e.metaKey) && e.altKey && e.code === 'KeyM') { e.preventDefault(); newComment(); return; }
    if ((e.ctrlKey || e.metaKey) && e.altKey && k.toLowerCase() === 'v') { e.preventDefault(); setDialog('pspecial'); return; }
    if (e.shiftKey && k === 'F11') { e.preventDefault(); insertSheet(); return; }
    if ((e.ctrlKey || e.metaKey) && (k === 'PageDown' || k === 'PageUp')) { e.preventDefault(); const d = k === 'PageDown' ? 1 : -1; let n = active + d; while (book[n]?.hidden) n += d; if (book[n]) { setActive(n); setGroup([n]); } return; }
    if (!e.shiftKey && (k.startsWith('Arrow') || k === 'Enter' || k === 'Tab' || k === 'Escape') && marks) setMarks(null);
    if (k === 'Escape' && trace) setTrace(null);
    if (e.altKey && k === 'ArrowDown' && sheet.filter && act[0] === sheet.filter.r0 && act[1] >= sheet.filter.c0 && act[1] <= sheet.filter.c1) {
      const b = gridRef.current?.querySelector(`td[data-a="${addr(act[0], act[1])}"] .flt-btn`)?.getBoundingClientRect();
      if (b) { e.preventDefault(); setFpop({ x: b.left, y: b.bottom + 2, c: act[1] }); return; }
    }
    if (e.altKey && k === 'ArrowDown') { const vd = validOf(act[0], act[1]); if (vd && (vd.type ?? 'list') === 'list') { e.preventDefault(); openValid(validItems(vd, bookApi, active, act[0], act[1])); return; } }
    if ((e.ctrlKey || e.metaKey) && e.shiftKey && k.toLowerCase() === 'u') { e.preventDefault(); setFxTall((v) => !v); return; }
    if (e.ctrlKey || e.metaKey) {
      const l = k.toLowerCase();
      const ctrlKeys: Record<string, () => void> = {
        b: toggle('b'), i: toggle('i'), u: toggle('u'), z: undo, y: redo, c: () => copySel(false), x: () => copySel(true), v: awaitPaste,
        d: fillDown, r: fillRight, '1': () => openFormat(), f: () => openFind('find'), g: () => setDialog('goto'), h: () => openFind('replace'),
        ';': () => setCell(curAddr, new Date().toLocaleDateString('vi-VN')), '`': () => setShowFormulas((v) => !v), '/': () => goSpecial('array'),
        // Ctrl+A như Excel: trong vùng dữ liệu thì chọn vùng hiện hành trước, nhấn lần nữa (hoặc ô trống) mới chọn cả trang
        a: () => { const x = currentRegion(act[0], act[1]); const one = x.r0 === x.r1 && x.c0 === x.c1 && !has(x.r0, x.c0); if (one || (x.r0 === r0 && x.r1 === r1 && x.c0 === c0 && x.c1 === c1)) selectRect({ r0: 0, c0: 0, r1: ROWS - 1, c1: COLS - 1 }); else { const a0: [number, number] = [x.r0, x.c0], f0: [number, number] = [x.r1, x.c1]; setExtra([]); setAnchor(a0); setFocus(f0); setActIn({ a: a0, f: f0, s: active, p: act }); } },
        ' ': () => selectRect({ r0: 0, c0, r1: ROWS - 1, c1 }),
        // Ctrl+' chép CÔNG THỨC ô trên (nguyên văn) vào ô hiện hành ở chế độ sửa
        "'": () => { if (act[0] > 0) startEdit(sheet.cells[addr(act[0] - 1, act[1])]?.v ?? ''); },
        t: () => formatAsTable(), l: () => formatAsTable(), k: () => setDialog('link'),
      };
      if (k.startsWith('Arrow')) { e.preventDefault(); jump(k === 'ArrowUp' ? -1 : k === 'ArrowDown' ? 1 : 0, k === 'ArrowLeft' ? -1 : k === 'ArrowRight' ? 1 : 0, e.shiftKey); return; }
      // Ctrl+Home: ô đầu (ô đầu tiên ngoài ngăn cố định); Ctrl+End: ô cuối của vùng đã dùng – như Excel
      if (k === 'Home') { e.preventDefault(); goTo(fr.r, fr.c, e.shiftKey); return; }
      if (k === 'End') { e.preventDefault(); const x = cellsExtent(sheet.cells).all; let mr = Math.max(0, x[0]), mc = Math.max(0, x[1]); sheet.merges?.forEach((m) => { mr = Math.max(mr, m.r1); mc = Math.max(mc, m.c1); }); goTo(mr, mc, e.shiftKey); return; }
      // Định dạng nhanh như Excel: Ctrl+Shift+~ Chung, ! Số, @ Giờ, # Ngày, $ Tiền tệ, % Phần trăm, ^ Khoa học, & viền ngoài, _ bỏ viền;
      // Ctrl+5 gạch ngang; Ctrl+Shift+F / Ctrl+Shift+P mở Định dạng ô ở thẻ Phông
      if (e.shiftKey && !e.altKey) {
        const q: Record<string, () => void> = {
          Backquote: () => styleSel((st) => { const { fmt: _f, ...rest } = st; return rest; }), Digit1: () => styleSel({ fmt: 'number2' }), Digit2: () => styleSel({ fmt: 'c:h:mm AM/PM' }),
          Digit3: () => styleSel({ fmt: 'c:dd-mmm-yy' }), Digit4: () => styleSel({ fmt: 'currency2' }), Digit5: () => styleSel({ fmt: 'percent0' }), Digit6: () => styleSel({ fmt: 'c:0.00E+00' }),
          Digit7: borders('outside'), Minus: borders('none'), KeyF: () => openFormat('font'), KeyP: () => openFormat('font'),
          // Ctrl+Shift+L bật/tắt Lọc; Ctrl+Shift+; giờ hiện tại; Ctrl+Shift+* (8) chọn vùng hiện hành; Ctrl+Shift+" chép GIÁ TRỊ ô trên vào ô đang sửa
          KeyL: toggleFilter, Semicolon: () => setCell(curAddr, new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }), undefined, true),
          Digit8: () => selectRect(currentRegion(act[0], act[1])),
          Quote: () => { if (act[0] > 0) startEdit(display(bookApi, active, addr(act[0] - 1, act[1]), sheet.cells[addr(act[0] - 1, act[1])]?.s?.fmt).text); },
        };
        if (q[e.code]) { e.preventDefault(); q[e.code](); return; }
      }
      if (!e.shiftKey && !e.altKey && e.code === 'Digit5') { e.preventDefault(); styleSel((st) => ({ ...st, strike: !curCell?.s?.strike || undefined })); return; }
      // Ctrl+9 / Ctrl+0: ẩn hàng / cột; thêm Shift: hiện lại (như Excel)
      if (!e.altKey && (e.code === 'Digit9' || e.code === 'Digit0')) { e.preventDefault(); (e.code === 'Digit9' ? (e.shiftKey ? unhideRowsSel : hideRowsSel) : e.shiftKey ? unhideColsSel : hideColsSel)(); return; }
      // Ctrl++ (Ctrl+Shift+= hoặc dấu + bàn phím số): chèn; Ctrl+-: xóa – cả hàng/cột thì làm ngay, còn lại mở hộp thoại như Excel
      if (!e.altKey && (k === '+' || (k === '=' && e.shiftKey))) { e.preventDefault(); insertSmart(true); return; }
      if (!e.altKey && (k === '-' || k === '_')) { e.preventDefault(); deleteSmart(true); return; }
      if (ctrlKeys[l]) { if (l !== 'v') e.preventDefault(); ctrlKeys[l](); } // Ctrl+V: để trình duyệt phát sự kiện dán
      return;
    }
    if (e.altKey && (k === '=' || k === '+')) { e.preventDefault(); autoFn('SUM')(); return; }
    if (e.altKey && !e.ctrlKey && !e.metaKey && e.code === 'Quote') { e.preventDefault(); newCellStyle(undefined, true); return; }
    if (k === ' ' && !e.shiftKey && !e.ctrlKey && !e.altKey && !e.metaKey && spaceCheck()) { e.preventDefault(); return; }
    if (k === ' ' && e.shiftKey) { e.preventDefault(); selectRect({ r0, c0: 0, r1, c1: COLS - 1 }); return; }
    // Home: cột đầu của hàng; PageUp/PageDown: lên/xuống một màn hình; Alt+PageUp/PageDown: sang trái/phải một màn hình
    if (k === 'Home') { e.preventDefault(); const h = e.shiftKey ? focus : act; goTo(h[0], fr.c && h[1] >= fr.c ? fr.c : 0, e.shiftKey); return; }
    if (k === 'PageDown' || k === 'PageUp') {
      e.preventDefault();
      const sgn = k === 'PageDown' ? 1 : -1;
      if (e.altKey) { const n = Math.max(1, Math.floor(vp.w / (zoom / 100) / (sheet.defColW ?? CW)) - 1); move(0, sgn * n, e.shiftKey); }
      else {
        const n = Math.max(1, Math.floor(vp.h / (zoom / 100) / (sheet.defRowH ?? RH)) - 1);
        move(sgn * n, 0, e.shiftKey);
        const el = gridRef.current?.parentElement; if (el) el.scrollTop = Math.max(0, el.scrollTop + sgn * n * (sheet.defRowH ?? RH) * (zoom / 100));
      }
      return;
    }
    if (k === 'ArrowUp') { e.preventDefault(); move(-1, 0, e.shiftKey); }
    else if (k === 'Enter' && !e.shiftKey && clip?.live) { e.preventDefault(); paste(); setClip(null); }
    else if (k === 'Enter') { e.preventDefault(); nextAfterEntry(e.shiftKey ? -1 : 1, 0); }
    else if (k === 'Tab') { e.preventDefault(); nextAfterEntry(0, e.shiftKey ? -1 : 1); }
    else if (k === 'ArrowDown') { e.preventDefault(); move(1, 0, e.shiftKey); }
    else if (k === 'ArrowLeft') { e.preventDefault(); move(0, -1, e.shiftKey); }
    else if (k === 'ArrowRight') { e.preventDefault(); move(0, 1, e.shiftKey); }
    else if (k === 'F2') { e.preventDefault(); startEdit(); }
    else if (k === 'F7') { e.preventDefault(); setDialog('spell'); }
    else if (k === 'Escape') { setClip(null); setAfter(null); }
    else if ((k === 'Delete' || k === 'Backspace') && selSl !== null) { e.preventDefault(); removeSlicer(selSl); }
    else if (k === 'Delete' && pvDeleteSel()) { e.preventDefault(); }
    else if ((k === 'Delete' || k === 'Backspace') && selPic !== null) { e.preventDefault(); setSheet((S) => (S.pics = S.pics?.filter((q) => q.id !== selPic)), false); setSelPic(null); }
    else if ((k === 'Delete' || k === 'Backspace') && selChart !== null) { e.preventDefault(); setSheet((S) => S.charts?.splice(selChart, 1), false); setSelChart(null); }
    // như Excel: Delete xóa nội dung cả vùng chọn; Backspace xóa ô hiện hành và vào chế độ sửa (Esc trả lại);
    // Shift+Backspace thu vùng chọn về ô hiện hành. Bàn phím Mac: phím "delete" chính là Backspace → xóa nội dung cả vùng như Excel cho Mac
    else if (k === 'Backspace' && e.shiftKey) { e.preventDefault(); selectRect({ r0: act[0], c0: act[1], r1: act[0], c1: act[1] }); }
    else if (k === 'Backspace' && !IS_MAC) { e.preventDefault(); startEdit(''); }
    else if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); clearSel('content'); }
    else if (k.length === 1) { e.preventDefault(); startEdit(withComplete(k, act[0], act[1])); }
  };

  /* ---------- tổng nhanh trên thanh trạng thái ---------- */
  /** số liệu ở thanh trạng thái cho CẢ vùng chọn (như Excel: bỏ qua hàng/cột ẩn và hàng bị lọc; vùng lớn thì chỉ duyệt ô có dữ liệu) */
  const stats = useMemo(() => {
    let count = 0, n = 0, sum = 0, min = Infinity, max = -Infinity, err = false;
    const seen = extra.length ? new Set<string>() : null;
    const visit = (r: number, c: number, a: string) => {
      if (hiddenRows.has(r) || colW(c) === 0 || !sheet.cells[a]?.v) return;
      if (seen) { if (seen.has(a)) return; seen.add(a); }
      count++;
      let v: unknown = '';
      try { v = getValue(bookApi, active, a); } catch { err = true; }
      if (typeof v === 'number') { n++; sum += v; if (v < min) min = v; if (v > max) max = v; }
    };
    let keys: string[] | null = null;
    for (const x of areas) {
      const size = (x.r1 - x.r0 + 1) * (x.c1 - x.c0 + 1);
      if (!keys) keys = size > 4096 ? Object.keys(sheet.cells) : null;
      if (keys && size > keys.length) { for (const a of keys) { const p = parseAddr(a); if (p && inRect(p[0], p[1], x)) visit(p[0], p[1], a); } }
      else for (let r = x.r0; r <= x.r1; r++) for (let c = x.c0; c <= x.c1; c++) { const a = addr(r, c); if (sheet.cells[a]) visit(r, c, a); }
    }
    if (err) n = 0; // vùng có ô lỗi: chỉ đếm, không cộng như Excel (tránh hiểu nhầm là tổng đủ)
    return { count, sum, avg: n ? sum / n : 0, n, min: n ? min : 0, max: n ? max : 0 };
  }, [bookApi, active, r0, r1, c0, c1, sheet, extra, hiddenRows]); // eslint-disable-line react-hooks/exhaustive-deps

  /* ---------- phân trang in ---------- */
  const used = useMemo(() => {
    const e = cellsExtent(sheet.cells).val;
    return { rows: Math.max(0, e[0]) + 1, cols: Math.max(0, e[1]) + 1 };
  }, [sheet]);
  /* chia trang in theo thiết lập trang thật (sheet/print.ts) */
  const curPages = useMemo(() => layoutPages(sheet, hiddenRows), [sheet, hiddenRows]);
  /* dạng xem Bố cục trang: mỗi trang vẽ đúng như khi in (độ rộng cột, định dạng, gộp ô, tỉ lệ) – chỉ tính khi đang ở dạng xem này */
  const zx = view === 'layout' && zoom < 100 ? zoom / 100 : 1; // dạng xem Bố cục trang thu nhỏ bằng zoom: chữ phải thu cùng (xem shell/min-font.ts)
  const layoutHtml = useMemo(() => (view !== 'layout' ? [] : lazyPages(curPages.pages.length, (k) => pageHtml({ book: bookApi, sheets: book, si: active, sd: sheet, pg: curPages.pages[k], pageNo: (Number(sheet.setup.firstPage) || 1) + k, pages: curPages.pages.length, file: displayName, hidden: hiddenRows, nth: k + 1, noHf: true, zx: zx }))),
    [view, curPages, bookApi, sheet, active, hiddenRows, displayName, zx]);
  const curPct = Math.round(curSc.kind === 'pct' ? curSc.pct : curPages.scale * 100);

  /* ---------- Bảng (Định dạng như bảng) như Excel: nhiều bảng mỗi trang, kiểu bảng là lớp hiển thị (sheet/table-style.ts) ---------- */
  const tables = tablesOf(sheet);
  const sameT = (a: TableDef, b: TableDef) => a.r0 === b.r0 && a.c0 === b.c0 && a.r1 === b.r1 && a.c1 === b.c1;
  const overlaps = (a: Rect, b: Rect) => !(a.r1 < b.r0 || a.r0 > b.r1 || a.c1 < b.c0 || a.c0 > b.c1);
  /** sửa một bảng của trang hiện hành; fn trả về false = bỏ bảng. Bảng đang giữ nút lọc thì vùng lọc đi theo bảng. */
  const editTable = (t: TableDef, fn: (x: TableDef, S: SheetData) => void | false) => commit((b) => {
    const S = b[active], list = tablesOf(S).map((x) => ({ ...x }));
    const i = list.findIndex((x) => sameT(x, t)); if (i < 0) return b;
    const f0 = S.filter, owned = ownsFilter(list[i], f0);
    if (fn(list[i], S) === false) list.splice(i, 1);
    else if (owned && f0 && S.filter === f0) S.filter = { ...f0, ...filterRectOf(list[i]) };
    if (list.length) S.tables = list; else delete S.tables;
    delete S.tableStyle;
    return b;
  });
  /** dịch các ô của cột c0..c1 từ hàng r trở xuống thêm n hàng (chèn chỗ trong phạm vi bảng như Excel) */
  const pushDown = (S: SheetData, r: number, c0x: number, c1x: number, n = 1) => {
    const out: Record<string, Cell> = {};
    Object.entries(S.cells).forEach(([a, cell]) => { const q = parseAddr(a); if (!q) return; if (q[1] >= c0x && q[1] <= c1x && q[0] >= r) { if (q[0] + n < ROWS) out[addr(q[0] + n, q[1])] = cell; } else out[a] = cell; });
    S.cells = out;
  };
  /** bảng tạo bằng bản 1.0.x tô màu thẳng vào ô (#3C81B5 tiêu đề, dải #E3F0F9) → bỏ màu đó để kiểu bảng hiện đúng */
  const scrubLegacy = (S: SheetData, t: TableDef) => {
    if ((S.cells[addr(t.r0, t.c0)]?.s?.fill ?? '').toLowerCase() !== '#3c81b5') return;
    for (let r = t.r0; r <= t.r1; r++) for (let c = t.c0; c <= t.c1; c++) {
      const a = addr(r, c), cell = S.cells[a]; if (!cell?.s) continue;
      const st = { ...cell.s };
      if (st.fill && ['#3c81b5', '#ffffff', '#e3f0f9'].includes(st.fill.toLowerCase())) delete st.fill;
      if (r === t.r0 || (t.total && r === t.r1)) { delete st.b; if (st.color?.toLowerCase() === '#ffffff') delete st.color; }
      if (st.bb === 'thin') delete st.bb;
      if (t.total && r === t.r1 && st.bt === 'double') delete st.bt;
      if (Object.values(st).every((v) => v === undefined)) { if (cell.v === '' && !cell.note && !cell.link) delete S.cells[a]; else delete cell.s; } else cell.s = st;
    }
  };
  /** Định dạng như bảng (Trang đầu › Kiểu), Chèn › Bảng, Ctrl+T/Ctrl+L như Excel: vùng chọn trong một bảng → thư viện đổi kiểu của
      bảng đó; ngoài bảng → hộp thoại Tạo bảng với vùng dữ liệu liền kề và tự nhận hàng tiêu đề */
  const formatAsTable = (style = sheet.defTs ?? DEFAULT_TABLE_STYLE, gallery = false) => {
    const t = tableOver(sheet, selRect) ?? tableAt(sheet, act[0], act[1]);
    if (t) { if (gallery) setTableStyle(t, style); else notify('Vùng chọn đang nằm trong một bảng – bảng không thể chồng lên bảng khác.'); return; }
    const x = dataRect();
    setTblDlg({ k: 'create', style, rect: x, header: hasHeader(x) });
  };
  const createTable = (x0: Rect, header: boolean, style: string) => {
    if (tables.some((t) => overlaps(t, x0))) return notify('Bảng không thể chồng lên một bảng khác.');
    if (!header && x0.r1 + 1 >= ROWS) return notify('Không còn chỗ để chèn hàng tiêu đề.');
    const name = nextTableName(book);
    const heads: string[] = [];
    if (header) {
      // tiêu đề bảng là chữ, không trống, không trùng (Excel tự đặt Cột1…, thêm số khi trùng)
      const seen = new Set<string>();
      for (let c = x0.c0; c <= x0.c1; c++) {
        const cell = sheet.cells[addr(x0.r0, c)];
        let v = cell?.v ?? '';
        if (v.startsWith('=')) v = display(bookApi, active, addr(x0.r0, c), cell?.s?.fmt).text;
        if (!v.trim()) v = `Cột${c - x0.c0 + 1}`;
        let u = v, k = 2; while (seen.has(u.toLowerCase())) u = v + k++;
        seen.add(u.toLowerCase()); heads.push(u);
      }
    }
    commit((b) => {
      const S = b[active], x = { ...x0 };
      if (!header) {
        // Excel: chèn hàng tiêu đề "Cột1, Cột2…" phía trên dữ liệu (các ô của những cột này dịch xuống một hàng)
        pushDown(S, x.r0, x.c0, x.c1);
        for (let c = x.c0; c <= x.c1; c++) S.cells[addr(x.r0, c)] = { v: `Cột${c - x.c0 + 1}` };
        x.r1 = Math.min(ROWS - 1, x.r1 + 1);
      } else heads.forEach((v, k) => { const a = addr(x.r0, x.c0 + k); if ((S.cells[a]?.v ?? '') !== v) S.cells[a] = { ...(S.cells[a] ?? {}), v }; });
      if (S.merges) S.merges = S.merges.filter((m) => !overlaps(m, x)); // bảng không chứa ô gộp (Excel tự bỏ gộp)
      S.tables = [...tablesOf(S), { ...x, name, style }]; delete S.tableStyle;
      // nút lọc ở hàng tiêu đề – trang tính giữ một bộ lọc: bảng mới nhận bộ lọc nếu trang chưa lọc vùng nào đang có điều kiện
      if (!S.filter || !Object.values(S.filter.hide ?? {}).some((h) => h?.length)) S.filter = { ...x, hide: {} };
      return b;
    });
    setTblDlg(null);
  };
  const setTableStyle = (t: TableDef, style: string) => editTable(t, (x, S) => { scrubLegacy(S, x); x.style = style; });
  /** Hàng tiêu đề: tắt → nhớ tên cột (hdr) rồi bỏ hàng tiêu đề khỏi bảng; bật → đặt lại tên cột ở hàng trên (hàng trên có dữ liệu thì dịch bảng xuống) */
  const toggleHeader = (t: TableDef) => {
    if (!t.noHeader) {
      if (t.r1 - t.r0 < 1 + (t.total ? 1 : 0)) return notify('Bảng cần ít nhất một hàng dữ liệu.');
      editTable(t, (x, S) => {
        x.hdr = Array.from({ length: x.c1 - x.c0 + 1 }, (_, k) => S.cells[addr(x.r0, x.c0 + k)]?.v ?? '');
        for (let c = x.c0; c <= x.c1; c++) delete S.cells[addr(x.r0, c)];
        if (ownsFilter(x, S.filter)) delete S.filter;
        x.r0++; x.noHeader = true;
      });
      return;
    }
    editTable(t, (x, S) => {
      const free = x.r0 > 0 && Array.from({ length: x.c1 - x.c0 + 1 }, (_, k) => !S.cells[addr(x.r0 - 1, x.c0 + k)]?.v).every(Boolean)
        && !tablesOf(S).some((o) => !sameT(o, x) && overlaps(o, { r0: x.r0 - 1, r1: x.r0 - 1, c0: x.c0, c1: x.c1 }));
      if (free) x.r0--; else { pushDown(S, x.r0, x.c0, x.c1); x.r1++; }
      const h = x.hdr ?? [];
      for (let c = x.c0; c <= x.c1; c++) S.cells[addr(x.r0, c)] = { ...(S.cells[addr(x.r0, c)] ?? {}), v: h[c - x.c0] || `Cột${c - x.c0 + 1}` };
      delete x.noHeader; delete x.hdr;
      if (!S.filter) S.filter = { ...filterRectOf(x), hide: {} };
    });
  };
  /** Hàng tổng: thêm một hàng dưới bảng ("Tổng" ở cột đầu, SUBTOTAL ở cột cuối như Excel; hàng dưới có dữ liệu thì dịch xuống); tắt → bỏ hàng tổng */
  const toggleTotal = (t: TableDef) => editTable(t, (x, S) => {
    if (x.total) { for (let c = x.c0; c <= x.c1; c++) delete S.cells[addr(x.r1, c)]; x.r1--; x.total = false; return; }
    const r = x.r1 + 1; if (r >= ROWS) return;
    const busy = Array.from({ length: x.c1 - x.c0 + 1 }, (_, k) => S.cells[addr(r, x.c0 + k)]?.v).some(Boolean) || tablesOf(S).some((o) => !sameT(o, x) && overlaps(o, { r0: r, r1: r, c0: x.c0, c1: x.c1 }));
    if (busy) pushDown(S, r, x.c0, x.c1);
    const from = x.noHeader ? x.r0 : x.r0 + 1;
    for (let c = x.c0; c <= x.c1; c++) {
      const a = addr(r, c);
      if (c === x.c1) {
        const numeric = Array.from({ length: x.r1 - from + 1 }, (_, k) => S.cells[addr(from + k, c)]?.v ?? '').some((v) => isNum(v) || v.startsWith('='));
        const fmt = S.cells[addr(x.r1, c)]?.s?.fmt;
        S.cells[a] = { v: `=SUBTOTAL(${numeric ? 109 : 103},${addr(from, c)}:${addr(x.r1, c)})`, ...(fmt && numeric ? { s: { fmt } } : {}) };
      } else if (c === x.c0) S.cells[a] = { v: 'Tổng' };
      else delete S.cells[a];
    }
    x.r1 = r; x.total = true;
  });
  /** chọn hàm cho ô hàng tổng (mũi tên ▾ ở ô hàng tổng, như Excel) */
  const setTotalFn = (t: TableDef, c: number, code: number | null) => editTable(t, (x, S) => {
    const a = addr(x.r1, c), from = x.noHeader ? x.r0 : x.r0 + 1, cur = S.cells[a];
    if (code === null) { if (cur) S.cells[a] = { ...cur, v: '' }; return; }
    const fmt = code === 102 || code === 103 ? undefined : S.cells[addr(x.r1 - 1, c)]?.s?.fmt;
    S.cells[a] = { ...(cur ?? {}), v: `=SUBTOTAL(${code},${addr(from, c)}:${addr(x.r1 - 1, c)})`, ...(fmt && !cur?.s?.fmt ? { s: { ...(cur?.s ?? {}), fmt } } : {}) };
  });
  const totalMenu = (t: TableDef, c: number, e: { clientX: number; clientY: number }) => {
    const code = totalCodeOf(sheet.cells[addr(t.r1, c)]?.v);
    setMenu({ x: e.clientX, y: e.clientY, items: [
      ...TOTAL_FNS.map((f) => ({ label: f.label, icon: MI['tot' + (f.code ?? 0)], checked: f.code === code || (f.code === null && !sheet.cells[addr(t.r1, c)]?.v), onClick: () => setTotalFn(t, c, f.code) })),
      { sep: true },
      { label: 'Hàm khác…', icon: MI.fx, onClick: () => setDialog('fn') },
    ] });
  };
  /** Chuyển thành vùng dữ liệu (Excel: Convert to Range): bỏ bảng và nút lọc, giữ dữ liệu và dáng của kiểu bảng (thành định dạng ô) */
  const convertToRange = (t: TableDef) => editTable(t, (x, S) => { scrubLegacy(S, x); bakeTableStyle(S, x); if (ownsFilter(x, S.filter)) delete S.filter; return false; });
  /** Bỏ bảng, chỉ giữ dữ liệu: bỏ bảng, kiểu bảng và nút lọc */
  const removeTable = (t: TableDef) => editTable(t, (x, S) => { scrubLegacy(S, x); if (ownsFilter(x, S.filter)) delete S.filter; return false; });
  const resizeTable = (t: TableDef, x: Rect) => {
    if (tables.some((o) => !sameT(o, t) && overlaps(o, x))) return notify('Bảng không thể chồng lên một bảng khác.');
    editTable(t, (y, S) => {
      if (y.hdr) y.hdr = Array.from({ length: x.c1 - x.c0 + 1 }, (_, k) => y.hdr![x.c0 + k - y.c0] ?? '');
      Object.assign(y, x);
      if (!y.noHeader) {
        const used = new Set<string>();
        for (let c = y.c0; c <= y.c1; c++) used.add((S.cells[addr(y.r0, c)]?.v ?? '').toLowerCase());
        for (let c = y.c0, k = 1; c <= y.c1; c++) if (!S.cells[addr(y.r0, c)]?.v) { while (used.has(`cột${k}`)) k++; used.add(`cột${k}`); S.cells[addr(y.r0, c)] = { ...(S.cells[addr(y.r0, c)] ?? {}), v: `Cột${k}` }; }
      }
      if (S.merges) S.merges = S.merges.filter((m) => !overlaps(m, y));
    });
    setTblDlg(null);
  };
  const renameTable = (t: TableDef, name: string) => {
    const used = [...book.flatMap((s) => tablesOf(s)).filter((o) => o.name !== t.name).map((o) => o.name ?? ''), ...Object.keys(defs)];
    const err = tableNameError(name, used);
    if (err) return notify(err);
    const old = t.name ?? '', nn = name.trim();
    // công thức dùng tên bảng cũ (BangCu[Cột], BangCu) đổi theo tên mới như Excel – cùng một bước Hoàn tác
    commit((b) => {
      const S = b[active], list = tablesOf(S).map((x) => (sameT(x, t) ? { ...x, name: nn } : { ...x }));
      S.tables = list; delete S.tableStyle;
      if (old) rewriteFormulas(b, (f) => f.toLowerCase().includes(old.toLowerCase()), (f) => renameStructured(f, old, { table: old }, nn, false));
      return b;
    });
  };
  /** Xóa trùng lặp (Dữ liệu › Công cụ dữ liệu, Thiết kế bảng › Công cụ) như Excel: so theo giá trị đang hiển thị, không phân biệt hoa thường */
  const dedupe = (x: Rect, cols: number[], header: boolean, t?: TableDef) => {
    const from = header ? x.r0 + 1 : x.r0, seen = new Set<string>(), keep: number[] = [];
    for (let r = from; r <= x.r1; r++) {
      const k = cols.map((c) => display(bookApi, active, addr(r, c), sheet.cells[addr(r, c)]?.s?.fmt).text.toLowerCase()).join('\u0001');
      if (!seen.has(k)) { seen.add(k); keep.push(r); }
    }
    const n = x.r1 - from + 1 - keep.length;
    setTblDlg(null);
    if (!n) return notify('Không tìm thấy giá trị trùng lặp nào.');
    const move = (S: SheetData) => {
      const rows = keep.map((r) => Array.from({ length: x.c1 - x.c0 + 1 }, (_, j) => S.cells[addr(r, x.c0 + j)]));
      for (let r = from; r <= x.r1; r++) for (let j = 0; j <= x.c1 - x.c0; j++) delete S.cells[addr(r, x.c0 + j)];
      rows.forEach((row, i) => row.forEach((c, j) => c && (S.cells[addr(from + i, x.c0 + j)] = c)));
    };
    if (t) editTable(t, (y, S) => {
      move(S);
      // bảng co lại như Excel (xóa hàng bảng); hàng tổng dời lên, công thức SUBTOTAL theo vùng mới
      if (y.total) {
        const last = y.r1 - n - 1;
        for (let c = y.c0; c <= y.c1; c++) {
          const cell = S.cells[addr(y.r1, c)]; delete S.cells[addr(y.r1, c)];
          if (!cell) continue;
          const code = totalCodeOf(cell.v);
          S.cells[addr(y.r1 - n, c)] = code ? { ...cell, v: `=SUBTOTAL(${code},${addr(from, c)}:${addr(last, c)})` } : cell;
        }
      }
      y.r1 -= n;
    });
    else commit((b) => { move(b[active]); return b; });
    notify(`Đã tìm thấy và xóa ${n} giá trị trùng lặp; còn lại ${keep.length} giá trị duy nhất.`);
  };
  const openDedup = () => {
    const t = tableAt(sheet, act[0], act[1]);
    if (t) return setTblDlg({ k: 'dedup', rect: { ...filterRectOf(t), r0: t.r0 }, header: !t.noHeader, t });
    const x = dataRect();
    setTblDlg({ k: 'dedup', rect: x, header: hasHeader(x) });
  };
  /* ---------- kiểu bảng, kiểu PivotTable tự tạo ---------- */
  const [tsDlg, setTsDlg] = useState<null | { mode: 'new' | 'edit'; pivot: boolean; init: TsDef; old?: string }>(null);
  const tsNameErr = (n: string, old?: string) => (!n ? 'Hãy nhập tên kiểu.' : n.length > 255 ? 'Tên kiểu quá dài.' : n.toLowerCase() !== old?.toLowerCase() && (elsOf(n, sheet.tstyles) || PV_STYLES.some((x) => x.id === n)) ? 'Đã có kiểu tên này.' : '');
  const newTs = (pivot: boolean, from?: TsDef) => {
    let n = 1; const base = from ? from.name : pivot ? 'Kiểu PivotTable' : 'Kiểu bảng'; while (tsNameErr(`${base} ${n}`)) n++;
    setTsDlg({ mode: 'new', pivot, init: { name: `${base} ${n}`, kind: pivot ? 'pivot' : 'table', el: from ? JSON.parse(JSON.stringify(from.el)) : {} } });
  };
  /** ghi danh sách kiểu tự tạo; đổi tên thì bảng, báo cáo đang dùng đổi theo; báo cáo PivotTable vẽ lại theo kiểu mới */
  const saveTs = (list: TsDef[], old?: string, now?: string, def?: { pivot: boolean; name?: string }) => {
    pvBypass.current = true;
    try {
      commit((b) => {
        b.forEach((sd) => {
          if (list.length) sd.tstyles = list; else delete sd.tstyles;
          if (def) { const k = def.pivot ? 'defPvs' : 'defTs'; if (def.name) sd[k] = def.name; else delete sd[k]; }
          if (old) {
            for (const k of ['defTs', 'defPvs'] as const) if (sd[k] === old) { if (now) sd[k] = now; else delete sd[k]; }
            if (tablesOf(sd).some((t) => t.style === old)) { sd.tables = tablesOf(sd).map((t) => (t.style === old ? { ...t, style: now ?? DEFAULT_TABLE_STYLE } : t)); delete sd.tableStyle; }
          }
          for (const p0 of sd.pivots ?? []) if (old && p0.style === old) { const p: Pivot = JSON.parse(JSON.stringify(p0)); if (now) p.style = now; else delete p.style; writePivot(sd, p, renderPivot(p, fmtItemOf(p.cache), { defs: list, theme: sd.theme }), measure); }
        });
        return b;
      }, 'any');
    } finally { pvBypass.current = false; }
  };
  const applyTs = (d: TsDef, asDef: boolean) => {
    const dlg = tsDlg; setTsDlg(null); if (!dlg) return;
    const list = tsDefs(book), { raw: _raw, ...clean } = d, was = dlg.pivot ? sheet.defPvs : sheet.defTs;
    const next = dlg.mode === 'edit' ? list.map((x) => (x.name === dlg.old ? clean : x)) : [...list, clean];
    saveTs(next, dlg.old, clean.name, asDef ? { pivot: dlg.pivot, name: clean.name } : was === (dlg.old ?? clean.name) ? { pivot: dlg.pivot } : undefined);
    notify(dlg.mode === 'edit' ? `Đã sửa kiểu “${clean.name}”.` : `Đã tạo kiểu “${clean.name}”.`);
  };
  /** menu chuột phải trên kiểu trong thư viện */
  const tsCtx = (style: string, pivot: boolean): MenuItem[] => {
    const own = sheet.tstyles?.find((d) => d.name === style), isDef = (pivot ? sheet.defPvs ?? 'PivotStyleLight16' : sheet.defTs ?? DEFAULT_TABLE_STYLE) === style, el = elsOf(style, sheet.tstyles);
    return [
      ...(el ? [{ label: 'Nhân bản…', icon: MI.duplicate, onClick: () => newTs(pivot, { name: own ? style : tableStyleLabel(style), kind: 'table', el }) } as MenuItem] : []),
      { label: 'Sửa…', icon: MI.modify, disabled: !own, onClick: () => own && setTsDlg({ mode: 'edit', pivot, init: { ...own, el: JSON.parse(JSON.stringify(own.el)) }, old: own.name }) },
      { label: 'Xóa', icon: MI.del, disabled: !own, onClick: () => { saveTs(tsDefs(book).filter((x) => x.name !== style), style); notify(`Đã xóa kiểu "${style}".`); } },
      { sep: true },
      { label: 'Đặt làm mặc định', icon: MI.applyStyle, checked: isDef, onClick: () => saveTs(tsDefs(book), undefined, undefined, { pivot, name: isDef ? undefined : style }) },
    ];
  };
  const pvThumb = (st: (typeof PV_STYLES)[number]) => <svg width={52} height={40} viewBox="0 0 52 40"><rect x="1" y="1" width="50" height="9" fill={st.head} />{[0, 1, 2].map((k) => <line key={k} x1="2" x2="50" y1={16 + k * 7} y2={16 + k * 7} stroke="#bfbfbf" strokeWidth="0.6" />)}<rect x="1" y="32" width="50" height="7" fill={st.head} /><rect x="1" y="1" width="50" height="38" fill="none" stroke={st.line} strokeWidth="0.8" /></svg>;
  const pvGallery = (p: Pivot): MenuItem[] => {
    const own = (sheet.tstyles ?? []).filter((d) => d.kind !== 'table'), pick = (id: string) => () => pvEdit((x) => { x.style = id; }), isOwn = !!own.find((d) => d.name === p.style);
    return [
      ...(own.length ? [{ header: true, label: 'Tùy chỉnh' } as MenuItem, ...own.map((d): MenuItem => ({ label: d.name, compact: true, checked: p.style === d.name, preview: <PivotThumb def={d} theme={sheet.theme} />, onClick: pick(d.name), ctx: () => tsCtx(d.name, true) }))] : []),
      { header: true, label: 'Có sẵn' }, ...PV_STYLES.map((st): MenuItem => ({ label: st.label, compact: true, checked: !isOwn && pvStyleOf(p).id === st.id, preview: pvThumb(st), onClick: pick(st.id), ctx: () => tsCtx(st.id, true) })),
      { sep: true }, { label: 'Kiểu PivotTable mới…', icon: MI.table, onClick: () => newTs(true) },
    ];
  };
  /** thư viện kiểu bảng (Nhạt / Trung bình / Đậm) dạng lưới như Excel; t: bảng đang chọn (thư viện ở Thiết kế bảng có "Không có", Xóa) */
  const tableGallery = (onPick: (style: string) => void, t?: TableDef | null): MenuItem[] => {
    const opts = t ? { noHeader: t.noHeader, total: t.total, banded: t.banded, firstCol: t.firstCol, lastCol: t.lastCol, bandCols: t.bandCols } : undefined;
    const cur = t ? styleOf(t) : undefined;
    const thumb = (style: string): MenuItem => ({ label: style ? tableStyleLabel(style) : 'Không có', compact: true, checked: cur === style, preview: <TableThumb style={style} opts={opts} theme={sheet.theme} defs={sheet.tstyles} />, ctx: style ? () => tsCtx(style, false) : undefined, hover: t ? (on) => setTsPreview(on ? { t, style } : null) : undefined, onClick: () => onPick(style) });
    const own = (sheet.tstyles ?? []).filter((d) => d.kind !== 'pivot');
    return [
      ...(own.length ? [{ header: true, label: 'Tùy chỉnh' } as MenuItem, ...own.map((d) => thumb(d.name))] : []),
      ...TABLE_GROUPS.flatMap((g): MenuItem[] => [{ header: true, label: g.label }, ...(t && g.id === 'Light' ? [thumb('')] : []), ...TABLE_STYLE_NAMES.filter((n) => n.startsWith('TableStyle' + g.id)).map(thumb)]),
      { sep: true },
      ...(t ? [{ label: 'Xóa', icon: MI.clearFormat, onClick: () => setTableStyle(t, '') } as MenuItem] : []),
      { label: 'Kiểu bảng mới…', icon: MI.table, onClick: () => newTs(false) },
      { label: 'Kiểu PivotTable mới…', icon: MI.table, onClick: () => newTs(true) },
    ];
  };

  /* ---------- biểu đồ trên trang tính ---------- */
  const specFromSel = (): ChartSpec => {
    const x = dataRect();
    const head = hasHeader(x);
    const from = head ? x.r0 + 1 : x.r0;
    const txtCol = Array.from({ length: x.r1 - from + 1 }, (_, i) => safeVal(from + i, x.c0)).some((v) => typeof v === 'string' && v !== '');
    const catC = txtCol ? x.c0 : -1;
    const cats: string[] = [];
    const rows: number[] = [];
    for (let r = from; r <= x.r1; r++) {
      const lab = catC >= 0 ? String(safeVal(r, catC)) : String(r - from + 1);
      if (catC >= 0 && (!lab || /^tổng/i.test(lab))) continue;
      cats.push(lab); rows.push(r);
    }
    const series: ChartSpec['series'] = [];
    const serCols: number[] = [];
    for (let c = catC >= 0 ? x.c0 + 1 : x.c0; c <= x.c1 && series.length < 6; c++) {
      const vals = rows.map((r) => safeVal(r, c));
      if (!vals.some((v) => typeof v === 'number')) continue;
      series.push({ name: head ? String(safeVal(x.r0, c)) : `Chuỗi ${series.length + 1}`, values: vals.map((v) => (typeof v === 'number' ? v : 0)) });
      serCols.push(c);
    }
    selRefs.current = undefined;
    if (!series.length || !cats.length) return { ...DEFAULT_CHART };
    // công thức vùng nguồn (ghi vào XLSX để Excel liên kết dữ liệu) – chỉ khi các hàng liền nhau
    const rws = rows.slice(0, 24);
    if (rws.every((r, i) => r === rws[0] + i)) {
      const q = `'${sheet.name.replace(/'/g, "''")}'!`;
      const rng = (c: number) => `${q}$${colName(c)}$${rws[0] + 1}:$${colName(c)}$${rws[rws.length - 1] + 1}`;
      selRefs.current = { cat: catC >= 0 ? rng(catC) : undefined, ser: serCols.map((c) => ({ name: head ? `${q}$${colName(c)}$${x.r0 + 1}` : undefined, vals: rng(c) })) };
    }
    const many = cats.length > 8;
    return { ...DEFAULT_CHART, type: many ? 'bar' : DEFAULT_CHART.type, title: series.length === 1 ? series[0].name : sheet.name, cats: cats.slice(0, 24), series: series.map((q) => ({ ...q, values: q.values.slice(0, 24) })), w: 560, h: many ? Math.min(560, 90 + Math.min(24, cats.length) * 24) : 300 };
  };
  const selRefs = useRef<ChartRefs | undefined>(undefined);
  const chartInit = useRef<ChartSpec | null>(null);
  const sameData = (a: ChartSpec, b: ChartSpec) => JSON.stringify([a.cats, a.series]) === JSON.stringify([b.cats, b.series]);
  const moveChart = (k: number, e: React.MouseEvent) => {
    e.stopPropagation(); e.preventDefault();
    setSelChart(k); setSelPic(null);
    const el = e.currentTarget as HTMLElement, z = zoom / 100;
    const x0 = e.clientX, y0 = e.clientY, ch = sheet.charts![k];  document.documentElement.classList.add('obj-drag');
    let nx = ch.x, ny = ch.y;
    const mm = (ev: MouseEvent) => { nx = Math.max(0, ch.x + (ev.clientX - x0) / z); ny = Math.max(0, ch.y + (ev.clientY - y0) / z); el.style.left = nx + 'px'; el.style.top = ny + 'px'; };
    const up = () => { document.documentElement.classList.remove('obj-drag'); window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up); if (nx !== ch.x || ny !== ch.y) setSheet((S) => { S.charts![k] = { ...S.charts![k], x: Math.round(nx), y: Math.round(ny) }; }, false); gridRef.current?.focus(); };
    window.addEventListener('mousemove', mm); window.addEventListener('mouseup', up);
  };
  /** mũi tên truy vết tính theo độ rộng cột, chiều cao hàng nên đúng cả khi ô ở ngoài khung nhìn, có hàng/cột ẩn hay thu phóng */
  const traceArrows = () => {
    if (!trace || trace.sheet !== active) return null;
    const xs = [showHead ? HW : 0], ys = [showHead ? HH : 0], X = (c: number) => { while (xs.length <= c) xs.push(xs[xs.length - 1] + colW(xs.length - 1)); return xs[c]; };
    const Y = (r: number) => { while (ys.length <= r) { const k = ys.length - 1; ys.push(ys[k] + (hiddenRows.has(k) ? 0 : rowH(k))); } return ys[r]; };
    const box = (x: { r0: number; c0: number; r1: number; c1: number }) => { const c1 = Math.min(x.c1, COLS - 1), r1 = Math.min(x.r1, ROWS - 1); return { x: X(x.c0), y: Y(x.r0), w: X(c1 + 1) - X(x.c0), h: Y(r1 + 1) - Y(x.r0) }; };
    const p = parseAddr(trace.from)!, f = box({ r0: p[0], c0: p[1], r1: p[0], c1: p[1] }), fx = f.x + f.w / 2, fy = f.y + f.h / 2, pre = trace.kind === 'pre';
    const near = trace.boxes.filter((x) => x.s === active).slice(0, 200), far = trace.boxes.filter((x) => x.s !== active);
    // biểu tượng trang khác đặt chéo phía trên (hoặc dưới khi ô ở hàng đầu), bên trái (ô tham chiếu) hoặc phải (ô phụ thuộc)
    const ix = pre && f.x - xs[0] > 34 ? f.x - 30 : f.x + f.w + 14, iy = f.y - ys[0] > 26 ? f.y - 22 : f.y + f.h + 6;
    return (
      <svg className={'trace-svg ' + trace.kind} width="100%" height="100%">
        <defs><marker id="tr-ar" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0,0 L10,5 L0,10 z" /></marker></defs>
        <rect className="from" x={f.x + 1} y={f.y + 1} width={Math.max(0, f.w - 2)} height={Math.max(0, f.h - 2)} />
        {near.map((n, i) => { const b = box(n), bx = b.x + Math.min(b.w, colW(n.c0)) / 2, by = b.y + Math.min(b.h, 24) / 2; return <g key={i}><rect x={b.x + 1} y={b.y + 1} width={Math.max(0, b.w - 2)} height={Math.max(0, b.h - 2)} /><circle cx={pre ? bx : fx} cy={pre ? by : fy} r={3} /><line x1={pre ? bx : fx} y1={pre ? by : fy} x2={pre ? fx : bx} y2={pre ? fy : by} markerEnd="url(#tr-ar)" /></g>; })}
        {!!far.length && (
          <g className="far" onMouseDown={(e) => { e.stopPropagation(); e.preventDefault(); if (far.length === 1) goRef(boxRef(far[0])); else setMenu({ x: e.clientX, y: e.clientY, items: far.slice(0, 100).map((x) => ({ label: boxRef(x), icon: MI.name, onClick: () => goRef(boxRef(x)) })) }); }}>
            <line x1={pre ? ix + 10 : fx} y1={pre ? iy + 8 : fy} x2={pre ? fx : ix + 10} y2={pre ? fy : iy + 8} markerEnd="url(#tr-ar)" />
            <rect className="ico" x={ix} y={iy} width={20} height={16} rx={2} /><path d={`M${ix} ${iy + 5}h20M${ix} ${iy + 10.5}h20M${ix + 7} ${iy}v16`} />
            <title>{far.slice(0, 12).map(boxRef).join('\n')}</title>
          </g>
        )}
      </svg>
    );
  };

  /* ---------- Ribbon ---------- */
  /* ô Định dạng số trên Ribbon như Excel: Chung, Số, Tiền tệ, Kế toán, Ngày dạng ngắn/dài, Giờ, Phần trăm, Phân số, Khoa học, Văn bản, Định dạng số khác… */
  const NF_RIBBON: [string, string | undefined][] = [['Chung', undefined], ['Số', 'c:0.00'], ['Tiền tệ', 'currency'], ['Kế toán', 'c:_-* #,##0 "₫"_-;-* #,##0 "₫"_-;_-* "-" "₫"_-;_-@_-'], ['Ngày dạng ngắn', 'date'], ['Ngày dạng dài', 'c:' + DATE_TYPES[1][0]],
    ['Giờ', 'c:h:mm:ss'], ['Phần trăm', 'percent2'], ['Phân số', 'c:# ?/?'], ['Khoa học', 'c:0.00E+00'], ['Văn bản', 'text']];
  const curFmt = curCell?.s?.fmt ?? 'general';
  const nfLabel = (() => {
    if (curFmt === 'checkbox') return 'Chung';
    const code = codeFromFmt(curFmt === 'general' ? undefined : curFmt), cat = catOf(code);
    if (cat === 'date') return code === DATE_TYPES[1][0] ? 'Ngày dạng dài' : 'Ngày dạng ngắn';
    const m: Record<string, string> = { general: 'Chung', number: 'Số', currency: 'Tiền tệ', accounting: 'Kế toán', time: 'Giờ', percent: 'Phần trăm', fraction: 'Phân số', scientific: 'Khoa học', text: 'Văn bản' };
    return m[cat] ?? 'Tùy chỉnh';
  })();
  const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
  const sizeStep = (d: 1 | -1) => styleSel((st) => { const cur = st.size ?? 11; const i = SIZES.findIndex((x) => (d > 0 ? x > cur : x >= cur)); const nx = d > 0 ? (i < 0 ? cur : SIZES[i]) : (i <= 0 ? SIZES[0] : SIZES[i - 1]); return { ...st, size: nx }; });
  /* Nhóm Số: phân cách hàng nghìn bấm nhanh (như nút dấu phẩy của Excel) và chọn nhanh đơn vị tiền tệ */
  const grouped1000 = /^(int|number\d|currency\d?)$/.test(curFmt) || (curFmt.startsWith('c:') && curFmt.includes('#,##'));
  const toggleThousands = () => styleSel((st) => {
    const f = st.fmt ?? 'general';
    if (grouped1000) return { ...st, fmt: f === 'int' || /^number\d$/.test(f) ? 'general' : f };
    const m = /^number(\d)$/.exec(f);
    return { ...st, fmt: m ? `number${m[1]}` : 'int' };
  });
  const thouMenu: MenuItem[] = [
    { label: '1.000 – phân cách hàng nghìn, không số lẻ', icon: MI.thou0, onClick: () => styleSel({ fmt: 'int' }) },
    { label: '1.000,00 – phân cách hàng nghìn, 2 số lẻ', icon: MI.thou2, onClick: () => styleSel({ fmt: 'number2' }) },
    { label: '1.000,0 – phân cách hàng nghìn, 1 số lẻ', icon: MI.thou1, onClick: () => styleSel({ fmt: 'number1' }) },
    { label: '1 tr – làm tròn triệu', icon: MI.thouM, onClick: () => styleSel({ fmt: 'c:#,##0,," tr"' }) },
    { label: '1000 – bỏ phân cách', icon: MI.thouNone, onClick: () => styleSel({ fmt: 'general' }) },
    { sep: true },
    { label: 'Định dạng số khác…', icon: MI.formatCells, onClick: () => openFormat('num') },
  ];
  const curMenu: MenuItem[] = [
    { label: '₫  Đồng Việt Nam', icon: MI.curVnd, onClick: () => styleSel({ fmt: 'currency' }) },
    { label: '$  Đô la Mỹ', icon: MI.curUsd, onClick: () => styleSel({ fmt: 'c:"$"#,##0.00' }) },
    { label: '€  Euro', icon: MI.curEur, onClick: () => styleSel({ fmt: 'c:#,##0.00 "€"' }) },
    { label: '¥  Yên Nhật / Nhân dân tệ', icon: MI.curYen, onClick: () => styleSel({ fmt: 'c:"¥"#,##0' }) },
    { label: '£  Bảng Anh', icon: MI.curGbp, onClick: () => styleSel({ fmt: 'c:"£"#,##0.00' }) },
    { sep: true },
    { label: 'Định dạng tiền tệ khác…', icon: MI.formatCells, onClick: () => openFormat('num') },
  ];
  const decStep = (d: number) => styleSel((st) => {
    const f = st.fmt ?? 'general';
    if (f.startsWith('c:') || f === 'general') {
      // dạng Chung: bắt đầu từ số chữ số thập phân đang hiện ở ô hiện hành
      const shown = f === 'general' ? /,(\d+)$/.exec(display(bookApi, active, curAddr, st.fmt).text)?.[1].length ?? 0 : 0;
      return { ...st, fmt: fmtFromCode(stepDecimals(f === 'general' ? '0' + (shown ? '.' + '0'.repeat(shown) : '') : f.slice(2), d > 0 ? 1 : -1)) ?? 'c:0' };
    }
    const m = /^(number|currency|percent)(\d)?$/.exec(f);
    const base = m ? m[1] : f === 'int' || f === 'general' ? 'number' : null;
    if (!base) return st;
    const cur = m?.[2] !== undefined ? +m[2] : base === 'number' && m ? 2 : f === 'int' || f === 'general' ? 0 : 0;
    return { ...st, fmt: base + Math.max(0, Math.min(6, cur + d)) };
  });
  const fnMenu = (cat: string): MenuItem[] => FN_CATALOG.filter((f) => f[1] === cat).map(([n, , syn, d]) => ({ label: `${n} — ${d}`, shortcut: '', onClick: () => { setEditing(curAddr); setDraft(`=${n}(`); notify(syn); } }));
  /* Danh sách tên vùng hiện trong hộp Tên / menu Dùng trong công thức: như Excel, bỏ tên hỏng (#REF!) và tên trỏ sang sổ khác ([1]…);
     tệp dự toán kéo theo hàng chục nghìn tên như vậy từng làm mỗi lần vẽ lại phải đối chiếu 37.000 <option>. Dựng một lần theo defs. */
  const goodNames = useMemo(() => Object.keys(defs).filter((n) => !/#REF!|^'?\[\d+\]/.test(defs[n]) && !n.startsWith('_xlnm.')).slice(0, 10000), [defs]);
  const nameList = useMemo(() => <datalist id="poffice-names">{goodNames.map((n) => <option key={n} value={n} />)}</datalist>, [goodNames]);
  const nameMenu = (): MenuItem[] => goodNames.length ? goodNames.slice(0, 300).map((n) => ({ label: `${defUse(n)}  (${defs[n]})`, icon: MI.name, onClick: () => { setEditing(curAddr); setDraft((editing ? draft : '=') + defUse(n)); } })) : [{ label: 'Chưa có tên nào', disabled: true }];
  const tbl = tableAt(sheet, act[0], act[1]);

  /* ---------- PivotTable và Slicer như Excel (Chèn › PivotTable, Thiết kế bảng › Tổng hợp bằng PivotTable, tab Phân tích PivotTable / Thiết kế PivotTable) ---------- */
  type PvDlg = null | { k: 'place'; mode: 'create' | 'move' | 'source'; src: string; loc: string; err?: string; si?: number; name?: string; /** tạo kèm PivotChart */ chart?: boolean }
    | { k: 'val'; si: number; name: string; i: number } | { k: 'items'; si: number; name: string; f: string; area: PvArea | null } | { k: 'opts'; si: number; name: string }
    | { k: 'group'; si: number; name: string; f: string }
    | { k: 'slicer'; si: number; name?: string; tbl?: string };
  const [pvDlg, setPvDlg] = useState<PvDlg>(null);
  const [pvPaneOn, setPvPaneOn] = useState(true);
  const [selSl, setSelSl] = useState<string | null>(null);
  // chọn ô/trang tính khác thì bỏ chọn slicer (như Excel)
  useEffect(() => { setSelSl(null); }, [anchor, focus, active]);
  const selPv = selChart !== null ? sheet.charts?.[selChart]?.pivot : undefined;
  // đang chọn PivotChart thì thẻ và ngăn trường là của PivotTable cấp số liệu cho nó
  const pvHere = (selPv ? sheet.pivots?.find((q) => q.name === selPv) : undefined) ?? pivotAt(sheet, act[0], act[1]) ?? null;
  const pvFind = (name: string) => { for (let i = 0; i < book.length; i++) { const q = book[i].pivots?.find((x) => x.name === name); if (q) return { si: i, p: q }; } return null; };
  const measure = (t: string, b?: boolean) => textWidth(t, { ...(b ? { b: true } : {}), font: fontOfSheet(sheet).name, size: fontOfSheet(sheet).size });
  /** chữ hiển thị của mục (ngày, số theo định dạng ô nguồn) */
  const fmtItemOf = (c: PvCache) => (f: string, v: string | number) => {
    if (typeof v !== 'number') return v === '' ? BLANK : v;
    const gl = groupLabel(c, f, v); if (gl !== null) return gl;
    const fmt = c.fmts[c.fields.indexOf(f)];
    return fmt ? display({ names: [''], raw: () => String(v) }, 0, 'A1', fmt).text : String(v);
  };
  /** Đọc nguồn: tên bảng hoặc tham chiếu 'Trang'!$A$1:$E$20 → vị trí */
  const resolveSrc = (src: string): { si: number; x: Rect } | null => {
    const t0 = src.trim().replace(/^=/, '');
    for (let i = 0; i < book.length; i++) { const t = tablesOf(book[i]).find((q) => (q.name ?? '').toLowerCase() === t0.toLowerCase()); if (t) return { si: i, x: { r0: t.noHeader ? t.r0 : t.r0, c0: t.c0, r1: t.total ? t.r1 - 1 : t.r1, c1: t.c1 } }; }
    const g = parseGoto(t0); if (!g || g.rects.length !== 1) return null;
    const si = g.sheet ? book.findIndex((b) => b.name.toLowerCase() === g.sheet!.toLowerCase()) : active;
    return si < 0 ? null : { si, x: g.rects[0] };
  };
  const srcText = (si: number, x: Rect) => `${/^[A-Za-z_\p{L}][\p{L}\p{N}_.]*$/u.test(book[si].name) ? book[si].name : `'${book[si].name.replace(/'/g, "''")}'`}!$${colName(x.c0)}$${x.r0 + 1}:$${colName(x.c1)}$${x.r1 + 1}`;
  /** Chụp nguồn dữ liệu vào bộ nhớ đệm (lúc tạo và Làm mới – như Excel) */
  const pivotCacheOf = (src: string): PvCache | string => {
    const loc = resolveSrc(src);
    if (!loc) return 'Tham chiếu nguồn dữ liệu không hợp lệ.';
    const { si, x } = loc; const S = book[si];
    const fields: string[] = [], seen = new Set<string>();
    for (let c = x.c0; c <= x.c1; c++) {
      let n = display(bookApi, si, addr(x.r0, c), S.cells[addr(x.r0, c)]?.s?.fmt).text.trim();
      if (!n) return 'Tên trường PivotTable không hợp lệ. Để tạo báo cáo PivotTable, dữ liệu phải là danh sách có hàng tiêu đề: mọi cột đều có tên.';
      const base = n; let k = 2; while (seen.has(n.toLowerCase())) n = `${base}${k++}`; seen.add(n.toLowerCase()); fields.push(n);
    }
    const recs: (string | number)[][] = [], fmts: (string | undefined)[] = fields.map(() => undefined);
    for (let r = x.r0 + 1; r <= x.r1; r++) {
      const row = fields.map((_, j) => {
        const a = addr(r, x.c0 + j); const v = getValue(bookApi, si, a);
        if (typeof v === 'number') { const q = S.cells[a]; fmts[j] ??= q?.s?.fmt ?? (q && !q.v.startsWith('=') && isNaN(+q.v) && parseDate(q.v) !== null ? 'date' : undefined); return v; } // ngày gõ tay chưa có định dạng riêng
        if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
        return typeof v === 'string' ? v.trim() : display(bookApi, si, a).text;
      });
      if (row.some((v) => v !== '')) recs.push(row);
    }
    return { fields, recs, fmts };
  };
  const pvOwn = { defs: sheet.tstyles, theme: sheet.theme };
  /** Sửa rồi vẽ lại PivotTable (refresh = Làm mới từ nguồn); hỏi khi đè dữ liệu, chặn khi chồng PivotTable khác */
  const pvApply = async (si: number, name: string, mut: (p: Pivot) => void, refresh = false): Promise<boolean> => {
    const p0 = book[si]?.pivots?.find((q) => q.name === name); if (!p0) return false;
    const p: Pivot = JSON.parse(JSON.stringify(p0)); mut(p);
    if (refresh) {
      const c = pivotCacheOf(p.src); if (typeof c === 'string') { notify(c); return false; }
      p.cache = regroup(c, p.cache);
      const ok = (f: string) => p.cache.fields.includes(f);
      p.rows = p.rows.filter((x) => ok(x.f)); p.cols = p.cols.filter((x) => ok(x.f)); p.filters = p.filters.filter((x) => ok(x.f)); p.vals = p.vals.filter((x) => ok(x.f));
    }
    const rd = renderPivot(p, fmtItemOf(p.cache), pvOwn);
    const clash = pivotClash(book[si], p0, rd.out);
    if (clash === 'pivot') { notify('Báo cáo PivotTable không thể chồng lên một báo cáo PivotTable khác.'); return false; }
    if (clash === 'data' && (await askChoice('Ở đây đã có dữ liệu. Bạn có muốn thay thế không?', [{ id: 'ok', label: 'OK', primary: true }, { id: 'cancel', label: 'Hủy' }], 'P.Office Sheet')) !== 'ok') return false;
    pvBypass.current = true;
    // bỏ nhóm, đổi cách nhóm hoặc nguồn mất cột: slicer của trường không còn nữa thì gỡ theo
    const gone = (q: Slicer) => q.pv === name && !p.cache.fields.includes(q.f);
    try { return commit((b) => { writePivot(b[si], p, rd, measure); syncPivotCharts(b, name, rd, p.name); b.forEach((S) => { if (S.slicers?.some(gone)) { S.slicers = S.slicers.filter((q) => !gone(q)); if (!S.slicers.length) delete S.slicers; } }); return b; }, book[si].protected ? 'pivotTables' : undefined); } finally { pvBypass.current = false; }
  };
  const pvApplyRef = useRef(pvApply); pvApplyRef.current = pvApply;
  const pvHereRef = useRef(pvHere); pvHereRef.current = pvHere;
  const pvEdit = (fn: (p: Pivot) => void) => { if (pvHere) void pvApply(active, pvHere.name, fn); };
  /** PivotChart mới đặt bên phải báo cáo, số liệu theo báo cáo */
  const newPvChart = (S: SheetData, p: Pivot, rd: PvRender): SChart => {
    const o = rd.out, at = geomOf(S).toPx(o.c1 + 2, 0, o.r0, 0), x = at.x + HEAD_W, y = at.y + HEAD_H;
    return { spec: { ...DEFAULT_CHART, type: 'col', title: '', legend: 'right', w: 520, h: 320, cats: rd.chart!.cats, series: rd.chart!.series }, x, y, pivot: p.name };
  };
  const insertPivotChart = () => {
    const p = pvHere; if (!p) { openCreatePivot(null, true); return; }
    const rd = renderPivot(p, fmtItemOf(p.cache), pvOwn), n = sheet.charts?.length ?? 0;
    setSheet((S) => { S.charts = [...(S.charts ?? []), newPvChart(S, p, rd)]; }, false); setSelChart(n); setPvPaneOn(true);
  };
  /** menu chuột phải của PivotChart */
  const pvChartMenu = (k: number): MenuItem[] => {
    const ch = sheet.charts![k], p = pivotOf(book, ch); if (!p) return [];
    const si = book.findIndex((S) => S.pivots?.includes(p)), put = (f: (c: SChart) => void) => setSheet((S) => { const c = { ...S.charts![k] }; f(c); S.charts![k] = c; }, false);
    const fl = [...p.filters.map((x) => ['filters', x.f] as const), ...p.rows.map((x) => ['rows', x.f] as const), ...p.cols.map((x) => ['cols', x.f] as const)];
    return [
      { label: 'Kiểu biểu đồ', icon: MI.chart, sub: CHART_TYPES.filter((t) => t.id !== 'scatter').map((t) => ({ label: t.label, icon: <t.icon size={16} strokeWidth={1.4} />, checked: ch.spec.type === t.id, onClick: () => put((c) => { c.spec = { ...c.spec, type: t.id }; }) })) },
      { label: 'Lọc mục', icon: MI.filter, disabled: !fl.length, sub: fl.map(([a, f]) => ({ label: rawA(f)!, icon: null, checked: !!p.hide?.[f]?.length, onClick: () => setPvDlg({ k: 'items', si, name: p.name, f, area: a }) })) },
      { label: 'Làm mới số liệu', icon: <RefreshCw size={16} strokeWidth={1.4} />, onClick: () => void pvApply(si, p.name, () => undefined, true) },
      { label: ch.noBtn ? 'Hiện các nút trường' : 'Ẩn các nút trường', icon: <ListTree size={16} strokeWidth={1.4} />, onClick: () => put((c) => { if (c.noBtn) delete c.noBtn; else c.noBtn = true; }) },
      { sep: true },
    ];
  };
  const openCreatePivot = (fromTable?: TableDef | null, chart?: boolean) => {
    const t = fromTable ?? tableAt(sheet, act[0], act[1]);
    let src = '';
    if (t?.name) src = t.name;
    else { const x = r1 > r0 || c1 > c0 ? selRect : currentRegion(act[0], act[1]); if (x.r1 > x.r0 || x.c1 > x.c0 || has(x.r0, x.c0)) src = srcText(active, x); }
    setPvDlg({ k: 'place', mode: 'create', src, loc: '', ...(chart ? { chart } : {}) });
  };
  const resolveLoc = (loc: string): { si: number; r: number; c: number } | null => {
    const g = parseGoto(loc); if (!g || !g.rects.length) return null;
    const si = g.sheet ? book.findIndex((b) => b.name.toLowerCase() === g.sheet!.toLowerCase()) : active;
    return si < 0 ? null : { si, r: g.rects[0].r0, c: g.rects[0].c0 };
  };
  const placePivot = async (src: string, where: 'new' | 'here', loc: string) => {
    const d = pvDlg; if (d?.k !== 'place') return;
    const err = (m: string) => setPvDlg((x) => (x?.k === 'place' ? { ...x, err: m } : x));
    if (d.mode === 'source') {
      const f = pvFind(d.name!); if (!f) return;
      const c = pivotCacheOf(src); if (typeof c === 'string') return err(c);
      setPvDlg(null); void pvApply(f.si, f.p.name, (p) => { p.src = src.trim(); }, true); return;
    }
    const cache = d.mode === 'move' ? pvFind(d.name!)?.p.cache : pivotCacheOf(src);
    if (!cache) return;
    if (typeof cache === 'string') return err(cache);
    const base: Pivot = d.mode === 'move' ? JSON.parse(JSON.stringify(pvFind(d.name!)!.p)) : { name: newPivotName(book), src: src.trim(), r: 2, c: 0, rows: [], cols: [], vals: [], filters: [], cache, ...(sheet.defPvs ? { style: sheet.defPvs } : {}) };
    if (where === 'new') {
      if (!structOk()) return;
      const at = active; const p = { ...base, r: 2, c: 0 }; delete p.out;
      const rd = renderPivot(p, fmtItemOf(cache), pvOwn);
      const from = d.mode === 'move' ? pvFind(d.name!) : null;
      pvBypass.current = true;
      try {
        commit((b) => {
          if (from) removePivot(b[from.si], base.name);
          b.splice(at, 0, { name: uniqueName(b, `Trang ${b.length + 1}`), cells: {}, setup: defaultSetup(), ...(b[0]?.defFont ? { defFont: { ...b[0].defFont } } : {}), ...sharedOf(b) });
          writePivot(b[at], p, rd, measure); if (d.mode === 'move') syncPivotCharts(b, base.name, rd); if (d.chart) b[at].charts = [newPvChart(b[at], p, rd)]; return b;
        });
      } finally { pvBypass.current = false; }
      setActive(at); setGroup([at]); setPvDlg(null); setPvPaneOn(true);
      setTimeout(() => { selectRect({ r0: 2, c0: 0, r1: 2, c1: 0 }); if (d.chart) setTimeout(() => setSelChart(0), 0); }, 0);
      return;
    }
    const t = resolveLoc(loc); if (!t) return err('Tham chiếu đích không hợp lệ.');
    const p: Pivot = { ...base, r: t.r, c: t.c }; delete p.out;
    const rd = renderPivot(p, fmtItemOf(cache), pvOwn);
    const from = d.mode === 'move' ? pvFind(d.name!) : null;
    const tmp = from && from.si === t.si ? { ...book[t.si], pivots: book[t.si].pivots?.filter((q) => q.name !== base.name), cells: Object.fromEntries(Object.entries(book[t.si].cells).filter(([a]) => { const o = from.p.out; const rc = parseAddr(a); return !(o && rc && rc[0] >= o.r0 && rc[0] <= o.r1 && rc[1] >= o.c0 && rc[1] <= o.c1); })) } : book[t.si];
    const clash = pivotClash(tmp, p, rd.out);
    if (clash === 'pivot') return err('Báo cáo PivotTable không thể chồng lên một báo cáo PivotTable khác.');
    if (clash === 'data' && (await askChoice('Ở đây đã có dữ liệu. Bạn có muốn thay thế không?', [{ id: 'ok', label: 'OK', primary: true }, { id: 'cancel', label: 'Hủy' }], 'P.Office Sheet')) !== 'ok') return;
    pvBypass.current = true;
    try { commit((b) => { if (from) removePivot(b[from.si], base.name); writePivot(b[t.si], p, rd, measure); if (d.chart) b[t.si].charts = [...(b[t.si].charts ?? []), newPvChart(b[t.si], p, rd)]; return b; }); } finally { pvBypass.current = false; }
    setActive(t.si); setGroup([t.si]); setPvDlg(null); setPvPaneOn(true);
    const nCh = book[t.si].charts?.length ?? 0; setTimeout(() => { selectRect({ r0: t.r, c0: t.c, r1: t.r, c1: t.c }); if (d.chart) setTimeout(() => setSelChart(nCh), 0); }, 0);
  };
  /** Chọn cả báo cáo rồi Delete = xóa PivotTable (như Excel); Delete trong một phần báo cáo bị chặn */
  const pvDeleteSel = (): boolean => {
    const ps = sheet.pivots?.filter((q) => q.out && q.out.r0 <= r1 && q.out.r1 >= r0 && q.out.c0 <= c1 && q.out.c1 >= c0) ?? [];
    if (!ps.length) return false;
    const whole = ps.every((q) => r0 <= q.out!.r0 && r1 >= q.out!.r1 && c0 <= q.out!.c0 && c1 >= q.out!.c1);
    if (!whole) { notify(PV_MSG); return true; }
    pvBypass.current = true;
    try { commit((b) => { ps.forEach((q) => removePivot(b[active], q.name)); clearSel0(b); b.forEach((S) => { if (S.slicers) { S.slicers = S.slicers.filter((x) => !x.pv || !ps.some((q) => q.name === x.pv)); if (!S.slicers.length) delete S.slicers; } }); return b; }); } finally { pvBypass.current = false; }
    return true;
  };
  const clearSel0 = (b: SheetData[]) => forSel(b, (S, a) => { if (S.cells[a]) S.cells[a] = { ...S.cells[a], v: '' }; });
  /** ô báo cáo đang chọn thuộc trường nào (Trường hiện hoạt, menu chuột phải) */
  const pvMeta = (p: Pivot, r: number, c: number) => renderPivot(p, fmtItemOf(p.cache), pvOwn).cells.find((x) => x.r === r && x.c === c)?.m ?? null;
  const pvRefreshAll = () => { const names = book.flatMap((S, i) => (S.pivots ?? []).map((q) => [i, q.name] as const)); if (!names.length) return notify('Sổ làm việc chưa có PivotTable.'); void (async () => { for (const [i, n] of names) await pvApply(i, n, () => undefined, true); notify(`Đã làm mới ${names.length} PivotTable.`); })(); };
  const pvRefreshAllRef = useRef(pvRefreshAll); pvRefreshAllRef.current = pvRefreshAll;
  /* ---------- Slicer ---------- */
  const slicerItems = (x: Slicer): { items: { id: string; label: string; on: boolean; has: boolean }[]; filtered: boolean } => {
    if (x.pv) {
      const f = pvFind(x.pv); if (!f) return { items: [], filtered: false };
      const p = f.p, c = p.cache, j = c.fields.indexOf(x.f), lab = fmtItemOf(c);
      const hid = new Set(p.hide?.[x.f] ?? []);
      const others = Object.entries(p.hide ?? {}).filter(([k, h]) => k !== x.f && h.length && c.fields.includes(k)).map(([k, h]) => [c.fields.indexOf(k), new Set(h)] as const);
      const live = new Set(c.recs.filter((r) => others.every(([q, h]) => !h.has(itemId(r[q] ?? '')))).map((r) => itemId(r[j] ?? '')));
      return { items: fieldItems(c, x.f).map((v) => ({ id: itemId(v), label: v === '' ? BLANK : lab(x.f, v), on: !hid.has(itemId(v)), has: live.has(itemId(v)) })), filtered: hid.size > 0 };
    }
    const t = tablesOf(sheet).find((q) => q.name === x.tbl); if (!t) return { items: [], filtered: false };
    const col = slicerCol(t, x.f); if (col < 0) return { items: [], filtered: false };
    const [d0, d1] = dataRows(t); const f = ownsFilter(t, sheet.filter) ? sheet.filter! : null;
    const hid = new Set(f?.hide[col] ?? []);
    const txt = (r: number, c: number) => display(bookApi, active, addr(r, c), sheet.cells[addr(r, c)]?.s?.fmt).text;
    const vals = new Map<string, unknown>(), live = new Set<string>(), others = f ? hideSets(f).filter(([c]) => c !== col) : [];
    for (let r = d0; r <= d1; r++) {
      const v = txt(r, col); if (!vals.has(v)) vals.set(v, safeVal(r, col));
      if (others.every(([c, h]) => !h.has(txt(r, c)))) live.add(v);
    }
    return { items: orderVals(vals).map((v) => ({ id: v, label: v || BLANK, on: !hid.has(v), has: live.has(v) })), filtered: hid.size > 0 };
  };
  const slicerCol = (t: TableDef, f: string) => { for (let c = t.c0; c <= t.c1; c++) { const h = (t.noHeader ? t.hdr?.[c - t.c0] : sheet.cells[addr(t.r0, c)]?.v) ?? ''; if (h === f) return c; } return -1; };
  const slicerSet = (x: Slicer, hide: string[]) => {
    if (x.pv) { const f = pvFind(x.pv); if (f) void pvApply(f.si, x.pv, (p) => { p.hide = { ...(p.hide ?? {}) }; if (hide.length) p.hide[x.f] = hide; else delete p.hide[x.f]; }); return; }
    const t = tablesOf(sheet).find((q) => q.name === x.tbl); if (!t) return;
    const col = slicerCol(t, x.f);
    setSheet((S) => { if (!ownsFilter(t, S.filter)) S.filter = { ...filterRectOf(t), hide: {} }; S.filter = { ...S.filter!, hide: { ...S.filter!.hide, [col]: hide } }; }, false);
  };
  const slicerPick = (x: Slicer, id: string, add: boolean) => {
    const { items } = slicerItems(x);
    const on = new Set(items.filter((i) => i.on).map((i) => i.id));
    // như Excel: bấm thường = chỉ giữ mục đó; Chọn nhiều/Ctrl + bấm = bật/tắt riêng mục đó (kể cả khi đang chọn tất cả)
    let next: Set<string>;
    if (add) { next = new Set(on); if (next.has(id)) next.delete(id); else next.add(id); if (!next.size) return; }
    else next = new Set([id]);
    slicerSet(x, items.filter((i) => !next.has(i.id)).map((i) => i.id));
  };
  const removeSlicer = (id: string) => { setSheet((S) => { S.slicers = S.slicers?.filter((q) => q.id !== id); if (!S.slicers?.length) delete S.slicers; }, false); setSelSl(null); };
  const insertSlicers = (fs: string[]) => {
    const d = pvDlg; if (d?.k !== 'slicer') return;
    setPvDlg(null);
    const anchor = d.name ? pvFind(d.name)?.p.out : tablesOf(sheet).find((q) => q.name === d.tbl);
    let x0 = 0; for (let c = 0; c <= (anchor ? anchor.c1 : act[1]) + 1; c++) x0 += colW(c);
    let y0 = 0; for (let r = 0; r < (anchor ? anchor.r0 : act[0]); r++) y0 += rowH(r);
    const used = new Set(book.flatMap((S) => (S.slicers ?? []).map((q) => q.cap ?? q.f)));
    setSheet((S) => {
      S.slicers = [...(S.slicers ?? []), ...fs.map((f, k) => {
        let cap = f, n = 1; while (used.has(cap)) cap = `${f} ${++n}`; used.add(cap);
        return { id: Math.random().toString(36).slice(2, 9), ...(d.name ? { pv: d.name } : { tbl: d.tbl }), f, cap, x: x0 + k * 24, y: y0 + k * 24, w: 180, h: 220 } as Slicer;
      })];
    }, false);
    notify(fs.length > 1 ? `Đã chèn ${fs.length} slicer.` : `Đã chèn slicer “${fs[0]}”.`);
  };
  const dragSlicer = (id: string, e: React.MouseEvent, mode: 'move' | 'size') => {
    e.stopPropagation(); e.preventDefault(); setSelSl(id); setSelPic(null); setSelChart(null);
    const z = zoom / 100, X0 = e.clientX, Y0 = e.clientY; const q = sheet.slicers!.find((v) => v.id === id)!;
    let nx = q.x, ny = q.y, nw = q.w, nh = q.h;
    const el = (e.currentTarget as HTMLElement).closest('.slicer') as HTMLElement | null;
    const mm = (ev: MouseEvent) => { const dx = (ev.clientX - X0) / z, dy = (ev.clientY - Y0) / z; if (mode === 'move') { nx = Math.max(0, q.x + dx); ny = Math.max(0, q.y + dy); } else { nw = Math.max(90, q.w + dx); nh = Math.max(70, q.h + dy); } if (el) { el.style.left = `${HW + nx}px`; el.style.top = `${HH + ny}px`; el.style.width = `${nw}px`; el.style.height = `${nh}px`; } };
    const up = () => { window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up); if (nx !== q.x || ny !== q.y || nw !== q.w || nh !== q.h) setSheet((S) => { S.slicers = S.slicers!.map((v) => (v.id === id ? { ...v, x: Math.round(nx), y: Math.round(ny), w: Math.round(nw), h: Math.round(nh) } : v)); }, false); };
    window.addEventListener('mousemove', mm); window.addEventListener('mouseup', up);
  };
  const SL_COLORS: [string, string][] = [['#4472C4', 'Xanh dương'], ['#ED7D31', 'Cam'], ['#A5A5A5', 'Xám'], ['#FFC000', 'Vàng'], ['#5B9BD5', 'Xanh nhạt'], ['#70AD47', 'Xanh lá']];
  const slEdit = (id: string, fn: (q: Slicer) => void) => setSheet((S) => { S.slicers = S.slicers?.map((v) => { if (v.id !== id) return v; const n = { ...v }; fn(n); return n; }); }, false);
  const slCur = selSl ? sheet.slicers?.find((q) => q.id === selSl) ?? null : null;
  /** hộp Nhóm trường; trường có chữ xen lẫn thì không nhóm được */
  const openGroup = (p: Pivot, f?: string) => {
    if (!f) return notify('Chọn một ô nhãn của trường ngày hoặc trường số trong báo cáo rồi bấm Nhóm trường.');
    if (!groupKind(p.cache, f)) return notify(`Không nhóm được trường “${f}”: mọi giá trị phải là ngày hoặc đều là số.`);
    setPvDlg({ k: 'group', si: active, name: p.name, f });
  };
  /** Shift+Alt+→/← khi đang đứng trong báo cáo PivotTable */
  const pvGroupKey = (on: boolean) => {
    const p = pvHere!, f = pvMeta(p, act[0], act[1])?.f;
    if (on) openGroup(p, f); else if (f && groupOf(p.cache, f)) pvEdit((x) => ungroupField(x, f)); else notify('Trường đang chọn chưa được nhóm.');
  };
  const pvPane = pvHere && pvPaneOn ? (
    <PivotFieldPane pv={pvHere} onEdit={pvEdit} onClose={() => setPvPaneOn(false)}
      onValueSettings={(i) => setPvDlg({ k: 'val', si: active, name: pvHere.name, i })}
      onItems={(f, area) => setPvDlg({ k: 'items', si: active, name: pvHere.name, f, area })}
      onGroup={(f) => openGroup(pvHere, f)} onUngroup={(f) => pvEdit((p) => ungroupField(p, f))}
      menu={(x, y, items) => setMenu({ x, y, items: items as MenuItem[] })} />
  ) : null;
  const pvDialogs = (
    <>
      {hfPicDlg && sheet.setup.hfPics?.[hfPicId(hfPicDlg.key, hfPicDlg.sec)] && <HfPicDialog pic={sheet.setup.hfPics[hfPicId(hfPicDlg.key, hfPicDlg.sec)]} onClose={() => setHfPicDlg(null)} onOk={(q) => { hfPicSet(hfPicDlg.key, hfPicDlg.sec, q); setHfPicDlg(null); }} onRemove={() => { hfPicSet(hfPicDlg.key, hfPicDlg.sec, null); setHfPicDlg(null); }} />}
      {pvDlg?.k === 'place' && <PivotPlaceDialog mode={pvDlg.mode} chart={pvDlg.chart} src={pvDlg.src} loc={pvDlg.loc} sel={`${r0},${c0},${r1},${c1}`} err={pvDlg.err} onClose={() => setPvDlg(null)} onOk={(a, w, l) => void placePivot(a, w, l)} />}
      {pvDlg?.k === 'val' && (() => { const f = pvFind(pvDlg.name); const v = f?.p.vals[pvDlg.i]; return v ? <ValueFieldDialog v={v} onClose={() => setPvDlg(null)} onOk={(nv) => { setPvDlg(null); void pvApply(f!.si, pvDlg.name, (p) => { p.vals[pvDlg.i] = nv; }); }} /> : null; })()}
      {pvDlg?.k === 'items' && (() => { const f = pvFind(pvDlg.name); if (!f) return null; const a = pvDlg.area; const fld = a && a !== 'vals' ? f.p[a].find((x) => x.f === pvDlg.f) : undefined; return (
        <ItemFilterDialog pv={f.p} f={pvDlg.f} label={(v) => fmtItemOf(f.p.cache)(pvDlg.f, v)} sort={fld?.sort} canSort={a === 'rows' || a === 'cols'} onClose={() => setPvDlg(null)}
          onOk={(hide, sort) => { setPvDlg(null); void pvApply(f.si, pvDlg.name, (p) => { p.hide = { ...(p.hide ?? {}) }; if (hide.length) p.hide[pvDlg.f] = hide; else delete p.hide[pvDlg.f]; if (a === 'rows' || a === 'cols') { const x = p[a].find((y) => y.f === pvDlg.f); if (x) { if (sort === 'desc') x.sort = 'desc'; else delete x.sort; } } }); }} />); })()}
      {pvDlg?.k === 'group' && (() => { const f = pvFind(pvDlg.name); return f ? <GroupDialog pv={f.p} f={pvDlg.f} onClose={() => setPvDlg(null)} onOk={(g) => { setPvDlg(null); void pvApply(f.si, pvDlg.name, (p) => groupField(p, g)); }} /> : null; })()}
      {pvDlg?.k === 'opts' && (() => { const f = pvFind(pvDlg.name); return f ? <PivotOptionsDialog pv={f.p} taken={book.flatMap((S) => (S.pivots ?? []).filter((q) => q.name !== pvDlg.name).map((q) => q.name.toLowerCase()))} onClose={() => setPvDlg(null)}
        onOk={(o) => { setPvDlg(null); const old = pvDlg.name; void pvApply(f.si, old, (p) => { p.name = o.name; p.grandRow = o.grandRow; p.grandCol = o.grandCol; p.headers = o.headers; }).then((ok) => { if (ok && o.name !== old) setSheet((S) => { S.slicers = S.slicers?.map((q) => (q.pv === old ? { ...q, pv: o.name } : q)); }, false); }); }} /> : null; })()}
      {pvDlg?.k === 'slicer' && <InsertSlicerDialog fields={pvDlg.name ? pvFind(pvDlg.name)?.p.cache.fields ?? [] : (() => { const t = tablesOf(sheet).find((q) => q.name === pvDlg.tbl); if (!t) return []; const out: string[] = []; for (let c = t.c0; c <= t.c1; c++) out.push((t.noHeader ? t.hdr?.[c - t.c0] : sheet.cells[addr(t.r0, c)]?.v) ?? `Cột${c - t.c0 + 1}`); return out; })()} onClose={() => setPvDlg(null)} onOk={insertSlicers} />}
    </>
  );
  // ===================== Sparkline (L7 – như Excel: Chèn › Sparkline, tab Sparkline, menu chuột phải) =====================
  type SpkDlg = { k: 'make'; mode: 'create' | 'group' | 'single'; type: SparkType; gid?: string; data: string; loc: string; err?: string } | { k: 'empty'; gid: string } | { k: 'axis'; gid: string; which: 'min' | 'max' };
  const [spkDlg, setSpkDlg] = useState<SpkDlg | null>(null);
  const spkHere = sparkAt(sheet.sparks, act[0], act[1]);
  /** ô của nhóm sparkline đang chọn: viền xanh như Excel */
  const spkGrp = spkHere ? new Set(spkHere.g.items.map((x) => addr(x.r, x.c))) : null;
  const refTxt = (x: Rect) => (x.r0 === x.r1 && x.c0 === x.c1 ? addr(x.r0, x.c0) : `${addr(x.r0, x.c0)}:${addr(x.r1, x.c1)}`);
  const sheetQ = (n: string) => (/^[A-Za-z_\p{L}][\p{L}\p{N}_.]*$/u.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
  /** giá trị một sparkline theo thứ tự ô (bỏ hàng/cột ẩn nếu nhóm không "Hiện dữ liệu trong hàng và cột ẩn") */
  const sparkVals = (g: SparkGroup, src: string): SparkPoint[] => {
    const loc = resolveSrc(src); if (!loc) return [];
    const { si, x } = loc; const S = book[si]; const out: SparkPoint[] = [];
    for (let r = x.r0; r <= x.r1; r++) for (let c = x.c0; c <= x.c1; c++) {
      if (!g.hidden && (bookApi.rowHidden?.(si, r) || S.colW?.[c] === 0)) continue;
      const v = S.cells[addr(r, c)]?.v ? getValue(bookApi, si, addr(r, c)) : '';
      out.push(typeof v === 'number' && Number.isFinite(v) ? v : typeof v === 'boolean' ? (v ? 1 : 0) : null);
    }
    return out;
  };
  /** hình vẽ của mọi sparkline trên trang (tính một lần mỗi lần vẽ lại) */
  const sparkView = useMemo(() => {
    const m = new Map<string, { g: SparkGroup; vals: SparkPoint[]; range?: { min: number; max: number } }>();
    for (const g of sheet.sparks ?? []) {
      const all = g.items.map((it) => sparkVals(g, it.src));
      const range = groupRange(g, all);
      g.items.forEach((it, i) => m.set(addr(it.r, it.c), { g, vals: all[i], range }));
    }
    return m;
  }, [book, active, bookApi]); // eslint-disable-line react-hooks/exhaustive-deps
  const spkEdit = (gid: string, mut: (g: SparkGroup) => void) => setSheet((S) => { S.sparks = (S.sparks ?? []).map((g) => { if (g.id !== gid) return g; const n = JSON.parse(JSON.stringify(g)) as SparkGroup; mut(n); return n; }); }, false);
  const newSpkId = () => { let i = 1; const ids = new Set(book.flatMap((S) => (S.sparks ?? []).map((g) => g.id))); while (ids.has(`spk${i}`)) i++; return `spk${i}`; };
  /** Chèn › Sparkline › Đường/Cột/Thắng-Thua: vùng chọn có dữ liệu → Dải dữ liệu; vùng trống → Dải vị trí (như Excel) */
  const openSpark = (type: SparkType) => {
    let any = false; for (let r = r0; r <= r1 && !any; r++) for (let c = c0; c <= c1 && !any; c++) if (sheet.cells[addr(r, c)]?.v) any = true;
    setSpkDlg({ k: 'make', mode: 'create', type, data: any ? refTxt(selRect) : '', loc: any ? '' : refTxt(selRect) });
  };
  const makeSpark = (data: string, loc: string) => {
    const d = spkDlg; if (d?.k !== 'make') return;
    const err = (m: string) => setSpkDlg({ ...d, data, loc, err: m });
    const g0 = d.gid ? sheet.sparks?.find((g) => g.id === d.gid) : undefined;
    if (d.mode === 'single') {
      if (!g0 || !resolveSrc(data)) return err('Tham chiếu dữ liệu không hợp lệ.');
      setSpkDlg(null); return spkEdit(g0.id, (g) => { const it = g.items.find((x) => x.r === act[0] && x.c === act[1]); if (it) it.src = data.includes('!') ? data : `${sheetQ(sheet.name)}!${data}`; });
    }
    const dl = resolveSrc(data), ll = parseGoto(loc);
    if (!data || !dl) return err('Tham chiếu nguồn dữ liệu không hợp lệ.');
    if (!loc || !ll || ll.rects.length !== 1 || (ll.sheet && ll.sheet.toLowerCase() !== sheet.name.toLowerCase())) return err('Tham chiếu vị trí không hợp lệ. Dải vị trí phải nằm trên trang tính hiện tại.');
    const parts = splitData(dl.x, ll.rects[0]);
    if (typeof parts === 'string') return err(parts);
    const L = ll.rects[0]; const cells: [number, number][] = [];
    for (let r = L.r0; r <= L.r1; r++) for (let c = L.c0; c <= L.c1; c++) cells.push([r, c]);
    const sq = sheetQ(book[dl.si].name);
    const items = cells.map(([r, c], i) => ({ r, c, src: `${sq}!${refTxt(parts[i])}` }));
    setSpkDlg(null);
    setSheet((S) => {
      const taken = new Set(items.map((x) => addr(x.r, x.c)));
      // ô đã có sparkline (của nhóm khác) thì thay như Excel
      S.sparks = (S.sparks ?? []).map((g) => (g.id === g0?.id ? g : { ...g, items: g.items.filter((x) => !taken.has(addr(x.r, x.c))) })).filter((g) => g.items.length);
      if (g0) S.sparks = S.sparks.map((g) => (g.id === g0.id ? { ...g, items } : g));
      else S.sparks.push({ id: newSpkId(), type: d.type, items, colors: { ...SPARK_DEFAULT }, empty: 'gap' });
    }, false);
    if (!g0) { selectRect(L); notify(`Đã chèn ${items.length} sparkline ${SPARK_TYPE_LABEL[d.type].toLowerCase()}.`); }
  };
  /** sparkline trong vùng chọn (Xóa sparkline đã chọn, Nhóm) */
  const spkInSel = () => (sheet.sparks ?? []).flatMap((g) => g.items.filter((x) => inAreas(x.r, x.c)).map((x) => ({ g, x })));
  const spkClear = (whole: boolean) => {
    const sel = spkInSel(); if (!sel.length && !spkHere) return;
    const gids = new Set((sel.length ? sel.map((q) => q.g.id) : [spkHere!.g.id]));
    setSheet((S) => {
      S.sparks = (S.sparks ?? []).map((g) => (whole ? (gids.has(g.id) ? null : g) : { ...g, items: g.items.filter((x) => !(inAreas(x.r, x.c) || (x.r === act[0] && x.c === act[1]))) })).filter((g): g is SparkGroup => !!g && g.items.length > 0);
      if (!S.sparks.length) delete S.sparks;
    }, false);
  };
  /** Nhóm: gộp các sparkline đang chọn vào nhóm của ô hiện hành (kiểu dáng theo nhóm đó) */
  const spkGroup = () => {
    const sel = spkInSel(); const host = spkHere?.g ?? sel[0]?.g; if (!host || sel.length < 2) return notify('Chọn ít nhất hai sparkline để nhóm.');
    const keys = new Set(sel.map((q) => addr(q.x.r, q.x.c)));
    setSheet((S) => {
      const moved = (S.sparks ?? []).flatMap((g) => g.items.filter((x) => keys.has(addr(x.r, x.c))));
      S.sparks = (S.sparks ?? []).map((g) => ({ ...g, items: g.items.filter((x) => !keys.has(addr(x.r, x.c))) }));
      const h = S.sparks.find((g) => g.id === host.id);
      if (h) h.items = [...h.items, ...moved].sort((a, b) => a.r - b.r || a.c - b.c); else S.sparks.push({ ...host, items: moved });
      S.sparks = S.sparks.filter((g) => g.items.length);
    }, false);
  };
  /** Rã nhóm: mỗi sparkline đang chọn thành một nhóm riêng giữ kiểu dáng */
  const spkUngroup = () => {
    const sel = spkInSel().length ? spkInSel() : spkHere ? [{ g: spkHere.g, x: spkHere.g.items[spkHere.i] }] : [];
    if (!sel.length) return;
    const gids = new Set(sel.map((q) => q.g.id));
    setSheet((S) => {
      const out: SparkGroup[] = []; let n = 0;
      const ids = new Set((S.sparks ?? []).map((g) => g.id));
      const fresh = () => { let k: string; do { k = `spk${++n}`; } while (ids.has(k)); ids.add(k); return k; };
      for (const g of S.sparks ?? []) {
        if (!gids.has(g.id)) { out.push(g); continue; }
        g.items.forEach((x, i) => out.push({ ...g, id: i === 0 ? g.id : fresh(), items: [x] }));
      }
      S.sparks = out;
    }, false);
  };
  const spkSwitch = () => {
    // Đổi hàng/cột: dữ liệu nhóm là khối hai chiều → đọc theo hướng còn lại (như Excel)
    const g = spkHere?.g; if (!g) return;
    const srcs = g.items.map((x) => resolveSrc(x.src)); if (srcs.some((x) => !x) || new Set(srcs.map((x) => x!.si)).size > 1) return notify('Không thể đổi hàng/cột cho nhóm sparkline này.');
    const xs = srcs.map((q) => q!.x);
    const box = { r0: Math.min(...xs.map((x) => x.r0)), c0: Math.min(...xs.map((x) => x.c0)), r1: Math.max(...xs.map((x) => x.r1)), c1: Math.max(...xs.map((x) => x.c1)) };
    const byRows = xs.every((x) => x.r0 === x.r1);
    const n = g.items.length, need = byRows ? box.c1 - box.c0 + 1 : box.r1 - box.r0 + 1;
    if (need !== n) return notify('Không thể đổi hàng/cột: số ô vị trí phải bằng số cột (hoặc số hàng) dữ liệu.');
    const sq = sheetQ(book[srcs[0]!.si].name);
    spkEdit(g.id, (q) => { q.items = q.items.map((it, i) => ({ ...it, src: `${sq}!${refTxt(byRows ? { r0: box.r0, r1: box.r1, c0: box.c0 + i, c1: box.c0 + i } : { r0: box.r0 + i, r1: box.r0 + i, c0: box.c0, c1: box.c1 })}` })); });
  };
  const spkEditGroupDlg = (g: SparkGroup) => {
    const srcs = g.items.map((x) => resolveSrc(x.src)); const ok = srcs.every(Boolean) && new Set(srcs.map((x) => x!.si)).size === 1;
    const data = ok ? (() => { const xs = srcs.map((q) => q!.x); return `${sheetQ(book[srcs[0]!.si].name)}!${refTxt({ r0: Math.min(...xs.map((x) => x.r0)), c0: Math.min(...xs.map((x) => x.c0)), r1: Math.max(...xs.map((x) => x.r1)), c1: Math.max(...xs.map((x) => x.c1)) })}`; })() : g.items[0].src;
    setSpkDlg({ k: 'make', mode: 'group', type: g.type, gid: g.id, data, loc: refTxt(groupRect(g)) });
  };
  const sparkMenu = (): MenuItem[] => {
    const g = spkHere?.g; if (!g) return [];
    return [
      { label: 'Sửa vị trí và dữ liệu nhóm…', icon: MI.chart, onClick: () => spkEditGroupDlg(g) },
      { label: 'Sửa dữ liệu một sparkline…', icon: MI.chart, onClick: () => setSpkDlg({ k: 'make', mode: 'single', type: g.type, gid: g.id, data: g.items[spkHere!.i].src, loc: addr(act[0], act[1]) }) },
      { label: 'Ô ẩn và ô trống…', icon: <EyeOff size={16} strokeWidth={1.4} />, onClick: () => setSpkDlg({ k: 'empty', gid: g.id }) },
      { sep: true },
      { label: 'Nhóm', icon: <Group size={16} strokeWidth={1.4} />, disabled: spkInSel().length < 2, onClick: spkGroup },
      { label: 'Rã nhóm', icon: <Ungroup size={16} strokeWidth={1.4} />, disabled: g.items.length < 2, onClick: spkUngroup },
      { sep: true },
      { label: 'Xóa sparkline đã chọn', icon: MI.clearAll, onClick: () => spkClear(false) },
      { label: 'Xóa nhóm sparkline đã chọn', icon: MI.clearAll, onClick: () => spkClear(true) },
      { sep: true },
      { label: 'Đổi hàng/cột', icon: <ArrowRightLeft size={16} strokeWidth={1.4} />, onClick: spkSwitch },
    ];
  };
  const spkDialogs = (
    <>
      {spkDlg?.k === 'make' && <SparkDialog mode={spkDlg.mode} data={spkDlg.data} loc={spkDlg.loc} sel={`${r0},${c0},${r1},${c1}`} err={spkDlg.err} onClose={() => setSpkDlg(null)} onOk={makeSpark} />}
      {spkDlg?.k === 'empty' && (() => { const g = sheet.sparks?.find((q) => q.id === spkDlg.gid); return g ? <SparkEmptyDialog g={g} onClose={() => setSpkDlg(null)} onOk={(empty, hidden) => { setSpkDlg(null); spkEdit(g.id, (q) => { q.empty = empty; if (hidden) q.hidden = true; else delete q.hidden; }); }} /> : null; })()}
      {spkDlg?.k === 'axis' && (() => { const g = sheet.sparks?.find((q) => q.id === spkDlg.gid); const w = spkDlg.which; return g ? <SparkAxisDialog which={w} value={w === 'min' ? g.min : g.max} onClose={() => setSpkDlg(null)} onOk={(v) => { setSpkDlg(null); spkEdit(g.id, (q) => { if (w === 'min') { q.minType = 'custom'; q.min = v; } else { q.maxType = 'custom'; q.max = v; } }); }} /> : null; })()}
    </>
  );
  /** menu chuột phải trong báo cáo PivotTable (thay menu ô thường như Excel) */
  const pivotMenuItems = (p: Pivot, r: number, c: number): MenuItem[] => {
    const m = pvMeta(p, r, c);
    const fld = m?.f, vi = m?.vi;
    const area = m?.area;
    const items: MenuItem[] = [
      { label: 'Sao chép', icon: MI.copy, shortcut: 'Ctrl+C', onClick: () => copySel(false) },
      { sep: true },
      { label: 'Làm mới', icon: <RefreshCw size={16} strokeWidth={1.4} />, shortcut: 'Alt+F5', onClick: () => void pvApply(active, p.name, () => undefined, true) },
    ];
    if (fld && (area === 'rows' || area === 'cols')) items.push({ label: 'Sắp xếp', icon: MI.az, sub: [
      { label: 'Sắp xếp từ A đến Z', icon: MI.az, onClick: () => pvEdit((x) => { const y = x[area].find((q) => q.f === fld); if (y) delete y.sort; }) },
      { label: 'Sắp xếp từ Z đến A', icon: MI.za, onClick: () => pvEdit((x) => { const y = x[area].find((q) => q.f === fld); if (y) y.sort = 'desc'; }) },
    ] });
    if (fld && (groupKind(p.cache, fld) || groupOf(p.cache, fld))) items.push(
      { label: 'Nhóm…', icon: <Group size={16} strokeWidth={1.4} />, shortcut: 'Shift+Alt+→', onClick: () => openGroup(p, fld) },
      ...(groupOf(p.cache, fld) ? [{ label: 'Bỏ nhóm', icon: <Ungroup size={16} strokeWidth={1.4} />, shortcut: 'Shift+Alt+←', onClick: () => pvEdit((x) => ungroupField(x, fld)) }] : []),
    );
    if (fld) items.push({ label: `Lọc mục của “${fld}”…`, icon: MI.filter, onClick: () => setPvDlg({ k: 'items', si: active, name: p.name, f: fld, area: area ?? null }) });
    if (fld) items.push({ label: `Bỏ “${fld}”`, icon: MI.del, onClick: () => pvEdit((x) => { x.rows = x.rows.filter((q) => q.f !== fld); x.cols = x.cols.filter((q) => q.f !== fld); x.filters = x.filters.filter((q) => q.f !== fld); }) });
    if (vi !== undefined && p.vals[vi]) {
      const v = p.vals[vi];
      items.push(
        { sep: true },
        { label: 'Tóm tắt giá trị theo', icon: <SquareSigma size={16} strokeWidth={1.4} />, sub: PV_FNS.slice(0, 6).map(([k, l]) => ({ label: l, checked: v.fn === k, onClick: () => pvEdit((x) => { x.vals[vi] = { ...x.vals[vi], fn: k as PvFn }; delete x.vals[vi].name; }) })) },
        { label: 'Hiện giá trị dưới dạng', icon: <Percent size={16} strokeWidth={1.4} />, sub: PV_SHOWS.map(([k, l]) => ({ label: l, checked: (v.show ?? 'normal') === k, onClick: () => pvEdit((x) => { x.vals[vi] = { ...x.vals[vi], show: k as PvShow }; if (k === 'normal') delete x.vals[vi].show; }) })) },
        { label: `Bỏ “${valName(v)}”`, icon: MI.del, onClick: () => pvEdit((x) => { x.vals.splice(vi, 1); }) },
        { label: 'Thiết đặt trường giá trị…', icon: <Settings2 size={16} strokeWidth={1.4} />, onClick: () => setPvDlg({ k: 'val', si: active, name: p.name, i: vi }) },
      );
    }
    items.push(
      { sep: true },
      { label: 'Tùy chọn PivotTable…', icon: <SlidersHorizontal size={16} strokeWidth={1.4} />, onClick: () => setPvDlg({ k: 'opts', si: active, name: p.name }) },
      { label: pvPaneOn ? 'Ẩn danh sách trường' : 'Hiện danh sách trường', icon: <ListTree size={16} strokeWidth={1.4} />, onClick: () => setPvPaneOn((v) => !v) },
    );
    return items;
  };
  const freezeMenu: MenuItem[] = [
    ...(fr.r || fr.c
      ? [{ label: 'Bỏ cố định ngăn', desc: 'Mở khóa toàn bộ hàng và cột để cuộn cả trang tính.', icon: <FreezeIcon off />, onClick: () => freezeAt(0, 0) }]
      : [{ label: 'Cố định ngăn', desc: `Giữ ${act[0]} hàng trên và ${act[1]} cột trái ô ${curAddr} khi cuộn.`, icon: <FreezeIcon rows={Math.min(2, act[0])} cols={Math.min(2, act[1])} />, onClick: () => (act[0] || act[1] ? freezeAt(act[0], act[1]) : notify('Chọn ô không phải A1: các hàng phía trên và cột bên trái ô đó sẽ được cố định.')) }]),
    // chọn lần lượt lệnh hàng rồi lệnh cột (hoặc ngược lại) thì giữ cả hai, không bỏ phần đã cố định trước
    { label: 'Cố định hàng trên cùng', desc: 'Hàng 1 luôn hiện khi cuộn xuống; cột đang cố định vẫn giữ.', icon: <FreezeIcon rows={1} />, onClick: () => freezeAt(1, fr.c) },
    { label: 'Cố định cột đầu tiên', desc: 'Cột A luôn hiện khi cuộn ngang; hàng đang cố định vẫn giữ.', icon: <FreezeIcon cols={1} />, onClick: () => freezeAt(fr.r, 1) },
    { sep: true },
    { label: `Cố định đến hàng ${r1 + 1}`, desc: 'Giữ các hàng từ trên xuống hết vùng đang chọn; cột đang cố định vẫn giữ.', icon: <FreezeIcon rows={2} />, onClick: () => freezeAt(r1 + 1, fr.c) },
    { label: `Cố định đến cột ${colName(c1)}`, desc: 'Giữ các cột từ trái sang hết vùng đang chọn; hàng đang cố định vẫn giữ.', icon: <FreezeIcon cols={2} />, onClick: () => freezeAt(fr.r, c1 + 1) },
  ];
  const autoMenu: MenuItem[] = [['SUM', 'Tổng', MI.sum], ['AVERAGE', 'Trung bình', MI.avg], ['COUNT', 'Đếm số', MI.count], ['MAX', 'Lớn nhất', MI.max], ['MIN', 'Nhỏ nhất', MI.min]].map(([f, l, i]) => ({ label: l as string, icon: i, onClick: autoFn(f as string) }));
  const BD_STYLE_LABEL: Record<BorderK, string> = { hair: 'Chấm rất mảnh', dotted: 'Chấm', dashDotDot: 'Gạch chấm chấm', dashDot: 'Gạch chấm', dashed: 'Gạch', thin: 'Liền mảnh', mediumDashDotDot: 'Gạch chấm chấm vừa', slantDashDot: 'Gạch chấm xiên', mediumDashDot: 'Gạch chấm vừa', mediumDashed: 'Gạch vừa', medium: 'Liền vừa', thick: 'Liền đậm', double: 'Kép' };
  const startDraw = (m: 'border' | 'grid' | 'erase') => setDrawBd((v) => (v === m ? null : m));
  const pickBd = (k: BKind, label: string, icon: React.ReactNode) => () => { setLastBd({ k, label, icon }); borders(k)(); };
  const borderMenu = (): MenuItem[] => [
    { header: true, label: 'Viền' },
    { label: 'Viền dưới', icon: MI.bBottom, onClick: pickBd('bottom', 'Viền dưới', MI.bBottom) }, { label: 'Viền trên', icon: MI.bTop, onClick: pickBd('top', 'Viền trên', MI.bTop) }, { label: 'Viền trái', icon: MI.bLeft, onClick: pickBd('left', 'Viền trái', MI.bLeft) }, { label: 'Viền phải', icon: MI.bRight, onClick: pickBd('right', 'Viền phải', MI.bRight) },
    { sep: true }, { label: 'Không viền', icon: MI.bNone, shortcut: 'Ctrl+Shift+_', onClick: pickBd('none', 'Không viền', MI.bNone) }, { label: 'Tất cả viền', icon: MI.bAll, onClick: pickBd('all', 'Tất cả viền', MI.bAll) }, { label: 'Viền ngoài', icon: MI.bOutside, shortcut: 'Ctrl+Shift+&', onClick: pickBd('outside', 'Viền ngoài', MI.bOutside) }, { label: 'Viền ngoài đậm', icon: MI.bThick, onClick: pickBd('thick', 'Viền ngoài đậm', MI.bThick) },
    { sep: true }, { label: 'Viền dưới kép', icon: MI.bDBottom, onClick: pickBd('dbottom', 'Viền dưới kép', MI.bDBottom) }, { label: 'Viền dưới đậm', icon: MI.bThickBottom, onClick: pickBd('thickBottom', 'Viền dưới đậm', MI.bThickBottom) }, { label: 'Viền trên và dưới', icon: MI.bTopBottom, onClick: pickBd('topBottom', 'Viền trên và dưới', MI.bTopBottom) },
    { label: 'Viền trên và dưới đậm', icon: MI.bTopThickBottom, onClick: pickBd('topThickBottom', 'Viền trên và dưới đậm', MI.bTopThickBottom) }, { label: 'Viền trên và dưới kép', icon: MI.bTopDblBottom, onClick: pickBd('topDoubleBottom', 'Viền trên và dưới kép', MI.bTopDblBottom) },
    { header: true, label: 'Vẽ viền' },
    { label: 'Vẽ viền', icon: MI.bDraw, checked: drawBd === 'border', onClick: () => startDraw('border') }, { label: 'Vẽ lưới viền', icon: MI.bDrawGrid, checked: drawBd === 'grid', onClick: () => startDraw('grid') }, { label: 'Xóa viền', icon: MI.bErase, checked: drawBd === 'erase', onClick: () => startDraw('erase') },
    { label: 'Màu đường', icon: MI.bLineColor, subCols: 10, sub: () => [{ label: 'Tự động', checked: !bdColor, onClick: () => { setBdColor(undefined); setDrawBd((v) => (v && v !== 'erase' ? v : 'border')); } }, { sep: true }, ...colorItems((c) => { setBdColor(c || undefined); setDrawBd((v) => (v && v !== 'erase' ? v : 'border')); }, { theme: fileTheme, current: bdColor })] },
    { label: 'Kiểu đường', icon: MI.bLineStyle, sub: () => BORDER_KS.map((k): MenuItem => ({ label: BD_STYLE_LABEL[k], preview: <svg width={70} height={10} aria-hidden>{k === 'double' ? <><line x1={2} y1={3} x2={68} y2={3} stroke="#000" /><line x1={2} y1={7} x2={68} y2={7} stroke="#000" /></> : <line x1={2} y1={5} x2={68} y2={5} stroke="#000" strokeWidth={BORDER_DASH[k][0]} strokeDasharray={BORDER_DASH[k][1] || undefined} />}</svg>, checked: bdStyle === k, onClick: () => { setBdStyle(k); setDrawBd((v) => (v && v !== 'erase' ? v : 'border')); } })) },
    { sep: true }, { label: 'Thêm viền…', icon: MI.formatCells, onClick: () => openFormat('border') },
  ];
  /* ---------- Trang in: ngắt trang, vùng in (menu chuột phải ở Xem ngắt trang + Ribbon › Bố cục trang) ---------- */
  /** Vị trí ngắt theo vùng chọn như Excel: chọn cả hàng → ngắt ngang trên hàng; cả cột → ngắt dọc bên trái cột; ô → cả hai (trên và trái ô) */
  type R4 = { r0: number; c0: number; r1: number; c1: number };
  const curRect = (): R4 => ({ r0, c0, r1, c1 });
  const brkAt = (rc: R4 = curRect()) => {
    const wholeRow = rc.c0 === 0 && rc.c1 === COLS - 1, wholeCol = rc.r0 === 0 && rc.r1 === ROWS - 1;
    return { row: wholeCol ? 0 : rc.r0, col: wholeRow ? 0 : rc.c0, kind: wholeRow ? 'row' : wholeCol ? 'col' : 'cell' } as const;
  };
  /** Chiều đang đặt vừa n trang thì ngắt trang thủ công không có tác dụng: thiết lập mới với chiều đó về Tự động (chiều kia giữ nguyên); đã có tác dụng → null */
  const breakSetup = (rows: boolean) => {
    const st = sheet.setup, sc = scaleOf(st); if (sc.kind === 'pct' || breaksOn(st)[rows ? 'rows' : 'cols']) return null;
    const w = rows ? sc.w : 0, h = rows ? 0 : sc.h;
    return w || h ? { ...st, scale: 'fit' as const, fitW: w, fitH: h } : { ...st, scale: 'pct' as const, pct: Math.max(10, Math.floor(curPages.scale * 100)) };
  };
  const insertPageBreak = (rc?: R4) => {
    const { row, col } = brkAt(rc);
    if (!row && !col) { notify('Ô A1 đã là đầu trang – chọn ô, hàng hoặc cột khác để chèn ngắt trang'); return; }
    const on = breaksOn(sheet.setup), next = row > 0 ? breakSetup(true) : breakSetup(false);
    setSheet((s) => {
      const b = { rows: [...(s.breaks?.rows ?? [])], cols: [...(s.breaks?.cols ?? [])] };
      if (row > 0 && !b.rows.includes(row)) b.rows.push(row);
      if (col > 0 && (on.cols || row === 0) && !b.cols.includes(col)) b.cols.push(col);
      b.rows.sort((x, y) => x - y); b.cols.sort((x, y) => x - y);
      s.breaks = b;
      if (next) s.setup = next;
    });
    if (next) notify(row > 0 ? 'Đã chuyển Chiều cao sang Tự động để ngắt trang có hiệu lực' : 'Đã chuyển Chiều rộng sang Tự động để ngắt trang có hiệu lực');
    if (view !== 'break') setView('break');
  };
  const hasManualBreak = (rc?: R4) => { const { row, col } = brkAt(rc); return (row > 0 && !!sheet.breaks?.rows.includes(row)) || (col > 0 && !!sheet.breaks?.cols.includes(col)); };
  const removePageBreak = (rc?: R4) => {
    const { row, col } = brkAt(rc);
    setSheet((s) => {
      if (!s.breaks) return;
      const b = { rows: s.breaks.rows.filter((x) => x !== row), cols: s.breaks.cols.filter((x) => x !== col) };
      if (b.rows.length || b.cols.length) s.breaks = b; else delete s.breaks;
    });
  };
  const resetPageBreaks = () => setSheet((s) => { delete s.breaks; });
  const areaRef = (rc: R4) => (rc.r0 === rc.r1 && rc.c0 === rc.c1 ? addr(rc.r0, rc.c0) : `${addr(rc.r0, rc.c0)}:${addr(rc.r1, rc.c1)}`);
  /** đang chọn nhiều vùng rời nhau thì đặt cả các vùng đó làm vùng in (mỗi vùng in ở trang riêng) */
  const selAreas = (rc: R4) => (extra.length && inRect(r0, c0, rc) ? [...areas] : [rc]).map(areaRef);
  const setPrintArea = (rc: R4 = curRect(), add = false) => { const list = [...(add && sheet.setup.printArea ? printRanges(sheet).map(areaRef) : []), ...selAreas(rc)], v = [...new Set(list)]; setSetup({ printArea: v.join(',') }); notify(`Vùng in: ${v.join('; ')}${grouped ? ` cho ${group.length} trang tính` : ''}`); };
  const clearPrintArea = () => { setSetup({ printArea: '' }); notify('Đã bỏ vùng in – khi in lấy cả vùng có dữ liệu'); };
  const pageBreakItems = (rc: R4 = curRect()): MenuItem[] => {
    const { row, col, kind } = brkAt(rc);
    return [
      { label: kind === 'row' ? `Chèn ngắt trang trên hàng ${row + 1}` : kind === 'col' ? `Chèn ngắt trang bên trái cột ${colName(col)}` : `Chèn ngắt trang tại ô ${addr(row, col)}`, icon: kind === 'row' ? MI.brkInsRow : kind === 'col' ? MI.brkInsCol : MI.brkIns, onClick: () => insertPageBreak(rc) },
      { label: 'Bỏ ngắt trang tại đây', icon: MI.brkDel, disabled: !hasManualBreak(rc), onClick: () => removePageBreak(rc) },
      { label: 'Đặt lại tất cả ngắt trang', icon: MI.brkReset, disabled: !sheet.breaks?.rows.length && !sheet.breaks?.cols.length, onClick: resetPageBreaks },
    ];
  };
  const printAreaItems = (rc: R4 = curRect()): MenuItem[] => [
    { label: `Đặt vùng in là ${selAreas(rc).join('; ')}`, icon: MI.areaSet, onClick: () => setPrintArea(rc) },
    ...(sheet.setup.printArea ? [{ label: `Thêm ${selAreas(rc).join('; ')} vào vùng in`, icon: MI.areaSet, onClick: () => setPrintArea(rc, true) }] : []),
    { label: 'Bỏ vùng in', icon: MI.areaClear, disabled: !sheet.setup.printArea, onClick: clearPrintArea },
  ];

  /* Trang được bảo vệ: làm mờ lệnh không được phép như Excel (định dạng khi không có quyền Định dạng ô, chèn/xóa, sắp xếp, lọc…).
     Lệnh sửa nội dung (dán, xóa nội dung, điền) vẫn bấm được – từng ô được kiểm tra khi sửa (ô đã khóa sẽ báo). */
  const protectTabs = (ts: Tab[]): Tab[] => {
    const ok = (k: ProtKey) => allows(sheet, k);
    const fmt = ok('formatCells');
    const need: Record<string, boolean> = {
      painter: fmt, font: fmt, fs: fmt, fsUp: fmt, fsDn: fmt, b: fmt, i: fmt, u: fmt, bd: fmt, fill: fmt, color: fmt,
      vt: fmt, vm: fmt, vb: fmt, rot: fmt, szW: ok('formatColumns'), szH: ok('formatRows'), al: fmt, ac: fmt, ar: fmt, wrap: fmt, nf: fmt, cur: fmt, pct: fmt, int: fmt, decup: fmt, decdn: fmt,
      merge: false, cond: false, fat: false, tbl: false, pivot: false, dup: false, valid: false, ttc: false, subt: false, grp: false, ungrp: false, chk: false,
      ins: ok('insertRows') || ok('insertColumns'), del: ok('deleteRows') || ok('deleteColumns'),
      az: ok('sort'), za: ok('sort'), sortc: ok('sort'), filter: ok('autoFilter'), fclear: ok('autoFilter'),
      img: ok('objects'), chart: ok('objects'), shapes: ok('objects'), textbox: ok('objects'), link: ok('insertHyperlinks'),
    };
    const fix = (c: Cmd): Cmd => (c.id in need && !need[c.id] ? { ...c, disabled: true } : c);
    return ts.map((t) => ({ ...t, groups: t.groups.map((g) => ({ ...g, items: g.items.map((it) => (it.type === 'big' ? { ...it, cmd: fix(it.cmd) } : it.type === 'stack' ? { ...it, rows: it.rows.map((r) => r.map(fix)) } : it)) })) }));
  };
  const tabs: Tab[] = [
    { id: 'home', label: 'Trang đầu', keytip: 'H', groups: [
      { id: 'clip', label: 'Bộ nhớ tạm', items: [
        big({ id: 'paste', label: 'Dán', icon: ClipboardPaste, shortcut: 'Ctrl+V', onClick: () => void pasteBtn(), menu: [{ label: 'Dán', icon: MI.paste, onClick: () => void pasteBtn() }, ...pasteMenu(pasteSpecial), { sep: true }, { label: 'Dán đặc biệt…', icon: MI.pasteSpecial, shortcut: 'Ctrl+Alt+V', onClick: () => setDialog('pspecial') }] }),
        stack([sm({ id: 'cut', label: 'Cắt', icon: Scissors, shortcut: 'Ctrl+X', onClick: () => copySel(true) })], [sm({ id: 'copy', label: 'Sao chép', icon: Copy, shortcut: 'Ctrl+C', onClick: () => copySel(false) })], [sm({ id: 'painter', label: 'Chép định dạng', icon: Paintbrush, active: !!painter, tip: 'Chép định dạng ô – bấm một lần: áp dụng một lần; bấm đúp: chép hàng loạt. Bấm lại nút, Esc hoặc phím bất kỳ để dừng', onClick: startPainter, onDoubleClick: stickyPainter })]),
      ] },
      { id: 'font', label: 'Phông chữ', launcher: () => openFormat('font'), items: [stack(
        [sel({ id: 'fn', label: 'Phông', options: fontList.includes(hS?.font ?? dfont.name) ? fontList : [hS?.font ?? dfont.name, ...fontList], value: hS?.font ?? dfont.name, width: 120, onChange: (v) => styleSel({ font: v }) }), sel({ id: 'fs', label: 'Cỡ', edit: true, tip: 'Cỡ chữ – chọn trong danh sách hoặc gõ số rồi Enter', options: fsOpts, value: fsVal, width: 56, onChange: (v) => { const n = Math.round(parseFloat(v.replace(',', '.')) * 2) / 2; if (!(n >= 1 && n <= 409)) { notify('Cỡ chữ là số từ 1 đến 409.'); return; } styleSel({ size: n }); } }),
         ic({ id: 'fsUp', label: 'Tăng cỡ chữ', icon: AArrowUp, onClick: () => sizeStep(1) }), ic({ id: 'fsDn', label: 'Giảm cỡ chữ', icon: AArrowDown, onClick: () => sizeStep(-1) })],
        [ic({ id: 'b', label: 'Đậm', icon: Bold, active: !!hS?.b, shortcut: 'Ctrl+B', onClick: toggle('b') }), ic({ id: 'i', label: 'Nghiêng', icon: Italic, active: !!hS?.i, shortcut: 'Ctrl+I', onClick: toggle('i') }), ic({ id: 'u', label: 'Gạch chân', icon: Underline, active: !!hS?.u, onClick: toggle('u') }),
         ic({ id: 'bd', label: 'Viền ô', tip: `Viền ô: ${lastBd.label}`, icon: LastBdIcon, active: !!drawBd, onClick: borders(lastBd.k as BKind), menu: borderMenu }),
         ic({ id: 'fill', label: 'Màu nền', icon: PaintBucket, swatch: lastFill, onClick: () => styleSel({ fill: lastFill }), menuCols: 10, menu: () => colorItems((c) => { if (c) { setLastFill(c); styleSel({ fill: c }); } else styleSel((s) => ({ ...s, fill: undefined })); }, { none: 'Không tô', theme: fileTheme, current: lastFill }) }),
         ic({ id: 'color', label: 'Màu chữ', icon: FontColorIcon, swatch: lastColor, onClick: () => styleSel({ color: lastColor }), menuCols: 10, menu: () => colorItems((c) => { const v = c || '#000000'; if (c) setLastColor(c); styleSel({ color: v }); }, { none: 'Tự động (đen)', theme: fileTheme, current: lastColor }) })],
      )] },
      { id: 'align', label: 'Căn chỉnh', launcher: () => openFormat('align'), items: [stack(
        [ic({ id: 'vt', label: 'Căn trên', icon: VTopIcon, tip: 'Căn trên: đưa chữ lên sát mép trên của hàng', active: hS?.valign === 'top', onClick: () => styleSel({ valign: 'top' }) }), ic({ id: 'vm', label: 'Căn giữa dọc', icon: VMidIcon, tip: 'Căn giữa của hàng: đặt chữ vào giữa chiều cao hàng', active: hS?.valign === 'middle', onClick: () => styleSel({ valign: 'middle' }) }),
         ic({ id: 'vb', label: 'Căn dưới', icon: VBotIcon, tip: 'Căn dưới: đưa chữ xuống sát mép dưới của hàng', active: (hS?.valign ?? 'bottom') === 'bottom', onClick: () => styleSel({ valign: 'bottom' }) }),
         ic({ id: 'rot', label: 'Hướng chữ', icon: TextRotIcon, tip: 'Hướng chữ: xoay chữ trong ô theo góc hoặc xếp dọc; chọn lại hướng đang dùng để về chữ ngang', active: !!curCell?.s?.rot, disabled: shpHere(), menu: rotMenu }),
         sm({ id: 'wrap', label: 'Xuống dòng', icon: WrapText, active: !!curCell?.s?.wrap, onClick: toggle('wrap') })],
        [ic({ id: 'al', label: 'Căn trái', icon: AlignLeft, active: hS?.align === 'left', onClick: alignSel('left') }), ic({ id: 'ac', label: 'Căn giữa', icon: AlignCenter, active: hS?.align === 'center', onClick: alignSel('center') }), ic({ id: 'ar', label: 'Căn phải', icon: AlignRight, active: hS?.align === 'right', onClick: alignSel('right') }), ic({ id: 'outdent', label: 'Giảm thụt lề', icon: IndentDecrease, disabled: !curCell?.s?.indent && r0 === r1 && c0 === c1, tip: 'Giảm thụt lề: đưa chữ trong ô ra gần mép một bậc', onClick: indentSel(-1) }), ic({ id: 'indent', label: 'Tăng thụt lề', icon: IndentIncrease, tip: 'Tăng thụt lề: đẩy chữ trong ô vào một bậc', onClick: indentSel(1) }),
         sm({ id: 'merge', label: 'Gộp & căn giữa', icon: MergeCenterIcon, active: selInMerge, tip: selInMerge ? 'Ô đang gộp – bấm để bỏ gộp ô' : undefined, onClick: doMerge(selInMerge ? 'unmerge' : 'center'), menu: [{ label: 'Gộp và căn giữa', icon: MI.mergeCenter, onClick: doMerge('center') }, { label: 'Gộp theo hàng', icon: MI.mergeAcross, onClick: doMerge('across') }, { label: 'Gộp ô', icon: MI.merge, onClick: doMerge('merge') }, { label: 'Bỏ gộp ô', icon: MI.unmerge, onClick: doMerge('unmerge') }, { sep: true }, { label: 'Căn giữa qua vùng chọn (không gộp ô)', icon: MI.centerAcross, onClick: () => styleSel({ align: 'ca' }) }] })],
      )] },
      { id: 'num', label: 'Số', launcher: () => openFormat('num'), items: [stack(
        [sel({ id: 'nf', label: 'Định dạng số', options: [...NF_RIBBON.map(([l]) => l), ...(nfLabel === 'Tùy chỉnh' ? ['Tùy chỉnh'] : []), 'Định dạng số khác…'], value: nfLabel, width: 130, onChange: (v) => { if (v === 'Định dạng số khác…') return openFormat('num'); const hit = NF_RIBBON.find(([l]) => l === v); if (!hit) return; const f = hit[1] ? fmtFromCode(codeFromFmt(hit[1])) : undefined; styleSel((st) => { const n = { ...st }; if (f) n.fmt = f; else delete n.fmt; return n; }); } })],
        [ic({ id: 'cur', label: 'Định dạng tiền tệ (₫)', icon: DollarSign, onClick: () => styleSel({ fmt: 'currency' }), menu: curMenu }), ic({ id: 'pct', label: 'Phần trăm (%)', icon: Percent, onClick: () => styleSel({ fmt: 'percent' }) }), ic({ id: 'int', label: 'Phân cách hàng nghìn (1.000) – bấm lại để bỏ', icon: ThousandsIcon, active: grouped1000, onClick: toggleThousands, menu: thouMenu }), ic({ id: 'decup', label: 'Tăng số chữ số thập phân', icon: DecimalsArrowRight, onClick: () => decStep(1) }), ic({ id: 'decdn', label: 'Giảm số chữ số thập phân', icon: DecimalsArrowLeft, onClick: () => decStep(-1) })],
      )] },
      { id: 'styles', label: 'Kiểu', items: [stack(
        [sm({ id: 'cond', label: 'Định dạng có điều kiện', icon: Sparkles, menu: cfMenu })],
        [sm({ id: 'fat', label: 'Định dạng như bảng', icon: Table, tip: 'Định dạng như bảng: chọn kiểu Nhạt / Trung bình / Đậm (Ctrl+T tạo bảng kiểu mặc định)', menuCols: 7, menu: () => tableGallery((st) => formatAsTable(st, true), tableAt(sheet, act[0], act[1])) })],
        [sm({ id: 'cstyles', label: 'Kiểu ô', icon: CellStylesIcon, tip: 'Kiểu ô: rê chuột để xem trước trên vùng chọn, bấm để áp dụng; chuột phải trên kiểu để sửa, nhân bản, xóa', menuCols: 6, menu: () => cellStyleGallery() })],
      )] },
      { id: 'cells', label: 'Ô', items: [stack(
        [sm({ id: 'ins', label: 'Chèn', icon: BetweenHorizontalStart, tip: 'Chèn ô, hàng, cột hoặc trang tính (Ctrl++). Bấm nút: chèn theo vùng chọn – cả hàng, cả cột, hàng bảng hoặc ô dịch xuống', onClick: () => insertSmart(), menu: () => [
          { label: 'Chèn ô…', icon: MI.insCells, shortcut: 'Ctrl++', onClick: () => setDialog('inscells') },
          { label: 'Chèn hàng trang tính', icon: MI.insRow, onClick: () => insertRows(true) },
          { label: 'Chèn cột trang tính', icon: MI.insCol, onClick: () => insertCols(true) },
          ...(tbl ? [{ sep: true } as MenuItem,
            { label: 'Chèn hàng bảng phía trên', icon: MI.insRow, disabled: !tbl.noHeader && r0 <= tbl.r0, onClick: () => insertTableRows(tbl) },
            ...(r1 >= dataRows(tbl)[1] ? [{ label: 'Chèn hàng bảng phía dưới', icon: MI.insRowBelow, onClick: () => insertTableRows(tbl, true) }] : []),
            { label: 'Chèn cột bảng bên trái', icon: MI.insCol, onClick: () => insertTableCols(tbl) },
            ...(c1 >= tbl.c1 ? [{ label: 'Chèn cột bảng bên phải', icon: MI.insColRight, onClick: () => insertTableCols(tbl, true) }] : [])] : []),
          { sep: true },
          { label: 'Chèn trang tính', icon: MI.insSheet, shortcut: 'Shift+F11', onClick: () => insertSheet(active) },
        ] })],
        [sm({ id: 'del', label: 'Xóa', icon: Trash2, tip: 'Xóa ô, hàng, cột hoặc trang tính (Ctrl+-). Bấm nút: xóa theo vùng chọn – cả hàng, cả cột, hàng bảng hoặc ô dịch lên', onClick: () => deleteSmart(), menu: () => [
          { label: 'Xóa ô…', icon: MI.delCells, shortcut: 'Ctrl+-', onClick: () => setDialog('delcells') },
          { label: 'Xóa hàng trang tính', icon: MI.delRow, onClick: deleteRows },
          { label: 'Xóa cột trang tính', icon: MI.delCol, onClick: deleteCols },
          ...(tbl ? [{ sep: true } as MenuItem,
            { label: 'Xóa hàng bảng', icon: MI.delRow, disabled: dataRows(tbl)[1] < Math.max(r0, dataRows(tbl)[0]), onClick: () => deleteTableRows(tbl) },
            { label: 'Xóa cột bảng', icon: MI.delCol, onClick: () => deleteTableCols(tbl) }] : []),
          { sep: true },
          { label: 'Xóa trang tính', icon: MI.delSheet, disabled: book.filter((x) => !x.hidden).length < 2, onClick: deleteSheetCmd },
        ] })],
        [sm({ id: 'fmtc', label: 'Định dạng', icon: PaintRoller, tip: 'Định dạng: kích thước ô, ẩn & hiện, sắp xếp trang tính, bảo vệ', menu: () => [
          { header: true, label: 'Kích thước ô' },
          { label: 'Chiều cao hàng…', icon: MI.rowH, disabled: !allows(sheet, 'formatRows'), onClick: () => setDialog('rowh') },
          { label: 'Tự vừa chiều cao hàng', icon: MI.rowFit, disabled: !allows(sheet, 'formatRows'), onClick: () => autofitRows(r0, r1) },
          { label: 'Độ rộng cột…', icon: MI.colW, disabled: !allows(sheet, 'formatColumns'), onClick: () => setDialog('colw') },
          { label: 'Tự vừa độ rộng cột', icon: MI.colFit, disabled: !allows(sheet, 'formatColumns'), onClick: () => autofit(c0, c1) },
          { label: 'Độ rộng mặc định…', icon: MI.colDefault, disabled: !allows(sheet, 'formatColumns'), onClick: () => setDialog('stdw') },
          { header: true, label: 'Khi kéo' }, ...dragSwitches(),
          { header: true, label: 'Hiển thị' },
          { label: 'Ẩn & Hiện', icon: MI.hide, sub: () => [
            { label: 'Ẩn hàng', icon: MI.hideRow, disabled: !allows(sheet, 'formatRows'), shortcut: 'Ctrl+9', onClick: hideRowsSel },
            { label: 'Ẩn cột', icon: MI.hideCol, disabled: !allows(sheet, 'formatColumns'), shortcut: 'Ctrl+0', onClick: hideColsSel },
            { label: 'Ẩn trang tính', icon: MI.hide, disabled: book.filter((x) => !x.hidden).length < 2, onClick: hideSheets },
            { sep: true },
            { label: 'Hiện hàng', icon: MI.showRow, disabled: !allows(sheet, 'formatRows'), shortcut: 'Ctrl+Shift+9', onClick: unhideRowsSel },
            { label: 'Hiện cột', icon: MI.showCol, disabled: !allows(sheet, 'formatColumns'), shortcut: 'Ctrl+Shift+0', onClick: unhideColsSel },
            { label: 'Hiện trang tính…', icon: MI.show, disabled: !book.some((x) => x.hidden), onClick: () => structOk() && setDialog('shunhide') },
          ] },
          { header: true, label: 'Sắp xếp trang tính' },
          { label: 'Đổi tên trang tính', icon: MI.rename, onClick: () => structOk() && setDialog('shrename') },
          { label: 'Di chuyển hoặc sao chép trang tính…', icon: MI.move, onClick: () => structOk() && setDialog('shmove') },
          { label: 'Màu tab', icon: MI.tabColor, subCols: 10, sub: () => tabColorItems(sheet.color) },
          { header: true, label: 'Bảo vệ' },
          { label: sheet.protected ? 'Bỏ bảo vệ trang tính…' : 'Bảo vệ trang tính…', icon: sheet.protected ? MI.unprotect : MI.protect, disabled: grouped, onClick: toggleProtect },
          { label: 'Khóa ô', icon: MI.lockCell, checked: isLocked(curCell), disabled: !!sheet.protected, onClick: toggleLockCell },
          { label: 'Định dạng ô…', icon: MI.formatCells, shortcut: 'Ctrl+1', onClick: () => openFormat() },
        ] })],
      ), stack(...sizeBoxes())] },
      { id: 'edit', label: 'Chỉnh sửa', items: [stack(
        [sm({ id: 'sum', label: 'Tự tính tổng', icon: Sigma, shortcut: 'Alt+=', onClick: autoFn('SUM'), menu: autoMenu })],
        [sm({ id: 'filld', label: 'Điền', icon: ArrowDownToLine, menu: [{ label: 'Xuống', icon: MI.fillDown, shortcut: 'Ctrl+D', onClick: fillDown }, { label: 'Sang phải', icon: MI.fillRight, shortcut: 'Ctrl+R', onClick: fillRight }, { label: 'Lên trên', icon: MI.fillUp, onClick: () => fillCopy(true, true) }, { label: 'Sang trái', icon: MI.fillLeft, onClick: () => fillCopy(false, true) }] }), sm({ id: 'clr', label: 'Xóa', icon: Eraser, menu: [{ label: 'Xóa tất cả', icon: MI.clearAll, onClick: () => clearSel('all') }, { label: 'Xóa định dạng', icon: MI.clearFormat, onClick: () => clearSel('format') }, { label: 'Xóa nội dung', icon: MI.clearContent, onClick: () => clearSel('content') }, { label: 'Xóa nhận xét và ghi chú', icon: MI.clearNotes, onClick: () => clearSel('note') }] })],
        [sm({ id: 'sort', label: 'Sắp xếp & Lọc', icon: ArrowDownAZ, menu: () => [{ label: 'Sắp xếp A → Z', icon: MI.az, onClick: () => sortBy(false) }, { label: 'Sắp xếp Z → A', icon: MI.za, onClick: () => sortBy(true) }, { sep: true }, { label: sheet.filter ? 'Tắt Lọc' : 'Lọc', icon: MI.filter,  shortcut: 'Ctrl+Shift+L', onClick: toggleFilter }, { label: 'Xóa điều kiện lọc', icon: MI.filterOff, onClick: () => setSheet((s) => s.filter && (s.filter.hide = {}), false) }] }), sm({ id: 'find', label: 'Tìm & Chọn', icon: Search, menu: () => [
          { label: 'Tìm…', icon: MI.find, shortcut: 'Ctrl+F', onClick: () => openFind('find') },
          { label: 'Thay thế…', icon: MI.replace, shortcut: 'Ctrl+H', onClick: () => openFind('replace') },
          { label: 'Đi tới…', icon: MI.goTo, shortcut: 'Ctrl+G', onClick: () => setDialog('goto') },
          { label: 'Đi tới đặc biệt…', icon: MI.special, onClick: () => setDialog('gspecial') },
          { sep: true },
          { label: 'Công thức', icon: MI.fx, onClick: () => goSpecial('formulas') },
          { label: 'Nhận xét và ghi chú', icon: MI.note, onClick: () => goSpecial('notes') },
          { label: 'Định dạng có điều kiện', icon: MI.cfScale, onClick: () => goSpecial('cf') },
          { label: 'Hằng số', icon: MI.constants, onClick: () => goSpecial('constants') },
          { label: 'Xác thực dữ liệu', icon: MI.pick, onClick: () => goSpecial('valid') },
          { sep: true },
          { label: 'Chọn đối tượng', icon: MI.selObjects, checked: pickObj, onClick: () => { setPickObj((v) => !v); setObjMulti(null); if (!pickObj) notify('Chọn đối tượng: kéo trên trang tính để chọn ảnh, biểu đồ, hình; Esc hoặc bấm lại lệnh để thoát.'); } },
          { label: 'Ngăn Chọn…', icon: MI.selPane, shortcut: 'Alt+F10', checked: selPane, onClick: () => setSelPane((v) => !v) },
        ] })],
      )] },
    ] },
    { id: 'insert', label: 'Chèn', keytip: 'N', groups: [
      { id: 'tables', label: 'Bảng', items: [big({ id: 'pivot', label: 'PivotTable', icon: Table, tip: 'Chèn PivotTable: tổng hợp, phân tích dữ liệu theo hàng, cột, giá trị', onClick: () => openCreatePivot() }), big({ id: 'tbl', label: 'Bảng', icon: Rows3, shortcut: 'Ctrl+T', onClick: () => formatAsTable() }), big({ id: 'drawtbl', label: 'Vẽ bảng', icon: PencilRuler, active: !!drawBd, tip: 'Kéo trên trang tính để vẽ khung bảng, đường kẻ; bấm lại hoặc Esc để thôi', onClick: () => (drawBd ? setDrawBd(null) : startDraw('grid')), menu: [{ label: 'Vẽ cả lưới bảng', icon: MI.bDrawGrid, checked: drawBd === 'grid', onClick: () => startDraw('grid') }, { label: 'Vẽ khung ngoài, đường kẻ', icon: MI.bDraw, checked: drawBd === 'border', onClick: () => startDraw('border') }, { label: 'Xóa đường kẻ', icon: MI.bErase, checked: drawBd === 'erase', onClick: () => startDraw('erase') }] })] },
      { id: 'illus', label: 'Minh họa', items: [big({ id: 'img', label: 'Ảnh', icon: Image, onClick: () => picInput.current?.click() }), big({ id: 'shapes', label: 'Hình khối', icon: Shapes, tip: 'Chèn hình có sẵn: hình cơ bản, mũi tên, sơ đồ, chú thích, đường nối', menuCols: 8, menu: () => shapeGallery(insertShape) }), big({ id: 'smart', label: 'SmartArt', icon: Workflow, tip: 'Chèn sơ đồ dựng sẵn: danh sách, quy trình, chu trình, sơ đồ tổ chức, ma trận, dòng thời gian', onClick: () => setSmart({}) }), big({ id: 'shot', label: 'Chụp màn hình', icon: Camera, tip: 'Chèn ảnh của một cửa sổ đang mở hoặc một vùng màn hình', onClick: () => setShot(underButton()) })] },
      { id: 'ctrl', label: 'Điều khiển', items: [big({ id: 'chk', label: 'Hộp kiểm', icon: SquareCheck, tip: 'Chèn hộp kiểm vào các ô đang chọn; giá trị TRUE/FALSE dùng được trong công thức', onClick: insertCheckbox, menu: () => [{ label: 'Chèn hộp kiểm vào ô đang chọn', icon: MI.checkbox, onClick: insertCheckbox }, { label: 'Bỏ hộp kiểm khỏi ô đang chọn', icon: MI.del, onClick: () => stripCells('checkbox', { r0, c0, r1, c1 }) }] })] },
      { id: 'charts', label: 'Biểu đồ', items: [big({ id: 'chart', label: 'Biểu đồ', icon: ChartColumn, onClick: () => { setChartEdit(null); setDialog('chart'); } }), stack([sm({ id: 'pchart', label: 'PivotChart', icon: ChartColumn, tip: 'Biểu đồ đi theo PivotTable, lọc được bằng nút trường ngay trên biểu đồ', onClick: insertPivotChart })])] },
      { id: 'sparks', label: 'Sparkline', items: [
        big({ id: 'spkline', label: 'Đường', icon: ChartLine, tip: 'Sparkline đường: biểu đồ đường nhỏ trong một ô', onClick: () => openSpark('line') }),
        big({ id: 'spkcol', label: 'Cột', icon: ChartColumnBig, tip: 'Sparkline cột: biểu đồ cột nhỏ trong một ô', onClick: () => openSpark('column') }),
        big({ id: 'spkwin', label: 'Thắng/Thua', icon: WinLossIcon, tip: 'Sparkline thắng/thua: giá trị dương lên, âm xuống', onClick: () => openSpark('stacked') }),
      ] },
      { id: 'links', label: 'Liên kết', items: [big({ id: 'link', label: 'Liên kết', icon: Link2, shortcut: 'Ctrl+K', onClick: () => setDialog('link') })] },
      { id: 'text', label: 'Văn bản', items: [big({ id: 'textbox', label: 'Hộp văn bản', icon: TypeIcon, tip: 'Chèn một hộp để gõ chữ, đặt được ở bất kỳ chỗ nào trên trang tính', onClick: () => insertShape('text'), menu: () => textBoxMenu(insertShape) }), big({ id: 'wordart', label: 'Chữ nghệ thuật', icon: WandSparkles, tip: 'Chèn chữ trang trí: viền chữ, tô chuyển sắc, bóng', menuCols: 5, menu: wordArtMenu(insertWordArt, shpAccents) }), big({ id: 'hf', label: 'Đầu trang & Chân trang', icon: PanelTop, tip: 'Chuyển sang Bố cục trang và sửa đầu trang, chân trang', onClick: insertHf })] },
      { id: 'notes', label: 'Ghi chú', items: [big({ id: 'note', label: 'Ghi chú', icon: StickyNote, onClick: () => setDialog('note') })] },
      { id: 'sym', label: 'Ký hiệu', items: [big({ id: 'symbol', label: 'Ký hiệu', icon: Omega, onClick: () => setDialog('symbol') })] },
    ] },
    { id: 'pagelayout', label: 'Bố cục trang', keytip: 'P', groups: [
      /* như Excel: Lề, Hướng, Khổ giấy, Vùng in, Ngắt trang, Nền, In tiêu đề – nút lớn có menu thả xuống */
      { id: 'setup', label: 'Thiết lập trang', launcher: () => openSetup('page'), items: [
        big({ id: 'margins', label: 'Lề', icon: SquareDashed, tip: 'Chọn lề trang có sẵn hoặc đặt lề tùy chỉnh', menu: () => [
          ...MARGIN_PRESETS.map((mp) => ({ label: mp.name, icon: <MarginPresetIcon m={mp.m} />, desc: mp.desc, checked: mp.m.every((x, k) => Math.abs(x - sheet.setup.margins[k]) < 0.03), onClick: () => setSetup({ margins: [...mp.m] as Setup['margins'], hfMargins: [...mp.hf] as [number, number] }) })),
          { sep: true },
          { label: 'Lề tùy chỉnh…', icon: MI.setup, onClick: () => openSetup('margins') },
        ] }),
        big({ id: 'orient', label: 'Hướng', icon: sheet.setup.orient === 'portrait' ? RectangleVertical : RectangleHorizontal, tip: 'Hướng giấy dọc hoặc ngang', menu: () => [
          { label: 'Dọc', icon: <RectangleVertical size={16} strokeWidth={1.3} />, checked: sheet.setup.orient === 'portrait', onClick: () => setSetup({ orient: 'portrait' }) },
          { label: 'Ngang', icon: <RectangleHorizontal size={16} strokeWidth={1.3} />, checked: sheet.setup.orient === 'landscape', onClick: () => setSetup({ orient: 'landscape' }) },
        ] }),
        big({ id: 'paper', label: 'Khổ giấy', icon: Proportions, tip: 'Chọn khổ giấy', menu: () => [
          ...(['A4', 'A3', 'A5', 'Letter'] as const).map((k) => ({ label: k, icon: <FileText size={16} strokeWidth={1.3} />, desc: `${PAPER_MM[k][0] / 10} × ${PAPER_MM[k][1] / 10} cm`.replace(/\./g, ','), checked: sheet.setup.paper === k, onClick: () => setSetup({ paper: k }) })),
          { sep: true },
          { label: 'Khổ giấy khác…', icon: MI.setup, onClick: () => openSetup('page') },
        ] }),
        big({ id: 'area', label: 'Vùng in', icon: Frame, menu: () => printAreaItems() }),
        big({ id: 'breaks', label: 'Ngắt trang', icon: ScanLine, menu: () => [...pageBreakItems(), { sep: true }, { label: 'Xem ngắt trang', icon: MI.brkIns, onClick: () => setView('break') }] }),
        sheet.bg ? big({ id: 'bg', label: 'Xóa nền', icon: ImageOff, tip: 'Xóa ảnh nền của trang tính', onClick: deleteBackground }) : big({ id: 'bg', label: 'Nền', icon: Image, tip: 'Chọn ảnh hiển thị làm nền trang tính (không in)', onClick: () => bgInput.current?.click() }),
        big({ id: 'titles', label: 'In tiêu đề', icon: Rows3, tip: 'Chọn hàng, cột lặp lại trên mỗi trang in', onClick: () => openSetup('sheet') }),
      ] },
      { id: 'fit', label: 'Co giãn vừa trang', launcher: () => openSetup('page'), items: [stack(
        [sel({ id: 'fitw', label: 'Chiều rộng', labeled: true, icon: MoveHorizontal, options: FIT_OPTS, value: fitLabel(curFit.w), width: 96, onChange: (v) => setFit(fitNum(v), curFit.h) })],
        [sel({ id: 'fith', label: 'Chiều cao', labeled: true, icon: MoveVertical, options: FIT_OPTS, value: fitLabel(curFit.h), width: 96, onChange: (v) => setFit(curFit.w, fitNum(v)) })],
        [sel({ id: 'pct', label: 'Tỉ lệ', labeled: true, icon: Scaling, disabled: curSc.kind === 'fit', tip: curSc.kind === 'fit' ? 'Tỉ lệ tự tính khi đặt Chiều rộng/Chiều cao (đặt cả hai về Tự động để chỉnh tỉ lệ)' : 'Phóng to/thu nhỏ khi in theo phần trăm kích thước thực', options: [...new Set([...PCT_OPTS, `${curPct}%`])].sort((a, b) => parseInt(a) - parseInt(b)), value: `${curPct}%`, width: 74, onChange: (v) => setSetup({ scale: 'pct', pct: parseInt(v) }) }),
         sm({ id: 'scaleinfo', label: `${curPages.pages.length} trang khi in`, icon: Scaling, onClick: () => setView('break') })],
      )] },
      /* như Excel: Đường lưới (Xem / In), Tiêu đề (Xem / In); mũi tên góc mở thẻ Trang tính của Thiết lập trang */
      { id: 'opts', label: 'Tùy chọn trang tính', launcher: () => openSetup('sheet'), items: [
        stack([sm({ id: 'vgrid', label: 'Xem đường lưới', icon: Grid3x3, active: showGrid, onClick: () => { setShowGrid((v) => !v); setForceDirty(true); } })], [sm({ id: 'pgrid', label: 'In đường lưới', icon: Printer, active: sheet.setup.gridlines, onClick: () => setSetup({ gridlines: !sheet.setup.gridlines }) })]),
        stack([sm({ id: 'vhead', label: 'Xem tiêu đề hàng cột', icon: Columns2, active: showHead, onClick: () => { setShowHead((v) => !v); setForceDirty(true); } })], [sm({ id: 'phead', label: 'In tiêu đề hàng cột', icon: Printer, active: sheet.setup.headings, onClick: () => setSetup({ headings: !sheet.setup.headings }) })]),
      ] },
    ] },
    { id: 'formulas', label: 'Công thức', keytip: 'M', groups: [
      { id: 'lib', label: 'Thư viện hàm', items: [
        big({ id: 'insfn', label: 'Chèn hàm', icon: Calculator, shortcut: 'Shift+F3', onClick: () => setDialog('fn') }),
        big({ id: 'asum', label: 'Tự tính tổng', icon: Sigma, onClick: autoFn('SUM'), menu: autoMenu }),
        stack([sm({ id: 'f-fin', label: 'Tài chính', icon: Landmark, menu: () => fnMenu('Tài chính') })], [sm({ id: 'f-log', label: 'Logic', icon: ToggleLeft, menu: () => fnMenu('Logic') })], [sm({ id: 'f-txt', label: 'Văn bản', icon: CaseSensitive, menu: () => fnMenu('Văn bản') })]),
        stack([sm({ id: 'f-date', label: 'Ngày giờ', icon: CalendarClock, menu: () => fnMenu('Ngày giờ') })], [sm({ id: 'f-look', label: 'Tra cứu', icon: BookOpenCheck, menu: () => fnMenu('Tra cứu') })], [sm({ id: 'f-math', label: 'Toán', icon: HashIcon, menu: () => fnMenu('Toán') })]),
        stack([sm({ id: 'f-stat', label: 'Thống kê', icon: ChartColumn, menu: () => fnMenu('Thống kê') })], [sm({ id: 'f-info', label: 'Thông tin', icon: Info, menu: () => fnMenu('Thông tin') })]),
      ] },
      { id: 'names', label: 'Tên đã định nghĩa', items: [
        big({ id: 'nmgr', label: 'Quản lý tên', icon: Tag, onClick: () => setDialog('names') }),
        stack([sm({ id: 'defn', label: 'Định nghĩa tên', icon: Tag, onClick: () => setDialog('defname') })], [sm({ id: 'usen', label: 'Dùng trong công thức', icon: Calculator, menu: nameMenu })]),
      ] },
      { id: 'audit', label: 'Kiểm tra công thức', items: [
        stack([sm({ id: 'trace', label: 'Truy vết ô tham chiếu', icon: ArrowRightLeft, onClick: tracePre })], [sm({ id: 'traced', label: 'Truy vết ô phụ thuộc', icon: ArrowRightLeft, onClick: traceDep })], [sm({ id: 'tclear', label: 'Xóa mũi tên', icon: Eraser, onClick: () => setTrace(null) })]),
        stack([sm({ id: 'showf', label: 'Hiện công thức', icon: Eye, active: showFormulas, shortcut: 'Ctrl+`', onClick: () => setShowFormulas((v) => !v) })], [sm({ id: 'errchk', label: 'Kiểm tra lỗi', icon: ListChecks, onClick: () => goSpecial('formulas', { types: { num: false, text: false, logical: false, err: true } }) })]),
      ] },
      { id: 'calc', label: 'Tính toán', items: [
        big({ id: 'calcopt', label: calcMode === 'auto' ? 'Tính tự động' : 'Tính thủ công', icon: Calculator, menu: [{ label: 'Tự động', icon: MI.calcAuto, checked: calcMode === 'auto', onClick: () => { setCalcMode('auto'); setFrozen(null); } }, { label: 'Thủ công (F9 để tính lại)', icon: MI.calcManual, checked: calcMode === 'manual', onClick: () => { setCalcMode('manual'); setFrozen(book); } }] }),
        stack([sm({ id: 'calcnow', label: 'Tính ngay', icon: RefreshCw, shortcut: 'F9', onClick: recalc })]),
      ] },
    ] },
    { id: 'data', label: 'Dữ liệu', keytip: 'A', groups: [
      { id: 'sf', label: 'Sắp xếp & Lọc', items: [
        stack([sm({ id: 'az', label: 'A → Z', icon: ArrowDownAZ, onClick: () => sortBy(false) })], [sm({ id: 'za', label: 'Z → A', icon: ArrowUpZA, onClick: () => sortBy(true) })]),
        big({ id: 'sortc', label: 'Sắp xếp', icon: ListFilter, tip: 'Sắp xếp tùy chỉnh nhiều cấp', onClick: () => setDialog('sort') }),
        big({ id: 'filter', label: 'Lọc', icon: Filter, active: !!sheet.filter, shortcut: 'Ctrl+Shift+L', onClick: toggleFilter }),
        stack([sm({ id: 'fclear', label: 'Xóa điều kiện lọc', icon: FunnelX, onClick: () => setSheet((s) => s.filter && (s.filter.hide = {}), false) })]),
      ] },
      { id: 'tools', label: 'Công cụ dữ liệu', items: [stack([sm({ id: 'dup', label: 'Xóa trùng lặp', icon: CopyMinus, onClick: openDedup  })], [sm({ id: 'valid', label: 'Xác thực dữ liệu', icon: ListFilter, onClick: () => { validRect.current = selRect; setDialog('valid'); } })], [sm({ id: 'ttc', label: 'Văn bản thành cột', icon: SplitSquareHorizontal, onClick: openTextCols })])] },
      { id: 'outline', label: 'Phân cấp', launcher: () => setOlAsk('set'), items: [
        big({ id: 'grp', label: 'Nhóm', icon: OlGroupIcon, tip: 'Nhóm các hàng hoặc cột đang chọn (Shift+Alt+→) để thu gọn, mở ra bằng nút − và +', onClick: groupSel, menu: [{ label: 'Nhóm…', icon: <OlGroupIcon size={16} />, onClick: groupSel }, { label: 'Tự động phân cấp', icon: <OlAutoIcon size={16} />, onClick: autoOutline }, { sep: true }, { label: 'Thiết lập phân cấp…', icon: MI.setup, onClick: () => setOlAsk('set') }] }),
        big({ id: 'ungrp', label: 'Bỏ nhóm', icon: OlUngroupIcon, tip: 'Bỏ nhóm các hàng hoặc cột đang chọn (Shift+Alt+←)', onClick: ungroupSel, menu: [{ label: 'Bỏ nhóm…', icon: <OlUngroupIcon size={16} />, onClick: ungroupSel }, { label: 'Xóa phân cấp', icon: MI.clearFormat, onClick: clearOutline }] }),
        big({ id: 'subt', label: 'Tổng phụ', icon: OlSubtotalIcon, tip: 'Tổng phụ: chèn hàng tổng cho từng nhóm giá trị và tạo phân cấp 1-2-3', onClick: openSubtotal }),
        stack([sm({ id: 'olshow', label: 'Hiện chi tiết', icon: OlShowIcon, onClick: () => olDetail(true) })], [sm({ id: 'olhide', label: 'Ẩn chi tiết', icon: OlHideIcon, onClick: () => olDetail(false) })]),
      ] },
      { id: 'conn', label: 'Liên kết', items: [big({ id: 'extl', label: 'Sửa liên kết', icon: Link2, tip: 'Các tệp mà công thức của sổ này lấy số liệu: cập nhật giá trị, đổi tệp nguồn, ngắt liên kết', onClick: () => setDialog('extlinks') })] },
      { id: 'whatif', label: 'Dự báo', items: [big({ id: 'goal', label: 'Phân tích What-If', icon: Sparkles, menu: [{ label: 'Tìm mục tiêu (Goal Seek)…', icon: MI.goal, onClick: openGoalSeek }, { label: 'Trình quản lý kịch bản…', icon: MI.scenario, onClick: () => { if (grouped) return notify('Kịch bản chỉ dùng trên một trang tính, hãy bỏ nhóm trang tính trước.'); setAsking(''); setScOn(true); } }, { label: 'Bảng dữ liệu…', icon: MI.dataTable, onClick: openDataTable }] })] },
    ] },
    { id: 'draw', label: 'Vẽ', keytip: 'JI', groups: [
      { id: 'dtools', label: 'Công cụ vẽ', items: [
        big({ id: 'dsel', label: 'Chọn', icon: MousePointer2, active: !drawTool, onClick: () => setDrawTool(null) }),
        big({ id: 'dpen', label: 'Bút', icon: Pen, active: drawTool === 'pen', onClick: () => setDrawTool('pen') }),
        big({ id: 'dhl', label: 'Bút dạ', icon: Highlighter, active: drawTool === 'hl', onClick: () => setDrawTool('hl') }),
        big({ id: 'derase', label: 'Tẩy', icon: Eraser, active: drawTool === 'erase', onClick: () => setDrawTool('erase') }),
      ] },
      { id: 'dpens', label: 'Bút', items: [stack(
        [ic({ id: 'dcolor', label: 'Màu bút', icon: FontColorIcon, swatch: penColor, menuCols: 10, menu: () => colorItems((c) => { if (c) setPenColor(c); }, { current: penColor }) })],
        [sel({ id: 'dw', label: 'Độ dày', options: ['1', '2', '3', '5', '8'], value: String(penW), width: 60, onChange: (v) => setPenW(+v) })],
      )] },
      { id: 'dclear', label: 'Nét vẽ', items: [big({ id: 'dclr', label: 'Xóa hết nét vẽ', icon: PenOff, onClick: () => { setSheet((S) => delete S.ink, false); notify('Đã xóa các nét vẽ trên trang tính.'); } })] },
    ] },
    { id: 'review', label: 'Xem lại', keytip: 'R', groups: [
      { id: 'proof', label: 'Soát lỗi', items: [big({ id: 'spell', label: 'Chính tả', icon: SpellCheck, shortcut: 'F7', onClick: () => setDialog('spell') })] },
      { id: 'cmts', label: 'Nhận xét', items: [
        big({ id: 'newcmt', label: curCell?.cmt && !curCell.note ? 'Trả lời nhận xét' : 'Nhận xét mới', icon: curCell?.cmt && !curCell.note ? MessageSquareReply : MessageSquarePlus, shortcut: 'Ctrl+Alt+M', disabled: !!curCell?.note, tip: curCell?.note ? 'Ô này đã có ghi chú – một ô chỉ chứa ghi chú hoặc nhận xét' : 'Bắt đầu cuộc trò chuyện về ô này: mọi người trả lời trong cùng một luồng', onClick: () => newComment() }),
        stack([
          sm({ id: 'delcmt', label: 'Xóa nhận xét', icon: MessageSquareX, disabled: !selHasCmt, tip: 'Xóa các luồng nhận xét trong vùng chọn', onClick: deleteComments }),
          sm({ id: 'prevcmt', label: 'Nhận xét trước', icon: ChevronLeft, disabled: !cmtList.length, onClick: () => goComment(-1) }),
          sm({ id: 'nextcmt', label: 'Nhận xét tiếp', icon: ChevronRight, disabled: !cmtList.length, onClick: () => goComment(1) }),
        ]),
        big({ id: 'showcmt', label: 'Hiện nhận xét', icon: MessagesSquare, active: cmtPane, tip: 'Mở ngăn Nhận xét: xem, trả lời mọi luồng nhận xét của trang tính', onClick: () => { setCmtPane((v) => !v); setCmtNew(null); } }),
      ] },
      { id: 'cm', label: 'Ghi chú', items: [big({ id: 'newc', label: 'Ghi chú', icon: StickyNote, tip: 'Ghi chú (kiểu cũ): lời nhắc gắn với ô, không có trả lời', menu: () => [
        { label: curCell?.note ? 'Sửa ghi chú' : 'Ghi chú mới', icon: MI.note, shortcut: 'Shift+F2', disabled: !!curCell?.cmt && !curCell.note, onClick: () => setDialog('note') },
        { label: 'Ghi chú trước', icon: <ChevronLeft size={16} strokeWidth={1.4} />, disabled: !noteList.length, onClick: () => goNote(-1) },
        { label: 'Ghi chú tiếp', icon: <ChevronRight size={16} strokeWidth={1.4} />, disabled: !noteList.length, onClick: () => goNote(1) },
        { label: 'Xóa ghi chú', icon: MI.clearNotes, disabled: !selHasNote, onClick: () => areas.forEach((x) => stripCells('note', x)) },
        { sep: true },
        { label: 'Chuyển thành nhận xét', icon: <MessageSquareShare size={16} strokeWidth={1.4} />, disabled: !book.some((S) => notedCells(S.cells).some((a) => S.cells[a].note)), onClick: () => void convertNotes() },
      ] })] },
      { id: 'prot', label: 'Bảo vệ', items: [big({ id: 'psheet', label: sheet.protected ? 'Bỏ bảo vệ trang tính' : 'Bảo vệ trang tính', icon: Lock, active: !!sheet.protected, disabled: grouped, tip: sheet.protected ? 'Bỏ bảo vệ trang tính (hỏi mật khẩu nếu có)' : 'Bảo vệ trang tính: chọn thao tác cho phép, đặt mật khẩu; ô đã khóa không sửa được', onClick: toggleProtect }), stack([sm({ id: 'pbook', label: 'Bảo vệ sổ làm việc', icon: Lock, active: !!wbProt, tip: wbProt ? 'Bỏ bảo vệ cấu trúc sổ làm việc (hỏi mật khẩu nếu có)' : 'Bảo vệ cấu trúc sổ làm việc: không cho thêm, xóa, đổi tên, di chuyển, ẩn/hiện trang tính', onClick: toggleBookProtect })], [sm({ id: 'pranges', label: 'Cho phép sửa vùng', icon: LockOpen, disabled: !!sheet.protected || grouped, tip: 'Cho phép sửa vùng: các vùng vẫn sửa được (có thể đặt mật khẩu) khi trang tính được bảo vệ', onClick: openEditRanges })])] },
    ] },
    { id: 'view', label: 'Xem', keytip: 'W', groups: [
      { id: 'views', label: 'Chế độ xem sổ làm việc', items: [
        big({ id: 'normal', label: 'Thường', icon: Table, active: view === 'normal', onClick: () => setView('normal') }),
        big({ id: 'break', label: 'Xem ngắt trang', icon: ScanLine, active: view === 'break', onClick: () => setView('break') }),
        big({ id: 'layout', label: 'Bố cục trang', icon: LayoutTemplate, active: view === 'layout', onClick: () => setView('layout') }),
        stack([sm({ id: 'custom', label: 'Dạng xem tùy chỉnh', icon: FileStack, disabled: book.some((x) => tablesOf(x).length > 0), tip: book.some((x) => tablesOf(x).length > 0) ? 'Không dùng được Dạng xem tùy chỉnh khi sổ có bảng (Định dạng như bảng)' : 'Lưu cách hiển thị và thiết đặt in hiện tại để chuyển lại nhanh', onClick: () => setCvDlg(true) })]),
      ] },
      ...(touchFf ? [{ id: 'imm', label: 'Đắm chìm', items: [big({ id: 'focus', label: 'Tập trung', icon: Focus, tip: 'Chỉ còn nội dung trang tính đang mở để xem và trình bày: kéo để di chuyển, chụm hai ngón để phóng', onClick: () => setZen(true) })] }] : []),
      { id: 'show', label: 'Hiển thị', items: [stack(
        [sm({ id: 'grid', label: 'Đường lưới', icon: Grid3x3, active: showGrid, onClick: () => { setShowGrid((v) => !v); setForceDirty(true); } })],
        [sm({ id: 'fbar', label: 'Thanh công thức', icon: FileText, active: showFbar, onClick: () => setShowFbar((v) => !v) })],
        [sm({ id: 'heads', label: 'Tiêu đề hàng cột', icon: Heading, active: showHead, onClick: () => { setShowHead((v) => !v); setForceDirty(true); } })],
      )] },
      { id: 'zoom', label: 'Thu phóng', items: [big({ id: 'z100', label: '100%', icon: ZoomIn, onClick: () => setZoom(100) }), big({ id: 'zsel', label: 'Vừa vùng chọn', icon: Maximize2, onClick: () => {
        const el = gridRef.current?.parentElement; if (!el) return;
        let w = HW; for (let c = c0; c <= c1; c++) w += colW(c);
        const h = 24 + (r1 - r0 + 1) * RH;
        setZoom(Math.max(25, Math.min(400, Math.floor(Math.min(el.clientWidth / w, el.clientHeight / h) * 100))));
        setTimeout(() => document.querySelector('.doc-host.act .cells td.focus')?.scrollIntoView({ block: 'center', inline: 'center' }), 50);
      } })] },
      { id: 'win', label: 'Cửa sổ', items: [
        big({ id: 'freeze', label: 'Cố định ngăn', icon: Snowflake, active: !!(fr.r || fr.c), menu: () => freezeMenu }),
        stack([sm({ id: 'split', label: 'Chia', icon: SquareSplitVertical, active: !!sheet.split, onClick: toggleSplit })], [sm({ id: 'neww', label: 'Cửa sổ mới', icon: AppWindow, onClick: openNewWindow })]),
        stack(...sbsRibbon(sbsAll)),
      ] },
    ] },
  ];

  if (tbl) {
    /* tab ngữ cảnh Thiết kế bảng như Excel (hiện khi ô hiện hành nằm trong bảng) */
    const chk = (id: string, label: string, on: boolean, onClick: () => void, tip?: string) => sm({ id, label, tip: tip ?? `${label}: ${on ? 'đang bật' : 'đang tắt'} – bấm để ${on ? 'tắt' : 'bật'}`, icon: on ? SquareCheck : Square, onClick });
    const tOpt = (k: 'banded' | 'firstCol' | 'lastCol' | 'bandCols') => editTable(tbl, (x) => { if (k === 'banded') x.banded = x.banded === false ? undefined : false; else if (x[k]) delete x[k]; else x[k] = true; });
    const tFilter = () => {
      if (tbl.noHeader) return notify('Bật Hàng tiêu đề để dùng nút lọc của bảng.');
      setSheet((S) => { if (ownsFilter(tbl, S.filter)) delete S.filter; else S.filter = { ...filterRectOf(tbl), hide: {} }; }, false);
    };
    const thumbOpts = { noHeader: tbl.noHeader, total: tbl.total, banded: tbl.banded, firstCol: tbl.firstCol, lastCol: tbl.lastCol, bandCols: tbl.bandCols };
    const cur = styleOf(tbl);
    tabs.push({ id: 'tdesign', label: 'Thiết kế bảng', keytip: 'JT', contextual: true, groups: [
      { id: 'tprops', label: 'Thuộc tính', items: [stack(
        [inp({ id: 'tname', label: 'Tên bảng', icon: TableProperties, value: tbl.name ?? '', width: 96, tip: 'Tên bảng dùng trong công thức và Đi tới (Enter để đổi)', onChange: (v) => renameTable(tbl, v) })],
        [sm({ id: 'tresize', label: 'Đổi kích thước bảng', icon: Scaling, onClick: () => setTblDlg({ k: 'resize', t: tbl }) })],
      )] },
      { id: 'ttools', label: 'Công cụ', items: [stack(
        [sm({ id: 'tpivot', label: 'Tổng hợp bằng PivotTable', icon: Table, onClick: () => openCreatePivot(tbl) })],
        [sm({ id: 'tdup', label: 'Xóa trùng lặp', icon: CopyMinus, onClick: openDedup })],
        [sm({ id: 'tconv', label: 'Chuyển thành vùng dữ liệu', icon: ArrowRightLeft, onClick: () => setTblDlg({ k: 'convert', t: tbl }) })],
      ), big({ id: 'tslicer', label: 'Chèn Slicer', icon: Slice, tip: 'Chèn slicer: nút lọc nhanh theo cột của bảng', onClick: () => { if (!tbl.name) return; if (tbl.noHeader) return notify('Bật Hàng tiêu đề để dùng slicer cho bảng.'); setPvDlg({ k: 'slicer', si: active, tbl: tbl.name }); } })] },
      { id: 'topts', label: 'Tùy chọn kiểu bảng', items: [
        stack([chk('thead', 'Hàng tiêu đề', !tbl.noHeader, () => toggleHeader(tbl))], [chk('ttotal', 'Hàng tổng', !!tbl.total, () => toggleTotal(tbl))], [chk('tband', 'Hàng dải màu', tbl.banded !== false, () => tOpt('banded'))]),
        stack([chk('tfirst', 'Cột đầu tiên', !!tbl.firstCol, () => tOpt('firstCol'))], [chk('tlast', 'Cột cuối cùng', !!tbl.lastCol, () => tOpt('lastCol'))], [chk('tbcol', 'Cột dải màu', !!tbl.bandCols, () => tOpt('bandCols'))]),
        stack([chk('tflt', 'Nút lọc', ownsFilter(tbl, sheet.filter), tFilter)]),
      ] },
      { id: 'tstyle', label: 'Kiểu bảng', items: [
        { type: 'gallery', cls: 'gal-thumbs', width: 6 * 58 + 12, moreCols: 7, more: () => tableGallery((st) => setTableStyle(tbl, st), tbl),
          entries: ['', ...(sheet.tstyles ?? []).filter((d) => d.kind !== 'pivot').map((d) => d.name), ...TABLE_STYLE_NAMES].map((st) => ({ label: st || 'Không có', title: st ? tableStyleLabel(st) : 'Không có', active: cur === st, preview: <TableThumb style={st} opts={thumbOpts} theme={sheet.theme} defs={sheet.tstyles} w={52} h={40} />, hover: (on: boolean) => setTsPreview(on ? { t: tbl, style: st } : null), onContext: st ? (e: { clientX: number; clientY: number }) => setMenu({ x: e.clientX, y: e.clientY, items: tsCtx(st, false) }) : undefined, onClick: () => setTableStyle(tbl, st) })) },
        stack([sm({ id: 'tclear', label: 'Xóa kiểu bảng', icon: Eraser, disabled: cur === '', onClick: () => setTableStyle(tbl, '') })]),
      ] },
    ] });
  }


  if (pvHere) {
    const p = pvHere;
    const m = pvMeta(p, act[0], act[1]);
    const actField = m?.vi !== undefined && p.vals[m.vi] ? valName(p.vals[m.vi]) : m?.f ?? '';
    const chk = (id: string, label: string, on: boolean, onClick: () => void) => sm({ id, label, tip: `${label}: ${on ? 'đang bật' : 'đang tắt'} – bấm để ${on ? 'tắt' : 'bật'}`, icon: on ? SquareCheck : Square, onClick });
    tabs.push({ id: 'pvanalyze', label: 'Phân tích PivotTable', keytip: 'JT', contextual: true, groups: [
      { id: 'pvname', label: 'PivotTable', items: [stack(
        [inp({ id: 'pvn', label: 'Tên PivotTable', icon: Table, value: p.name, width: 100, onChange: (v) => { const n = v.trim(); if (!n || n === p.name) return; if (book.some((S) => S.pivots?.some((q) => q.name.toLowerCase() === n.toLowerCase()))) return notify('Tên PivotTable đã có. Hãy chọn tên khác.'); const old = p.name; void pvApply(active, old, (x) => { x.name = n; }).then((ok) => ok && setSheet((S) => { S.slicers = S.slicers?.map((q) => (q.pv === old ? { ...q, pv: n } : q)); }, false)); } })],
        [sm({ id: 'pvopts', label: 'Tùy chọn PivotTable', icon: SlidersHorizontal, onClick: () => setPvDlg({ k: 'opts', si: active, name: p.name }) })],
      )] },
      { id: 'pvfield', label: 'Trường hiện hoạt', items: [stack(
        [inp({ id: 'pvaf', label: 'Trường hiện hoạt', value: actField, width: 110, disabled: true })],
        [sm({ id: 'pvfs', label: 'Thiết đặt trường', icon: Settings2, disabled: !actField, onClick: () => { if (m?.vi !== undefined) setPvDlg({ k: 'val', si: active, name: p.name, i: m.vi }); else if (m?.f) setPvDlg({ k: 'items', si: active, name: p.name, f: m.f, area: m.area ?? null }); } })],
      )] },
      { id: 'pvgroup', label: 'Nhóm', items: [stack(
        [sm({ id: 'pvgrp', label: 'Nhóm trường', icon: Group, shortcut: 'Shift+Alt+→', tip: 'Nhóm trường ngày theo ngày, tháng, quý, năm; nhóm trường số theo khoảng', onClick: () => openGroup(p, m?.f) })],
        [sm({ id: 'pvungrp', label: 'Bỏ nhóm', icon: Ungroup, shortcut: 'Shift+Alt+←', disabled: !(m?.f && groupOf(p.cache, m.f)), tip: 'Bỏ nhóm: trường trở về từng giá trị của nguồn', onClick: () => pvEdit((x) => ungroupField(x, m!.f!)) })],
      )] },
      { id: 'pvfilter', label: 'Lọc', items: [big({ id: 'pvslicer', label: 'Chèn Slicer', icon: Slice, tip: 'Chèn slicer: nút lọc nhanh theo trường của PivotTable', onClick: () => setPvDlg({ k: 'slicer', si: active, name: p.name }) })] },
      { id: 'pvdata', label: 'Dữ liệu', items: [
        big({ id: 'pvrefresh', label: 'Làm mới', icon: RefreshCw, shortcut: 'Alt+F5', tip: 'Làm mới: đọc lại nguồn dữ liệu (PivotTable không tự cập nhật khi nguồn đổi)', onClick: () => void pvApply(active, p.name, () => undefined, true).then((ok) => ok && notify('Đã làm mới PivotTable.')),
          menu: [{ label: 'Làm mới', icon: <RefreshCw size={16} strokeWidth={1.4} />, shortcut: 'Alt+F5', onClick: () => void pvApply(active, p.name, () => undefined, true) }, { label: 'Làm mới tất cả', icon: <RefreshCw size={16} strokeWidth={1.4} />, shortcut: 'Ctrl+Alt+F5', onClick: pvRefreshAll }] }),
        big({ id: 'pvsrc', label: 'Đổi nguồn dữ liệu', icon: DatabaseZap, onClick: () => setPvDlg({ k: 'place', mode: 'source', src: p.src, loc: '', name: p.name }) }),
      ] },
      { id: 'pvact', label: 'Thao tác', items: [stack(
        [sm({ id: 'pvclear', label: 'Xóa PivotTable', icon: Eraser, menu: [
          { label: 'Xóa tất cả trường', icon: MI.clearAll, onClick: () => pvEdit((x) => { x.rows = []; x.cols = []; x.vals = []; x.filters = []; delete x.hide; }) },
          { label: 'Xóa mọi bộ lọc', icon: <FunnelX size={16} strokeWidth={1.4} />, disabled: !Object.keys(p.hide ?? {}).length, onClick: () => pvEdit((x) => { delete x.hide; }) },
          { sep: true },
          { label: 'Xóa báo cáo PivotTable', icon: MI.del, onClick: () => { if (p.out) selectRect(p.out); setTimeout(() => { pvBypass.current = true; try { commit((b) => { removePivot(b[active], p.name); b.forEach((S) => { if (S.slicers) { S.slicers = S.slicers.filter((q) => q.pv !== p.name); if (!S.slicers.length) delete S.slicers; } }); return b; }); } finally { pvBypass.current = false; } }, 0); } },
        ] })],
        [sm({ id: 'pvsel', label: 'Chọn toàn bộ PivotTable', icon: SquareMousePointer, onClick: () => p.out && selectRect(p.out) })],
        [sm({ id: 'pvmove', label: 'Di chuyển PivotTable', icon: Move, onClick: () => setPvDlg({ k: 'place', mode: 'move', src: p.src, loc: '', name: p.name }) })],
      )] },
      { id: 'pvshow', label: 'Hiện', items: [
        big({ id: 'pvlist', label: 'Danh sách trường', icon: ListTree, active: pvPaneOn, onClick: () => setPvPaneOn((v) => !v) }),
        stack([chk('pvhead', 'Tiêu đề trường', p.headers !== false, () => pvEdit((x) => { x.headers = x.headers === false; }))]),
      ] },
    ] });
    const lay = p.layout ?? 'compact', sub = p.subtotals ?? (lay === 'tabular' ? 'bottom' : 'top');
    const gr = p.grandRow !== false, gc = p.grandCol !== false;
    tabs.push({ id: 'pvdesign', label: 'Thiết kế PivotTable', keytip: 'JY', contextual: true, groups: [
      { id: 'pvlayout', label: 'Bố cục', items: [
        big({ id: 'pvsub', label: 'Tổng phụ', icon: Rows3, menu: [
          { label: 'Không hiện tổng phụ', icon: MI.clearAll, checked: sub === 'none', onClick: () => pvEdit((x) => { x.subtotals = 'none'; }) },
          { label: 'Hiện mọi tổng phụ ở cuối nhóm', icon: MI.insRowBelow, checked: sub === 'bottom', onClick: () => pvEdit((x) => { x.subtotals = 'bottom'; }) },
          { label: 'Hiện mọi tổng phụ ở đầu nhóm', icon: MI.insRow, checked: sub === 'top', disabled: lay === 'tabular', onClick: () => pvEdit((x) => { x.subtotals = 'top'; }) },
        ] }),
        big({ id: 'pvgrand', label: 'Tổng cuối', icon: Grid2x2, menu: [
          { label: 'Tắt cho hàng và cột', icon: MI.clearAll, checked: !gr && !gc, onClick: () => pvEdit((x) => { x.grandRow = false; x.grandCol = false; }) },
          { label: 'Bật cho hàng và cột', icon: MI.table, checked: gr && gc, onClick: () => pvEdit((x) => { delete x.grandRow; delete x.grandCol; }) },
          { label: 'Chỉ bật cho hàng (cột tổng bên phải)', icon: MI.insColRight, checked: !gr && gc, onClick: () => pvEdit((x) => { x.grandRow = false; delete x.grandCol; }) },
          { label: 'Chỉ bật cho cột (hàng tổng ở cuối)', icon: MI.insRowBelow, checked: gr && !gc, onClick: () => pvEdit((x) => { delete x.grandRow; x.grandCol = false; }) },
        ] }),
        big({ id: 'pvrl', label: 'Bố cục báo cáo', icon: LayoutPanelLeft, menu: [
          { label: 'Hiện ở dạng thu gọn', icon: <LayoutList size={16} strokeWidth={1.4} />, checked: lay === 'compact', onClick: () => pvEdit((x) => { delete x.layout; delete x.subtotals; }) },
          { label: 'Hiện ở dạng phác thảo', icon: <Columns3 size={16} strokeWidth={1.4} />, checked: lay === 'outline', onClick: () => pvEdit((x) => { x.layout = 'outline'; delete x.subtotals; }) },
          { label: 'Hiện ở dạng bảng', icon: <Table size={16} strokeWidth={1.4} />, checked: lay === 'tabular', onClick: () => pvEdit((x) => { x.layout = 'tabular'; delete x.subtotals; }) },
        ] }),
      ] },
      { id: 'pvsopts', label: 'Tùy chọn kiểu PivotTable', items: [stack(
        [chk('pvband', 'Hàng xen kẽ', !!p.bandRows, () => pvEdit((x) => { x.bandRows = !x.bandRows; }))],
        [chk('pvbandc', 'Cột xen kẽ', !!p.bandCols, () => pvEdit((x) => { x.bandCols = !x.bandCols; }))],
      )] },
      { id: 'pvstyles', label: 'Kiểu PivotTable', items: [
        { type: 'gallery', cls: 'gal-thumbs', width: 4 * 58 + 12, moreCols: 4, more: () => pvGallery(p), entries: [...(sheet.tstyles ?? []).filter((d) => d.kind !== 'table').map((d) => ({ label: d.name, title: d.name, active: p.style === d.name, preview: <PivotThumb def={d} theme={sheet.theme} />, onContext: (e: { clientX: number; clientY: number }) => setMenu({ x: e.clientX, y: e.clientY, items: tsCtx(d.name, true) }), onClick: () => pvEdit((x) => { x.style = d.name; }) })), ...PV_STYLES.map((st) => ({ label: st.label, title: st.label, active: !elsOf(p.style, sheet.tstyles) && pvStyleOf(p).id === st.id,
          preview: pvThumb(st),
          onClick: () => pvEdit((x) => { x.style = st.id; }) }))] },
      ] },
    ] });
  }
  if (spkHere) {
    const g = spkHere.g;
    const chk = (id: string, label: string, on: boolean, mut: (q: SparkGroup) => void, disabled?: boolean) => sm({ id, label, disabled, tip: `${label}: ${on ? 'đang bật' : 'đang tắt'} – bấm để ${on ? 'tắt' : 'bật'}`, icon: on ? SquareCheck : Square, onClick: () => spkEdit(g.id, mut) });
    const markColor = (k: 'negative' | 'markers' | 'high' | 'low' | 'first' | 'last', label: string): MenuItem => ({ label, icon: <span className="sw" style={{ display: 'inline-block', width: 14, height: 14, background: g.colors[k], border: '1px solid #9ca3af' }} />, subCols: 10, sub: () => colorItems((c) => { if (c) spkEdit(g.id, (q) => { q.colors[k] = c; if (k !== 'markers') q[k] = true; else if (q.type === 'line') q.markers = true; }); }, { theme: fileTheme, current: g.colors[k] }) });
    const axisItems = (): MenuItem[] => [
      { header: true, label: 'Tùy chọn trục ngang' },
      { label: 'Hiện trục', icon: MI.insRowBelow, checked: !!g.axis, onClick: () => spkEdit(g.id, (q) => { q.axis = !q.axis; }) },
      { label: 'Vẽ dữ liệu từ phải sang trái', icon: <ArrowRightLeft size={16} strokeWidth={1.4} />, checked: !!g.rtl, onClick: () => spkEdit(g.id, (q) => { q.rtl = !q.rtl; }) },
      { header: true, label: 'Giá trị nhỏ nhất trục dọc' },
      { label: 'Tự động cho từng sparkline', checked: (g.minType ?? 'individual') === 'individual', onClick: () => spkEdit(g.id, (q) => { delete q.minType; delete q.min; }) },
      { label: 'Như nhau cho mọi sparkline', checked: g.minType === 'group', onClick: () => spkEdit(g.id, (q) => { q.minType = 'group'; delete q.min; }) },
      { label: 'Giá trị tùy chỉnh…', checked: g.minType === 'custom', onClick: () => setSpkDlg({ k: 'axis', gid: g.id, which: 'min' }) },
      { header: true, label: 'Giá trị lớn nhất trục dọc' },
      { label: 'Tự động cho từng sparkline', checked: (g.maxType ?? 'individual') === 'individual', onClick: () => spkEdit(g.id, (q) => { delete q.maxType; delete q.max; }) },
      { label: 'Như nhau cho mọi sparkline', checked: g.maxType === 'group', onClick: () => spkEdit(g.id, (q) => { q.maxType = 'group'; delete q.max; }) },
      { label: 'Giá trị tùy chỉnh…', checked: g.maxType === 'custom', onClick: () => setSpkDlg({ k: 'axis', gid: g.id, which: 'max' }) },
    ];
    tabs.push({ id: 'sparkline', label: 'Sparkline', keytip: 'JS', contextual: true, groups: [
      { id: 'spkdata', label: 'Sparkline', items: [big({ id: 'spkedit', label: 'Sửa dữ liệu', icon: PencilLine, tip: 'Sửa vị trí và dữ liệu của nhóm sparkline', onClick: () => spkEditGroupDlg(g), menu: () => sparkMenu().filter((x, i) => i < 3 || (x as { label?: string }).label === 'Đổi hàng/cột') })] },
      { id: 'spktype', label: 'Kiểu', items: [
        big({ id: 'spktl', label: 'Đường', icon: ChartLine, active: g.type === 'line', onClick: () => spkEdit(g.id, (q) => { q.type = 'line'; }) }),
        big({ id: 'spktc', label: 'Cột', icon: ChartColumnBig, active: g.type === 'column', onClick: () => spkEdit(g.id, (q) => { q.type = 'column'; }) }),
        big({ id: 'spktw', label: 'Thắng/Thua', icon: WinLossIcon, active: g.type === 'stacked', onClick: () => spkEdit(g.id, (q) => { q.type = 'stacked'; }) }),
      ] },
      { id: 'spkshow', label: 'Hiện', items: [stack(
        [chk('spkhigh', 'Điểm cao', !!g.high, (q) => { q.high = !q.high; })], [chk('spklow', 'Điểm thấp', !!g.low, (q) => { q.low = !q.low; })], [chk('spkneg', 'Điểm âm', !!g.negative, (q) => { q.negative = !q.negative; })],
      ), stack(
        [chk('spkfirst', 'Điểm đầu', !!g.first, (q) => { q.first = !q.first; })], [chk('spklast', 'Điểm cuối', !!g.last, (q) => { q.last = !q.last; })], [chk('spkmark', 'Đánh dấu', !!g.markers, (q) => { q.markers = !q.markers; }, g.type !== 'line')],
      )] },
      { id: 'spkstyle', label: 'Kiểu dáng', items: [
        { type: 'gallery', cls: 'gal-thumbs', width: 6 * 58 + 12, moreCols: 6, entries: SPARK_STYLES.slice(0, 6).map((st) => ({ label: st.label, title: st.label, active: g.colors.series === st.colors.series && g.colors.high === st.colors.high,
          preview: <svg width={52} height={40} viewBox="0 0 52 40"><rect x="0.5" y="0.5" width="51" height="39" fill="#fff" stroke="#d1d5db" /><path d="M5 28 L13 18 L21 24 L29 10 L37 20 L47 14" fill="none" stroke={st.colors.series} strokeWidth="1.6" /><circle cx="29" cy="10" r="2.2" fill={st.colors.high} /><circle cx="5" cy="28" r="2.2" fill={st.colors.first} /></svg>,
          onClick: () => spkEdit(g.id, (q) => { q.colors = { ...st.colors }; }) })),
          more: () => SPARK_STYLES.map((st) => ({ label: st.label, icon: <svg width={36} height={20} viewBox="0 0 36 20"><path d="M2 15 L9 7 L16 12 L23 3 L34 9" fill="none" stroke={st.colors.series} strokeWidth="1.6" /><circle cx="23" cy="3" r="2" fill={st.colors.high} /></svg>, onClick: () => spkEdit(g.id, (q) => { q.colors = { ...st.colors }; }) })) },
        stack(
          [ic({ id: 'spkcolor', label: 'Màu sparkline', icon: Paintbrush, swatch: g.colors.series, menuCols: 10, menu: () => [
            ...colorItems((c) => { if (c) spkEdit(g.id, (q) => { q.colors.series = c; }); }, { theme: fileTheme, current: g.colors.series }),
            { sep: true },
            { label: 'Độ dày', icon: MI.bLineStyle, sub: [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3].map((w) => ({ label: `${String(w).replace('.', ',')} pt`, checked: (g.weight ?? 0.75) === w, onClick: () => spkEdit(g.id, (q) => { q.weight = w; }) })) },
          ] })],
          [sm({ id: 'spkmcolor', label: 'Màu đánh dấu', icon: CircleDot, menu: () => [markColor('negative', 'Điểm âm'), markColor('markers', 'Đánh dấu'), markColor('high', 'Điểm cao'), markColor('low', 'Điểm thấp'), markColor('first', 'Điểm đầu'), markColor('last', 'Điểm cuối')] })],
        ),
      ] },
      { id: 'spkgroup', label: 'Nhóm', items: [stack(
        [sm({ id: 'spkaxis', label: 'Trục', icon: MoveHorizontal, menu: axisItems })],
        [sm({ id: 'spkgrp', label: 'Nhóm', icon: Group, onClick: spkGroup })],
        [sm({ id: 'spkungrp', label: 'Rã nhóm', icon: Ungroup, disabled: g.items.length < 2, onClick: spkUngroup })],
      ), big({ id: 'spkclear', label: 'Xóa', icon: Eraser, tip: 'Xóa sparkline đã chọn', onClick: () => spkClear(false), menu: () => [
        { label: 'Xóa sparkline đã chọn', icon: MI.clearAll, onClick: () => spkClear(false) },
        { label: 'Xóa nhóm sparkline đã chọn', icon: MI.clearAll, onClick: () => spkClear(true) },
      ] })] },
    ] });
  }
  const shH = shpHost(); if (shH) tabs.push(shapeTab(shH));
  if (slCur) {
    const q = slCur;
    tabs.push({ id: 'slicer', label: 'Slicer', keytip: 'JS', contextual: true, groups: [
      { id: 'slcap', label: 'Slicer', items: [stack(
        [inp({ id: 'slcapt', label: 'Chú thích slicer', value: q.cap ?? q.f, width: 110, onChange: (v) => slEdit(q.id, (x) => { x.cap = v.trim() || x.f; }) })],
        [sm({ id: 'slclear', label: 'Xóa bộ lọc', icon: FunnelX, disabled: !slicerItems(q).filtered, onClick: () => slicerSet(q, []) })],
        [sm({ id: 'sldel', label: 'Xóa slicer', icon: Trash2, onClick: () => removeSlicer(q.id) })],
      )] },
      { id: 'slstyle', label: 'Kiểu slicer', items: [
        { type: 'gallery', cls: 'gal-thumbs', width: 3 * 58 + 12, entries: SL_COLORS.map(([c, l]) => ({ label: l, title: `Kiểu slicer ${l}`, active: (q.color ?? '#4472C4') === c,
          preview: <svg width={52} height={40} viewBox="0 0 52 40"><rect x="1" y="1" width="50" height="38" fill="#fff" stroke="#c8c8c8" /><rect x="6" y="8" width="40" height="7" fill={c} /><rect x="6" y="18" width="40" height="7" fill={c} /><rect x="6" y="28" width="40" height="7" fill="#fff" stroke="#c8c8c8" strokeWidth="0.6" /></svg>,
          onClick: () => slEdit(q.id, (x) => { x.color = c; }) })) },
      ] },
      { id: 'slbtn', label: 'Nút', items: [stack(
        [inp({ id: 'slcols', label: 'Cột', value: String(q.cols ?? 1), width: 40, onChange: (v) => { const n = parseInt(v, 10); if (n >= 1 && n <= 20) slEdit(q.id, (x) => { x.cols = n; }); } })],
      )] },
      { id: 'slsize', label: 'Kích thước', items: [stack(
        [inp({ id: 'slh', label: 'Chiều cao (px)', value: String(q.h), width: 48, onChange: (v) => { const n = parseInt(v, 10); if (n >= 70) slEdit(q.id, (x) => { x.h = n; }); } })],
        [inp({ id: 'slw', label: 'Chiều rộng (px)', value: String(q.w), width: 48, onChange: (v) => { const n = parseInt(v, 10); if (n >= 90) slEdit(q.id, (x) => { x.w = n; }); } })],
      )] },
    ] });
  }
  if (view === 'layout' && hfEdit) {
    const st = sheet.setup;
    const ins = (id: string, label: string, icon: typeof Clock, code: string) => sm({ id, label, icon, onClick: () => hfInsert(code) });
    const goto = (part: 'hdr' | 'ftr') => () => { const nth = hfEdit.page + 1, pageNo = (Number(st.firstPage) || 1) + hfEdit.page; startHf(hfEdit.page, part, 1, hfKeyOf(part, nth, pageNo)); };
    tabs.push({ id: 'hfdesign', label: 'Đầu trang & Chân trang', keytip: 'JH', contextual: true, groups: [
      { id: 'hfp', label: 'Đầu trang & Chân trang', items: [
        big({ id: 'hfh', label: 'Đầu trang', icon: PanelTop, menu: () => hfPresetItems('hdr') }),
        big({ id: 'hff', label: 'Chân trang', icon: PanelBottom, menu: () => hfPresetItems('ftr') }),
      ] },
      { id: 'hfel', label: 'Thành phần đầu trang & chân trang', items: [
        big({ id: 'hfpg', label: 'Số trang', icon: HashIcon, onClick: () => hfInsert('&[Page]') }),
        big({ id: 'hfpgs', label: 'Tổng số trang', icon: Files, onClick: () => hfInsert('&[Pages]') }),
        stack([ins('hfdate', 'Ngày hiện tại', CalendarDays, '&[Date]')], [ins('hftime', 'Giờ hiện tại', Clock, '&[Time]')], [ins('hfpath', 'Đường dẫn tệp', FolderOpen, '&[Path]&[File]')]),
        stack([ins('hffile', 'Tên tệp', FileText, '&[File]')], [ins('hftab', 'Tên trang tính', FileSpreadsheet, '&[Tab]')], [sm({ id: 'hfpic', label: 'Ảnh', icon: ImagePlus, onClick: () => void hfAddPic() })]),
      ] },
      { id: 'hfpicg', label: 'Ảnh', items: [stack(
        [sm({ id: 'hfpicf', label: 'Định dạng ảnh', icon: SlidersHorizontal, disabled: !hfPicHere, onClick: () => { if (hfEdit) { const { key, sec } = hfEdit; commitHf(); setHfPicDlg({ key, sec }); } } })],
        [sm({ id: 'hfpicx', label: 'Bỏ ảnh', icon: Trash2, disabled: !hfPicHere, onClick: () => { if (hfEdit) hfPicSet(hfEdit.key, hfEdit.sec, null); } })],
      )] },
      { id: 'hfnav', label: 'Di chuyển', items: [
        big({ id: 'hfgoh', label: 'Đi tới đầu trang', icon: PanelTop, disabled: hfEdit.part === 'hdr', onClick: goto('hdr') }),
        big({ id: 'hfgof', label: 'Đi tới chân trang', icon: PanelBottom, disabled: hfEdit.part === 'ftr', onClick: goto('ftr') }),
      ] },
      { id: 'hfopt', label: 'Tùy chọn', launcher: () => { commitHf(); openSetup('hf'); }, items: [
        stack([sm({ id: 'hffirst', label: 'Trang đầu khác', icon: !!st.hfFirst ? SquareCheck : Square, active: !!st.hfFirst, onClick: () => { commitHf(); setSetup({ hfFirst: !st.hfFirst }); } })], [sm({ id: 'hfodd', label: 'Trang chẵn lẻ khác', icon: !!st.hfOddEven ? SquareCheck : Square, active: !!st.hfOddEven, onClick: () => { commitHf(); setSetup({ hfOddEven: !st.hfOddEven }); } })]),
        stack([sm({ id: 'hfscale', label: 'Co giãn theo tài liệu', icon: st.hfScale !== false ? SquareCheck : Square, active: st.hfScale !== false, onClick: () => setSetup({ hfScale: st.hfScale === false }) })], [sm({ id: 'hfalign', label: 'Căn theo lề trang', icon: st.hfAlign !== false ? SquareCheck : Square, active: st.hfAlign !== false, onClick: () => setSetup({ hfAlign: st.hfAlign === false }) })]),
      ] },
      { id: 'hfclose', label: 'Đóng', items: [big({ id: 'hfdone', label: 'Đóng đầu trang & chân trang', icon: XIcon, onClick: () => commitHf() })] },
    ] });
  }

  /* ---------- Xem ngắt trang: kéo vùng in và đường ngắt trang như Excel ---------- */
  useEffect(() => {
    if (view !== 'break') return;
    setPbSeen(true); // rời Xem ngắt trang thì dạng xem Thường vẫn hiện đường ngắt trang nét đứt (như Excel)
    if (!localStorage.getItem('poffice.sheet.pbTip')) { localStorage.setItem('poffice.sheet.pbTip', '1'); notify('Xem ngắt trang: kéo đường viền xanh để đổi vùng in, kéo đường ngắt trang để dời; kéo đường ngắt thủ công ra ngoài vùng in để bỏ.'); }
  }, [view]);
  const applyPb = (d: PbDrag) => {
    const list = printRanges(sheet), area = list[d.ai] ?? list[0], ref = (n: Rect) => list.map((x, i) => areaRef(i === d.ai ? n : x)).join(',');
    if (d.kind === 't' || d.kind === 'b' || d.kind === 'l' || d.kind === 'r') {
      const n = { ...area };
      if (d.kind === 't') n.r0 = Math.min(d.at, area.r1); else if (d.kind === 'b') n.r1 = Math.max(d.at - 1, area.r0);
      else if (d.kind === 'l') n.c0 = Math.min(d.at, area.c1); else n.c1 = Math.max(d.at - 1, area.c0);
      setSetup({ printArea: ref(n) });
      notify(`Vùng in: ${ref(n).replace(/,/g, '; ')}`);
      return;
    }
    const horiz = d.kind === 'row';
    const lo = horiz ? area.r0 : area.c0, hi = horiz ? area.r1 : area.c1;
    const inside = d.at > lo && d.at <= hi;
    if (!inside && !d.man) return; // đường ngắt tự động kéo ra ngoài vùng in: giữ nguyên
    // trang phía trên/bên trái đường ngắt rộng hơn khổ giấy → giảm tỉ lệ in cho vừa (Excel đổi "Điều chỉnh tới %")
    let pct: number | null = null; const next = inside ? breakSetup(horiz) : null, scale = next ? layoutPages({ ...sheet, setup: next }, hiddenRows).scale : curPages.scale;
    if (inside) {
      const lay = curPages.areas[d.ai] ?? curPages, chunks = horiz ? lay.rowChunks : lay.colChunks;
      const start = d.idx > 0 ? chunks[d.idx - 1]?.[0] ?? lo : lo;
      const titles = horiz ? parseTitleRows(sheet.setup.titleRows) : parseTitleCols(sheet.setup.titleCols);
      let size = 0;
      for (let i = start; i < d.at; i++) if (!titles.includes(i) && !(horiz && hiddenRows.has(i))) size += horiz ? rowH(i) : colW(i) * printK(sheet);
      const D = curPages.dims;
      const need = (horiz ? D.usableH : D.usableW) / Math.max(1, size + (horiz ? D.headH + D.titleH : D.headW + D.titleW));
      if (need < scale - 0.001) pct = Math.max(10, Math.floor(Math.min(scale, need) * 100));
    }
    setSheet((s) => {
      const b = { rows: [...(s.breaks?.rows ?? [])], cols: [...(s.breaks?.cols ?? [])] };
      const k = horiz ? 'rows' : 'cols';
      const cks = horiz ? (curPages.areas[d.ai] ?? curPages).rowChunks : (curPages.areas[d.ai] ?? curPages).colChunks, before = cks[d.idx - 1], prev = before?.length ? before[before.length - 1] : d.from - 1; // ngắt có thể nằm ở hàng/cột ẩn ngay trước
      b[k] = b[k].filter((x) => x <= prev || x > d.from);
      if (inside && !b[k].includes(d.at)) b[k].push(d.at);
      b[k].sort((x, y) => x - y);
      if (b.rows.length || b.cols.length) s.breaks = b; else delete s.breaks;
      if (pct) s.setup = { ...s.setup, scale: 'pct', pct }; else if (next) s.setup = next;
    });
    notify(!inside ? 'Đã bỏ ngắt trang' : `Ngắt trang ${horiz ? `trên hàng ${d.at + 1}` : `bên trái cột ${colName(d.at)}`}${pct ? ` – tỉ lệ in giảm còn ${pct}% để vừa trang` : ''}`);
  };
  const startPb = (ai: number, e: React.MouseEvent, kind: PbDrag['kind'], from: number, idx: number, man: boolean) => {
    if (e.button !== 0) return;
    e.preventDefault(); e.stopPropagation();
    const horiz = kind === 't' || kind === 'b' || kind === 'row';
    pbRef.current = { ai, kind, from, at: from, idx, man };
    setPbDrag(pbRef.current);
    document.body.classList.add(horiz ? 'pb-drag-ns' : 'pb-drag-ew');
    const scroller = gridRef.current?.parentElement;
    const move = (ev: MouseEvent) => {
      // kéo sát mép vùng lưới thì cuộn tiếp như Excel
      const sr = scroller?.getBoundingClientRect();
      if (scroller && sr) {
        if (ev.clientY > sr.bottom - 24) scroller.scrollTop += 24; else if (ev.clientY < sr.top + 24) scroller.scrollTop -= 24;
        if (ev.clientX > sr.right - 24) scroller.scrollLeft += 24; else if (ev.clientX < sr.left + 24) scroller.scrollLeft -= 24;
      }
      const el = document.elementFromPoint(ev.clientX, ev.clientY)?.closest('td[data-a]') as HTMLElement | null;
      const p = el && parseAddr(el.dataset.a ?? '');
      if (!el || !p) return;
      const rc = el.getBoundingClientRect();
      const at = horiz ? (ev.clientY > rc.top + rc.height / 2 ? p[0] + 1 : p[0]) : (ev.clientX > rc.left + rc.width / 2 ? p[1] + 1 : p[1]);
      if (pbRef.current && at !== pbRef.current.at) { pbRef.current = { ...pbRef.current, at }; setPbDrag(pbRef.current); }
    };
    const up = () => {
      window.removeEventListener('mousemove', move); window.removeEventListener('mouseup', up);
      document.body.classList.remove('pb-drag-ns', 'pb-drag-ew');
      const fin = pbRef.current; pbRef.current = null; setPbDrag(null);
      if (fin && fin.at !== fin.from) applyPb(fin);
    };
    window.addEventListener('mousemove', move); window.addEventListener('mouseup', up);
  };
  /** cột trên lưới phải đúng cỡ của trang: thao tác nào đó để lại cỡ khác trên màn hình thì khung vùng in, đường ngắt trang vẽ theo trang sẽ lệch với ô */
  useLayoutEffect(() => {
    if (resizing.current) return; const want = [HW, ...Array.from({ length: RC }, (_, c) => colW(c))];
    tableRef.current?.closest('.split-wrap, .sheet-scroll, .grid')?.querySelectorAll<HTMLTableElement>('table.cells').forEach((t) => Array.from(t.querySelector('colgroup')?.children ?? []).forEach((x, i) => { const el = x as HTMLElement; if (want[i] !== undefined && Math.abs(parseFloat(el.style.width) - want[i]) > 0.01) el.style.width = want[i] + 'px'; }));
  });
  /** chiều cao thật của hàng vừa đổi → vẽ lại khung vùng in */
  const [, setPbTick] = useState(0);
  const pbOverlay = () => {
    const list = curPages.areas, maxR = Math.max(...list.map((x) => x.rect.r1)), maxC = Math.max(...list.map((x) => x.rect.c1));
    const hx = showHead ? HW : 0, hy = showHead ? HH : 0;
    const last = Math.max(maxR + 2, pbDrag ? pbDrag.at + 1 : 0), lastC = Math.max(maxC + 2, pbDrag ? pbDrag.at + 1 : 0);
    // vị trí theo kích thước hàng, cột trong mô hình (lưới vẽ đúng số đó; hàng cao hơn số đã đặt thì lấy chiều cao thật đã đo): không đo lại
    // trang mỗi lần cuộn, khung không giật
    // trình duyệt giữ cỡ ô theo 1/64 điểm ảnh, phần cắt bớt dồn qua nhiều cột làm khung lệch một điểm ảnh
    const real = realH.current.m, zk = (zoom / 100) * 64, snap = (v: number) => Math.floor(v * zk + 1e-3) / zk;
    const py: number[] = [hy]; for (let r = 0; r <= last; r++) py.push(py[r] + (hiddenRows.has(r) ? 0 : snap(real.get(r) ?? rowH(r))));
    const px: number[] = [hx]; for (let c = 0; c <= lastC; c++) px.push(px[c] + snap(colW(c)));
    const one = ({ rect: area, rowChunks, colChunks }: (typeof list)[number], ai: number) => {
    const L = px[area.c0], T = py[area.r0], R = px[area.c1 + 1], B = py[area.r1 + 1];
    const live = view === 'break';
    const on = breaksOn(sheet.setup), last1 = (l: number[] | undefined) => (l?.length ? l[l.length - 1] : -1);
    const rowLines = rowChunks.slice(1).map((rr, i) => ({ at: rr[0], idx: i + 1, man: on.rows && breakIn(sheet.breaks?.rows, last1(rowChunks[i]), rr[0]) })).filter((l) => l.at !== undefined);
    const colLines = colChunks.slice(1).map((cc, i) => ({ at: cc[0], idx: i + 1, man: on.cols && breakIn(sheet.breaks?.cols, last1(colChunks[i]), cc[0]) })).filter((l) => l.at !== undefined);
    const firstR = rowChunks[0]?.[0], firstC = colChunks[0]?.[0];
    const tipLine = (man: boolean, h: boolean) => `${man ? 'Ngắt trang thủ công' : 'Ngắt trang tự động'} – kéo để dời${man ? '; kéo ra ngoài vùng in để bỏ' : ` (thành ngắt trang thủ công)`}${h ? '' : ''}`;
    return (
      <Fragment key={ai}>
        {live && curPages.pages.map((pg, k) => {
          if ((pg.ai ?? 0) !== ai || !pg.rowList.length || !pg.colList.length) return null;
          const r0 = pg.rowList[0] === firstR ? area.r0 : pg.rowList[0], r1 = pg.rowList[pg.rowList.length - 1] + 1;
          const c0 = pg.colList[0] === firstC ? area.c0 : pg.colList[0], c1 = pg.colList[pg.colList.length - 1] + 1;
          const w = px[c1] - px[c0];
          return <div key={k} className="page-wm" style={{ left: px[c0], top: py[r0], width: w, height: py[r1] - py[r0], fontSize: Math.max(11, Math.min(34, w / 5)) }}><span>Trang {k + 1}</span></div>;
        })}
        {live && <div className="pb-area" style={{ left: L, top: T, width: `calc(${R - L}px + var(--pw))`, height: `calc(${B - T}px + var(--pw))` }} />}
        {rowLines.map((l) => <div key={'r' + l.at} className={'pb-line row' + (l.man ? ' man' : '') + (live ? '' : ' passive')} style={{ left: L, top: py[l.at] - 3, width: R - L }} title={live ? tipLine(l.man, true) : undefined} onMouseDown={live ? (e) => startPb(ai, e, 'row', l.at, l.idx, l.man) : undefined} />)}
        {colLines.map((l) => <div key={'c' + l.at} className={'pb-line col' + (l.man ? ' man' : '') + (live ? '' : ' passive')} style={{ left: px[l.at] - 3, top: T, height: B - T }} title={live ? tipLine(l.man, false) : undefined} onMouseDown={live ? (e) => startPb(ai, e, 'col', l.at, l.idx, l.man) : undefined} />)}
        {live && <>
          <div className="pb-edge t" title="Kéo để đổi vùng in" style={{ left: L, top: T - 4, width: R - L }} onMouseDown={(e) => startPb(ai, e, 't', area.r0, 0, false)} />
          <div className="pb-edge b" title="Kéo để đổi vùng in" style={{ left: L, top: B - 4, width: R - L }} onMouseDown={(e) => startPb(ai, e, 'b', area.r1 + 1, 0, false)} />
          <div className="pb-edge l" title="Kéo để đổi vùng in" style={{ left: L - 4, top: T, height: B - T }} onMouseDown={(e) => startPb(ai, e, 'l', area.c0, 0, false)} />
          <div className="pb-edge r" title="Kéo để đổi vùng in" style={{ left: R - 4, top: T, height: B - T }} onMouseDown={(e) => startPb(ai, e, 'r', area.c1 + 1, 0, false)} />
        </>}
        {pbDrag && pbDrag.ai === ai && (pbDrag.kind === 't' || pbDrag.kind === 'b' || pbDrag.kind === 'row'
          ? <div className="pb-ghost row" style={{ left: Math.min(L, px[0]), top: (py[pbDrag.at] ?? B) - 1, width: Math.max(R, px[lastC]) - Math.min(L, px[0]) }} />
          : <div className="pb-ghost col" style={{ left: (px[pbDrag.at] ?? R) - 1, top: Math.min(T, py[0]), height: Math.max(B, py[last]) - Math.min(T, py[0]) }} />)}
      </Fragment>
    );
    };
    const layer = <div className="pb-l" style={{ '--gz': zoom / 100 } as CSSProperties}>{list.map(one)}</div>;
    /* Cố định ngăn: như Excel, phần khung/đường ngắt nằm ở ngăn cố định đứng yên, phần ở ngăn cuộn chạy theo. Lớp của ngăn cuộn nằm dưới
       các ô cố định; mỗi ngăn cố định có một bản riêng, đứng yên nhờ position: sticky (trình duyệt giữ, không dời bằng mã nên không giật). */
    if (!fr.r && !fr.c) return layer;
    const fx = px[fr.c] ?? hx, fy = py[fr.r] ?? hy;
    const pane = (k: string, st: CSSProperties, z: number) => <div key={k} className="pb-q" style={{ zIndex: z }}><div className="pb-pane" style={st}>{layer}</div></div>;
    return (
      <>
        <div className="pb-q" style={{ zIndex: 1 }}>{layer}</div>
        {fr.c > 0 && pane('bl', { left: 0, width: fx, height: '100%' }, 3)}
        {fr.r > 0 && pane('tr', { top: 0, height: fy, width: '100%' }, 5)}
        {fr.r > 0 && fr.c > 0 && pane('tl', { left: 0, top: 0, width: fx, height: fy }, 6)}
      </>
    );
  };

  /* ---------- tab trang tính và nhóm ---------- */
  const clickSheetTab = (i: number, e: React.MouseEvent) => {
    if (e.type === 'click' && Date.now() - ctxToggleAt.current < 400) return; // đã xử lý ở sự kiện chuột phải (Ctrl + bấm trên Mac)
    if (editing && draft.startsWith('=') && pointable() && !e.ctrlKey && !e.metaKey && !e.shiftKey) {
      // đang gõ công thức: bấm tab trang khác để trỏ ô ở trang đó (như Excel) – tiếp tục sửa trên thanh công thức
      const pos = point ? point.end : edRef.current?.selectionStart ?? draft.length;
      setPoint(null); setActive(i); setGroup([i]);
      requestAnimationFrame(() => { const el = fxRef.current; if (el) { edRef.current = el; el.focus(); if (el.value === draft) { el.setSelectionRange(pos, pos); setCaret(pos); } } });
      return;
    }
    if (editing && !finishEdit(0, 0)) return;
    if (e.ctrlKey || e.metaKey) {
      const g = group.includes(i) ? group.filter((x) => x !== i) : [...group, i];
      // như Excel: trang đang mở vẫn đứng yên; chỉ khi chính nó bị bỏ khỏi nhóm mới chuyển sang trang còn lại
      setGroup(g.length ? g.sort((a, b) => a - b) : [i]);
      if (g.length && !g.includes(active)) setActive(g[0]);
    } else if (e.shiftKey) {
      const a = Math.min(active, i), b = Math.max(active, i);
      setGroup(Array.from({ length: b - a + 1 }, (_, k) => a + k).filter((k) => !book[k].hidden));
    } else {
      // bấm sang trang tính khác (kể cả trang trong nhóm) là thoát chế độ nhóm, không phải bấm Bỏ nhóm; bấm lại trang đang mở thì giữ nhóm
      if (i !== active || !grouped) setGroup([i]);
      setActive(i);
    }
  };

  /* ---------- menu chuột phải ---------- */
  /** rc: vùng sẽ được chọn khi bấm chuột phải ra ngoài vùng chọn (trạng thái chọn chưa kịp cập nhật trong lần vẽ này) */
  const cellMenu = (e: React.MouseEvent, kind: 'cell' | 'row' | 'col', _rc?: R4) => {
    e.preventDefault();
    setMenu({ x: e.clientX, y: e.clientY, items: [], cell: kind });
  };
  const cellMenuItems = (kind: 'cell' | 'row' | 'col', e: { clientX: number; clientY: number }, rc?: R4): MenuItem[] => {
    { const pa = kind === 'cell' ? pivotAt(sheet, rc?.r0 ?? act[0], rc?.c0 ?? act[1]) : undefined; if (pa) return pivotMenuItems(pa, rc?.r0 ?? act[0], rc?.c0 ?? act[1]); }
    const at: R4 = rc ?? curRect(), atA = rc ? addr(rc.r0, rc.c0) : curAddr, atCell = sheet.cells[atA];
    const items: MenuItem[] = [
      { label: 'Cắt', icon: MI.cut, shortcut: 'Ctrl+X', onClick: () => copySel(true) },
      { label: 'Sao chép', icon: MI.copy, shortcut: 'Ctrl+C', onClick: () => copySel(false) },
      { label: 'Dán', icon: MI.paste, shortcut: 'Ctrl+V', onClick: () => void pasteBtn() },
      ...pasteBar(),
      { label: 'Dán đặc biệt', icon: MI.pasteSpecial, sub: ([
        ...pasteMenu((o) => void pasteSpecial(o)),
        { sep: true },
        { label: 'Dán đặc biệt…', icon: MI.pasteSpecial, shortcut: 'Ctrl+Alt+V', onClick: () => setDialog('pspecial') },
      ]) },
      { sep: true },
      { label: 'Chèn ô đã chép…', icon: MI.insCells, onClick: () => void insertCopied(kind) },
    ];
    // trong bảng: Chèn ▸ / Xóa ▸ hàng, cột của bảng (như Excel); ngoài bảng: hộp thoại Chèn… / Xóa…
    if (kind === 'cell' && tbl) items.push(
      { label: 'Chèn', icon: MI.insCells, sub: ([
        { label: 'Cột bảng bên trái', icon: MI.insCol, onClick: () => insertTableCols(tbl) },
        ...(c1 >= tbl.c1 ? [{ label: 'Cột bảng bên phải', icon: MI.insColRight, onClick: () => insertTableCols(tbl, true) }] : []),
        { label: 'Hàng bảng phía trên', icon: MI.insRow, disabled: !tbl.noHeader && r0 <= tbl.r0, onClick: () => insertTableRows(tbl) },
        ...(r1 >= dataRows(tbl)[1] ? [{ label: 'Hàng bảng phía dưới', icon: MI.insRowBelow, onClick: () => insertTableRows(tbl, true) }] : []),
      ]) },
      { label: 'Xóa', icon: MI.delCells, sub: ([
        { label: 'Cột bảng', icon: MI.delCol, onClick: () => deleteTableCols(tbl) },
        { label: 'Hàng bảng', icon: MI.delRow, disabled: dataRows(tbl)[1] < Math.max(r0, dataRows(tbl)[0]), onClick: () => deleteTableRows(tbl) },
      ]) });
    else if (kind === 'cell') items.push({ label: 'Chèn…', icon: MI.insCells, shortcut: 'Ctrl++', onClick: () => setDialog('inscells') }, { label: 'Xóa…', icon: MI.delCells, shortcut: 'Ctrl+-', onClick: () => setDialog('delcells') });
    if (kind === 'row') items.push({ label: r1 > r0 ? `Chèn ${r1 - r0 + 1} hàng` : 'Chèn hàng', icon: MI.insRow, shortcut: 'Ctrl++', onClick: () => insertRows(true) }, { label: r1 > r0 ? `Xóa ${r1 - r0 + 1} hàng` : 'Xóa hàng', icon: MI.delRow, shortcut: 'Ctrl+-', onClick: deleteRows });
    if (kind === 'col') items.push({ label: c1 > c0 ? `Chèn ${c1 - c0 + 1} cột` : 'Chèn cột', icon: MI.insCol, shortcut: 'Ctrl++', onClick: () => insertCols(true) }, { label: c1 > c0 ? `Xóa ${c1 - c0 + 1} cột` : 'Xóa cột', icon: MI.delCol, shortcut: 'Ctrl+-', onClick: deleteCols });
    items.push({ label: 'Xóa nội dung', icon: MI.clearContent, shortcut: 'Delete', onClick: () => clearSel('content') }, { sep: true });
    // đặt ở nửa trên: bảng lệnh dài hơn màn hình máy xách tay, để cuối thì khuất, phải cuộn mới thấy
    if (kind === 'row') items.push({ label: 'Ẩn hàng', icon: MI.hideRow, shortcut: 'Ctrl+9', onClick: hideRowsSel }, { label: 'Hiện hàng', icon: MI.showRow, shortcut: 'Ctrl+Shift+9', onClick: unhideRowsSel }, { sep: true });
    if (kind === 'col') items.push({ label: 'Ẩn cột', icon: MI.hideCol, shortcut: 'Ctrl+0', onClick: hideColsSel }, { label: 'Hiện cột', icon: MI.showCol, shortcut: 'Ctrl+Shift+0', onClick: unhideColsSel }, { sep: true });
    if (kind === 'col') items.push({ label: 'Độ rộng cột…', icon: MI.colW, onClick: () => setDialog('colw') }, { label: 'Chiều cao hàng…', icon: MI.rowH, onClick: () => setDialog('rowh') }, { label: 'Rộng thêm 10 điểm ảnh', icon: MI.colW, onClick: () => stepCols(10) }, { label: 'Hẹp bớt 10 điểm ảnh', icon: MI.colW, onClick: () => stepCols(-10) }, { label: 'Vừa đủ nội dung', icon: MI.colFit, onClick: () => autofit(c0, c1) }, { sep: true }, { header: true, label: 'Khi kéo' }, ...dragSwitches(), { sep: true },
      { label: 'Cố định đến cột này', icon: MI.freeze, onClick: () => freezeAt(fr.r, c1 + 1) });
    if (kind === 'row') items.push({ label: 'Chiều cao hàng…', icon: MI.rowH, onClick: () => setDialog('rowh') }, { label: 'Độ rộng cột…', icon: MI.colW, onClick: () => setDialog('colw') }, ...[3, 6, 12].map((n): MenuItem => ({ label: `Giãn thêm ${n} pt`, icon: MI.rowH, onClick: () => stepRows(n) })), { label: 'Vừa đủ nội dung', icon: MI.rowFit, onClick: () => autofitRows(r0, r1) }, { sep: true }, { header: true, label: 'Khi kéo' }, ...dragSwitches(), { sep: true },
      { label: 'Cố định đến hàng này', icon: MI.freeze, onClick: () => freezeAt(r1 + 1, fr.c) });
    if (kind === 'cell') items.push(
      { label: 'Lọc', icon: MI.filter, sub: ([
        { label: 'Lọc theo giá trị ô này', icon: MI.filterValue, onClick: () => { const x = sheet.filter ?? { ...dataRect(), hide: {} }; const val = display(bookApi, active, curAddr, curCell?.s?.fmt).text; const vals = new Set<string>(); for (let r = x.r0 + 1; r <= x.r1; r++) vals.add(display(bookApi, active, addr(r, focus[1]), sheet.cells[addr(r, focus[1])]?.s?.fmt).text); setSheet((s) => (s.filter = { ...x, hide: { ...x.hide, [focus[1]]: [...vals].filter((v) => v !== val) } }), false); } },
        { label: 'Lọc theo màu ô này', icon: MI.filterColor, onClick: filterByColor },
        { sep: true },
        { label: sheet.filter ? 'Tắt Lọc' : 'Bật Lọc', icon: MI.filter,  onClick: toggleFilter },
        { label: 'Xóa điều kiện lọc', icon: MI.filterOff, disabled: !sheet.filter, onClick: () => setSheet((s) => { if (s.filter) s.filter.hide = {}; }, false) },
      ]) },
      { label: 'Sắp xếp', icon: MI.az, sub: ([
        { label: 'Sắp xếp A → Z', icon: MI.az, onClick: () => sortBy(false) },
        { label: 'Sắp xếp Z → A', icon: MI.za, onClick: () => sortBy(true) },
        { label: 'Đưa màu ô đang chọn lên đầu', icon: MI.sortColor, onClick: sortByColor },
        { sep: true },
        { label: 'Sắp xếp tùy chỉnh…', icon: MI.sortCustom, onClick: () => setDialog('sort') },
      ]) },
      ...(spkHere ? [{ label: 'Sparkline', icon: <ChartLine size={16} strokeWidth={1.4} />, sub: sparkMenu() }] : []),
      { sep: true },
      ...(atCell?.cmt && !atCell.note ? [
        { label: 'Trả lời nhận xét', icon: <MessageSquareReply size={16} strokeWidth={1.4} />, shortcut: 'Ctrl+Alt+M', onClick: () => setCmtCard({ a: atA, pinned: true, reply: true }) },
        { label: 'Xóa nhận xét', icon: <MessageSquareX size={16} strokeWidth={1.4} />, onClick: () => commit((b) => { const c = b[active].cells[atA]; if (c) delete c.cmt; return b; }, 'objects') },
      ] : atCell?.note ? [] : [{ label: 'Nhận xét mới', icon: MI.comment, shortcut: 'Ctrl+Alt+M', onClick: () => newComment(atA) }]),
      ...(atCell?.cmt && !atCell.note ? [] : [{ label: atCell?.note ? 'Sửa ghi chú' : 'Ghi chú mới', icon: MI.note, shortcut: 'Shift+F2', onClick: () => setDialog('note') }]),
      ...(atCell?.note ? [{ label: 'Xóa ghi chú', icon: MI.clearNotes, onClick: () => stripCells('note', at) }] : []),
      { sep: true },
      ...(tbl ? [
        { label: 'Chọn', icon: MI.selectAll, sub: ([
          { label: 'Dữ liệu cột bảng', icon: MI.selCol, onClick: () => selectRect({ r0: tbl.noHeader ? tbl.r0 : tbl.r0 + 1, r1: tbl.total ? tbl.r1 - 1 : tbl.r1, c0: focus[1], c1: focus[1] }) },
          { label: 'Cả cột bảng', icon: MI.selCol, onClick: () => selectRect({ r0: tbl.r0, r1: tbl.r1, c0: focus[1], c1: focus[1] }) },
          { label: 'Hàng bảng', icon: MI.selRow, onClick: () => selectRect({ r0: focus[0], r1: focus[0], c0: tbl.c0, c1: tbl.c1 }) },
          { label: 'Cả bảng', icon: MI.selectAll, onClick: () => selectRect(tbl) },
        ]) },
        { label: 'Bảng', icon: MI.table, sub: ([
          { label: 'Hàng tổng', icon: MI.tot109, checked: !!tbl.total, onClick: () => toggleTotal(tbl) },
          { label: 'Hàng tiêu đề', icon: MI.table, checked: !tbl.noHeader, onClick: () => toggleHeader(tbl) },
          { sep: true },
          { label: 'Đổi kích thước bảng…', icon: MI.tableResize, onClick: () => setTblDlg({ k: 'resize', t: tbl }) },
          { label: 'Xóa kiểu bảng', icon: MI.clearFormat, disabled: styleOf(tbl) === '', onClick: () => setTableStyle(tbl, '') },
          { label: 'Chuyển thành vùng dữ liệu', icon: MI.tableConvert, onClick: () => setTblDlg({ k: 'convert', t: tbl }) },
          { label: 'Bỏ bảng, chỉ giữ dữ liệu', icon: MI.del, onClick: () => removeTable(tbl) },
        ]) } as MenuItem] : []),
      { label: 'Định dạng ô…', icon: MI.formatCells, shortcut: 'Ctrl+1', onClick: () => openFormat() },
      { label: 'Chọn từ danh sách thả xuống…', icon: MI.pick, onClick: () => pickFromList(e) },
      { label: 'Định nghĩa tên…', icon: MI.name, onClick: () => setDialog('defname') },
      { sep: true },
      { label: atCell?.link ? 'Sửa liên kết…' : 'Liên kết…', icon: MI.link,  shortcut: 'Ctrl+K', onClick: () => setDialog('link') },
      ...(atCell?.link ? [{ label: 'Mở liên kết', icon: MI.link, onClick: openLink }, { label: 'Bỏ liên kết', icon: MI.unlink, onClick: () => stripCells('link', at) }] : []),
      ...(atCell?.s?.fmt === 'checkbox' ? [{ label: 'Bỏ hộp kiểm', icon: MI.del, onClick: () => stripCells('checkbox', at) }] : []),
      { sep: true },
      { label: 'Cố định ngăn tại ô này', icon: MI.freeze, onClick: () => freezeAt(focus[0], focus[1]) },
    );
    else items.push({ sep: true }, { label: 'Định dạng ô…', icon: MI.formatCells, shortcut: 'Ctrl+1', onClick: () => openFormat() });
    // Xem ngắt trang: lệnh chỉnh trang in đứng đầu menu (như Excel có Chèn ngắt trang, Đặt vùng in, Thiết lập trang)
    if (view === 'break') items.unshift(...pageBreakItems(rc), { sep: true }, ...printAreaItems(rc), { label: 'Thiết lập trang in…', icon: MI.setup, onClick: () => openSetup() }, { sep: true });
    return items;
  };

  /* ---------- độ rộng cột ---------- */
  /* Tự vừa độ rộng cột theo chữ thật trong từng ô (đo theo phông/cỡ/đậm). rows: chỉ xét các hàng này
     (lệnh menu khi chọn một vùng, như Excel); bấm đúp đường chia cột thì xét cả cột. Cột trống giữ nguyên;
     ô gộp nhiều cột và ô "căn giữa qua vùng" không tính (như Excel). */
  const autofitCols = (cols: number[], rows?: [number, number]) => setSheet((s) => {
    s.colW = { ...(s.colW ?? {}) };
    const want = new Set(cols), need = new Map<number, number>();
    for (const a of Object.keys(s.cells)) {
      const p = parseAddr(a); if (!p || !want.has(p[1])) continue;
      if (rows && (p[0] < rows[0] || p[0] > rows[1])) continue;
      const cell = s.cells[a];
      if (cell.s?.align === 'ca' || s.merges?.some((m) => m.c1 > m.c0 && inRect(p[0], p[1], m))) continue;
      const t = display(bookApi, active, a, cell.s?.fmt).text;
      if (!t) continue;
      const btn = (s.valid?.some((v) => inRect(p[0], p[1], v)) ? 16 : 0) + (s.filter && p[0] === s.filter.r0 && p[1] >= s.filter.c0 && p[1] <= s.filter.c1 ? 18 : 0);
      need.set(p[1], Math.max(need.get(p[1]) ?? 0, cellWidthNeed(t, cell.s, btn)));
    }
    for (const c of cols) { const w = need.get(c); if (w && s.colW[c] !== 0) s.colW[c] = Math.min(800, Math.max(16, w)); }
    if (s.lockC) setLock(s, 'c', cols, false);
  });
  /** Các cột/hàng được tự vừa khi bấm đúp đường chia: cột/hàng đó nằm trong vùng chọn → mọi cột/hàng của các vùng chọn */
  const fitTargets = (axis: 'col' | 'row', k: number) => {
    const hit = areas.some((x) => (axis === 'col' ? k >= x.c0 && k <= x.c1 : k >= x.r0 && k <= x.r1));
    if (!hit) return [k];
    const set = new Set<number>();
    areas.forEach((x) => { const [a, b] = axis === 'col' ? [x.c0, Math.min(x.c1, COLS - 1)] : [x.r0, Math.min(x.r1, ROWS - 1)]; for (let i = a; i <= b; i++) set.add(i); });
    return [...set].sort((p, q) => p - q);
  };
  const autofit = (a: number, b: number) => autofitCols(Array.from({ length: b - a + 1 }, (_, k) => a + k), r0 === 0 && r1 === ROWS - 1 ? undefined : [r0, r1]);
  /* Kéo biên tiêu đề cột: nếu cột nằm trong vùng cột đang chọn thì áp dụng cho cả vùng (như Excel) */
  const startResize = (c: number, e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const x0 = e.clientX, w0 = colW(c), z = zoom / 100;
    let th = (e.currentTarget as HTMLElement).parentElement as HTMLElement; if ((e.currentTarget as HTMLElement).classList.contains('col-rs2')) { th = th.previousElementSibling as HTMLElement; if (!w0 || !th) return; }
    const all = c >= c0 && c <= c1 && r0 === 0 && r1 === ROWS - 1 ? Array.from({ length: c1 - c0 + 1 }, (_, k) => c0 + k) : [c];
    // đổi độ rộng ngay trong lúc kéo: bảng dùng table-layout: fixed nên phải đổi thẻ <col> (cả lưới chính và ngăn chia)
    const root: ParentNode = th.closest('.split-wrap') ?? th.closest('.grid') ?? document;
    const cols = Array.from(root.querySelectorAll<HTMLTableElement>('table.cells')).map((t) => t.querySelector('colgroup')?.children[c + 1] as HTMLTableColElement | undefined).filter(Boolean) as HTMLTableColElement[];
    // ô trong cột mang max-width = độ rộng cột (giữ chữ không tràn) → đổi theo luôn, nếu không cột không thu nhỏ khi kéo
    const re = new RegExp('^' + colName(c) + '\\d+$');
    const tds = Array.from(root.querySelectorAll<HTMLTableCellElement>('td[data-a]')).filter((td) => td.colSpan <= 1 && re.test(td.dataset.a ?? ''));
    // thả chuột thì trả lại cỡ cũ trên màn hình rồi mới ghi vào trang: cỡ không được nhận (trang khóa, chạm mức vừa đủ chữ) thì lưới không bị lệch với khung vùng in
    const undo = [...cols, th].map((x) => [x, x.style.width] as const), undoTd = tds.map((td) => [td, td.style.maxWidth] as const);
    const back = () => { undo.forEach(([x, v]) => { x.style.width = v; }); undoTd.forEach(([td, v]) => { td.style.maxWidth = v; }); };
    let w = w0, raw = w0; const low = fullShow ? Math.min(w0, (minCols(sheet, [c], textAt).get(c) ?? 0) * colK) : 0;
    resizing.current = true;
    document.body.classList.add('resizing-col');
    const mm = (ev: MouseEvent) => {
      ev.preventDefault();
      raw = Math.max(0, w0 + (ev.clientX - x0) / z); w = raw <= 2 ? 0 : Math.max(low, raw);
      const px = Math.round(w) + 'px';
      cols.forEach((col) => (col.style.width = px)); th.style.width = px; tds.forEach((td) => (td.style.maxWidth = px));
      setSizeHint(`Độ rộng: ${px2w(Math.round(w / colK), mdwOf(sheet)).toFixed(2)} (${Math.round(w / colK)} điểm ảnh)${all.length > 1 ? ` – ${all.length} cột` : ''}${raw > 2 && raw < low - 1 ? ' – vừa đủ nội dung, không hẹp hơn được' : ''}`);
    };
    const up = () => {
      window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up);
      resizing.current = false; document.body.classList.remove('resizing-col'); setSizeHint(null); back();
      if (Math.round(w) === Math.round(w0)) return; // chỉ bấm (hoặc bấm đúp) – không ghi lịch sử hoàn tác
      setSheet((s) => putCols(s, all, w / colK, textAt));
    };
    window.addEventListener('mousemove', mm);
    window.addEventListener('mouseup', up);
  };
  /* ---------- chiều cao hàng ---------- */
  const startResizeRow = (r: number, e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    let tr = (e.currentTarget as HTMLElement).closest('tr') as HTMLElement; if (+(tr.dataset.r ?? r) !== r) { tr = tr.parentElement?.querySelector(`tr[data-r="${r}"]`) as HTMLElement; if (!tr) return; }
    // bắt đầu từ chiều cao đang thấy trên màn hình (hàng tự giãn theo chữ có thể cao hơn số đã lưu) – kéo lên không làm ẩn hàng
    const z = zoom / 100, y0 = e.clientY, h0 = Math.max(rowH(r), Math.round(tr.getBoundingClientRect().height / z));
    const all = r >= r0 && r <= r1 && c0 === 0 && c1 === COLS - 1 ? Array.from({ length: r1 - r0 + 1 }, (_, k) => r0 + k) : [r];
    const hOld = tr.style.height;
    let h = h0, raw = h0; const low = fullShow && (!fitCols || sheet.protected) ? Math.min(h0, rowNeeds(sheet, [r], textAt).get(r) ?? 0) : 0;
    resizing.current = true;
    document.body.classList.add('resizing-row');
    const mm = (ev: MouseEvent) => { ev.preventDefault(); raw = Math.max(0, h0 + (ev.clientY - y0) / z); h = raw <= 2 ? 0 : Math.max(low, raw); tr.style.height = Math.round(h) + 'px'; setSizeHint(`Chiều cao: ${px2pt(Math.round(h)).toFixed(2)} (${Math.round(h)} điểm ảnh)${all.length > 1 ? ` – ${all.length} hàng` : ''}${raw > 2 && raw < low - 1 ? ' – vừa đủ chữ, không thấp hơn được' : ''}`); };
    const up = () => {
      window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up);
      resizing.current = false; document.body.classList.remove('resizing-row'); setSizeHint(null); tr.style.height = hOld;
      if (Math.round(h) === Math.round(h0)) return;
      setSheet((s) => putRows(s, all, h, textAt, true));
    };
    window.addEventListener('mousemove', mm);
    window.addEventListener('mouseup', up);
  };
  /* Khung sửa ô: giãn sang phải theo dòng dài nhất (ô thường) hoặc xuống dưới theo số dòng (ô Xuống dòng) như Excel */
  const editBoxStyle = (r: number, c: number, st: Style | undefined, mg?: Rect | null): CSSProperties => {
    let w = 0; for (let cc = c; cc <= (mg ? mg.c1 : c); cc++) w += colW(cc);
    let h = 0; for (let rr = r; rr <= (mg ? mg.r1 : r); rr++) h += sheet.rowH?.[rr] ?? sheet.defRowH ?? RH;
    const t = draft || ' ';
    const wrapped = !!st?.wrap || t.includes('\n');
    const ww = wrapped && st?.wrap ? w : Math.max(w, Math.min(900, cellWidthNeed(t, { ...st, wrap: true }, 8)));
    const hh = Math.max(h, cellHeightNeed(t, { ...st, wrap: wrapped }, ww) + 2);
    return { width: ww, height: hh, fontSize: st?.size ? `${st.size}pt` : undefined, fontWeight: st?.b ? 700 : undefined, fontStyle: st?.i ? 'italic' : undefined, fontFamily: symFf(st?.font) };
  };
  /* Tự vừa hai chiều: số dòng cần của một ô xuống dòng với độ rộng cho trước, và chiều cao/độ rộng suy ra */
  /* Ô vừa gõ (giá trị hằng) chưa có trong bộ tính của lần vẽ này: đọc thẳng từ trang tính đang sửa – không thì hàng tự giãn theo chữ cũ (S29) */
  const textOf = (s: SheetData, r: number, c: number) => {
    const a = addr(r, c), cell = s.cells[a]; if (!cell) return null;
    const si = Math.max(0, book.findIndex((x) => x.name === s.name)); // nhóm trang tính: đọc đúng trang đang sửa
    const api: Book = cell.v && !cell.v.startsWith('=') && bookApi.raw(si, a) !== cell.v ? { ...bookApi, raw: (i, x) => (i === si ? s.cells[x]?.v ?? '' : bookApi.raw(i, x)) } : bookApi;
    const d = display(api, si, a, cell.s?.fmt), st = d.num && cell.s?.wrap ? { ...cell.s, wrap: false } : cell.s; // số không bao giờ xuống dòng trong ô (Excel)
    return { t: d.text, pt: st?.size ?? 11, wrap: !!st?.wrap || (!d.num && (st?.align === 'justify' || st?.align === 'dist')), num: d.num, s: st };
  };
  const textAt: TextAt = textOf;
  /** Hàng tự giãn (Excel ghi ht không kèm customHeight) hay đặt tay */
  const markAuto = (s: SheetData, r: number, auto = true) => { if (auto) { if (!s.autoRows?.[r]) s.autoRows = { ...(s.autoRows ?? {}), [r]: 1 }; } else if (s.autoRows?.[r]) { s.autoRows = { ...s.autoRows }; delete s.autoRows[r]; } };
  /** ô gộp không tham gia tự giãn hàng, như Excel */
  const merged = (s: SheetData, r: number, c: number) => !!s.merges?.some((m) => inRect(r, c, m));
  /* Tự vừa chiều cao: theo số dòng của ô xuống dòng (ước lượng 7,4 px/ký tự) và cỡ chữ */
  /* Tự vừa chiều cao hàng theo chữ thật (số dòng khi xuống dòng trong độ rộng cột, cỡ chữ từng ô); hàng ẩn giữ nguyên */
  const autofitRowList = (rows: number[]) => setSheet((s) => {
    s.rowH = { ...(s.rowH ?? {}) };
    const want = new Set(rows), need = new Map<number, number>();
    for (const a of Object.keys(s.cells)) {
      const p = parseAddr(a); if (!p || !want.has(p[0])) continue;
      const cell = s.cells[a];
      if (s.merges?.some((m) => m.r1 > m.r0 && inRect(p[0], p[1], m))) continue;
      const t = display(bookApi, active, a, cell.s?.fmt).text;
      if (!t) continue;
      const mg = s.merges?.find((m) => inRect(p[0], p[1], m));
      let w = 0; for (let c = mg ? mg.c0 : p[1]; c <= (mg ? mg.c1 : p[1]); c++) w += s.colW?.[c] ?? s.defColW ?? CW;
      need.set(p[0], Math.max(need.get(p[0]) ?? 0, cellHeightNeed(t, cell.s, w)));
    }
    for (const r of rows) {
      if (s.rowH[r] === 0) continue;
      const d = s.defRowH ?? RH, h = Math.max(d, Math.round(need.get(r) ?? d));
      if (h === d) delete s.rowH[r]; else s.rowH[r] = Math.min(545, h);
      markAuto(s, r);
    }
    if (s.lockR) setLock(s, 'r', rows, false);
  });
  const autofitRows = (a: number, b: number) => autofitRowList(Array.from({ length: Math.min(b, ROWS - 1) - a + 1 }, (_, k) => a + k));
  /** hàng đang chọn tính lại theo nội dung sau khi đổi cỡ chữ, Xuống dòng, hướng chữ; hàng giữ cỡ chỉ cao thêm khi thiếu chỗ */
  const refitSel = () => setSheet((s) => {
    const l = Array.from({ length: Math.min(r1, ROWS - 1) - r0 + 1 }, (_, k) => r0 + k), auto = (r: number) => !s.lockR?.[r] && (s.rowH?.[r] === undefined || !!s.autoRows?.[r]);
    fitRowsOf(s, l.filter(auto), textAt, true);
    // hàng đã đặt chiều cao: chỉ cao thêm khi chính các ô vừa đổi thiếu chỗ
    const own = l.filter((r) => !auto(r)); if (own.length && c1 - c0 < 200) fitRowsOf(s, own, textAt, false, undefined, new Set(own.flatMap((r) => Array.from({ length: c1 - c0 + 1 }, (_, k) => addr(r, c0 + k)))));
  });
  const axName = (axis: SizeAxis, l: number[]) => { const n = (k: number) => (axis === 'c' ? colName(k) : String(k + 1)), a = n(l[0] ?? 0), b = n(l[l.length - 1] ?? 0); return l.length < 2 ? (axis === 'c' ? `Đang chọn: cột ${a}` : `Đang chọn: hàng ${a}`) : l[l.length - 1] - l[0] === l.length - 1 ? (axis === 'c' ? `Đang chọn: cột ${a} đến ${b}` : `Đang chọn: hàng ${a} đến ${b}`) : axis === 'c' ? `Đang chọn: ${l.length} cột` : `Đang chọn: ${l.length} hàng`; };
  const needAx = (axis: SizeAxis): ProtKey => (axis === 'c' ? 'formatColumns' : 'formatRows');
  /** mọi thay đổi cỡ cột đều có thể kéo theo chiều cao hàng: trên trang bảo vệ chỉ cần quyền của chiều đang đặt */
  const sizeOps: SizeOps = {
    set: (axis, l, px, lock) => setSheet((s) => { if (axis === 'c') putCols(s, l, px, textAt); else putRows(s, l, px, textAt); setLock(s, axis, l, lock && px > 0); }, true, needAx(axis)),
    lock: (axis, l, on) => { const k = axis === 'c' ? 'lockC' : 'lockR'; if (on ? l.every((i) => sheet[k]?.[i]) : !l.some((i) => sheet[k]?.[i])) return; if (on && sameSize(sheet, axis, l) === null) return; setSheet((s) => setLock(s, axis, l, on), true, needAx(axis)); },
    fit: (axis, l) => (axis === 'c' ? autofitCols(l) : autofitRowList(l)),
    def: (axis, l) => setSheet((s) => { setLock(s, axis, l, false); if (axis === 'c') { putCols(s, l, s.defColW ?? CW, textAt); if (s.colW) { const o = { ...s.colW }; l.forEach((c) => { if (o[c] === (s.defColW ?? CW)) delete o[c]; }); s.colW = o; } } else { const o = { ...(s.rowH ?? {}) }; l.forEach((r) => delete o[r]); s.rowH = o; fitRowsOf(s, l, textAt, s.full !== false); } }, true, needAx(axis)),
    page: (l) => setSheet((s) => { const w = pageWidths(s, l, printWidth(s), textAt); putCols(s, l, w, textAt); }, true, 'formatColumns'),
  };
  /** Rộng thêm, Hẹp bớt: từng cột cộng vào cỡ đang có */
  const stepCols = (d: number) => setSheet((s) => { const l = pickAx().c; putCols(s, l, new Map(l.filter((c) => s.colW?.[c] !== 0).map((c) => [c, Math.max(8, (s.colW?.[c] ?? s.defColW ?? CW) + d)])), textAt); }, true, 'formatColumns');
  /** Giãn thêm hàng để in thoáng: cộng vào từng hàng */
  const stepRows = (pt: number) => setSheet((s) => { const l = pickAx().r; putRows(s, l, new Map(l.filter((r) => s.rowH?.[r] !== 0).map((r) => [r, (s.rowH?.[r] ?? Math.max(s.defRowH ?? RH, rowNeeds(s, [r], textAt).get(r) ?? 0)) + (pt * 4) / 3])), textAt); }, true, 'formatRows');
  /** ba công tắc của trang tính; bật Luôn hiện đủ nội dung thì nới ngay chỗ đang thiếu */
  /** ba công tắc độc lập: bấm chỉ bật, tắt mục đó, bảng lệnh vẫn mở để bấm tiếp (chỉ đóng khi bấm ra ngoài); đọc trạng thái lúc bấm, không theo lúc mở menu */
  const dragSwitches = (): MenuItem[] => [
    { label: 'Hàng tự co theo cột', icon: MI.rowFit, checked: autoFit, keepOpen: true, onClick: () => setSheet((s) => { if (s.fitRows) delete s.fitRows; else s.fitRows = true; }) },
    { label: 'Cột tự co theo hàng', icon: MI.colFit, checked: fitCols, keepOpen: true, onClick: () => setSheet((s) => { if (s.fitCols) delete s.fitCols; else s.fitCols = true; }) },
    { label: 'Luôn hiện đủ nội dung', icon: MI.autoFit, checked: fullShow, keepOpen: true, onClick: () => setSheet((s) => { if (s.full) delete s.full; else { s.full = true; showAll(s, textAt); } }) },
  ];
  const setColWidth = (w: number) => setSheet((s) => putCols(s, span(c0, c1), w, textAt));
  const setRowHeight = (h: number) => setSheet((s) => putRows(s, span(r0, r1), h, textAt));
  /** hộp Cỡ hàng và cột: Hủy trả về như lúc mở, OK gộp các bước đã bấm trong hộp thành một bước hoàn tác */
  const sizeFrom = useRef<SheetData[] | null>(null);
  const sizeEnd = (keepIt: boolean) => { const b0 = sizeFrom.current; sizeFrom.current = null; setDialog(null); if (!b0) return; if (!keepIt && b0 !== book) setBook(b0); setHistory((h) => { const i = h.indexOf(b0); return i < 0 ? h : h.slice(0, keepIt ? i + 1 : i); }); };
  /* Ẩn & Hiện (Trang đầu › Định dạng, Ctrl+9 / Ctrl+0, Ctrl+Shift+9 / Ctrl+Shift+0): hiện lại các hàng/cột ẩn trong vùng chọn
     (kể cả hàng/cột ẩn liền kề vùng chọn, để chọn một ô cạnh chỗ ẩn cũng hiện được) */
  const hideRowsSel = () => setRowHeight(0);
  const hideColsSel = () => setColWidth(0);
  /** hàng/cột ẩn nằm trong vùng chọn; vùng chọn không ôm chỗ ẩn nào thì lấy chỗ ẩn sát cạnh. Nhóm đang thu gọn trong vùng chọn cũng mở ra */
  const unhideSel = (ax: 'row' | 'col') => {
    const row = ax === 'row', sz = row ? sheet.rowH : sheet.colW, gs = row ? sheet.groups : sheet.colGroups;
    const spans = areas.map((x): [number, number] => (row ? [x.r0, x.r1] : [x.c0, x.c1])), hits = (a: number, b: number, d: number) => spans.some(([p, q]) => b >= p - d && a <= q + d);
    const zero = Object.keys(sz ?? {}).map(Number).filter((k) => sz![k] === 0), find = (d: number) => ({ ks: zero.filter((k) => hits(k, k, d)), g: (gs ?? []).flatMap((g, i) => (g.collapsed && hits(g.r0, g.r1, d) ? [i] : [])) });
    let f = find(0); if (!f.ks.length && !f.g.length) f = find(1);
    if (row && [...filterHidden].some((k) => hits(k, k, f.ks.length || f.g.length ? 0 : 1))) notify('Hàng đang ẩn do Lọc: vào Dữ liệu › Lọc, bỏ bộ lọc để hiện lại.');
    if (!f.ks.length && !f.g.length) return;
    setSheet((S) => { const w = row ? S.rowH : S.colW, G = row ? S.groups : S.colGroups; f.ks.forEach((k) => { if (w) unhideAt(S, row ? 'r' : 'c', k); }); f.g.forEach((i) => { if (G?.[i]) G[i].collapsed = false; }); });
  };
  const unhideRowsSel = () => unhideSel('row');
  const unhideColsSel = () => unhideSel('col');
  /** bấm đúp vào vạch đôi ở tiêu đề: hiện dải hàng/cột ẩn ngay sau hàng/cột k như Excel */
  /** bấm đúp ở biên có hàng, cột ẩn ngay sau: đúng vạch đôi (2 điểm ảnh sát biên) thì hiện chỗ ẩn; lùi vào trong thì tự vừa hàng, cột này như Excel (KB-014) */
  const onLine = (e: React.MouseEvent, ax: 'x' | 'y') => { const b = (e.currentTarget as HTMLElement).getBoundingClientRect(); return ax === 'x' ? e.clientX > b.right - 2.3 : e.clientY > b.bottom - 2.3; };
  const hidAfter = (ax: 'row' | 'col', k: number) => (ax === 'row' ? sheet.rowH : sheet.colW)?.[k + 1] === 0;
  const showAfter = (ax: 'row' | 'col', k: number) => setSheet((S) => { const w = ax === 'row' ? S.rowH : S.colW; for (let i = k + 1; w && w[i] === 0; i++) unhideAt(S, ax === 'row' ? 'r' : 'c', i); });
  /** Khóa ô (bật/tắt theo ô hiện hành như Excel) – chỉ có tác dụng khi trang được bảo vệ */
  /* ---------- Kiểu ô (Trang đầu › Kiểu › Kiểu ô) ---------- */
  const fileTheme = sheet.theme;
  /** định nghĩa đang dùng của kiểu (kiểu dựng sẵn đã sửa nằm trong danh sách kiểu của sổ) */
  const styleDef = (name: string) => findStyle(book, name, fileTheme);
  const applyCellStyle = (ns: NamedStyle, clean = false) => { setCsPreview(null); styleSel((st) => applyNamedStyle(clean ? {} : st, ns)); };
  /** ghi danh sách kiểu của sổ (chép ở mọi trang) và áp lại cho ô đang dùng kiểu (như Excel: sửa kiểu → mọi ô dùng kiểu đổi theo) */
  const saveStyles = (list: NamedStyle[], retouch?: { from: string; to: NamedStyle | null; inc: NamedStyle['inc'] }) =>
    commit((b) => {
      b.forEach((sd) => {
        if (list.length) sd.cellStyles = list; else delete sd.cellStyles;
        if (!retouch) return;
        const from = retouch.from.toLowerCase();
        for (const k of Object.keys(sd.cells)) {
          if (sd.cells[k].s?.cs?.toLowerCase() !== from) continue;
          const c = sd.cells[k];
          // xóa kiểu: các nhóm định dạng của kiểu trở về Bình thường; sửa kiểu: áp định nghĩa mới
          c.s = applyNamedStyle(c.s, retouch.to ?? { name: 'Normal', inc: retouch.inc, s: {} });
          if (!Object.keys(c.s).length) delete c.s;
        }
      });
      return b;
    }, 'any');
  const commitStyleDlg = (ns: NamedStyle) => {
    const dlg = styleDlg; setStyleDlg(null);
    if (!dlg) return;
    if (ns.name === 'Normal') {
      // như Excel: sửa kiểu Bình thường = đổi phông mặc định của cả sổ (mọi ô chưa tự đặt phông)
      const d = fontOfSheet(sheet), nf = { name: ns.s.font ?? d.name, size: ns.s.size ?? d.size };
      commit((b) => { b.forEach((sd) => { sd.defFont = nf; }); return b; }, 'any');
      notify(`Phông mặc định của sổ: ${nf.name} ${nf.size}.`);
      return;
    }
    const list = customStyles(book).filter((x) => x.name.toLowerCase() !== (dlg.old ?? ns.name).toLowerCase());
    list.push(ns);
    if (dlg.mode === 'edit' && dlg.old) { saveStyles(list, { from: dlg.old, to: ns, inc: ns.inc }); notify(`Đã sửa kiểu "${styleLabel(ns.name)}": các ô dùng kiểu này đã cập nhật.`); }
    else {
      // như Excel: Kiểu ô mới…/Nhân bản chỉ thêm kiểu vào thư viện; hộp Kiểu mở bằng Alt+' thì OK áp luôn kiểu cho vùng chọn
      saveStyles(list);
      if (dlg.apply && canEditSel()) styleSel((st) => applyNamedStyle(st, ns));
      notify(`Đã tạo kiểu "${ns.name}" – có trong mục Tùy chỉnh của Kiểu ô.`);
    }
  };
  const [mergeSt, setMergeSt] = useState(false);
  const bookId = useOpenBook(() => ({ name: displayName, styles: customStyles(book), sheets: book.map((x) => ({ name: x.name, scen: x.scen ?? [] })) }));
  /** Gộp kiểu: kiểu mới thêm vào sổ; kiểu trùng tên chỉ thay khi người dùng chọn, ô đang dùng kiểu đó đổi theo */
  const mergeStyles = (from: string, list: NamedStyle[], replace: boolean) => {
    setMergeSt(false);
    const has = new Map(customStyles(book).map((x) => [x.name.toLowerCase(), x])), swap = new Map<string, NamedStyle>(); let n = 0;
    for (const x of list) { const k = x.name.toLowerCase(), old = has.get(k) ?? builtinStyles(fileTheme).find((b) => b.name.toLowerCase() === k); if (!old) { has.set(k, x); n++; } else if (replace && !sameNs(old, x)) { has.set(k, x); swap.set(k, x); n++; } }
    if (!n) { notify('Không có kiểu nào cần gộp.'); return; }
    const all = [...has.values()];
    commit((b) => { b.forEach((sd) => { sd.cellStyles = all; if (swap.size) for (const c of Object.values(sd.cells)) { const to = c.s?.cs && swap.get(c.s.cs.toLowerCase()); if (to) c.s = applyNamedStyle(c.s, to); } }); return b; }, 'any');
    notify(`Đã gộp ${n} kiểu từ “${from}”.`);
  };
  const styleClash = (list: NamedStyle[]) => list.filter((x) => { const old = findStyle(book, x.name, fileTheme); return !!old && !sameNs(old, x); }).map((x) => styleLabel(x.name));
  const deleteCellStyle = (ns: NamedStyle) => {
    saveStyles(customStyles(book).filter((x) => x.name.toLowerCase() !== ns.name.toLowerCase()), { from: ns.name, to: null, inc: ns.inc });
    notify(`Đã xóa kiểu "${styleLabel(ns.name)}".`);
  };
  /** Kiểu ô mới… (Alt+'): theo ví dụ định dạng của ô hiện hành */
  const newCellStyle = (from?: NamedStyle, apply = false) => {
    let n = 1; const base = from ? styleLabel(from.name) : 'Kiểu';
    while (styleNameError(`${base} ${n}`, book, fileTheme)) n++;
    setStyleDlg({ mode: 'new', apply, init: from ? { name: `${base} ${n}`, inc: [...from.inc], s: { ...from.s } } : styleFromCell(`${base} ${n}`, curCell?.s, ['num', 'align', 'font', 'border', 'fill', 'prot']) });
  };
  const canEditSel = () => !sheet.protected || allows(sheet, 'formatCells');
  const cellStyleGallery = (): MenuItem[] => {
    const curName = (curCell?.s?.cs ?? 'Normal').toLowerCase();
    const lock = !canEditSel();
    const tile = (ns: NamedStyle): MenuItem => ({
      label: styleLabel(ns.name), compact: true, checked: curName === ns.name.toLowerCase(), disabled: lock,
      preview: <span className="cs-tile" style={styleTileCss(ns.s)}>{styleLabel(ns.name)}</span>,
      hover: (on) => setCsPreview(on ? ns : null),
      onClick: () => applyCellStyle(ns),
      ctx: () => [
        { label: 'Áp dụng', icon: MI.applyStyle, disabled: lock, onClick: () => applyCellStyle(ns) },
        { label: 'Áp dụng và xóa định dạng', icon: MI.applyClean, disabled: lock, onClick: () => applyCellStyle(ns, true) },
        { sep: true },
        { label: 'Sửa kiểu…', icon: MI.modify, onClick: () => setStyleDlg({ mode: 'edit', init: { ...ns, inc: [...ns.inc], s: { ...ns.s } }, old: ns.name }) },
        { label: 'Nhân bản kiểu…', icon: MI.duplicate, onClick: () => newCellStyle(ns) },
        { label: 'Xóa kiểu', icon: MI.del, disabled: ns.builtin !== undefined && ns.builtin < 54 || ns.name === 'Normal', onClick: () => deleteCellStyle(ns) },
      ],
    });
    const builtinNames = new Set(builtinGroups(fileTheme).flatMap((g) => g.items.map((x) => x.name.toLowerCase())));
    const custom = customStyles(book).filter((x) => !builtinNames.has(x.name.toLowerCase()));
    return [
      ...(custom.length ? [{ header: true, label: 'Tùy chỉnh' } as MenuItem, ...custom.map(tile)] : []),
      ...builtinGroups(fileTheme).flatMap((g): MenuItem[] => [{ header: true, label: g.title }, ...g.items.map((x) => tile(styleDef(x.name) ?? x))]),
      { sep: true },
      { label: 'Kiểu ô mới…', icon: MI.newStyle, shortcut: "Alt+'", onClick: () => newCellStyle() },
      { label: 'Gộp kiểu từ sổ khác…', icon: MI.mergeStyles, onClick: () => { setAsking(bookId); setMergeSt(true); } },
    ];
  };
  const toggleLockCell = () => { const lock = !isLocked(curCell); styleSel(lock ? (st) => { const { unlocked: _u, ...rest } = st; return rest; } : { unlocked: true }); notify(lock ? 'Đã khóa ô (có tác dụng khi bảo vệ trang tính).' : 'Đã bỏ khóa ô: ô sửa được cả khi trang tính được bảo vệ.'); };

  /* ---------- lưới ---------- */
  const bw = borderCss;
  /* Viền dùng chung với ô bên cạnh: bảng gộp viền (border-collapse) ưu tiên ô bên trên/bên trái khi hai viền cùng độ dày,
     nên đường lưới mờ của ô trên che mất viền trên của ô dưới (góp ý 1.0.0: "viền trên cùng không có").
     Ô nào có viền thì ô kề cạnh vẽ cùng viền đó ở cạnh chung. */
  const mgRows = new Map<number, Rect[]>();
  /** ô gộp chứa ô (r, c) – nhớ theo hàng trong một lượt vẽ, vì mỗi ô hỏi cả bốn ô kề */
  const mergeNear = (r: number, c: number): Rect | undefined => {
    if (!sheet.merges?.length) return undefined;
    let l = mgRows.get(r); if (!l) mgRows.set(r, l = sheet.merges.filter((m) => r >= m.r0 && r <= m.r1));
    return l.find((m) => c >= m.c0 && c <= m.c1);
  };
  /** viền ở một cạnh của ô. Tệp Excel ghi viền ô gộp trên từng ô thành phần (cạnh dưới nằm ở ô hàng cuối…); ô thành phần không ghi thì lấy của ô đầu */
  const sideOf = (r: number, c: number, k: 'bt' | 'bb' | 'bl' | 'br'): string | undefined => {
    if (r < 0 || c < 0) return undefined;
    const q = sheet.cells[addr(r, c)]?.s; if (q?.[k]) return bw(q[k], q[`${k}C`]);
    const m = mergeNear(r, c); if (!m || (k === 'bt' ? r !== m.r0 : k === 'bb' ? r !== m.r1 : k === 'bl' ? c !== m.c0 : c !== m.c1)) return undefined;
    const h = sheet.cells[addr(m.r0, m.c0)]?.s; return bw(h?.[k], h?.[`${k}C`]);
  };
  /** nét do kiểu bảng (Định dạng như bảng) kẻ ở một cạnh ô; hai ô kề nhau cùng kẻ thì vẫn là MỘT đường, không được vẽ thành hai nét sát nhau */
  const tsSide = (r: number, c: number, k: 'bt' | 'bb' | 'bl' | 'br') => (tables.length && r >= 0 && c >= 0 ? sheetTableCell(sheet, r, c, tsPreview)?.[k] : undefined);
  const hLine = (r: number, c: number) => sideOf(r, c, 'bb') ?? sideOf(r + 1, c, 'bt') ?? tsSide(r, c, 'bb') ?? tsSide(r + 1, c, 'bt'); // đường ngang ngay dưới ô (r, c)
  const vLine = (r: number, c: number) => sideOf(r, c, 'br') ?? sideOf(r, c + 1, 'bl') ?? tsSide(r, c, 'br') ?? tsSide(r, c + 1, 'bl'); // đường dọc ngay bên phải ô (r, c)
  /** đường dưới, đường phải của ô gộp theo từng cột, từng hàng */
  const mgLines = (m: Rect) => {
    const b: (string | undefined)[] = [], e: (string | undefined)[] = [];
    for (let c = m.c0; c <= m.c1; c++) b.push(hLine(m.r1, c));
    for (let r = m.r0; r <= m.r1; r++) e.push(vLine(r, m.c1));
    return { b, e };
  };
  const same = (l: unknown[]) => l.every((x) => x === l[0]);
  const sharedEdges = (r: number, c: number, s: Style | undefined, mg?: Rect): CSSProperties => {
    const o: CSSProperties = {};
    if (mg) { const { b, e } = mgLines(mg); o.borderBottom = same(b) ? b[0] : undefined; o.borderRight = same(e) ? e[0] : undefined; }
    else {
      if (!s?.bb) { const v = sideOf(r + 1, c, 'bt'); const w = v ?? (tsSide(r, c, 'bb') ? undefined : tsSide(r + 1, c, 'bt')); if (w) o.borderBottom = w; }
      if (!s?.br) { const v = sideOf(r, c + 1, 'bl'); const w = v ?? (tsSide(r, c, 'br') ? undefined : tsSide(r, c + 1, 'bl')); if (w) o.borderRight = w; }
    }
    if (!s?.bt) { const v = sideOf(r - 1, c, 'bb'); if (v) o.borderTop = v; }
    if (!s?.bl) { const v = sideOf(r, c - 1, 'br'); if (v) o.borderLeft = v; }
    return o;
  };
  /** màu của định dạng có điều kiện thay hẳn mẫu tô, tô chuyển màu của ô (đường chéo vẫn giữ) */
  const cfOver = (cf: CfStyle, s: Style | undefined, under?: string): CSSProperties => { const o = cfCss(cf, s?.fill ?? under) as CSSProperties; if (cf.fill && !cf.bar && (s?.pat || s?.grad)) o.backgroundImage = cellBgImage({ ...s, pat: undefined, grad: undefined }) ?? 'none'; return o; };
  const cellStyle = (s?: Style): CSSProperties => {
    const img = cellBgImage(s);
    const wrapLike = s?.wrap || s?.align === 'justify' || s?.align === 'dist' || s?.valign === 'justify' || s?.valign === 'dist';
    return {
      fontWeight: s?.b ? 700 : undefined, fontStyle: s?.i ? 'italic' : undefined, ...textDeco(s),
      background: s?.fill, ...(img ? { backgroundImage: img } : {}), color: s?.color, fontFamily: symFf(s?.font), fontSize: s?.size ? `${s.size}pt` : undefined,
      // căn dọc Căn đều/Phân bố của Excel: CSS không có → gần nhất là trên/giữa (chữ tự xuống dòng)
      verticalAlign: s?.valign === 'justify' ? 'top' : s?.valign === 'dist' ? 'middle' : s?.valign, whiteSpace: wrapLike ? 'pre-wrap' : undefined, overflowWrap: wrapLike ? 'anywhere' : undefined, // chữ liền quá dài ngắt theo ký tự như Excel
      ...(s?.dir ? { direction: s.dir } : {}),
      borderTop: bw(s?.bt, s?.btC), borderBottom: bw(s?.bb, s?.bbC), borderLeft: bw(s?.bl, s?.blC), borderRight: bw(s?.br, s?.brC),
    };
  };
  /** căn ngang của ô như Excel: Chung = số bên phải, chữ bên trái, lỗi và TRUE/FALSE ở giữa */
  const hAlign = (s: Style | undefined, d: { num: boolean; err: boolean; text: string }, w = Infinity): CSSProperties => {
    const a = s?.align;
    const ta = a === 'ca' ? 'center' : a === 'fill' ? 'left' : a === 'dist' ? 'justify' : a ?? (d.num ? 'right' : d.err || d.text === 'TRUE' || d.text === 'FALSE' ? 'center' : 'left');
    const o: CSSProperties = { textAlign: ta as CSSProperties['textAlign'] };
    if (a === 'dist') o.textAlignLast = 'justify';
    const ip = indentPx(s, d.num ? Infinity : w), ind = ip ? 4 + ip : 0;
    if (ind) { if (a === 'right') o.paddingRight = ind; else if (a === 'dist') { o.paddingLeft = ind; o.paddingRight = ind; } else o.paddingLeft = ind; }
    return o;
  };
  /** nội dung chữ của ô: lấp đầy (*x của mã định dạng), Lặp đầy (Fill), xoay/xếp dọc, chỉ số trên/dưới */
  /* Ô Xuống dòng trong hàng đã đặt chiều cao (kéo tay, hộp Chiều cao hàng, tệp Excel customHeight): chữ thừa bị cắt như Excel,
     hàng không tự cao lên khác với số đã lưu (S29) */
  const clipWrap = (r: number, s: Style | undefined, mg: Rect | null | undefined, node: React.ReactNode): React.ReactNode =>
    s?.wrap && !s.rot && fixedH(r, mg) ? <span className="wrap-clip" style={{ maxHeight: Math.max(0, spanH(r, mg) - 2) }}>{node}</span> : node;
  /** mọi hàng của ô (ô gộp: các hàng nó chiếm) đều đã có chiều cao → chữ thừa bị cắt, hàng đứng yên như Excel */
  const fixedH = (r: number, mg: Rect | null | undefined) => { for (let k = r; k <= (mg ? mg.r1 : r); k++) if (!hiddenRows.has(k) && !sheet.rowH?.[k]) return false; return true; };
  const spanW = (c: number, mg: Rect | null | undefined) => { let w = 0; for (let k = c; k <= (mg ? mg.c1 : c); k++) w += colW(k); return w; };
  const spanH = (r: number, mg: Rect | null | undefined) => { let h = 0; for (let k = r; k <= (mg ? mg.r1 : r); k++) if (!hiddenRows.has(k)) h += rowH(k); return h; };
  /* Phóng khác 100 %: trình duyệt làm tròn cỡ chữ và dòng theo mức phóng nên chữ rộng hẹp khác đi, từ cuối dòng nhảy lên xuống, hàng cao thêm.
     Lưới giữ đúng chỗ xuống dòng và chiều cao dòng của mức 100 % (cũng là của bản in): chỉ xem thì trang tính không được đổi (S79) */
  const zLine = (s: Style | undefined, size?: number, n = 1): CSSProperties | null => {
    if (zoom === 100) return null;
    const f = size ? { ...s, size } : s, h0 = s?.rot ? 0 : lineBox(f, dfont),
      h = h0 && zoom < 100 ? h0 - (100 / zoom - 1) / n : h0, // nét kẻ ô không mảnh hơn 1 điểm ảnh màn hình: thu nhỏ thì phần dày thêm lấy ở dòng chữ, hàng không cao lên
      a = zoom < 100 ? fsAdjust(famOf(f, dfont), f?.size ?? dfont.size, !!f?.b, !!f?.i, zoom / 100) : null;
    return { ...(h ? { lineHeight: `${h}px` } : null), ...(zoom < 100 ? { fontSizeAdjust: a ?? 'none' } : null) } as CSSProperties;
  };
  /** các dòng của ô Xuống dòng ở mức 100 %; null: ô một dòng, hoặc để trình duyệt tự ngắt */
  const zLines = (s: Style | undefined, d: { text: string; num?: boolean; star?: number }, c: number, mg: Rect | null | undefined): string[][] | null => {
    if (zoom === 100 || !d.text || d.num || d.star !== undefined || !wrapLike(s) || s!.rot || s!.va) return null;
    let W = 0; for (let k = c; k <= (mg ? mg.c1 : c); k++) W += colW(k);
    const ip = indentPx(s, W), ind = ip ? ip - 1 : 0, iw = Math.max(0, W - CELL_IN - ind);
    return iw ? d.text.split('\n').map((x) => wrapBreaks(x, s, iw, dfont)) : null;
  };
  const zCount = (s: Style | undefined, d: { text: string; num?: boolean; star?: number }, c: number, mg: Rect | null | undefined) => zLines(s, d, c, mg)?.reduce((a, l) => a + l.length, 0) || 1;
  const zWrap = (s: Style | undefined, d: { text: string; num?: boolean; star?: number }, c: number, mg: Rect | null | undefined): React.ReactNode | null => {
    const ps = zLines(s, d, c, mg); if (!ps) return null;
    if (s!.align !== 'justify' && s!.align !== 'dist') return <span className="z-ln">{raw(ps.map((l) => l.join('\n')).join('\n'))}</span>;
    return ps.map((ls, k) => ls.map((l, i) => <span key={`${k}.${i}`} className={'z-ln b' + (i < ls.length - 1 || s!.align === 'dist' ? ' j' : '')}>{l ? raw(l) : '\u200b'}</span>));
  };
  const cellText = (s: Style | undefined, d: { text: string; num?: boolean; star?: number }, w: number, at?: { c: number; mg: Rect | null | undefined }): React.ReactNode => {
    let t: React.ReactNode = (at && zWrap(s, d, at.c, at.mg)) ?? raw(d.text);
    if (d.star !== undefined) t = <span className="nf-star"><span>{raw(d.text.slice(0, d.star))}</span><span>{raw(d.text.slice(d.star))}</span></span>;
    else if (s?.align === 'fill' && d.text) { const tw = Math.max(1, textWidth(d.text, s)); t = raw(d.text.repeat(Math.max(1, Math.floor((w - 8) / tw)))); }
    const inner = innerTextCss(s);
    if (inner && s?.va && zoom < 100) inner.fontSizeAdjust = fsAdjust(famOf(s, dfont), s.size ?? dfont.size, !!s.b, !!s.i, zoom / 100, 0.7) ?? 'none';
    return inner ? <span className="cell-in" style={inner}>{t}</span> : t;
  };
  /** kiểu bảng nằm DƯỚI định dạng trực tiếp của ô (như Excel): chỉ điền phần ô chưa tự định dạng */
  const underTable = (ts: TsCell | null, base: CSSProperties): CSSProperties => {
    if (!ts) return base;
    const o = { ...base };
    if (o.background === undefined && ts.fill) o.background = ts.fill;
    if (o.color === undefined && ts.color) o.color = ts.color;
    if (o.fontWeight === undefined && ts.b) o.fontWeight = 700;
    if (o.fontStyle === undefined && ts.i) o.fontStyle = 'italic';
    if (o.borderTop === undefined && ts.bt) o.borderTop = ts.bt;
    if (o.borderBottom === undefined && ts.bb) o.borderBottom = ts.bb;
    if (o.borderLeft === undefined && ts.bl) o.borderLeft = ts.bl;
    if (o.borderRight === undefined && ts.br) o.borderRight = ts.br;
    return o;
  };
  const hasTables = tables.length > 0;
  /* Xem ngắt trang: ngoài vùng in tô xám (như Excel); đường ngắt trang, khung vùng in vẽ ở lớp phủ (kéo được) */
  const pa = view === 'break' ? curPages.areas.map((x) => x.rect) : null;
  /* Nét của lưới: mỗi ô (và tiêu đề hàng, cột) chỉ vẽ cạnh PHẢI và cạnh DƯỚI, nằm trọn trong ô. Cùng một đường thì mọi ô vẽ ở đúng một
     điểm ảnh → đường kẻ của tiêu đề A B C, 1 2 3, ô cố định và vùng dữ liệu thẳng một mạch, cuộn hay phóng màn hình 125 % cũng không lệch
     (viền gộp của bảng HTML thì ô dính lệch nửa điểm so với ô thường).
     Cạnh trên/trái đặt riêng thì ô phía trên/bên trái vẽ hộ; ô đó không vẽ được (bị ẩn, ô gộp) thì vẽ sát mép trong ô này.
     Hai cạnh cùng kiểu: viền của chính ô (mặc định trong styles.css là đường lưới). Khác kiểu: thẻ i.ln chồng nhau – viền CSS hai màu bị cắt chéo ở góc. */
  const FRZ_LINE = '1px solid #4b5563', GRID_LINE = '1px solid var(--line)';
  const cellSt = (r: number, c: number) => (r < 0 || c < 0 ? undefined : sheet.cells[addr(r, c)]?.s);
  const drawLines = (bottom?: string, right?: string, top?: string, left?: string, corner?: string, grid = GRID_LINE): { css: CSSProperties; extra: React.ReactNode } => {
    const css: CSSProperties = {}, extra: React.ReactNode[] = [];
    const add = (side: 't' | 'b' | 'l' | 'r', v: string) => extra.push(<i key={side} className={'ln ln-' + side} style={side === 't' || side === 'b' ? { borderTop: v } : { borderLeft: v }} aria-hidden />);
    if (bottom !== right || (!grid && !bottom)) {
      css.borderWidth = 0;
      if (!right && grid) add('r', grid); if (!bottom && grid) add('b', grid); if (right) add('r', right); if (bottom) add('b', bottom);
    } else if (bottom) { css.borderBottom = bottom; css.borderRight = right; }
    if (top) add('t', top); if (left) add('l', left);
    if (corner) extra.push(<i key="c" className="ln ln-c" style={{ borderTop: corner, borderLeft: corner }} aria-hidden />);
    return { css, extra: extra.length ? extra : null };
  };
  const cellLines = (r: number, c: number, mg: Rect | null | undefined, st: CSSProperties): { css: CSSProperties; extra: React.ReactNode } => {
    const { borderTop, borderBottom, borderLeft, borderRight, ...css } = st, S = (v: unknown) => (v ? String(v) : undefined);
    const frB = fr.r > 0 && r === fr.r - 1, frR = fr.c > 0 && c === fr.c - 1, bottom = frB ? FRZ_LINE : S(borderBottom), right = frR ? FRZ_LINE : S(borderRight);
    let top: string | undefined, left: string | undefined, corner: string | undefined;
    if (borderTop) {
      if (!(r === 0 ? showHead : !hiddenRows.has(r - 1) && hLine(r - 1, c))) top = S(borderTop);
    }
    if (borderLeft) {
      if (!(c === 0 ? showHead : colW(c - 1) > 0 && vLine(r, c - 1))) left = S(borderLeft);
    }
    // góc trên trái của một khung có viền là điểm ảnh ở góc dưới phải của ô chéo phía trên
    if (!bottom && !right && !mg) {
      const D = cellSt(r + 1, c + 1), x = D?.bt ? borderCss(D.bt, D.btC) : (() => { const q = cellSt(r, c + 1); return borderCss(q?.bb, q?.bbC); })();
      if (x) { const q = cellSt(r + 1, c); if (D?.bl || q?.br) corner = x; }
    }
    const grid = css.background || css.backgroundColor ? '' : GRID_LINE; // ô tô nền: màu nền che đường lưới như Excel
    const o = drawLines(bottom, right, top, left, corner, grid);
    // ô gộp mà cạnh dưới (cạnh phải) mỗi cột (hàng) một kiểu viền: vẽ từng đoạn
    const segs: React.ReactNode[] = [];
    if (mg) {
      const { b, e } = mgLines(mg);
      if (!same(b) && !frB) { let x = 0; b.forEach((v, i) => { const w = colW(mg.c0 + i); if (v && w > 0) segs.push(<i key={'sb' + i} className="ln ln-b" style={{ left: x, right: 'auto', width: w, borderTop: v }} aria-hidden />); x += w; }); }
      if (!same(e) && !frR) { const hs = e.map((_, i) => (hiddenRows.has(mg.r0 + i) ? 0 : rowH(mg.r0 + i))), H = hs.reduce((p, q) => p + q, 0) || 1; let y = 0; e.forEach((v, i) => { if (v && hs[i]) segs.push(<i key={'sr' + i} className="ln ln-r" style={{ top: `${(y / H) * 100}%`, bottom: 'auto', height: `${(hs[i] / H) * 100}%`, borderLeft: v }} aria-hidden />); y += hs[i]; }); }
      if (segs.length && o.css.borderWidth !== 0) { o.css.borderWidth = 0; delete o.css.borderBottom; delete o.css.borderRight; segs.unshift(<i key="gb" className="ln ln-b" style={{ borderTop: bottom ?? grid }} aria-hidden />, <i key="gr" className="ln ln-r" style={{ borderLeft: right ?? grid }} aria-hidden />); }
    }
    if (o.css.borderWidth === 0) css.paddingRight ??= 5; // bề rộng chữ như ô có viền thường
    return { css: { ...css, ...o.css }, extra: segs.length ? <>{o.extra}{segs}</> : o.extra };
  };
  /** tiêu đề cột vẽ hộ cạnh trên của hàng 1, số hàng vẽ hộ cạnh trái của cột A */
  const colLn = (c: number) => { const q = cellSt(0, c); return drawLines(borderCss(q?.bt, q?.btC), fr.c > 0 && c === fr.c - 1 ? FRZ_LINE : undefined); };
  const rowLn = (r: number) => { const q = cellSt(r, 0); return drawLines(fr.r > 0 && r === fr.r - 1 ? FRZ_LINE : undefined, borderCss(q?.bl, q?.blC)); };
  const sticky = (r: number, c: number, cross = false): CSSProperties => {
    const st: CSSProperties = {};
    const fzR = r < fr.r && offs.top[r] !== undefined, fzC = !cross && c < fr.c && offs.left[c] !== undefined;
    if (fzR) { st.position = 'sticky'; st.top = offs.top[r]; }
    if (fzC) { st.position = 'sticky'; st.left = offs.left[c]; }
    // thứ tự lớp như Excel: ô cố định theo hàng (4) đè ô cố định theo cột đang cuộn dọc (2); ô ở cả hai (6); chữ tràn, khung ô chọn của ngăn cuộn (1) nằm dưới cùng; ô có chữ tràn cao hơn một bậc để chữ
    // nằm trên các ô trống bên phải (ô cố định là lớp riêng, ô sau trong DOM sẽ che chữ tràn); tiêu đề hàng/cột trên cùng
    if (fzR || fzC) st.zIndex = fzR && fzC ? 6 : fzR ? 4 : 2;
    // ô gộp vắt qua đường cố định cột: bản sao ở ngăn cố định phải đè các ô cùng hàng đang cuộn qua bên dưới
    if (cross) { st.zIndex = fzR ? 6 : 3; if (!fzR) st.position = 'relative'; }
    return st;
  };
  const clip0 = clip && (clip.live || clip.cut) && clip.sheet === active ? clip.rect : null;
  /** cạnh ngoài đang hiện của vùng sao chép (hàng, cột đầu/cuối có thể đang ẩn) */
  const clipV = useMemo(() => {
    if (!clip0) return null; const x = { ...clip0 };
    while (x.r0 < x.r1 && hiddenRows.has(x.r0)) x.r0++; while (x.r1 > x.r0 && hiddenRows.has(x.r1)) x.r1--;
    while (x.c0 < x.c1 && sheet.colW?.[x.c0] === 0) x.c0++; while (x.c1 > x.c0 && sheet.colW?.[x.c1] === 0) x.c1--;
    return x;
  }, [clip0, hiddenRows, sheet.colW]);
  const visibleRows = Array.from({ length: ROWS }, (_, r) => r).filter((r) => !hiddenRows.has(r));
  /* Ảo hóa hàng: chỉ vẽ hàng cố định và các hàng trong tầm nhìn (± đệm); khoảng bỏ qua thay bằng một hàng đệm có chiều cao tương ứng (mã hóa: số âm = -px·1e6) */
  const vrows = (v = vpNow.current, own = true) => {
    const z = zoom / 100, top = v.top / z, bottom = (v.top + v.h) / z, pad = 800 / Math.min(1, z);
    if (realH.current.key !== sheet) realH.current = { key: sheet, m: realH.current.m.size && (realH.current.key as SheetData | null)?.name === sheet.name ? new Map([...realH.current.m].filter(([r]) => sheet.rowH?.[r] === (realH.current.key as SheetData).rowH?.[r])) : new Map() };
    const real = realH.current.m;
    const out: VRow[] = []; let cum = 24 /* tiêu đề cột */, skipped = 0, from = 0;
    const flush = () => { if (skipped > 0) { out.push({ pad: skipped, key: `p${from}` }); skipped = 0; } };
    for (const r of visibleRows) {
      const h = real.get(r) ?? rowH(r);
      const show = r < fr.r || (cum + h >= top - pad && cum <= bottom + pad);
      if (show) { flush(); out.push(r); } else { if (!skipped) from = r; skipped += h; }
      cum += h;
    }
    flush();
    if (own) gridEnd.current = cum;
    return out;
  };
  /* Giữ ô hiện hành trong tầm nhìn như Excel: phím mũi tên, Ctrl+mũi tên, Ctrl+End, PageDown, Đi tới… cuộn theo ô
     (lưới chỉ vẽ các hàng trong tầm nhìn nên không dùng scrollIntoView được với ô ở xa). */
  useLayoutEffect(() => {
    if (!reveal.current) return;
    reveal.current = false;
    const at = revealAt.current; revealAt.current = null;
    if (editing && editSheet !== active) return;
    const el = gridRef.current?.parentElement; if (!el || view === 'layout') return;
    const z = zoom / 100, [r, c] = at ?? (actOn ? act : focus);
    const headH = showHead ? HH : 0, headW = showHead ? HEAD_W : 0;
    let frH = 0; for (let i = 0; i < fr.r; i++) if (!hiddenRows.has(i)) frH += rowH(i);
    let frW = 0; for (let i = 0; i < fr.c; i++) frW += colW(i);
    if (r >= fr.r) {
      let y = headH; for (const rr of visibleRows) { if (rr >= r) break; y += rowH(rr); }
      const h = rowH(r), top = el.scrollTop / z + headH + frH, bottom = (el.scrollTop + el.clientHeight) / z;
      if (y < top) el.scrollTop = Math.max(0, (y - headH - frH) * z);
      else if (y + h > bottom) el.scrollTop = Math.max(0, (y + h) * z - el.clientHeight + 2);
    }
    if (c >= fr.c) {
      let x = headW; for (let i = 0; i < c; i++) x += colW(i);
      const w = colW(c), left = el.scrollLeft / z + headW + frW, right = (el.scrollLeft + el.clientWidth) / z;
      if (x < left) el.scrollLeft = Math.max(0, (x - headW - frW) * z);
      else if (x + w > right) el.scrollLeft = Math.max(0, (x + w) * z - el.clientWidth + 2);
    }
    // hàng tự giãn theo chữ cao hơn số ghi trong tệp: vẽ xong mới biết vị trí thật → cuộn bù cho ô nằm trọn trong khung
    const fix = (n: number) => requestAnimationFrame(() => {
      const td = gridRef.current?.querySelector<HTMLElement>(`td[data-a="${addr(r, c)}"]`); if (!td || r < fr.r) return;
      const q = td.getBoundingClientRect(), b = el.getBoundingClientRect(), bot = b.top + el.clientHeight, top = b.top + (headH + frH) * z;
      const d = q.bottom > bot ? Math.min(q.bottom - bot + 2, q.top - top) : q.top < top - 1 ? q.top - top : 0;
      if (Math.abs(d) > 1) { el.scrollTop += d; if (n) fix(n - 1); }
    });
    if (el.scrollTop > 0) fix(2);
  }, [revealTick, focus[0], focus[1], active, act[0], act[1]]); // eslint-disable-line react-hooks/exhaustive-deps
  /* Mở rộng lưới khi cuộn gần cuối */
  useEffect(() => {
    if (barHeld.current) return;
    const z = zoom / 100;
    const total = visibleRows.reduce((a, r) => a + rowH(r), 24);
    if (Math.max((vp.top + vp.h) / z, otherFar.bottom) > total - 300) setExtraRows(ROWS + 100);
    let w = HW; for (let c = 0; c < COLS; c++) w += colW(c);
    if (Math.max((vp.left + vp.w) / z, otherFar.right) > w - 300) setExtraCols(COLS + 10);
  }, [vp, otherFar]); // eslint-disable-line react-hooks/exhaustive-deps
  /* Ảo hóa cột (một phần): chỉ vẽ tới cột cuối trong tầm nhìn + đệm – trang có dữ liệu rộng hàng trăm cột không phải vẽ hết mỗi hàng;
     cuộn sang phải thì vp đổi → vẽ thêm. */
  const RC = useMemo(() => {
    const z = zoom / 100, right = Math.max((vp.left + vp.w) / z, otherFar.right) + 800;
    let x = HW, c = 0;
    while (c < COLS && (x <= right || c < fr.c)) { x += colW(c); c++; }
    return Math.min(COLS, Math.max(c + 5, MIN_COLS));
  }, [vp.left, vp.w, zoom, COLS, sheet.colW, sheet.defColW, fr.c, otherFar.right]); // eslint-disable-line react-hooks/exhaustive-deps
  /* số cột có vẽ ô: cột ở xa bên phải chỉ giữ chỗ bằng <col> và tiêu đề, cuộn ngang tới mới vẽ ô */
  const CC = useMemo(() => {
    const right = Math.max((vp.left + vp.w) / (zoom / 100), otherFar.right) + 500;
    let x = HW, c = 0; while (c < RC && (x <= right || c < fr.c)) { x += colW(c); c++; }
    return Math.min(RC, c + 1);
  }, [vp.left, vp.w, zoom, RC, HW, sheet.colW, sheet.defColW, fr.c, otherFar.right]); // eslint-disable-line react-hooks/exhaustive-deps
  const dragPlan = drag?.kind === 'fill' && drag.moved ? planOf(drag) : null, dragBox = dragPlan ? dragPlan.all : drag?.kind === 'move' && drag.moved ? moveBox(drag) : null, tip = drag ? dragTip() : '';
  /** chữ của ô ở ngăn cố định tràn qua đường cố định, vẽ nhờ ở ô đầu tiên của ngăn cuộn cùng hàng → tự chạy theo ngăn cuộn, không phải dời bằng mã khi cuộn */
  const colsW = (a: number, b: number) => { let x = 0; for (let k = a; k < b; k++) x += colW(k); return x; }, gridW = colsW(0, RC);
  let passOv: { fz: number; w: number; v: string; s?: Style; color?: string; text: string } | null = null;
  const renderGrid = (main: boolean, sameRows = true) => (
    <div className={`grid view-${view}${showGrid ? '' : ' nogrid'}${showHead ? '' : ' nohead'}${drag ? (drag.kind === 'fill' ? ' filling' : drag.copy ? ' moving copy' : ' moving') : ''}${drawTool ? ' drawing' : ''}${painter ? ' painting' : ''}${drawBd ? ' bd-draw bd-' + drawBd : ''}`} ref={main ? gridRef : undefined} tabIndex={main ? 0 : -1} onKeyDown={onGridKey} onContextMenuCapture={(e) => { if (dragAt.current || Date.now() < noCtx.current) { e.preventDefault(); e.stopPropagation(); } }} style={{ zoom: zoom / 100, ...(sheet.bg && view !== 'break' ? { backgroundImage: `url("${sheet.bg.src}")`, backgroundRepeat: 'repeat', backgroundSize: `${sheet.bg.w}px ${sheet.bg.h}px`, backgroundPosition: showHead ? `${HW}px 24px` : '0 0' } : {}) }}>
      <table className={'cells' + (fr.c ? ' fz-c' : '')} ref={main ? tableRef : undefined} style={{ fontFamily: `"${dfont.name}", Arial, ${POF_SYM}, sans-serif`, fontSize: `${dfont.size}pt`, ...(zoom < 100 ? { '--thl': '8px', fontSizeAdjust: fsAdjust(famOf(undefined, dfont), dfont.size, false, false, zoom / 100) ?? undefined } : null) } as CSSProperties}>
        <colgroup>
          <col style={{ width: HW, display: showHead ? undefined : 'none' }} />{/* ẩn tiêu đề thì cột này phải rút hẳn, không thì bề rộng mọi cột lệch đi một cột */}
          {Array.from({ length: RC }, (_, c) => <col key={c} style={{ width: colW(c) }} />)}
        </colgroup>
        <thead>
          <tr>
            <th className="corner" title="Chọn tất cả" style={olW || olH ? { width: HW, height: HH } : undefined} onMouseDown={() => selectRect({ r0: 0, c0: 0, r1: ROWS - 1, c1: COLS - 1 })}>
              {olW > 0 && Array.from({ length: olN + 1 }, (_, k) => (
                <button key={k} className="ol-lvl" style={{ left: 1 + k * 12, ...(olH ? { top: 'auto', bottom: 5 } : {}) }} title={`Mức ${k + 1}: ${k === olN ? 'hiện mọi hàng chi tiết' : k === 0 ? 'chỉ hiện tổng chung' : `hiện tới mức ${k + 1}`}`}
                  onMouseDown={(e) => { e.stopPropagation(); e.preventDefault(); showOlLevel(k + 1); }}>{k + 1}</button>
              ))}
              {olH > 0 && Array.from({ length: olCN + 1 }, (_, k) => (
                <button key={'c' + k} className="ol-lvl col" style={{ top: 1 + k * 12, left: HW - 14 }} title={`Mức ${k + 1}: ${k === olCN ? 'hiện mọi cột chi tiết' : k === 0 ? 'chỉ hiện cột tổng chung' : `hiện cột tới mức ${k + 1}`}`}
                  onMouseDown={(e) => { e.stopPropagation(); e.preventDefault(); setSheet((S) => setColGroups(S, showLevel(S.colGroups, k + 1)), false); }}>{k + 1}</button>
              ))}
            </th>
            {Array.from({ length: RC }, (_, c) => (
              <th
                key={c}
                className={(areas.some((x) => c >= x.c0 && c <= x.c1) ? 'hl' : '') + (c === fr.c - 1 ? ' frz-r' : '') + (colW(c) === 0 ? ' hidc' : '')}
                style={{ width: colW(c), ...(olH ? { height: HH, paddingTop: olH } : {}), ...(c < fr.c && offs.left[c] !== undefined ? { left: offs.left[c], zIndex: 7 } : {}), ...colLn(c).css }}
                onMouseDown={(e) => { if (e.button !== 0) return; if (e.shiftKey) setFocus([ROWS - 1, c]); else beginSel(e, [0, c], [ROWS - 1, c]); }}
                onMouseEnter={(e) => !resizing.current && !pbRef.current && e.buttons === 1 && setFocus([ROWS - 1, c])}
                // cảm ứng: dải kéo 5 px không nhận chạm (cướp mất lần chạm chọn cột) → chạm hai lần gần mép phải tiêu đề = tự vừa cột
                onDoubleClick={touchFf ? (e) => { if (e.currentTarget.getBoundingClientRect().right - e.clientX < 16) autofitCols(fitTargets('col', c)); } : undefined}
                onContextMenu={(e) => { const out = !(c >= c0 && c <= c1 && r0 === 0 && r1 === ROWS - 1); if (out) { setAnchor([0, c]); setFocus([ROWS - 1, c]); } cellMenu(e, 'col', out ? { r0: 0, c0: c, r1: ROWS - 1, c1: c } : undefined); }}
              >
                {colLn(c).extra}{colName(c)}{olH > 0 && olCLv.map(({ g, lvl, i }) => {
                  const T = 1 + (lvl - 1) * 12;
                  if (c === summaryRow(g, sheet.olLeft)) return <button key={i} className="ol-btn col" style={{ top: T }} title={g.collapsed ? 'Hiện chi tiết' : 'Ẩn chi tiết'} onMouseDown={(e) => { e.stopPropagation(); e.preventDefault(); toggleColGroup(i); }}>{g.collapsed ? '+' : '−'}</button>;
                  return c >= g.r0 && c <= g.r1 ? <span key={i} className={'ol-bar col' + (c === (sheet.olLeft ? g.r1 : g.r0) ? (sheet.olLeft ? ' end r' : ' end') : '')} style={{ top: T + 5 }} /> : null;
                })}
                {/* dải kéo ăn sang hai bên vạch như Excel: phần nằm bên cột sau vẫn kéo cột trước */}
                {c > 0 && <span className="col-rs2" onMouseDown={(e) => startResize(c - 1, e)} onDoubleClick={(e) => { e.stopPropagation(); if (colW(c - 1) === 0) { let k = c - 1; while (k > 0 && sheet.colW?.[k - 1] === 0) k--; showAfter('col', k - 1); } else autofitCols(fitTargets('col', c - 1)); }} title={colW(c - 1) === 0 ? 'Có cột ẩn ở đây: bấm đúp để hiện lại' : undefined} />}
                <span className="col-rsz" onMouseDown={(e) => startResize(c, e)} onDoubleClick={(e) => { e.stopPropagation(); if (hidAfter('col', c) && onLine(e, 'x')) showAfter('col', c); else autofitCols(fitTargets('col', c)); }} title={hidAfter('col', c) ? 'Bấm đúp đúng vạch đôi: hiện cột ẩn; bấm đúp sát bên trái vạch: tự vừa cột này' : 'Kéo để đổi độ rộng; bấm đúp để tự vừa khít dữ liệu (cột này nằm trong vùng chọn → mọi cột đang chọn)'} />
              </th>
            ))}
          </tr>
        </thead>
        <VRows rows={sameRows ? vrows : () => vrows(vpOther.current, false)} span={RC + 1} subs={sameRows ? rowSubs.current : otherSubs.current} onDraw={main ? () => { placeAfter(); measureRows(); } : placeAfter} row={(r) => (
            <tr key={r} data-r={r} style={{ height: rowH(r) }}>
              <th
                className={(areas.some((x) => r >= x.r0 && r <= x.r1) ? 'hl' : '') + (r === fr.r - 1 ? ' frz-b' : '') + (olW ? ' ol-th' : '') + (r > 0 && sheet.rowH?.[r - 1] === 0 ? ' hidr-above' : '') + (rowH(r) < 10 ? (rowH(r) < 7 ? ' thin tiny' : ' thin') : '')}
                style={{ ...(olW ? { width: HW, paddingLeft: olW } : {}), ...(r < fr.r && offs.top[r] !== undefined ? { top: offs.top[r], zIndex: 7 } : {}), ...rowLn(r).css }}
                onMouseDown={(e) => { if (e.button !== 0) return; if (e.shiftKey) setFocus([r, COLS - 1]); else beginSel(e, [r, 0], [r, COLS - 1]); }}
                onMouseEnter={(e) => !resizing.current && !pbRef.current && e.buttons === 1 && setFocus([r, COLS - 1])}
                onDoubleClick={touchFf ? (e) => { if (e.currentTarget.getBoundingClientRect().bottom - e.clientY < 9) autofitRowList(fitTargets('row', r)); } : undefined}
                onContextMenu={(e) => { const out = !(r >= r0 && r <= r1 && c0 === 0 && c1 === COLS - 1); if (out) { setAnchor([r, 0]); setFocus([r, COLS - 1]); } cellMenu(e, 'row', out ? { r0: r, c0: 0, r1: r, c1: COLS - 1 } : undefined); }}
              >{rowLn(r).extra}{r + 1}{olW > 0 && olAt.get(r)?.map(({ g, lvl, i }) => {
                const L = 1 + (lvl - 1) * 12;
                if (r === summaryRow(g, sheet.olAbove)) return <button key={i} className="ol-btn" style={{ left: L }} title={g.collapsed ? 'Hiện chi tiết' : 'Ẩn chi tiết'} onMouseDown={(e) => { e.stopPropagation(); e.preventDefault(); toggleGroup(i); }}>{g.collapsed ? '+' : '−'}</button>;
                return r >= g.r0 && r <= g.r1 ? <span key={i} className={'ol-bar' + (r === (sheet.olAbove ? g.r1 : g.r0) ? (sheet.olAbove ? ' end b' : ' end') : '')} style={{ left: L + 6 }} /> : null;
              })}{r > 0 && <span className="row-rs2" onMouseDown={(e) => startResizeRow(r - 1, e)} onDoubleClick={(e) => { e.stopPropagation(); if (sheet.rowH?.[r - 1] === 0) { let k = r - 1; while (k > 0 && sheet.rowH?.[k - 1] === 0) k--; showAfter('row', k - 1); } else autofitRowList(fitTargets('row', r - 1)); }} title={sheet.rowH?.[r - 1] === 0 ? 'Có hàng ẩn ở đây: bấm đúp để hiện lại' : undefined} />}<span className="row-rsz" onMouseDown={(e) => startResizeRow(r, e)} onDoubleClick={(e) => { e.stopPropagation(); if (hidAfter('row', r) && onLine(e, 'y')) showAfter('row', r); else autofitRowList(fitTargets('row', r)); }} title={hidAfter('row', r) ? 'Bấm đúp đúng vạch đôi: hiện hàng ẩn; bấm đúp sát phía trên vạch: tự vừa hàng này' : 'Kéo để đổi chiều cao; bấm đúp để tự vừa khít dữ liệu (hàng này nằm trong vùng chọn → mọi hàng đang chọn)'} /></th>
              {Array.from({ length: CC }, (_, c) => {
                if (!c) passOv = null;
                const mg = mergeOf(r, c);
                if (mg && (mg.r0 !== r || mg.c0 !== c)) return null;
                const a = addr(r, c);
                const inSel = inAreas(r, c);
                const cell0 = sheet.cells[a] ?? colCells?.get(c);
                // xem trước Kiểu ô khi rê chuột trên thư viện (như Excel: hiện ngay trên vùng chọn)
                const cell = csPreview && inSel ? { ...(cell0 ?? { v: '' }), s: applyNamedStyle(cell0?.s, csPreview) } : cell0;
                const isFocus = r === act[0] && c === act[1];
                let d = showFormulas && cell?.v.startsWith('=') ? { text: cell.v, num: false, err: false } : cell?.v ? show(active, a, cell?.s?.fmt) : { text: '', num: false, err: false };
                // số/ngày có định dạng không vừa bề rộng cột: Excel hiện chuỗi # đầy ô (không cắt chữ số); mở rộng cột thì hiện lại
                if (d.num && d.text && !mg && !cell?.s?.shrink && editing !== a && colW(c) > 0) { const t = fitNumber(d.text, colW(c), cell?.s ?? (dfont.size !== 11 ? { size: dfont.size } : undefined)); if (t !== d.text) d = { ...d, text: t }; }
                let caW = 0;
                if (cell?.s?.align === 'ca' && d.text) { caW = colW(c); for (let k = c + 1; k < COLS && sheet.cells[addr(r, k)]?.s?.align === 'ca' && !sheet.cells[addr(r, k)]?.v; k++) caW += colW(k); }
                // chữ dài, không Xuống dòng, căn trái: tràn sang các ô trống bên phải như Excel (dừng ở ô có nội dung)
                let ovW = 0, ovL = 0, ovM = 0, ovFz = 0; // ovFz: ô ở ngăn cố định, bề rộng từ ô tới đường cố định khi chữ còn tràn qua đường đó
                if (!caW && d.text && !d.num && !d.err && !mg && canSpill(cell?.s) && !cfCell(r, c)?.icon && !(editing === a)) {
                  const o = spillOf(d.text, cell?.s ?? (dfont.size !== 11 ? { size: dfont.size } : undefined), c, colW, (k) => !sheet.cells[addr(r, k)]?.v && !mergeOf(r, k), c < fr.c ? 0 : fr.c, cell?.s?.align && cell.s.align !== 'left' && c < fr.c ? fr.c : COLS);
                  if (o) { ovW = o.w; ovL = o.l; ovM = o.m; }
                  if (ovW && c < fr.c) { for (let k = c; k < fr.c; k++) ovFz += colW(k); if (ovW <= ovFz) ovFz = 0; }
                  if (ovFz) passOv = { fz: ovFz, w: ovW, v: flexV(cellStyle(cell?.s) as CSSProperties), s: cell?.s, color: d.color, text: d.text };
                }
                const ovV = caW || ovW ? flexV(cellStyle(cell?.s) as CSSProperties) : undefined;
                const shrinkPt = cell?.s?.shrink && d.text ? Math.max(6, Math.min(cell.s.size ?? 11, ((cell.s.size ?? 11) * (colW(c) - 8)) / Math.max(1, d.text.length * 7.2))) : undefined;
                const vd = isFocus ? validOf(r, c) : undefined;
                const outside = !!pa && !pa.some((x) => inRect(r, c, x));
                const f = sheet.filter;
                const isFilterHead = f && r === f.r0 && c >= f.c0 && c <= f.c1;
                const inClip = clip0 && inRect(r, c, clip0);
                // vùng đang kéo: viền đậm quanh vùng sẽ có, nền cho ô sẽ điền (hoặc gạch chéo cho ô sẽ xóa)
                const dgR = mg ? mg.r1 : r, dgC = mg ? mg.c1 : c;
                const dgIn = !!dragBox && r >= dragBox.r0 && r <= dragBox.r1 && c >= dragBox.c0 && c <= dragBox.c1;
                const dgCls = dgIn ? 'dg' + (r === dragBox!.r0 ? ' t' : '') + (dgR >= dragBox!.r1 ? ' b' : '') + (c === dragBox!.c0 ? ' l' : '') + (dgC >= dragBox!.c1 ? ' r' : '') + (dragPlan ? (inRect(r, c, dragPlan.tgt) ? (dragPlan.dir === 'clear' ? ' off' : ' on') : '') : ' on') : '';
                const endR = r <= r1 && (mg ? mg.r1 : r) >= r1, endC = c <= c1 && (mg ? mg.c1 : c) >= c1; // ô chiếm hàng cuối, cột cuối của vùng chọn (ô gộp chỉ vẽ một lần ở góc trên trái)
                const isCorner = endR && endC && !editing;
                const cfx = cfCell(r, c);
                const tsx = hasTables ? sheetTableCell(sheet, r, c, tsPreview) : null;
                const totT = isFocus && !editing && hasTables ? tableAt(sheet, r, c) : null;
                const isTot = !!totT?.total && r === totT.r1;
                // viền đậm quanh vùng chọn như Excel (cạnh ngoài của vùng chính); ô hiện hành trong vùng không có khung riêng
                // chỉ chọn đúng một ô gộp: khung, nền và nút kéo như một ô thường
                const multi = (r0 !== r1 || c0 !== c1) && !(mg && mg.r0 === r0 && mg.c0 === c0 && mg.r1 === r1 && mg.c1 === c1);
                const inMain = multi && r >= r0 && r <= r1 && c >= c0 && c <= c1;
                const sb = inMain ? [r === r0 ? 'sb-t' : '', endR ? 'sb-b' : '', c === c0 ? 'sb-l' : '', endC ? 'sb-r' : ''].filter(Boolean).join(' ') : '';
                const crossFz = !!mg && fr.c > 0 && mg.c0 < fr.c && mg.c1 >= fr.c;
                const cls = [crossFz ? 'mg-cross' : '', colW(c) === 0 ? 'hidc' : '', inSel ? 'sel' : '', isFocus ? (multi ? 'focus in-rng' : 'focus') : '', sb, d.err ? 'err' : '', outside ? 'outside' : '', r === fr.r - 1 ? 'frz-b' : '', c === fr.c - 1 ? 'frz-r' : '', r < fr.r || c < fr.c ? 'frz' : '', inClip ? 'clip' + (r === clipV!.r0 ? ' ca-t' : '') + (r === clipV!.r1 ? ' ca-b' : '') + (c === clipV!.c0 ? ' ca-l' : '') + (c === clipV!.c1 ? ' ca-r' : '') : '', cell?.note ? 'has-note' : '', cell?.cmt ? (cell.cmt.done ? 'has-cmt cmt-done' : 'has-cmt') : '', marks?.has(a) ? 'gs-mark' : '', caW ? 'ca-cell' : '', ovW || (passOv && c === fr.c) ? 'ov-cell' : '', cell?.link ? 'has-link' : '', bdDrag && inRect(r, c, bdDrag) ? 'bd-drag' : '', spkGrp?.has(a) ? 'spk-grp' : ''].join(' ');
                const ln = cellLines(r, c, mg, { ...underTable(tsx, { ...cellStyle(cell?.s), ...sharedEdges(r, c, cell?.s, mg) }), ...hAlign(cell?.s, d, spanW(c, mg)), ...(d.num && cell?.s?.wrap ? { whiteSpace: 'nowrap', overflowWrap: 'normal' } : null), ...(d.color ? { color: d.color } : null), maxWidth: mg ? undefined : colW(c), ...(shrinkPt ? { fontSize: `${shrinkPt}pt` } : {}), ...(d.text ? zLine(cell?.s, shrinkPt, zoom < 100 ? zCount(cell?.s, d, c, mg) : 1) : null), ...(cfx ? cfOver(cfx, cell?.s, tsx?.fill) : null), ...sticky(r, c, crossFz), ...(cell?.s?.rot && cell.s.rot !== 255 && !mg && d.text && sheet.rowH?.[r] === undefined ? { height: cellHeightNeed(d.text, cell.s, colW(c)) } : null), ...(ovW && (c < fr.c || r < fr.r) ? { zIndex: r < fr.r ? (c < fr.c ? 7 : 5) : 3 } : null), ...rfBox(r, c) });
                return (
                  <td
                    key={c}
                    rowSpan={mg ? mg.r1 - mg.r0 + 1 : undefined}
                    colSpan={mg ? mg.c1 - mg.c0 + 1 : undefined}
                    className={cls}
                    title={rawA(cell?.note)}
                    data-a={a}
                    onMouseLeave={cell?.cmt ? () => cmtHover(a, false) : undefined}
                    style={ln.css}
                    onMouseMove={(e) => { if (e.buttons || dragAt.current) return; const s = e.currentTarget.style, v = onSelEdge(e, e.currentTarget, r, c, mg) ? 'move' : ''; if (s.cursor !== v) s.cursor = v; }}
                    onMouseDown={(e) => {
                      if (e.button === 2 && onSelEdge(e, e.currentTarget, r, c, mg)) { beginDrag('move', e, r, c); return; }
                      if (e.button !== 0) return;
                      if (drawBd && !editing && bdDown(e, r, c)) return;
                      // đang gõ công thức ở chỗ nhận tham chiếu: bấm ô để đưa ô vào công thức (kéo: vùng, Shift: mở rộng)
                      if (editing && (editing !== a || active !== editSheet) && pointable()) {
                        e.preventDefault();
                        const tl: [number, number] = mg ? [mg.r0, mg.c0] : [r, c], br: [number, number] = mg ? [mg.r1, mg.c1] : [r, c];
                        if (e.shiftKey && point) pointTo(point.anchor, br); else pointTo(tl, br);
                        pointDrag.current = true;
                        return;
                      }
                      if (editing && !finishEdit(0, 0)) return;
                      if (!e.shiftKey && onSelEdge(e, e.currentTarget, r, c, mg)) { beginDrag('move', e, r, c); return; }
                      setSelChart(null);
                      if (marks && !e.shiftKey) setMarks(null);
                      if (cell?.link && (e.ctrlKey || e.metaKey)) { e.preventDefault(); followLink(cell.link); return; }
                      if (e.shiftKey) setFocus([r, c]);
                      else beginSel(e, mg ? [mg.r0, mg.c0] : [r, c], mg ? [mg.r1, mg.c1] : [r, c]);
                    }}
                    onMouseEnter={(e) => { if (cell?.cmt) cmtHover(a, true); if (pointDrag.current && e.buttons === 1 && point) { pointTo(point.anchor, [r, c]); return; } if (dragAt.current) return; if (e.buttons === 1 && !resizing.current && !pbRef.current) setFocus([r, c]); }}
                    onDoubleClick={() => startEdit()}
                    onContextMenu={(e) => { if (!inSel) selectRect({ r0: r, c0: c, r1: r, c1: c }); cellMenu(e, 'cell', inSel ? undefined : { r0: r, c0: c, r1: r, c1: c }); }}
                  >
                    {ln.extra}
                    {passOv && c === fr.c && (() => { const o = passOv!, { background: _b, backgroundImage: _i, ...tx } = cellStyle(o.s) as CSSProperties;
                      return <span className="ov-pass" aria-hidden style={{ ...tx, ...zLine(o.s), ...(o.color ? { color: o.color } : {}), left: 0, width: o.w - o.fz }}><span className="ov-span" style={{ left: -o.fz, width: o.w, alignItems: o.v }}><span style={{ ...textDeco(o.s), ...(o.s?.indent ? { paddingLeft: o.s.indent * 10 } : null) }}>{raw(o.text)}</span></span></span>; })()}
                    {crossFz && editing !== a && (() => {
                      // ô gộp vắt qua đường cố định cột (như Excel): ô chạy theo ngăn cuộn, phần nằm ở ngăn cố định là bản sao đứng yên
                      let fzW = 0, fullW = 0; for (let k = mg!.c0; k <= mg!.c1; k++) { fullW += colW(k); if (k < fr.c) fzW += colW(k); }
                      const cs = cellStyle(cell?.s) as CSSProperties, ha = hAlign(cell?.s, d) as CSSProperties;
                      const va = flexV(cs);
                      const bg = cfx?.fill ?? cell?.s?.fill ?? tsx?.fill ?? 'var(--panel, #fff)'; // cùng màu nền với ô gốc (cfCss, cellStyle)
                      return <div className="mg-fzw" aria-hidden style={{ width: Math.max(fullW, gridW - colsW(0, mg!.c0)) }}><div className="mg-fz" style={{ left: (showHead ? HW : 0) + colsW(0, mg!.c0) - (offs.sx ?? 0), width: fzW, backgroundColor: bg }}><div className="mg-fz-in" style={{ width: fullW, justifyContent: va, textAlign: ha.textAlign, whiteSpace: cs.whiteSpace }}>{clipWrap(r, cell?.s, mg, cellText(cell?.s, d, 0, { c: mg!.c0, mg }))}</div></div></div>;
                    })()}
                    {editing === a && active === editSheet && main ? (<>
                      {draft.startsWith('=') && <div className="cell-input cell-input-hl" aria-hidden style={editBoxStyle(r, c, cell?.s, mg)}>{coloredFormula(draft, 'cell')}</div>}
                      <textarea
                        className={'cell-input' + (draft.startsWith('=') ? ' ed-colored' : '')}
                        autoFocus
                        spellCheck={false}
                        value={draft}
                        style={editBoxStyle(r, c, cell?.s, mg)}
                        // vào sửa (gõ chữ, F2, bấm đúp): con trỏ ở cuối nội dung như Excel
                        onFocus={(e) => { edRef.current = e.currentTarget; const n = caretInit.current ?? e.currentTarget.value.length; caretInit.current = null; const pend = acPend.current; acPend.current = null; if (pend) e.currentTarget.setSelectionRange(pend[0], pend[1]); else e.currentTarget.setSelectionRange(n, n); setCaret(pend ? pend[0] : n); }}
                        // bấm/bấm đúp trong ô đang sửa: chỉ đặt con trỏ, chọn từ (như Excel) – không thoát sửa, không nạp lại nội dung cũ; chuyển sang chế độ Sửa
                        onMouseDown={(e) => { e.stopPropagation(); setEditMode('edit'); setPoint(null); }}
                        onDoubleClick={(e) => e.stopPropagation()}
                        onChange={(e) => {
                          const ne = e.nativeEvent as InputEvent; let v = e.target.value; acFull.current = null;
                          if (editMode === 'enter' && ne.inputType === 'insertText' && !ne.isComposing && e.target.selectionStart === v.length) {
                            v = withComplete(v, r, c);
                            // đặt luôn nội dung + vùng bôi chọn vào ô sửa (nội dung có thể trùng lần gợi ý trước nên React không vẽ lại)
                            const pend = acPend.current; if (pend) { acPend.current = null; e.target.value = v; e.target.setSelectionRange(pend[0], pend[1]); }
                          }
                          setDraft(v); setPoint(null); setAcOff(false); setAcSel(0); setCaret(e.target.selectionStart);
                        }}
                        onCompositionEnd={(e) => { const el = e.currentTarget; if (editMode !== 'enter' || el.selectionStart !== el.value.length) return; const v = withComplete(el.value, r, c); const pend = acPend.current; if (pend) { acPend.current = null; el.value = v; el.setSelectionRange(pend[0], pend[1]); setDraft(v); } }}
                        onSelect={(e) => setCaret(e.currentTarget.selectionStart)}
                        onKeyDown={(e) => editorKey(e, 'cell')}
                      />
                    </>) : caW ? (
                      <span className="ca-span" style={{ width: caW, alignItems: ovV }}><span style={textDeco(cell?.s)}>{raw(d.text)}</span></span>
                    ) : ovW ? (
                      // chữ qua đường cố định: phần trong ngăn cố định đứng yên ở đây, phần còn lại nằm ở ô đầu của ngăn cuộn (passOv)
                      <span className="ov-span" style={{ left: -ovL || undefined, width: ovFz || ovW, alignItems: ovV }}><span className={cell?.link && !cell.s?.color ? 'cell-link' : undefined} style={{ ...textDeco(cell?.s), ...(ovM ? { marginLeft: ovM } : null), ...(cell?.s?.indent && cell.s.align !== 'center' ? (cell.s.align === 'right' ? null : { paddingLeft: cell.s.indent * 10 }) : null) }}>{raw(d.text)}</span></span>
                    ) : (
                      <>{cfx?.icon && <span className="cf-ico" dangerouslySetInnerHTML={{ __html: cfx.icon }} />}{cfx?.hideValue ? null : cell?.s?.fmt === 'checkbox' ? <span className={'cb' + (cell.v.toUpperCase() === 'TRUE' ? ' on' : '')} role="checkbox" aria-checked={cell.v.toUpperCase() === 'TRUE'} onClick={(e) => { e.stopPropagation(); toggleCheck(r, c); }} onDoubleClick={(e) => e.stopPropagation()}>{cell.v.toUpperCase() === 'TRUE' ? '☑' : '☐'}</span> : cell?.link ? <span className="cell-link" style={cell.s?.color ? { color: 'inherit', textDecoration: 'inherit' } : undefined} title={`${cell.link} — Ctrl+bấm để mở`}>{raw(d.text)}</span> : clipWrap(r, cell?.s, mg, cellText(cell?.s, d, mg ? 0 : colW(c), { c, mg }))}</>
                    )}
                    {(() => { const sv = sparkView.get(a); if (!sv) return null; const w = mg ? 0 : colW(c), h = rowH(r); if (!w) return null; return (
                      <svg className="spark" width={w} height={h} viewBox={`0 0 ${w} ${h}`} aria-label={`Sparkline ${SPARK_TYPE_LABEL[sv.g.type]}`}>
                        {sparkShapes(sv.g, sv.vals, w, h, sv.range).map((x, k) => x.k === 'path' ? <path key={k} d={x.d} fill="none" stroke={x.stroke} strokeWidth={x.w} strokeLinejoin="round" strokeLinecap="round" /> : x.k === 'rect' ? <rect key={k} x={x.x} y={x.y} width={x.w} height={x.h} fill={x.fill} /> : x.k === 'dot' ? <circle key={k} cx={x.x} cy={x.y} r={x.r} fill={x.fill} /> : <line key={k} x1={0} x2={w} y1={x.y} y2={x.y} stroke={x.stroke} strokeWidth={0.75} />)}
                      </svg>
                    ); })()}
                    {inClip && (r === clipV!.r0 || r === clipV!.r1 || c === clipV!.c0 || c === clipV!.c1) && <i className="ants" />}
                    {isTot && totT && <button className="vd-btn" title="Chọn hàm cho hàng tổng" aria-label="Hàm hàng tổng" onMouseDown={(e) => { e.stopPropagation(); e.preventDefault(); const bx = e.currentTarget.getBoundingClientRect(); totalMenu(totT, c, { clientX: bx.left, clientY: bx.bottom + 2 }); }}>▾</button>}
                    {vd && !editing && (vd.type ?? 'list') === 'list' && !vd.noDrop && <button className="vd-btn" title="Chọn từ danh sách (Alt+↓)" onMouseDown={(e) => { e.stopPropagation(); e.preventDefault(); openValid(validItems(vd, bookApi, active, r, c)); }}>▾</button>}
                    {vd && !vd.noPrompt && (vd.prompt || vd.promptTitle) && <span className="vd-tip" role="note">{vd.promptTitle && <b>{raw(vd.promptTitle)}</b>}{raw(vd.prompt)}</span>}
                    {isFilterHead && <button className="flt-btn" onMouseDown={(e) => e.stopPropagation()} onClick={(e) => { const b = (e.currentTarget as HTMLElement).getBoundingClientRect(); setFpop({ x: b.left, y: b.bottom + 2, c }); }}>{f.hide[c]?.length ? '⏷' : '▾'}</button>}
                    {dgCls && <i className={dgCls} aria-hidden />}
                    {isCorner && !extra.length && <span className="fill-handle" title="Kéo để điền (giữ Ctrl để đổi giữa chép lại và nối tiếp; kéo bằng nút phải để chọn cách điền; bấm đúp để điền xuống hết dữ liệu)" onMouseDown={(e) => { if (e.button === 0 || e.button === 2) beginDrag('fill', e, r1, c1); }} onDoubleClick={(e) => { e.stopPropagation(); fillToEnd(); }} />}
                  </td>
                );
              })}
            </tr>
          )} />
      </table>
      {(view === 'break' || (view === 'normal' && pbSeen)) && pbOverlay()}
      {traceArrows()}
      {main && afterOn && <button ref={afterRef} className="after-btn" title={after!.kind === 'fill' ? 'Tùy chọn điền: chép ô, nối tiếp chuỗi, chỉ định dạng…' : 'Tùy chọn dán: công thức, giá trị, định dạng…'} aria-label={after!.kind === 'fill' ? 'Tùy chọn điền' : 'Tùy chọn dán'}
        onMouseDown={(e) => { e.preventDefault(); e.stopPropagation(); }} onClick={(e) => { const q = e.currentTarget.getBoundingClientRect(); setMenu({ x: q.left, y: q.bottom + 2, items: after!.items() }); }}>{after!.kind === 'fill' ? MI.fillSeries : MI.paste}<i>▾</i></button>}
      {pickObj && main && (
        <div className="obj-pick-layer" onMouseDown={pickStart} title="Chọn đối tượng: kéo để chọn; Esc để thoát">
          {objBox && <div className="obj-pick-box" style={{ left: Math.min(objBox.x0, objBox.x1), top: Math.min(objBox.y0, objBox.y1), width: Math.abs(objBox.x1 - objBox.x0), height: Math.abs(objBox.y1 - objBox.y0) }} />}
        </div>
      )}
      {sheet.charts?.map((ch, k) => ch.hidden ? null : (
        <div key={k} className={'sh-chart' + (selChart === k || objMulti?.includes('c' + k) ? ' on' : '')} style={{ left: ch.x + olW, top: ch.y + olH, width: ch.spec.w, height: ch.spec.h }}
          onMouseDown={(e) => { if ((e.ctrlKey || e.shiftKey) && (pickObj || objMulti || selChart !== null || selPic !== null)) { e.preventDefault(); e.stopPropagation(); toggleObj('c' + k); return; } setObjMulti(null);
            const b = (e.target as Element).closest?.('[data-pf]'), p = b && e.button === 0 ? pivotOf(book, ch) : undefined;
            if (b && p) { e.preventDefault(); e.stopPropagation(); setSelChart(k); setPvDlg({ k: 'items', si: book.findIndex((S) => S.pivots?.includes(p)), name: p.name, f: b.getAttribute('data-pf')!, area: b.getAttribute('data-pa') as PvArea }); return; }
            moveChart(k, e); }}
          onContextMenu={(e) => { e.preventDefault(); e.stopPropagation(); setSelChart(k); setMenu({ x: e.clientX, y: e.clientY, items: [
            { label: 'Cắt', icon: MI.cut, shortcut: 'Ctrl+X', onClick: () => copyRef.current(true) },
            { label: 'Sao chép', icon: MI.copy, shortcut: 'Ctrl+C', onClick: () => copyRef.current(false) },
            { sep: true },
            ...pvChartMenu(k),
            { label: 'Sửa biểu đồ…', icon: MI.chart, onClick: () => { setChartEdit(k); setDialog('chart'); } },
            { label: 'Xóa biểu đồ', icon: MI.del, onClick: () => { setSheet((S) => S.charts?.splice(k, 1), false); setSelChart(null); } },
          ] }); }}
          onDoubleClick={(e) => { if ((e.target as Element).closest?.('[data-pf]')) return; setChartEdit(k); setDialog('chart'); }} title="Kéo để di chuyển · bấm đúp để sửa · Delete để xóa"
          dangerouslySetInnerHTML={{ __html: sheetChartSvg(book, ch, ch.refs ? liveSpec(ch.spec, ch.refs) : ch.spec) }} />
      ))}
      {sheet.pics?.map((p) => p.hidden ? null : p.shape ? (
        <ShapeObj key={p.id} p={p} on={selPic === p.id || !!objMulti?.includes('p' + p.id)} solo={!objMulti} editing={main && shpEdit === p.id} zoom={zoom / 100} x0={HW} y0={HH} api={shpApi} />
      ) : (
        <div key={p.id} data-pic={p.id} className={'sh-pic' + (selPic === p.id || objMulti?.includes('p' + p.id) ? ' on' : '') + (p.raw ? ' keep' : '')} style={{ left: HW + p.x, top: HH + p.y, width: p.w, height: p.h }}
          onMouseDown={(e) => { if ((e.ctrlKey || e.shiftKey) && (pickObj || objMulti || selChart !== null || selPic !== null)) { e.preventDefault(); e.stopPropagation(); toggleObj('p' + p.id); return; } setObjMulti(null); dragPic(p.id, e, 'move'); }}
          onContextMenu={(e) => { e.preventDefault(); e.stopPropagation(); setSelPic(p.id); setMenu({ x: e.clientX, y: e.clientY, items: [
            ...(p.raw ? [] : [{ label: 'Cắt', icon: MI.cut, shortcut: 'Ctrl+X', onClick: () => copyRef.current(true) }, { label: 'Sao chép', icon: MI.copy, shortcut: 'Ctrl+C', onClick: () => copyRef.current(false) }, { sep: true as const }]),
            { label: p.raw ? `Xóa ${p.label ?? 'đối tượng'}` : 'Xóa ảnh', icon: MI.del, onClick: () => { setSheet((S) => (S.pics = S.pics?.filter((q) => q.id !== p.id)), false); setSelPic(null); } },
          ] }); }}
          title={p.raw ? `${p.label ?? 'Đối tượng'} – P.Office chưa chỉnh sửa được, giữ nguyên khi lưu` : `${p.name ?? 'Ảnh'} – kéo để di chuyển, kéo góc để đổi cỡ, Delete để xóa`}>
          {p.src ? <img src={p.src} alt={rawA(p.name) ?? ''} draggable={false} /> : <span className="keep-label">{p.label ?? 'Đối tượng'}</span>}
          {selPic === p.id && <i className="handle" onMouseDown={(e) => dragPic(p.id, e, 'size')} />}
        </div>
      ))}
      {main && sheet.slicers?.map((q) => { const it = slicerItems(q); return (
        <SlicerBox key={q.id} cap={q.cap ?? q.f} items={it.items} cols={q.cols ?? 1} multi={!!q.multi} filtered={it.filtered} selected={selSl === q.id}
          style={{ left: HW + q.x, top: HH + q.y, width: q.w, height: q.h }} color={q.color ?? '#4472C4'}
          onPick={(id, add) => { setSelSl(q.id); slicerPick(q, id, add); }} onMulti={() => slEdit(q.id, (x) => { x.multi = !x.multi; })} onClear={() => slicerSet(q, [])}
          onMoveStart={(e) => dragSlicer(q.id, e, 'move')} onSizeStart={(e) => dragSlicer(q.id, e, 'size')}
          onContext={(e) => { e.preventDefault(); e.stopPropagation(); setSelSl(q.id); setMenu({ x: e.clientX, y: e.clientY, items: [
            { label: `Xóa bộ lọc khỏi “${q.f}”`, icon: <FunnelX size={16} strokeWidth={1.4} />, disabled: !it.filtered, onClick: () => slicerSet(q, []) },
            { label: 'Chọn nhiều', icon: <ListChecks size={16} strokeWidth={1.4} />, checked: !!q.multi, onClick: () => slEdit(q.id, (x) => { x.multi = !x.multi; }) },
            { sep: true },
            { label: `Xóa “${q.cap ?? q.f}”`, icon: MI.del, onClick: () => removeSlicer(q.id) },
          ] }); }} />
      ); })}
      {(drawTool || sheet.ink?.length) ? (
        <svg className={'ink-layer' + (drawTool ? ' active' : '')} style={{ left: HW, top: HH }} onPointerDown={inkStart}>
          {sheet.ink?.map((st, i) => <polyline key={i} points={st.pts.map((q) => q.join(',')).join(' ')} fill="none" stroke={st.color} strokeWidth={st.width ?? (st.tool === 'hl' ? 18 : 3)} strokeOpacity={st.tool === 'hl' ? 0.4 : 1} strokeLinecap="round" strokeLinejoin="round" />)}
        </svg>
      ) : null}
      {main && touchFf && !zen && !drawTool && !drawBd && !painter && !pickObj && selChart === null && selPic === null && (() => {
        const pt = editing ? point : null;
        if (editing && !pt) return null;
        const q: Rect = pt ? { r0: Math.min(pt.anchor[0], pt.cur[0]), c0: Math.min(pt.anchor[1], pt.cur[1]), r1: Math.max(pt.anchor[0], pt.cur[0]), c1: Math.max(pt.anchor[1], pt.cur[1]) } : selRect;
        const wholeC = !pt && q.r0 === 0 && q.r1 >= ROWS - 1, wholeR = !pt && q.c0 === 0 && q.c1 >= COLS - 1;
        if ((wholeC && wholeR) || ((wholeC || wholeR) && !showHead)) return null;
        return <TouchHandles grid={gridRef} rect={q} mode={wholeC ? 'col' : wholeR ? 'row' : 'cell'} freeze={fr} merges={sheet.merges} isHiddenRow={(r) => hiddenRows.has(r)}
          onDrag={(x, _fixed, to) => {
            if (pt) return pointTo([x.r0, x.c0], [x.r1, x.c1]);
            if (prot && !wholeC && !wholeR && !canSelect(to[0], to[1])) return;
            if (marks) setMarks(null);
            selectRect(x);
          }} />;
      })()}
    </div>
  );
  const grid = sheet.split && view !== 'layout' ? null : renderGrid(true);
  const splitView = sheet.split && view !== 'layout' && (() => {
    const z = zoom / 100, H = headPx.h * z, W = headPx.w * z, sp = sheet.split!;
    const y = splitDrag?.y ?? (hasR ? ((sp.y ?? topOf(sp.r)) + headPx.h) * z : 0), x = splitDrag?.x ?? (hasC ? ((sp.x ?? leftOf(sp.c)) + headPx.w) * z : 0);
    const tr = (on: boolean, n: number) => (on ? `min(${n}px, calc(100% - 48px)) var(--sp-bar) minmax(0, 1fr)` : 'minmax(0, 1fr)');
    /* ngăn dưới, ngăn phải không lặp tiêu đề: khung cuộn dời lên (sang trái) đúng bề dày tiêu đề rồi khung ngoài cắt đi, nên mọi phép tính vị trí trong lưới giữ nguyên */
    const pane = (k: PaneKey) => (
      <div key={k} className={'sp-cell' + (k === actPane ? ' on' : '')} data-pane={k} style={{ gridRow: k[0] === 't' || !hasR ? 1 : 3, gridColumn: k[1] === 'l' || !hasC ? 1 : 3 }} onPointerDownCapture={() => pickPane(k)} onPointerUp={() => pickPane(k)}>
        <div className={'sheet-scroll ' + (k === actPane ? 'main' : 'idle') + (hasR && k[0] === 't' ? ' no-hb' : '') + (hasC && k[1] === 'l' ? ' no-vb' : '')} ref={(el) => { paneEls.current[k] = el; }}
          style={{ ...(hasR && k[0] === 'b' ? { marginTop: -H, height: `calc(100% + ${H}px)` } : { height: '100%' }), ...(hasC && k[1] === 'r' ? { marginLeft: -W, width: `calc(100% + ${W}px)` } : { width: '100%' }) }}>
          {renderGrid(k === actPane, k[0] === actPane[0])}
        </div>
      </div>);
    const tip = 'Kéo để dời, bấm đúp để bỏ chia';
    return (
      <div className="split-wrap" style={{ gridTemplateRows: tr(hasR, y), gridTemplateColumns: tr(hasC, x) }}>
        {hasR && hasC && pane('tl')}{hasR && pane('tr')}{hasC && pane('bl')}{pane('br')}
        {hasR && <div className="split-bar h" style={{ gridRow: 2, gridColumn: '1 / -1' }} title={tip} onPointerDown={(e) => dragSplit(true, false, e)} onDoubleClick={() => unsplit(true, false)} />}
        {hasC && <div className="split-bar v" style={{ gridColumn: 2, gridRow: '1 / -1' }} title={tip} onPointerDown={(e) => dragSplit(false, true, e)} onDoubleClick={() => unsplit(false, true)} />}
        {hasR && hasC && <div className="split-bar x" style={{ gridRow: 2, gridColumn: 2 }} title={tip} onPointerDown={(e) => dragSplit(true, true, e)} onDoubleClick={() => unsplit(true, true)} />}
      </div>);
  })();

  const hfPart = (k: number, part: 'hdr' | 'ftr') => {
    const pageNo = (Number(sheet.setup.firstPage) || 1) + k;
    const key = hfKeyOf(part, k + 1, pageNo);
    const secs = splitHf(sheet.setup[key] ?? '');
    const v = { page: pageNo, pages: curPages.pages.length, tab: sheet.name, file: displayName };
    const where = key.startsWith('first') ? ' (trang đầu)' : key.startsWith('even') ? ' (trang chẵn)' : sheet.setup.hfOddEven ? ' (trang lẻ)' : '';
    return (
      <div className={'sp-hf ' + (part === 'hdr' ? 'sp-header' : 'sp-footer')} aria-label={(part === 'hdr' ? 'Đầu trang' : 'Chân trang') + where}
        style={{ [part === 'hdr' ? 'top' : 'bottom']: `${(sheet.setup.hfMargins ?? [0.76, 0.76])[part === 'hdr' ? 0 : 1]}cm`, left: sheet.setup.hfAlign === false ? '1.8cm' : `${sheet.setup.margins[3]}cm`, right: sheet.setup.hfAlign === false ? '1.8cm' : `${sheet.setup.margins[1]}cm`,
          fontSize: `${(11 * (sheet.setup.hfScale !== false ? curPages.scale : 1)).toFixed(1)}pt`, fontFamily: `'${(sheet.defFont?.name ?? 'Arial').replace(/'/g, '')}', Arial, sans-serif` }}>
        {secs.map((t, i) => hfEdit && hfEdit.page === k && hfEdit.part === part && hfEdit.sec === i
          ? <textarea key={i} ref={hfRef} className="sp-hf-ed" autoFocus value={hfDraft} aria-label="Sửa đầu/chân trang" onChange={(e) => setHfDraft(e.target.value)} onBlur={commitHf}
              onFocus={(e) => { const n = e.target.value.length; e.target.setSelectionRange(n, n); }}
              onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape') { e.preventDefault(); setHfEdit(null); } }} />
          : <div key={i} className="sp-hf-sec" data-ph={t18(part === 'hdr' ? 'Thêm đầu trang' : 'Thêm chân trang')} title={`Bấm để sửa ${part === 'hdr' ? 'đầu trang' : 'chân trang'}${where} – phần ${['trái', 'giữa', 'phải'][i]}`}
              onMouseDown={(e) => { e.preventDefault(); startHf(k, part, i, key); }} dangerouslySetInnerHTML={{ __html: hfHtml(t, v) }} />)}
        {where && <span className="sp-hf-tag">{(part === 'hdr' ? 'Đầu trang' : 'Chân trang') + where}</span>}
      </div>
    );
  };
  const pageLayout = view !== 'layout' ? null : (
    <div className="sheet-pages" style={{ zoom: zoom / 100 }}>
      {Array.from({ length: layoutHtml.length }, (_, k) => (
        <NearPage key={k} first={k < 4 || hfEdit?.page === k} w={curPages.pw} h={curPages.ph} render={() => <>
          <div className="sp-body" dangerouslySetInnerHTML={{ __html: layoutHtml[k] }} />
          {hfPart(k, 'hdr')}
          {hfPart(k, 'ftr')}
        </>} />
      ))}
    </div>
  );

  /* ---------- xem trước khi in / in thật (nhiều trang tính) ---------- */
  // In cả sổ: bỏ trang tính ẩn như Excel
  const printSheets = printScope === 'book' ? book.map((_, i) => i).filter((i) => !book[i].hidden && !book[i].veryHidden) : group;
  const hiddenOf = (si: number) => (si === active ? hiddenRows : new Set<number>());
  const buildPrint = () => sheetPrintPages(bookApi, book, printSheets, hiddenOf, displayName);
  const previewKey = `${printScope}|${printSheets.join(',')}|${JSON.stringify(book.map((b) => b.setup))}|${book.length}`;
  const preview = <PrintPreview key={previewKey} build={buildPrint} note={`${printSheets.length} trang tính: ${printSheets.map((i) => book[i].name).join(', ')}`} />;
  const doPrint = (mode: 'print' | 'pdf', o?: PrintOpts) => { const d = buildPrint(); return runPrint({ title: displayName.replace(/\.[^.]+$/, ''), wMm: d.pw, hMm: d.ph, pages: d.pages, sizes: d.sizes }, mode, o); };
  const printSettings = (
    <>
      <label className="field">Nội dung in
        <select value={printScope} onChange={(e) => setPrintScope(e.target.value as typeof printScope)}>
          <option value="selected">In trang tính đang chọn ({group.length})</option>
          <option value="book">In toàn bộ sổ làm việc</option>
          <option value="selection">In vùng chọn</option>
        </select>
      </label>
      <label className="field">Hướng <select value={sheet.setup.orient} onChange={(e) => setSetup({ orient: e.target.value as Setup['orient'] })}><option value="portrait">Hướng dọc</option><option value="landscape">Hướng ngang</option></select></label>
      <label className="field">Khổ giấy <select value={sheet.setup.paper} onChange={(e) => setSetup({ paper: e.target.value as Setup['paper'] })}>{Object.keys(PAPER_MM).map((k) => <option key={k}>{k}</option>)}</select></label>
      <label className="field">Co giãn <select value={scaleKey === 'custom' ? 'cur' : scaleKey} onChange={(e) => { const v = e.target.value; if (v === 'custom') openSetup('page'); else setSetup(v === 'none' ? { scale: 'pct', pct: 100 } : { scale: v as Setup['scale'] }); }}>
        <option value="none">Không co giãn</option><option value="fitSheet">Vừa trang tính trên một trang</option><option value="fitCols">Vừa tất cả cột trên một trang</option><option value="fitRows">Vừa tất cả hàng trên một trang</option>
        {scaleKey === 'custom' && <option value="cur" disabled hidden>Co giãn tùy chỉnh ({curSc.kind === 'pct' ? `${curSc.pct}%` : `${curSc.w || 'tự động'} × ${curSc.h || 'tự động'} trang`})</option>}
        <option value="custom">Tùy chọn co giãn tùy chỉnh…</option>
      </select></label>
      <button className="link-btn" onClick={() => openSetup()}>Thiết lập trang…</button>
      {grouped && <div className="group-note">Thay đổi ở đây áp dụng cho {group.length} trang tính đang chọn.</div>}
    </>
  );

  const status = (
    <>
      <span>{editing ? (point ? 'Trỏ' : editMode === 'edit' ? 'Sửa' : 'Nhập') : drag ? (drag.kind === 'fill' ? 'Kéo để điền, kéo vào trong để xóa' : 'Kéo để dời ô, giữ Ctrl để chép') : painter ? 'Chọn ô, cột hoặc hàng để áp dụng định dạng' : clip && (clip.live || clip.cut) ? 'Chọn đích rồi nhấn Enter hoặc Ctrl+V' : 'Sẵn sàng'}</span>
      {painter && <span className="st-badge">{painter.sticky ? 'Chép định dạng hàng loạt – Esc, phím bất kỳ hoặc bấm lại nút để dừng' : 'Chép định dạng – Esc để hủy'}</span>}
      {extra.length > 0 && <span className="st-badge">{extra.length + 1} vùng đang chọn (Ctrl)</span>}
      {(fr.r > 0 || fr.c > 0) && <span className="st-badge">Cố định: {fr.r} hàng · {fr.c} cột</span>}
      {sheet.filter && Object.values(sheet.filter.hide).some((v) => v?.length) && <span className="st-badge">Đang lọc: hiện {sheet.filter.r1 - sheet.filter.r0 - filterHidden.size}/{sheet.filter.r1 - sheet.filter.r0} hàng</span>}
      {grouped && <span className="st-badge warn">[Nhóm] Đang chỉnh sửa {group.length} trang tính</span>}
      {marks && <span className="st-badge">Đã chọn {marks.size} ô (Đi tới đặc biệt)</span>}
      {calcMode === 'manual' && <span className={'st-badge' + (calcDirty ? ' warn' : '')}>{calcDirty ? 'Tính toán (nhấn F9)' : 'Tính thủ công'}</span>}
    </>
  );
  // các mục số liệu (như Excel: Trung bình, Đếm, Tổng hiện sẵn; bấm chuột phải thanh trạng thái để bật/tắt)
  const stNum = (v: number) => v.toLocaleString('vi-VN', { maximumFractionDigits: 10 });
  const stItems: [keyof typeof stShow, string, string | null][] = [
    ['avg', 'Trung bình', stats.n ? stNum(stats.avg) : null], ['count', 'Đếm', stats.count ? String(stats.count) : null], ['ncount', 'Đếm số', stats.n ? String(stats.n) : null],
    ['min', 'Nhỏ nhất', stats.n ? stNum(stats.min) : null], ['max', 'Lớn nhất', stats.n ? stNum(stats.max) : null], ['sum', lang() === 'en' ? 'Sum' : 'Tổng', stats.n ? stNum(stats.sum) : null],
  ];
  const statusMenu = (e: React.MouseEvent) => {
    e.preventDefault();
    setStMenu({ x: e.clientX, y: e.clientY });
  };
  const statusItems = (): MenuItem[] => [{ header: true, label: 'Tùy chỉnh thanh trạng thái' }, ...stItems.map(([k, l, v]): MenuItem => ({ label: l, icon: null, checked: !!stShow[k], shortcut: v ?? '', keepOpen: true, onClick: () => setStShow((o) => { const nx = { ...o, [k]: !o[k] }; try { localStorage.setItem('poffice.sheet.status', JSON.stringify(nx)); } catch { /* bỏ qua */ } return nx; }) }))];
  const statusRight = (
    <>
      {stats.count > 1 && stItems.map(([k, l, v]) => (stShow[k] && v !== null ? <span key={k} className="st-stat">{l}: {v}</span> : null))}
      <button className={'st-view' + (view === 'normal' ? ' on' : '')} title="Thường" onClick={() => setView('normal')}><Table size={14} /></button>
      <button className={'st-view' + (view === 'layout' ? ' on' : '')} title="Bố cục trang" onClick={() => setView('layout')}><LayoutTemplate size={14} /></button>
      <button className={'st-view' + (view === 'break' ? ' on' : '')} title="Xem ngắt trang" onClick={() => setView('break')}><ScanLine size={14} /></button>
      {touchFf && <button className="st-view" title="Tập trung" onClick={() => setZen(true)}><Focus size={14} /></button>}
    </>
  );

  const filterPopup = fpop && sheet.filter && (() => {
    const f = sheet.filter;
    const vals = new Map<string, unknown>(); let nN = 0;
    for (let r = f.r0 + 1; r <= f.r1; r++) { const t = display(bookApi, active, addr(r, fpop.c), sheet.cells[addr(r, fpop.c)]?.s?.fmt).text; if (!vals.has(t)) { const v = safeVal(r, fpop.c); vals.set(t, v); if (t !== '') nN += typeof v === 'number' ? 1 : -1; } }
    return <FilterPopup key={fpop.c} x={fpop.x} y={fpop.y} values={orderVals(vals)} num={nN > 0} hidden={f.hide[fpop.c] ?? []} onClose={() => setFpop(null)}
      onSort={(desc) => { setFpop(null); sortBy(desc, fpop.c); }}
      onApply={(hide) => { setFpop(null); setSheet((s) => s.filter && (s.filter.hide = { ...s.filter.hide, [fpop.c]: hide }), false); }} />;
  })();

  return (
    <>
      <Shell
        fitTo={(w) => {
          // vừa bề rộng các cột có dữ liệu; trang trống: cỡ mặc định của máy
          if (!Object.keys(sheet.cells).length) return currentFormFactor() === 'tablet' ? 125 : 100;
          let x = showHead ? HW : 0; for (let c = 0; c < used.cols; c++) x += colW(c);
          return Math.max(25, Math.min(200, Math.floor((w / x) * 100)));
        }}
        onComments={() => { setCmtPane((v) => !v); setCmtNew(null); }}
        requestTab={reqTab}
        requestPage={printReq ? { page: 'print', n: printReq } : undefined}
        meta={APPS.sheet}
        fileName={displayName}
        fileProt={fprot.api}
        docInfo={{
          st: dprops, path: fileRef?.path,
          stats: [['Số trang tính', String(book.length)], ['Ô có dữ liệu', book.reduce((n, sh) => n + cellsExtent(sh.cells).count, 0).toLocaleString('vi-VN')], ['Trang tính ẩn', String(book.filter((sh) => (sh as { hidden?: boolean }).hidden).length)]],
          onInspect: () => {
            const all = Object.fromEntries(book.map((sh, i) => [i, Object.entries(sh.cells)])) as Record<number, [string, Cell][]>;
            const cnt = (k: 'note' | 'cmt') => book.reduce((n, _s, i) => n + all[i].filter(([, c]) => c[k]).length, 0);
            const wipe = (k: 'note' | 'cmt') => () => { commit((b) => { book.forEach((_s, i) => all[i].forEach(([a, c]) => { if (c[k]) delete b[i].cells[a]![k]; })); return b; }, 'objects'); };
            const hid = book.filter((x) => x.hidden).map((x) => x.name);
            return [
              ...(cnt('cmt') ? [{ label: `${cnt('cmt')} nhận xét`, act: 'Xóa', run: wipe('cmt') }] : []),
              ...(cnt('note') ? [{ label: `${cnt('note')} ghi chú trong ô`, act: 'Xóa', run: wipe('note') }] : []),
              ...(hid.length ? [{ label: `${hid.length} trang tính ẩn: ${hid.slice(0, 3).join(', ')}${hid.length > 3 ? '…' : ''}`, act: 'Hiện lại', run: () => { if (structOk()) setBook((b) => b.map((x) => (x.hidden ? { ...x, hidden: false } : x))); } }] : []),
            ];
          },
        }}
        loading={loading}
        titleNote={grouped ? '[Nhóm]' : loading ? '(đang mở…)' : undefined}
        tabs={sheet.protected ? protectTabs(tabs) : tabs}
        rightPane={pvPane ?? commentsPane ?? selectionPane}
        onOpen={doOpen}
        onSave={() => void userSave(false)}
        onSaveAs={() => void userSave(true)}
        share={{ ext: 'xlsx', bytes: async () => fprot.seal(await dprops.apply(await writeXlsx(...packed({ names: defs, active, keep, cellValue, needsArray: isArrCell, wbProt, views: cviews, title: displayName.replace(/\.[^.]+$/, '') })))) }}
        exports={[{ label: 'Xuất CSV', hint: 'Ghi giá trị đang hiển thị của trang tính hiện tại ra tệp CSV (UTF-8, dấu phẩy). Công thức và định dạng không được ghi.', run: () => void exportCsv() }]}
        onNew={newDoc}
        dirty={dirty}
        autoSave={{ on: autoSave, toggle: toggleAutoSave, ready: canAutoSave }}
        belowRibbon={<>
          {unsupported.length > 0 && (
            <div className="info-bar" role="status">
              <Info size={14} /> Tệp có thành phần P.Office chưa chỉnh sửa được: {unsupported.join(', ')}. Các phần này được giữ nguyên khi lưu.
              <button className="link-btn" onClick={() => setUnsupported([])}>Đóng</button>
            </div>
          )}
          {showFbar && (
          <div className="formula-bar">
            <input className="namebox" key={`${active}-${r0}-${c0}-${r1}-${c1}-${curAddr}`} defaultValue={nameOfSel ? nameOfSel.slice(nameOfSel.lastIndexOf('!') + 1) : curAddr} list="poffice-names" onFocus={(e) => e.currentTarget.select()} onKeyDown={(e) => { if (e.key === 'Enter') nameBoxEnter((e.target as HTMLInputElement).value); if (e.key === 'Escape') gridRef.current?.focus(); }} aria-label="Ô tên" title="Gõ địa chỉ hoặc tên vùng rồi Enter để đi tới; gõ tên mới để đặt tên cho vùng đang chọn" />
            {nameList}
            <span className="fx">fx</span>
            <div className="fx-wrap">
            {farOn && <div className="fx-far"><span className="muted">Đang chọn ô cho công thức của {raw(remote.name)}:</span><code>{raw(remote.text)}</code><button className="btn primary" onClick={() => tellKey(remote.id, { k: 'enter' })}>Xong</button><button className="btn" onClick={() => tellKey(remote.id, { k: 'esc' })}>Hủy</button></div>}
            {editing && draft.startsWith('=') && <div className="fx-input fx-hl" aria-hidden ref={fxHl}>{coloredFormula(draft, 'fx')}</div>}
            <textarea
              ref={fxRef}
              className={'fx-input' + (editing && draft.startsWith('=') ? ' ed-colored' : '')}
              rows={fxTall ? 4 : 1}
              spellCheck={false}
              value={editing ? draft : sheet.protected && curCell?.s?.fhide ? '' : showExt(editText(curCell?.v ?? '', curCell?.s?.fmt))}
              onFocus={(e) => { edRef.current = e.currentTarget; if (!editing) startEdit(undefined, 'edit', e.currentTarget.selectionStart); }}
              onMouseDown={() => { if (editing) { setEditMode('edit'); setPoint(null); } }}
              onChange={(e) => { if (!editing) startEdit(undefined, 'edit'); setDraft(e.target.value); setPoint(null); setAcOff(false); setAcSel(0); setCaret(e.target.selectionStart); }}
              onSelect={(e) => setCaret(e.currentTarget.selectionStart)}
              onScroll={(e) => { if (fxHl.current) fxHl.current.scrollTop = e.currentTarget.scrollTop; }}
              onKeyDown={(e) => editorKey(e, 'fx')}
              aria-label="Thanh công thức"
            />
            </div>
            <button className="fx-tall" title={fxTall ? 'Thu gọn thanh công thức (Ctrl+Shift+U)' : 'Mở rộng thanh công thức (Ctrl+Shift+U)'} onMouseDown={(e) => e.preventDefault()} onClick={() => setFxTall((v) => !v)}>{fxTall ? <ChevronUp size={14} /> : <ChevronDown size={14} />}</button>
          </div>
        )}</>}
        statusLeft={status}
        statusRight={statusRight}
        onStatusMenu={statusMenu}
        zoom={zoom}
        setZoom={setZoom}
        hideChrome={!!zen}
        zen={!!zen}
        onZenExit={() => setZen(false)}
        printPreview={preview}
        printSettings={printSettings}
        onPrint={doPrint}
        theme={theme}
        setTheme={setTheme}
        onHome={onHome}
        onUndo={undo}
        onRedo={redo}
      >
        {zen && <FocusExit low onExit={() => setZen(false)} />}
        <div className="sheet-area">
          {view !== 'layout' && splitView ? splitView : <div className="sheet-scroll">{view === 'layout' ? pageLayout : grid}</div>}
          <div className="sheet-tabs">
            {book.map((s, i) => s.hidden ? null : (
              <button
                key={s.name}
                className={[i === active ? 'on' : '', group.includes(i) && grouped ? 'grouped' : '', s.protected ? 'locked' : '', s.color ? 'colored' : ''].join(' ')}
                style={s.color ? { background: s.color, color: inkOn(s.color), borderTopColor: s.color } : undefined}
                onClick={(e) => clickSheetTab(i, e)}
                onDoubleClick={() => { setActive(i); setGroup([i]); if (structOk()) setDialog('shrename'); }}
                onContextMenu={(e) => tabMenu(e, i)}
                title={`${IS_MAC ? '⌘ hoặc Ctrl' : 'Ctrl'} + bấm: chọn thêm/bỏ từng trang tính · Shift + bấm: chọn liền dải · bấm đúp: đổi tên · chuột phải: lệnh`}
              >
                {s.protected && <Lock size={11} />} {raw(s.name)}
              </button>
            ))}
            <button className="add" title={wbProt ? 'Sổ làm việc đang được bảo vệ cấu trúc' : 'Trang tính mới (Shift+F11)'} disabled={!!wbProt} onClick={() => insertSheet(book.length)}><Plus size={14} /></button>
            <span className="muted hint">{touchFf ? 'Mẹo: chạm một ô rồi kéo chấm tròn ở góc để chọn nhiều ô; chạm giữ để mở menu lệnh.' : `Mẹo: Xem › Cố định ngăn; kéo ô vuông nhỏ ở góc vùng chọn để điền chuỗi; ${IS_MAC ? '⌘' : 'Ctrl'}/Shift + bấm tab để chọn nhiều trang tính.`}</span>
          </div>
        </div>
      </Shell>
      {fprot.dialogs}
      {tip && <div className="drag-tip" style={{ left: drag!.x + 14, top: drag!.y + 18 }}>{tip}</div>}
      {askMove && <Dialog title="Thay dữ liệu ở vùng đích" width={380} onClose={() => setAskMove(null)} footer={<><button className="btn primary" onClick={() => { const f = askMove; setAskMove(null); f(); }}>Thay thế</button><button className="btn" onClick={() => setAskMove(null)}>Hủy</button></>}>
        <div>Vùng đích đã có dữ liệu. Thay bằng các ô đang dời tới?</div></Dialog>}
      {stMenu && <PopupMenu x={stMenu.x} y={stMenu.y} items={statusItems()} onClose={() => setStMenu(null)} />}
      {menu && (() => {
        const all = menu.cell ? cellMenuItems(menu.cell, { clientX: menu.x, clientY: menu.y }) : menu.tab !== undefined ? tabMenuItems(menu.tab, menu.x, menu.y) : menu.items, items = viewLock ? viewItems(all) : all;
        return items.length > 0 && <PopupMenu x={menu.x} y={menu.y} items={items} cols={menu.cols} onClose={() => setMenu(null)} />;
      })()}
      {filterPopup}
      {dialog === 'setup' && <SetupDialog value={sheet.setup} tab={setupTab} sheetName={sheet.name} file={displayName} count={group.length} names={group.map((i) => book[i].name)} sel={`${r0},${c0},${r1},${c1}`} onClose={() => setDialog(null)}
        onApply={(s) => { setSetup(setupDiff(s)); setDialog(null); notify(grouped ? `Đã áp dụng thiết lập trang cho ${group.length} trang tính` : 'Đã áp dụng thiết lập trang'); }}
        onPreview={(s) => { setSetup(setupDiff(s)); setDialog(null); setPrintReq((n) => n + 1); }} />}
      {dialog === 'symbol' && <SymbolDialog onClose={() => setDialog(null)} onInsert={(ch) => { setCell(curAddr, (curCell?.v ?? '') + ch); setDialog(null); }} />}
      {(dialog === 'inscells' || dialog === 'delcells') && <ShiftDialog kind={dialog} tall={r1 - r0 > c1 - c0} onClose={() => setDialog(null)} onApply={(m) => { if (m === 'row') { if (dialog === 'inscells') insertRows(true); else deleteRows(); setDialog(null); } else if (m === 'col') { if (dialog === 'inscells') insertCols(true); else deleteCols(); setDialog(null); } else shiftPartial(m); }} />}
      {dialog === 'shrename' && <NameDialog title="Đổi tên trang tính" label="Tên trang tính" value={sheet.name} onClose={() => setDialog(null)} onApply={renameSheet} />}
      {dialog === 'shdelete' && <Dialog title="Xóa trang tính" width={380} onClose={() => setDialog(null)} footer={<><button className="btn primary" onClick={deleteSheets}>Xóa</button><button className="btn" onClick={() => setDialog(null)}>Hủy</button></>}>
        <div>Trang tính đang chọn có dữ liệu. Trang tính sẽ bị xóa cùng toàn bộ dữ liệu (bấm Ctrl+Z để hoàn tác). Tiếp tục?</div></Dialog>}
      {dialog === 'shmove' && <MoveSheetDialog book={book} active={active} onClose={() => setDialog(null)} onApply={moveSheet} />}
      {dialog === 'shunhide' && <Dialog title="Hiện trang tính" width={340} onClose={() => setDialog(null)}>
        <div className="muted">Chọn trang tính cần hiện:</div>
        {book.map((x, i) => x.hidden ? <button key={x.name} className="btn" onClick={() => unhideSheet(i)}>{raw(x.name)}</button> : null)}
      </Dialog>}
      {(dialog === 'colw' || dialog === 'rowh') && (() => { sizeFrom.current ??= book; return <SizeRcDialog axis={dialog === 'colw' ? 'c' : 'r'} sheet={sheet} mdw={mdwOf(sheet)} picked={pickAx()} used={usedAx()} nameOf={axName} can={{ c: allows(sheet, 'formatColumns'), r: allows(sheet, 'formatRows') }} txt={textAt} ops={sizeOps} onUnit={setSizeU} onOk={() => sizeEnd(true)} onCancel={() => sizeEnd(false)} />; })()}
      {tsDlg && <TableStyleDialog mode={tsDlg.mode} pivot={tsDlg.pivot} init={tsDlg.init} isDef={tsDlg.mode === 'edit' && (tsDlg.pivot ? sheet.defPvs : sheet.defTs) === tsDlg.old} theme={sheet.theme} defFont={fontOfSheet(sheet)} nameError={(n) => tsNameErr(n, tsDlg.old)} onClose={() => setTsDlg(null)} onApply={applyTs} />}
      {mergeSt && <MergeStylesDialog clash={styleClash} onClose={() => setMergeSt(false)} onOk={mergeStyles} />}
      {styleDlg && <CellStyleDialog mode={styleDlg.mode} init={styleDlg.init} def={fontOfSheet(sheet)} onClose={() => setStyleDlg(null)} onApply={commitStyleDlg}
        nameError={(n) => styleNameError(n, book, fileTheme, styleDlg.old)}
        renderFormat={(v, done) => <FormatCellsDialog mode="style" value={v} defFont={fontOfSheet(sheet)} theme={fileTheme} usedCodes={usedNumCodes()} onClose={() => done(null)} onApply={(x) => done(x.style)} />} />}
      {dialog === 'protect' && <ProtectDialog name={sheet.name} onClose={() => setDialog(null)} onApply={(allow, pw) => setProtection({ allow, ...(pw ? { hash: hashPassword(pw) } : {}) })} />}
      {dialog === 'unprotect' && protOf(sheet) && <UnprotectDialog prot={protOf(sheet)!} onClose={() => setDialog(null)} onApply={() => setProtection(null)} />}
      {dialog === 'stdw' && <SizeDialog mdw={mdwOf(sheet)} kind="stdw" value={sheet.defColW ?? CW} def={CW} count={0} onClose={() => setDialog(null)} onApply={(v) => { setSheet((s) => { if (v === CW) delete s.defColW; else s.defColW = v; }, true, 'formatColumns'); setDialog(null); }} />}
      {sizeHint && <div className="size-hint">{sizeHint}</div>}
      {dialog === 'format' && fmtInit && <FormatCellsDialog tab={fmtInit.tab} onTab={(t) => (lastFmtTab.current = t)} value={fmtInit.style} rows={r1 > r0} cols={c1 > c0} borders={fmtInit.borders} merged={fmtInit.merged}
        sample={fmtInit.sample} usedCodes={fmtInit.used} theme={fileTheme} defFont={fontOfSheet(sheet)} onDeleteCode={deleteNumCode}
        onClose={() => setDialog(null)} onApply={(r) => { applyFormat(r); setDialog(null); }} />}
      {dialog === 'goto' && <GotoDialog names={Object.keys(defs).sort((x, y) => x.localeCompare(y, 'vi'))} history={gotoHist} onClose={() => setDialog(null)} onGo={gotoRef} onSpecial={() => setDialog('gspecial')} />}
      {findDlg && <FindReplaceDialog tab={findDlg} opts={findOpts} onOpts={setFindOpts} repl={replText} onRepl={setReplText} replFmt={replFmt} onReplFmt={setReplFmt}
        onClose={() => { shareFind({ open: false }); setFindDlg(null); gridRef.current?.focus(); }} onNext={(back) => findNext(back)} onAll={findRows} onPick={(h) => jumpTo(h.si, h.r, h.c)} onSelectAll={selectRows}
        onReplace={replaceCur} onReplaceAll={replaceAll} fromCell={() => ({ ...(curCell?.s ?? {}) })}
        renderFormat={(v, done) => <FormatCellsDialog mode="style" title="Tìm định dạng" value={v} defFont={fontOfSheet(sheet)} theme={fileTheme} onClose={() => done(null)} onApply={(x) => done(x.style)} />} />}
      <input ref={shpImg} type="file" accept="image/*" hidden onChange={(e) => { const f = e.target.files?.[0]; e.target.value = ''; if (f) void readImage(f).then((src) => updShapes((sh) => (canType(sh) ? patchFill({ kind: 'img', src }) : null)), () => notify('Không đọc được ảnh này.')); }} />
      {shpDlg === 'grad' && shpHere() && (() => { const f = fillNow(picsSel().find((p) => canType(p.shape))?.shape ?? picsSel().find((p) => p.shape)!.shape!); return <ShapeGradDialog kinds={['h', 'v', 'up', 'down', 'center']} init={fillToGrad(f)} base={baseColor(f) || '#4472C4'} theme={shpAccents} onClose={() => setShpDlg(null)} onOk={(g) => { setShpDlg(null); updShapes((sh) => (canType(sh) ? patchFill(gradWith(fillNow(sh), g)) : null)); }} />; })()}
      {shpDlg === 'size' && shpHere() && (() => { const p = picsSel().find((q) => q.shape)!; return <ShapeSizeDialog w={cmStr(p.w)} h={cmStr(p.h)} rot={p.shape!.rot ?? 0} onClose={() => setShpDlg(null)} onOk={(w, h, rot) => { setShpDlg(null); updPics(picsSel().map((q) => q.id), (q) => ({ ...scaleTo(q, w * PX_CM, h * PX_CM), ...(q.shape ? { shape: { ...q.shape, rot: rot || undefined } } : {}) })); }} />; })()}
      <input ref={picInput} type="file" accept="image/*" hidden onChange={(e) => { const f = e.target.files?.[0]; if (f) insertPicture(f); e.target.value = ''; }} />
      <input ref={bgInput} type="file" accept="image/png,image/jpeg,image/gif,image/bmp,image/webp,image/svg+xml" hidden aria-label="Chọn ảnh nền" onChange={(e) => { const f = e.target.files?.[0]; if (f) setBackground(f); e.target.value = ''; }} />
      {dialog === 'spell' && <SpellDialog title={rawA(`${t18('Chính tả')} – ${sheet.name}`)!} onClose={() => setDialog(null)}
        segments={Object.entries(sheet.cells).filter(([, c]) => c.v && !c.v.startsWith('=') && /\p{L}/u.test(c.v)).sort(([a], [b]) => { const A = parseAddr(a)!, B = parseAddr(b)!; return A[0] - B[0] || A[1] - B[1]; }).map(([a, c]) => ({ id: a, text: c.v, label: 'Ô ' + a }))}
        onReplace={(id, m, to) => commit((b) => { const c = b[active].cells[id]; if (c) c.v = c.v.slice(0, m.start) + to + c.v.slice(m.end); return b; })} />}
      {dialog === 'sort' && <SortDialog cols={(() => { const x = dataRect(); return Array.from({ length: x.c1 - x.c0 + 1 }, (_, j) => ({ c: x.c0 + j, label: `Cột ${colName(x.c0 + j)}${hasHeader(x) && sheet.cells[addr(x.r0, x.c0 + j)]?.v ? ` (${sheet.cells[addr(x.r0, x.c0 + j)]!.v})` : ''}` })); })()} header={hasHeader(dataRect())} first={act[1]} onClose={() => setDialog(null)}
        onApply={(levels, head) => { const x = dataRect(); sortRows(levels, x, head); setDialog(null); notify(`Đã sắp xếp theo ${levels.map((l) => colName(l.col) + (l.desc ? ' ↓' : ' ↑')).join(', ')}.`); }} />}
      {cvDlg && <CustomViewsDialog views={cviews} onClose={() => setCvDlg(false)} onShow={showView} onAdd={addView} onDelete={(g) => { setCviews((vs) => vs.filter((v) => v.guid !== g)); setForceDirty(true); }} />}
      {cmtCard && !sheet.cells[cmtCard.a]?.note && (sheet.cells[cmtCard.a]?.cmt || cmtCard.pinned) && (
        <ThreadCard at={cmtCard.a} anchor={() => (gridRef.current?.querySelector(`td[data-a="${cmtCard.a}"]`) as HTMLElement | null)?.getBoundingClientRect() ?? null}
          thread={sheet.cells[cmtCard.a]?.cmt} ops={cmtOps(cmtCard.a)} focusReply={cmtCard.reply} pinned={cmtCard.pinned}
          onClose={() => setCmtCard(null)} onPin={() => setCmtCard((k) => (k && !k.pinned ? { ...k, pinned: true } : k))}
          onEnter={() => clearTimeout(cmtTimer.current)} onLeave={() => { if (!cmtCard.pinned) cmtHover(cmtCard.a, false); }} />
      )}
      {dialog === 'note' && <NoteDialog value={curCell?.note ?? ''} at={curAddr} onClose={() => setDialog(null)} onSave={(t) => { commit((b) => { const c = b[active].cells[curAddr] ?? { v: '' }; if (t) c.note = t; else delete c.note; b[active].cells[curAddr] = c; return b; }); setDialog(null); }} />}
      {cfDlg?.k === 'quick' && <CfQuickDialog kind={cfDlg.q} area={cfArea()} init={cfDlg.init} sel={`${r0},${c0},${r1},${c1}`} onPreview={setCfPreview} onClose={() => { setCfPreview(null); setCfDlg(null); }} onApply={(x) => { addCfRule(x); setCfDlg(null); }} />}
      {cfDlg?.k === 'rule' && <CfRuleDialog rule={cfDlg.rule} area={cfArea()} sel={`${r0},${c0},${r1},${c1}`} onClose={() => setCfDlg(null)} onApply={(x) => { addCfRule(x); setCfDlg(null); }} />}
      {tblDlg?.k === 'create' && <TableCreateDialog rect={tblDlg.rect} header={tblDlg.header} sel={`${r0},${c0},${r1},${c1}`} onClose={() => setTblDlg(null)} onApply={(x, h) => createTable(x, h, tblDlg.style)} />}
      {tblDlg?.k === 'resize' && <TableResizeDialog t={tblDlg.t} sel={`${r0},${c0},${r1},${c1}`} onClose={() => setTblDlg(null)} onApply={(x) => resizeTable(tblDlg.t, x)} />}
      {tblDlg?.k === 'dedup' && <DedupDialog rect={tblDlg.rect} header={tblDlg.header} fixedHeader={!!tblDlg.t} headOf={(c) => display(bookApi, active, addr(tblDlg.rect.r0, c), sheet.cells[addr(tblDlg.rect.r0, c)]?.s?.fmt).text} onClose={() => setTblDlg(null)} onApply={(cols, h) => dedupe(h ? tblDlg.rect : { ...tblDlg.rect }, cols, h, tblDlg.t)} />}
      {tblDlg?.k === 'convert' && (
        <Dialog title="Chuyển thành vùng dữ liệu" width={400} onClose={() => setTblDlg(null)} footer={<><button className="btn primary" autoFocus onClick={() => { convertToRange(tblDlg.t); setTblDlg(null); }}>Có</button><button className="btn" onClick={() => setTblDlg(null)}>Không</button></>}>
          <p>Bạn có muốn chuyển bảng “{raw(tblDlg.t.name)}” thành vùng dữ liệu thường không? Dữ liệu và màu của bảng được giữ, nút lọc và các tùy chọn bảng sẽ bỏ.</p>
        </Dialog>
      )}
      {cfDlg?.k === 'manage' && <CfManageDialog rules={sheet.cf ?? []} sel={selRect} onClose={() => setCfDlg(null)} onApply={(rules) => setSheet((s) => (s.cf = rules))} />}
      {dialog === 'fn' && <FnDialog cat={fnCat} setCat={setFnCat} onClose={() => setDialog(null)} onPick={(f) => { setDialog(null); setEditing(curAddr); setDraft(`=${f}(`); }} />}
      {olAsk === 'set' && <OutlineDialog above={!!sheet.olAbove} left={!!sheet.olLeft} onClose={() => setOlAsk(null)} onAuto={(a, l) => { setOlAsk(null); olSet(a, l, true); }} onApply={(a, l) => { setOlAsk(null); olSet(a, l); }} />}
      {(olAsk === 'group' || olAsk === 'ungroup') && <RowsColsDialog title={olAsk === 'group' ? 'Nhóm' : 'Bỏ nhóm'} onClose={() => setOlAsk(null)} onApply={(cols) => { const g = olAsk === 'group'; setOlAsk(null); if (cols) (g ? groupCols : ungroupCols)(); else (g ? groupRows : ungroupRows)(); gridRef.current?.focus(); }} />}
      {dialog === 'extlinks' && <ExtLinksDialog list={extRef.current.list} used={(n) => extFormulas().filter((f) => f.includes(`'[${n}]`)).length} onClose={() => setDialog(null)} onUpdate={(n) => void extUpdate(n)} onChange={(n) => void extUpdate(n, true)} onBreak={extBreak} />}
      {dialog === 'pspecial' && <PasteSpecialDialog has onClose={() => setDialog(null)} onApply={(o) => { setDialog(null); void pasteSpecial(o); }} />}
      {dialog === 'insclip' && <ShiftDialog kind="inscells" only title="Chèn ô đã chép" onClose={() => setDialog(null)} onApply={(m) => void insertCopied('cell', m as 'down' | 'right', insClip.current)} />}
      {dialog === 'gspecial' && <GoSpecialDialog onClose={() => setDialog(null)} onGo={(k, o) => goSpecial(k, o)} />}
      {dialog === 'names' && <NamesDialog defs={defs} cur={selRef()} sheets={book.map((x) => x.name)} onClose={() => setDialog(null)} onChange={setDefs} onGo={(n) => { setDialog(null); goRef(defs[n]); }} />}
      {dialog === 'defname' && <DefNameDialog init={selRef()} sheets={book.map((x) => x.name)} defs={defs} onClose={() => setDialog(null)} onSave={(n, ref) => { setDefs((d) => ({ ...d, [n]: ref })); setDialog(null); notify(`Đã đặt tên “${defUse(n)}” = ${ref}`); }} />}
      {bookDlg === 'protect' && <ProtectBookDialog onClose={() => setBookDlg(null)} onApply={applyBookProtect} />}
      {bookDlg === 'unprotect' && wbProt && <UnprotectDialog title="Bỏ bảo vệ sổ làm việc" prot={wbProt} onClose={() => setBookDlg(null)} onApply={() => { setBookDlg(null); setWbProt(null); setForceDirty(true); notify('Đã bỏ bảo vệ sổ làm việc.'); }} />}
      {bookDlg === 'ranges' && <AllowRangesDialog ranges={sheet.editRanges ?? []} sel={`${r0},${c0},${r1},${c1}`} onClose={() => setBookDlg(null)} onApply={applyEditRanges} />}
      {unlockDlg && <UnlockRangeDialog title={unlockDlg.range.title} check={unlockDlg.range} onClose={() => setUnlockDlg(null)} onApply={() => { unlockedRanges.current.add((book[unlockDlg.si]?.name ?? '') + '\u0000' + unlockDlg.range.title); const then = unlockDlg.then; setUnlockDlg(null); then(); }} />}
      {dtDlg && <DataTableDialog err={dtDlg.err} sel={`${r0},${c0},${r1},${c1}`} onClose={() => setDtDlg(null)} onOk={doDataTable} />}
      {scOn && <ScenarioDialog list={sheet.scen ?? []} shown={sheet.scenAt?.shown} sel={`${r0},${c0},${r1},${c1}`} sheetName={sheet.name} bookId={bookId} user={userName()} result={scResult()} prot={!!sheet.protected && !allows(sheet, 'scenarios')}
        value={(a) => { const v = sheet.cells[a]?.v ?? ''; return v.replace(/^'/, ''); }} label={scLabel} hasFormula={(a) => (sheet.cells[a]?.v ?? '').startsWith('=')}
        parse={(t) => { const e = parseEntry(t.trim()).v; if (!e.startsWith('=')) return e; try { return String(getValue(whatIf(bookApi, new Map([[`${active}!XFD1048576`, e]])), active, 'XFD1048576')); } catch { return e; } }}
        onClose={() => setScOn(false)} onChange={scSave} onShow={scShow} onSummary={scSummary} />}
      {gsDlg && <GoalSeekDialog init={gsDlg.init} err={gsDlg.err} sel={`${r0},${c0},${r1},${c1}`} onClose={() => setGsDlg(null)} onOk={doGoalSeek} />}
      {gsRes && <GoalSeekStatus {...gsRes} onOk={() => setGsRes(null)} onCancel={() => { setGsRes(null); revertLast(); }} />}
      {pvDialogs}
      {spkDialogs}
      {subDlg && <SubtotalDialog heads={subDlg.heads} init={subDlg.init} hasSubs={subDlg.hasSubs} onClose={() => setSubDlg(null)} onOk={(o) => doSubtotal(subDlg.x, o)} onRemove={() => removeSubtotals(subDlg.x)} />}
      {dialog === 'ttc' && <TextColsDialog values={ttcVals.current} onClose={() => setDialog(null)} onApply={(split, fmts) => {
        setDialog(null);
        const keep = fmts.map((f, i) => ({ f, i })).filter((x) => x.f !== 'skip'); let over = 0;
        commit((b) => { targets().forEach((si) => { for (let r = r0; r <= Math.min(r1, r0 + ttcVals.current.length - 1); r++) {
          const v = b[si].cells[addr(r, c0)]?.v ?? ''; if (!v || v.startsWith('=')) continue;
          const parts = split(v.startsWith("'") ? v.slice(1) : v);
          keep.forEach(({ f, i }, j) => {
            const a = addr(r, c0 + j), cur = b[si].cells[a], x = convertPart(parts[i] ?? '', f);
            if (j && cur?.v) over++;
            if (!x.v && !cur) return;
            const s = { ...(cur?.s ?? {}), ...(f === 'text' ? { fmt: 'text' } : x.fmt ? { fmt: x.fmt } : {}) };
            const n: Cell = { ...(cur ?? {}), v: x.v, ...(Object.keys(s).length ? { s } : {}) }; delete n.cv; b[si].cells[a] = n;
          });
        } }); return b; });
        notify(`Đã tách cột ${colName(c0)} thành ${keep.length} cột.${over ? ` Đã ghi đè ${over.toLocaleString('vi-VN')} ô có dữ liệu bên phải (Ctrl+Z để trả lại).` : ''}`);
      }} />}
      {dialog === 'valid' && <ValidDialog init={validOf(act[0], act[1])} range={((x: Rect) => (x.r0 === x.r1 && x.c0 === x.c1 ? addr(x.r0, x.c0) : `${addr(x.r0, x.c0)}:${addr(x.r1, x.c1)}`))(validRect.current ?? selRect)} sel={`${r0},${c0},${r1},${c1}`} onClose={() => { setDialog(null); if (validRect.current) selectRect(validRect.current); }} onApply={(v) => {
        setDialog(null);
        const area = validRect.current ?? selRect;
        setSheet((S) => setValid(S, area, v), false); selectRect(area);
        const nm = area.r0 === area.r1 && area.c0 === area.c1 ? addr(area.r0, area.c0) : `${addr(area.r0, area.c0)}:${addr(area.r1, area.c1)}`;
        notify(v ? `Đã đặt xác thực dữ liệu cho ${nm}.` : `Đã xóa xác thực dữ liệu của ${nm}.`);
      }} />}
      {vErr && <ValidErrorDialog v={vErr.v} onRetry={() => { setVErr(null); requestAnimationFrame(() => (document.querySelector('.doc-host.act .cell-edit, .doc-host.act textarea.fx-input') as HTMLTextAreaElement | null)?.select()); }}
        onAccept={() => { const g = vErr; setVErr(null); validSkip.current = true; finishEdit(...g.args); validSkip.current = false; }}
        onCancel={() => { setVErr(null); setEditing(null); setPoint(null); gridRef.current?.focus(); }} />}
      {dialog === 'link' && <LinkDialog sheets={book.map((x) => x.name)} cur={sheet.name} text={curCell?.v && !curCell.v.startsWith('=') ? curCell.v : ''} link={curCell?.link ?? ''} onClose={() => setDialog(null)} onApply={(text, link) => {
        setDialog(null);
        commit((b) => { targets().forEach((si) => { const c = b[si].cells[curAddr] ?? { v: '' }; if (text) c.v = text; if (link) c.link = link; else delete c.link; b[si].cells[curAddr] = c; }); return b; });
      }} />}
      {smart && <SmartDialog look={shpLook()} edit={smart.sh} onClose={() => setSmart(null)} onOk={putSmart} />}
      {shot && <ScreenshotPanel at={shot} onClose={() => setShot(null)} onShot={(u, n) => void insertShot(u, n)} />}
      {dialog === 'chart' && <ChartDialog init={chartEdit !== null ? sheet.charts?.[chartEdit]?.spec : (chartInit.current = specFromSel())} edit={chartEdit !== null} pivot={chartEdit !== null && !!pivotOf(book, sheet.charts![chartEdit])} theme={[]} onClose={() => setDialog(null)} onDone={(spec) => {
        setDialog(null);
        // sửa số liệu trong hộp thoại → bỏ liên kết vùng nguồn và XML gốc; chỉ đổi kiểu/tiêu đề → giữ liên kết
        if (chartEdit !== null) setSheet((S) => { const old = S.charts![chartEdit]; S.charts![chartEdit] = old.pivot ? { ...old, spec: { ...spec, cats: old.spec.cats, series: old.spec.series } } : { spec, x: old.x, y: old.y, refs: sameData(old.spec, spec) ? old.refs : undefined }; }, false);
        else { let x = 40; for (let c = 0; c <= c1 + 1; c++) x += colW(c); const refs = chartInit.current && sameData(chartInit.current, spec) ? selRefs.current : undefined; setSheet((S) => (S.charts = [...(S.charts ?? []), { spec, x, y: 24 + r0 * RH, refs }]), false); setSelChart(sheet.charts?.length ?? 0); notify('Đã chèn biểu đồ: kéo để di chuyển, bấm đúp để sửa, Delete để xóa.'); }
      }} />}
      {editing && (acList.length > 0 || fnTipDef) && (() => {
        const el = edRef.current; const b = el?.getBoundingClientRect();
        if (!b) return null;
        const pos: CSSProperties = { left: Math.max(4, Math.min(b.left, window.innerWidth - 380)), top: b.bottom + 2 };
        if (acList.length && acPre) return (
          <div className="fn-ac" style={pos} role="listbox" onMouseDown={(e) => e.preventDefault()}>
            {acList.map((it, i) => (
              <div key={it.name} role="option" aria-selected={i === acSel} className={'fn-ac-it' + (i === acSel ? ' on' : '')} onMouseEnter={() => setAcSel(i)} onClick={() => acceptAc(i)} onDoubleClick={() => acceptAc(i)}>
                <span className="fn-ac-ic">{it.kind === 'fn' ? 'ƒ' : '▦'}</span>{it.name}
              </div>
            ))}
            {acList[acSel] && <div className="fn-ac-desc">{acList[acSel].desc}<span className="muted"> · Tab để chọn</span></div>}
          </div>
        );
        if (!fnTipDef || !fnTip) return null;
        const sp = syntaxParts(t18(fnTipDef[2])); const bi = paramIndex(sp.params, fnTip.arg);
        return (
          <div className="fn-tip" style={pos} onMouseDown={(e) => e.preventDefault()}>
            <b className="fn-tip-name" title={fnTipDef[3]}>{sp.name}</b>(
            {sp.params.map((x, i) => <span key={i}>{i > 0 && ', '}<span className={i === bi ? 'on' : ''}>{x}</span></span>)})
          </div>
        );
      })()}
      {vpop && <PopupMenu x={vpop.x} y={vpop.y} minWidth={140} items={vpop.list.map((v) => ({ label: v, checked: (curCell?.v ?? '') === v, onClick: () => { setCell(curAddr, v); gridRef.current?.focus(); } }))} onClose={() => setVpop(null)} />}
    </>
  );
}

const FILTER_OPS: [string, string][] = [['=', 'Bằng'], ['<>', 'Khác'], ['>', 'Lớn hơn, sau ngày'], ['>=', 'Lớn hơn hoặc bằng'], ['<', 'Nhỏ hơn, trước ngày'], ['<=', 'Nhỏ hơn hoặc bằng'], ['trong', 'Trong khoảng'], ['chua', 'Chứa'], ['kchua', 'Không chứa'], ['dau', 'Bắt đầu bằng'], ['cuoi', 'Kết thúc bằng']];
/** giá trị đang hiện v có thỏa điều kiện lọc không (số, ngày, phần trăm viết kiểu Việt Nam; còn lại so theo chữ) */
function filterCond(op: string, v: string, a: string, b: string): boolean {
  const n = (t: string) => { try { const x = getValue({ names: [''], raw: (_s, q) => (q === 'A1' ? `=VALUE("${t.replace(/"/g, '""')}")` : '') }, 0, 'A1'); return typeof x === 'number' ? x : NaN; } catch { return NaN; } };
  const V = v.trim().toLowerCase(), A = a.trim().toLowerCase();
  if (op === 'chua') return V.includes(A); if (op === 'kchua') return !V.includes(A); if (op === 'dau') return V.startsWith(A); if (op === 'cuoi') return V.endsWith(A);
  const x = n(v), y = n(a), num = !isNaN(x) && !isNaN(y), c = num ? x - y : V.localeCompare(A, 'vi');
  if (op === '=') return num ? c === 0 : V === A; if (op === '<>') return num ? c !== 0 : V !== A;
  if (!V || isNaN(x) !== isNaN(y)) return false; // so lớn nhỏ: chữ và số không lẫn nhau, ô trống không tính
  if (op === '>') return c > 0; if (op === '>=') return c >= 0; if (op === '<') return c < 0; if (op === '<=') return c <= 0;
  const z = n(b); return isNaN(z) === isNaN(x) && c >= 0 && (num ? x <= z : V.localeCompare(b.trim().toLowerCase(), 'vi') <= 0);
}

/** số giá trị tối đa trong danh sách Chọn từ danh sách thả xuống */
const PICK_MAX = 2000;
/** giá trị bị ẩn của từng cột đang lọc, dạng tập hợp: lọc một giá trị trên cột hàng chục nghìn giá trị khác nhau thì danh sách ẩn cũng dài chừng ấy */
const hideSets = (f: NonNullable<SheetData['filter']>): [number, Set<string>][] => Object.entries(f.hide).filter(([, v]) => v?.length).map(([c, v]) => [+c, new Set(v)]);
function FilterPopup(p: { x: number; y: number; values: string[]; num?: boolean; hidden: string[]; onClose: () => void; onSort: (desc: boolean) => void; onApply: (hide: string[]) => void }) {
  const [hide, setHide] = useState<string[]>(p.hidden);
  const [q, setQ] = useState(''), [off, setOff] = useState<string[]>([]);
  const [op, setOp] = useState(''), [v1, setV1] = useState(''), [v2, setV2] = useState('');
  const ref = useRef<HTMLDivElement>(null);
  const closeRef = useRef(p.onClose);
  closeRef.current = p.onClose;
  useEffect(() => {
    const d = (e: MouseEvent) => { if (ref.current && !ref.current.contains(e.target as Node)) closeRef.current(); };
    const k = (e: KeyboardEvent) => { if (e.key === 'Escape') closeRef.current(); };
    window.addEventListener('mousedown', d, true);
    window.addEventListener('keydown', k, true);
    return () => { window.removeEventListener('mousedown', d, true); window.removeEventListener('keydown', k, true); };
  }, []);
  // đang tìm: chỉ các kết quả tìm được tích mới còn hiện sau khi bấm OK; có điều kiện: giá trị không thỏa bị ẩn
  const shown = q ? p.values.filter((v) => v.toLowerCase().includes(q.toLowerCase())) : p.values, seen = new Set(q ? shown : []), out = new Set(q ? off : hide);
  const two = op === 'trong', cond = !!op && !!v1.trim() && (!two || !!v2.trim());
  const apply = () => p.onApply(cond ? p.values.filter((v) => !filterCond(op, v, v1, v2)) : q ? p.values.filter((v) => !seen.has(v) || out.has(v)) : hide);
  const mark = (v: string, on: boolean) => (q ? setOff : setHide)((h) => (on ? h.filter((x) => x !== v) : [...h, v]));
  const LIM = 2000;
  return (
    <div ref={ref} className="pop-menu flt-pop" style={{ left: p.x, top: p.y }}>
      <button className="pm-item" onClick={() => p.onSort(false)}><ArrowDownAZ size={14} /> {p.num ? 'Sắp xếp nhỏ → lớn' : 'Sắp xếp A → Z'}</button>
      <button className="pm-item" onClick={() => p.onSort(true)}><ArrowUpZA size={14} /> {p.num ? 'Sắp xếp lớn → nhỏ' : 'Sắp xếp Z → A'}</button>
      <div className="pm-sep" />
      <div className="flt-cond">
        <select aria-label="Điều kiện lọc" value={op} onChange={(e) => setOp(e.target.value)}><option value="">Lọc theo điều kiện…</option>{FILTER_OPS.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select>
        {op && <input aria-label="Giá trị điều kiện" autoFocus value={v1} onChange={(e) => setV1(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && cond && apply()} />}
        {two && <input aria-label="Đến giá trị" value={v2} onChange={(e) => setV2(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && cond && apply()} />}
      </div>
      <input className="flt-search" placeholder="Tìm kiếm" value={q} onChange={(e) => { setQ(e.target.value); setOff([]); setOp(''); }} onKeyDown={(e) => { if (e.key === 'Enter' && shown.length) apply(); }} />
      <div className="flt-list">
        <label><input type="checkbox" checked={!shown.some((v) => out.has(v))} onChange={(e) => (q ? setOff : setHide)(e.target.checked ? [] : [...shown])} /> (Chọn tất cả{q ? ' kết quả tìm' : ''})</label>
        {shown.slice(0, LIM).map((v) => (
          <label key={v}><input type="checkbox" checked={!out.has(v)} onChange={(e) => mark(v, e.target.checked)} /> {v || '(Trống)'}</label>
        ))}
        {shown.length > LIM && <div className="muted small">Còn {(shown.length - LIM).toLocaleString('vi-VN')} giá trị. Gõ vào ô tìm kiếm để thu hẹp.</div>}
      </div>
      <div className="flt-foot"><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!!q && !cond && !shown.length} onClick={apply}>OK</button></div>
    </div>
  );
}

function NoteDialog(p: { value: string; at: string; onClose: () => void; onSave: (t: string) => void }) {
  const [t, setT] = useState(p.value);
  return (
    <Dialog title={`Ghi chú ô ${p.at}`} onClose={p.onClose} width={380} footer={<><button className="btn" onClick={() => p.onSave('')}>Xóa ghi chú</button><button className="btn primary" onClick={() => p.onSave(t)}>Lưu</button></>}>
      <textarea autoFocus value={t} onChange={(e) => setT(e.target.value)} style={{ width: '100%', minHeight: 90 }} />
    </Dialog>
  );
}

function FnDialog(p: { cat: string; setCat: (c: string) => void; onClose: () => void; onPick: (f: string) => void }) {
  const [q, setQ] = useState('');
  const list = FN_CATALOG.filter((f) => (p.cat === 'Tất cả' || f[1] === p.cat) && (!q || (f[0] + ' ' + f[3]).toLowerCase().includes(q.toLowerCase())));
  const [pick, setPick] = useState<string>(list[0]?.[0] ?? 'SUM');
  const cur = FN_CATALOG.find((f) => f[0] === pick) ?? list[0];
  return (
    <Dialog title="Chèn hàm" onClose={p.onClose} width={560} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!cur} onClick={() => cur && p.onPick(cur[0])}>OK</button></>}>
      <div className="form-grid">
        <label className="field">Tìm hàm<input autoFocus value={q} placeholder="vd: tổng có điều kiện, ngày làm việc, trả góp" onChange={(e) => { setQ(e.target.value); p.setCat('Tất cả'); }} /></label>
        <label className="field">Nhóm<select value={p.cat} onChange={(e) => p.setCat(e.target.value)}>{['Tất cả', ...FN_CATS].map((c) => <option key={c}>{c}</option>)}</select></label>
      </div>
      <div className="fn-pick">
        {list.map(([n, c, , d]) => <button key={n} className={pick === n ? 'on' : ''} onClick={() => setPick(n)} onDoubleClick={() => p.onPick(n)}><b>{n}</b><span className="muted">{c} · {d}</span></button>)}
        {!list.length && <div className="muted small">Không có hàm phù hợp.</div>}
      </div>
      {cur && <div className="fn-help"><code>{cur[2]}</code><div>{cur[3]}.</div></div>}
    </Dialog>
  );
}

function PasteSpecialDialog(p: { has: boolean; onClose: () => void; onApply: (o: PSpec) => void }) {
  const [what, setWhat] = useState<PasteWhat>('all');
  const [op, setOp] = useState<PasteOp>('none');
  const [skip, setSkip] = useState(false);
  const [tr, setTr] = useState(false);
  return (
    <Dialog title="Dán đặc biệt" onClose={p.onClose} width={460} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!p.has} onClick={() => p.onApply({ what, op, skipBlanks: skip, transpose: tr })}>OK</button></>}>
      {!p.has && <div className="group-note">Chưa có vùng sao chép: chọn vùng và nhấn Ctrl+C trước.</div>}
      <div className="ps-grid">
        <fieldset><legend>Dán</legend>
          {([['all', 'Tất cả'], ['formulas', 'Công thức'], ['values', 'Giá trị'], ['formats', 'Định dạng'], ['notes', 'Nhận xét và ghi chú'], ['valid', 'Xác thực dữ liệu'], ['noborder', 'Tất cả trừ viền'], ['widths', 'Độ rộng cột'], ['fnum', 'Công thức và định dạng số'], ['vnum', 'Giá trị và định dạng số'], ['link', 'Liên kết tới ô nguồn']] as const).map(([k, l]) => <label key={k} className="check"><input type="radio" name="psw" checked={what === k} onChange={() => setWhat(k)} /> {l}</label>)}
        </fieldset>
        <fieldset><legend>Phép tính</legend>
          {([['none', 'Không'], ['add', 'Cộng'], ['sub', 'Trừ'], ['mul', 'Nhân'], ['div', 'Chia']] as const).map(([k, l]) => <label key={k} className="check"><input type="radio" name="pso" checked={op === k} onChange={() => setOp(k)} /> {l}</label>)}
        </fieldset>
      </div>
      <div className="form-grid">
        <label className="check"><input type="checkbox" checked={skip} onChange={(e) => setSkip(e.target.checked)} /> Bỏ qua ô trống</label>
        <label className="check"><input type="checkbox" checked={tr} onChange={(e) => setTr(e.target.checked)} /> Chuyển vị (hàng ↔ cột)</label>
      </div>
    </Dialog>
  );
}


function NamesDialog(p: { defs: Record<string, string>; cur: string; sheets: string[]; onClose: () => void; onChange: (d: Record<string, string>) => void; onGo: (n: string) => void }) {
  const [sel, setSel] = useState<string | null>(Object.keys(p.defs)[0] ?? null);
  const [nn, setNn] = useState(''), [sc, setSc] = useState('');
  const names = Object.keys(p.defs).sort((a, b) => a.localeCompare(b, 'vi'));
  const add = () => { const n = nn.trim(); if (!/^[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*$/.test(n) || /^[A-Za-z]{1,3}\d+$/.test(n)) return notify('Tên không hợp lệ.'); const k = (sc ? sc + '!' : '') + n; if (hasDef(p.defs, k)) return notify('Tên này đã có. Chọn tên khác hoặc sửa tham chiếu của tên đó.'); p.onChange({ ...p.defs, [k]: p.cur }); setSel(k); setNn(''); };
  return (
    <Dialog title="Quản lý tên" onClose={p.onClose} width={600} footer={<button className="btn primary" onClick={p.onClose}>Đóng</button>}>
      <table className="nm-table">
        <thead><tr><th>Tên</th><th>Phạm vi</th><th>Tham chiếu tới</th><th /></tr></thead>
        <tbody>
          {names.map((n) => (
            <tr key={n} className={sel === n ? 'on' : ''} onClick={() => setSel(n)}>
              <td><b>{raw(n.slice(n.lastIndexOf('!') + 1))}</b></td>
              <td>{n.includes('!') ? raw(n.slice(0, n.lastIndexOf('!'))) : 'Sổ làm việc'}</td>
              <td><input value={p.defs[n]} onChange={(e) => p.onChange({ ...p.defs, [n]: e.target.value })} /></td>
              <td className="nm-act"><button className="link-btn" onClick={() => p.onGo(n)}>Đi tới</button><button className="link-btn" onClick={() => { const d = { ...p.defs }; delete d[n]; p.onChange(d); }}>Xóa</button></td>
            </tr>
          ))}
          {!names.length && <tr><td colSpan={4} className="muted">Chưa có tên nào.</td></tr>}
        </tbody>
      </table>
      <div className="form-grid">
        <label className="field">Tên mới cho vùng đang chọn ({p.cur})<input value={nn} placeholder="vd: Ty_gia" onChange={(e) => setNn(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && add()} /></label>
        <ScopeField sheets={p.sheets} value={sc} onChange={setSc} />
        <button className="btn" onClick={add} style={{ alignSelf: 'end' }}>Thêm</button>
      </div>
      <div className="muted small">Mẹo: gõ tên vào Ô tên (bên trái thanh công thức) rồi Enter để đặt tên nhanh; dùng tên trong công thức như =SUM(Don_gia).</div>
    </Dialog>
  );
}

const hasDef = (d: Record<string, string>, k: string) => Object.keys(d).some((x) => x.toLowerCase() === k.toLowerCase());
/** Phạm vi của tên: cả sổ hoặc riêng một trang tính */
function ScopeField(p: { sheets: string[]; value: string; onChange: (v: string) => void }) {
  return <label className="field">Phạm vi<select value={p.value} onChange={(e) => p.onChange(e.target.value)}><option value="">Sổ làm việc</option>{p.sheets.map((s) => <option key={s} value={s}>{s}</option>)}</select></label>;
}

function DefNameDialog(p: { init: string; sheets: string[]; defs: Record<string, string>; onClose: () => void; onSave: (n: string, ref: string) => void }) {
  const [n, setN] = useState('');
  const [ref, setRef] = useState(p.init), [sc, setSc] = useState('');
  const ok = () => { const t = n.trim(); if (!/^[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*$/.test(t) || /^[A-Za-z]{1,3}\d+$/.test(t)) return notify('Tên phải bắt đầu bằng chữ hoặc _, không có khoảng trắng và không trùng địa chỉ ô.'); const k = (sc ? sc + '!' : '') + t; if (hasDef(p.defs, k)) return notify('Tên này đã có. Đặt tên khác, hoặc sửa trong Quản lý tên.'); p.onSave(k, ref); };
  return (
    <Dialog title="Định nghĩa tên" onClose={p.onClose} width={420} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={ok}>OK</button></>}>
      <label className="field">Tên<input autoFocus value={n} placeholder="vd: Don_gia" onChange={(e) => setN(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && ok()} /></label>
      <ScopeField sheets={p.sheets} value={sc} onChange={setSc} />
      <label className="field">Tham chiếu tới<input value={ref} onChange={(e) => setRef(e.target.value)} /></label>
    </Dialog>
  );
}

function LinkDialog(p: { sheets: string[]; cur: string; text: string; link: string; onClose: () => void; onApply: (text: string, link: string) => void }) {
  const internal = !!p.link && !/^(https?:|mailto:)/i.test(p.link);
  const [kind, setKind] = useState<'web' | 'place'>(internal ? 'place' : 'web');
  const [url, setUrl] = useState(internal ? '' : p.link);
  const [sh, setSh] = useState(internal ? p.link.replace(/^#/, '').split('!')[0].replace(/^'|'$/g, '') : p.cur);
  const [cell, setCell] = useState(internal ? p.link.split('!')[1] ?? 'A1' : 'A1');
  const [text, setText] = useState(p.text);
  const link = kind === 'web' ? url.trim() : `'${sh}'!${cell.toUpperCase()}`;
  return (
    <Dialog title="Chèn liên kết" onClose={p.onClose} width={460} footer={<><button className="btn" onClick={() => p.onApply(text, '')}>Gỡ liên kết</button><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(text, link)}>OK</button></>}>
      <div className="seg"><button className={kind === 'web' ? 'on' : ''} onClick={() => setKind('web')}>Trang web, email</button><button className={kind === 'place' ? 'on' : ''} onClick={() => setKind('place')}>Vị trí trong sổ</button></div>
      <label className="field">Văn bản hiển thị<input value={text} onChange={(e) => setText(e.target.value)} /></label>
      {kind === 'web' ? <label className="field">Địa chỉ<input autoFocus value={url} placeholder="https://… hoặc mailto:…" onChange={(e) => setUrl(e.target.value)} /></label> : (
        <div className="form-grid">
          <label className="field">Trang tính<select value={sh} onChange={(e) => setSh(e.target.value)}>{p.sheets.map((x) => <option key={x}>{x}</option>)}</select></label>
          <label className="field">Ô<input value={cell} onChange={(e) => setCell(e.target.value)} /></label>
        </div>
      )}
      <div className="muted small">Ctrl+bấm vào ô để mở liên kết.</div>
    </Dialog>
  );
}


/** Độ rộng cột (số ký tự, 0–255) / Chiều cao hàng (điểm, 0–409) / Độ rộng chuẩn – đơn vị như Excel; lưu ở dạng điểm ảnh */
function SizeDialog({ kind, value, count, def, mdw = 7, onClose, onApply }: { mdw?: number; kind: 'colw' | 'rowh' | 'stdw'; value: number; count: number; def?: number; onClose: () => void; onApply: (px: number) => void }) {
  const row = kind === 'rowh';
  const toU = (px: number) => (row ? px2pt(px) : px2w(px, mdw)), toPx = (u: number) => (row ? pt2px(u) : u > 0 ? w2px(u, mdw) : 0);
  const [v, setV] = useState(String(toU(value)));
  const max = row ? 409 : 255;
  const n = Number(v.replace(',', '.'));
  const bad = !Number.isFinite(n) || n < 0 || n > max;
  const ok = () => { if (!bad) onApply(toPx(n)); };
  const title = kind === 'stdw' ? 'Độ rộng chuẩn' : row ? 'Chiều cao hàng' : 'Độ rộng cột';
  return (
    <Dialog title={title} width={320} onClose={onClose}
      footer={<><button className="btn primary" disabled={bad} onClick={ok}>OK</button><button className="btn" onClick={onClose}>Hủy</button></>}>
      <label className="field">{kind === 'stdw' ? 'Độ rộng cột chuẩn (số ký tự)' : row ? 'Chiều cao hàng (điểm)' : 'Độ rộng cột (số ký tự)'}
        <input autoFocus aria-label={title} inputMode="decimal" value={v} onFocus={(e) => e.target.select()} onChange={(e) => setV(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && ok()} />
      </label>
      {bad ? <div className="err-text" role="alert">Nhập số từ 0 đến {max}.</div>
        : <div className="muted">{kind === 'stdw' ? 'Áp dụng cho mọi cột chưa đặt độ rộng riêng.' : `Áp dụng cho ${count} ${row ? 'hàng' : 'cột'} đang chọn; nhập 0 để ẩn.`} = {toPx(n)} điểm ảnh{def ? ` (mặc định ${toU(def)})` : ''}.</div>}
    </Dialog>
  );
}

function NameDialog({ title, label, value, onClose, onApply }: { title: string; label: string; value: string; onClose: () => void; onApply: (v: string) => void }) {
  const [v, setV] = useState(value);
  return (
    <Dialog title={title} width={340} onClose={onClose} footer={<><button className="btn primary" onClick={() => onApply(v)}>OK</button><button className="btn" onClick={onClose}>Hủy</button></>}>
      <label className="field">{label}<input autoFocus value={v} maxLength={31} onFocus={(e) => e.target.select()} onChange={(e) => setV(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && onApply(v)} /></label>
      <div className="muted">Tối đa 31 ký tự, không dùng : \\ / ? * [ ]</div>
    </Dialog>
  );
}

function MoveSheetDialog({ book, active, onClose, onApply }: { book: SheetData[]; active: number; onClose: () => void; onApply: (to: number, copy: boolean) => void }) {
  const [to, setTo] = useState(book.length);
  const [copy, setCopy] = useState(false);
  return (
    <Dialog title="Di chuyển hoặc sao chép" width={360} onClose={onClose} footer={<><button className="btn primary" onClick={() => onApply(to, copy)}>OK</button><button className="btn" onClick={onClose}>Hủy</button></>}>
      <div className="field">Đặt trước trang tính
        <div className="list-box">
          {book.map((x, i) => <button key={x.name} className={'list-item' + (to === i ? ' on' : '')} disabled={i === active && !copy} onClick={() => setTo(i)}>{raw(x.name)}{i === active ? ' (hiện tại)' : ''}</button>)}
          <button className={'list-item' + (to === book.length ? ' on' : '')} onClick={() => setTo(book.length)}>(chuyển đến cuối)</button>
        </div>
      </div>
      <label className="check"><input type="checkbox" checked={copy} onChange={(e) => setCopy(e.target.checked)} /> Tạo bản sao</label>
    </Dialog>
  );
}

/** Hộp thoại Chèn / Xóa (như Excel); mặc định dịch theo hình vùng chọn: vùng cao hơn rộng → dịch ngang, còn lại dịch dọc */
function ShiftDialog({ kind, tall, only, title, onClose, onApply }: { kind: 'inscells' | 'delcells'; tall?: boolean; /** chỉ hỏi hướng dịch ô */ only?: boolean; title?: string; onClose: () => void; onApply: (m: 'down' | 'right' | 'up' | 'left' | 'row' | 'col') => void }) {
  const ins = kind === 'inscells';
  const [m, setM] = useState<'down' | 'right' | 'up' | 'left' | 'row' | 'col'>(ins ? (tall ? 'right' : 'down') : (tall ? 'left' : 'up'));
  const opts: [typeof m, string][] = ins
    ? [['right', 'Dịch ô sang phải'], ['down', 'Dịch ô xuống dưới'], ['row', 'Cả hàng'], ['col', 'Cả cột']]
    : [['left', 'Dịch ô sang trái'], ['up', 'Dịch ô lên trên'], ['row', 'Cả hàng'], ['col', 'Cả cột']];
  if (only) opts.length = 2;
  return (
    <Dialog title={title ?? (ins ? 'Chèn' : 'Xóa')} width={300} onClose={onClose} footer={<><button className="btn primary" onClick={() => onApply(m)}>OK</button><button className="btn" onClick={onClose}>Hủy</button></>}>
      {opts.map(([k, l]) => <label key={k} className="field inline"><input type="radio" checked={m === k} onChange={() => setM(k)} />{l}</label>)}
    </Dialog>
  );
}


/* ---------- hộp thoại Sắp xếp tùy chỉnh nhiều cấp ---------- */
function SortDialog(p: { cols: { c: number; label: string }[]; header: boolean; first: number; onClose: () => void; onApply: (levels: { col: number; desc: boolean }[], header: boolean) => void }) {
  const firstCol = p.cols.some((x) => x.c === p.first) ? p.first : p.cols[0]?.c ?? 0;
  const [levels, setLevels] = useState<{ col: number; desc: boolean }[]>([{ col: firstCol, desc: false }]);
  const [head, setHead] = useState(p.header);
  const set = (i: number, patch: Partial<{ col: number; desc: boolean }>) => setLevels((ls) => ls.map((l, k) => (k === i ? { ...l, ...patch } : l)));
  return (
    <Dialog title="Sắp xếp" width={560} onClose={p.onClose} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(levels, head)}>Sắp xếp</button></>}>
      <div className="sort-levels">
        {levels.map((l, i) => (
          <div key={i} className="sort-row">
            <span className="muted">{i === 0 ? 'Sắp xếp theo' : 'Rồi theo'}</span>
            <select value={l.col} onChange={(e) => set(i, { col: +e.target.value })}>{p.cols.map((c) => <option key={c.c} value={c.c}>{c.label}</option>)}</select>
            <select value={l.desc ? 'za' : 'az'} onChange={(e) => set(i, { desc: e.target.value === 'za' })}><option value="az">A → Z / nhỏ → lớn</option><option value="za">Z → A / lớn → nhỏ</option></select>
            <button className="icon-btn" title="Xóa cấp" disabled={levels.length === 1} onClick={() => setLevels((ls) => ls.filter((_, k) => k !== i))}><Trash2 size={14} /></button>
          </div>
        ))}
      </div>
      <div className="row" style={{ gap: 12, marginTop: 10 }}>
        <button className="btn" disabled={levels.length >= 4} onClick={() => setLevels((ls) => [...ls, { col: p.cols.find((c) => !ls.some((x) => x.col === c.c))?.c ?? p.cols[0].c, desc: false }])}><Plus size={14} /> Thêm cấp</button>
        <label className="check"><input type="checkbox" checked={head} onChange={(e) => setHead(e.target.checked)} /> Dữ liệu có hàng tiêu đề</label>
      </div>
      <p className="muted" style={{ marginTop: 8 }}>Ô trống luôn xếp cuối; chữ so sánh theo tiếng Việt, số so sánh theo giá trị.</p>
    </Dialog>
  );
}
/** Một trang của chế độ Bố cục trang: chỉ dựng nội dung khi ở gần khung nhìn (bảng 20.000 hàng là 870 trang, dựng hết một lúc đứng 9 giây trên bản Mac) */
function NearPage({ first, w, h, render }: { first: boolean; w: number; h: number; render: () => ReactNode }) {
  const ref = useRef<HTMLDivElement>(null);
  const [near, setNear] = useState(first);
  useEffect(() => {
    const el = ref.current; if (!el || typeof IntersectionObserver === 'undefined') { setNear(true); return; }
    const io = new IntersectionObserver((es) => setNear(es[es.length - 1].isIntersecting), { root: el.closest('.sheet-scroll'), rootMargin: '1600px 0px' });
    io.observe(el); return () => io.disconnect();
  }, []);
  return <div ref={ref} className="sheet-page sp-paper" style={{ width: `${w}mm`, height: `${h}mm` }}>{near || first ? render() : null}</div>;
}
