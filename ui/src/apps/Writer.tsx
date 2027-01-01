import { raw, rawA } from '../i18n/raw';
import { progPart, withProgress } from '../shell/save-progress';
import { pick, t as t18 } from '../i18n/core';
import { ViewKeep, ViewNote, showSelection } from './writer/view-keep';
import { pasteInTx, txOf } from './writer/box-clip';
import { readClipboard } from '../shell/clipboard';
import { ReadPager } from './writer/read-pager';
import { setUserName, useDocProps, userName } from '../shell/docprops';
import { currentFormFactor, fitZoom, selCellAt, useFormFactor } from '../shell/formfactor';
import { StockImagesDialog, type StockItem } from '../shell/stock-images';
import { compareModels } from './writer/compare';
import { CompareDialog, type CmpChoice } from './writer/compare-dialog';
import { Fragment, memo, useCallback, useContext, useEffect, useLayoutEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { createPortal, flushSync } from 'react-dom';
import { hasMarks, liftMarks, markRanges, repaintMarks, reveal, type MirCell } from './writer/mirror';
import { lazyPages, pageCutter, scaleOf, slicePages, type PageBox } from '../shell/page-slices';
import { cleanPastedHtml, fitPastedTables, pastedBody, textToHtml, isOfficeHtml } from './writer/paste';
import { installListGrip, listLevel } from './writer/list-grip';
import { NavPages } from './writer/nav-pages';
import { headInView, markNav, pageInView } from './writer/nav-follow';
import {
  Settings2, ClipboardPaste, Scissors, Copy, Paintbrush, Bold, Italic, Underline, Strikethrough, Subscript, Superscript,
  Highlighter, Baseline, List, ListOrdered, ListTree, ListRestart, ListEnd, ListX, IndentIncrease, IndentDecrease, AlignLeft, AlignCenter,
  AlignRight, AlignJustify, Pilcrow, Search, Replace, MousePointer2, Table, Image, Shapes, ChartColumn, Link,
  Bookmark, FileText, Files, LetterText, PanelTop, PanelBottom, Hash, Type, Omega, Sigma, Save, PencilLine, Library, BookPlus, RefreshCw, Quote, Eraser, CaseSensitive, Frame,
  RectangleHorizontal, Circle, ArrowRight, Columns2, Columns3, Ruler, Grid3x3, PanelLeft, BookOpen, Globe, Printer,
  ArrowDownUp, PanelsLeftRight, MessageSquarePlus, MessageSquareX, Trash2, Check, CheckCheck, XCircle, X, GitCompare, Lock, SpellCheck, SpellCheck2, UserPen, ListChecks, Eye, Palette,
  PaintBucket, LayoutTemplate, Rows2, Rows3, BetweenHorizontalStart, BetweenVerticalStart, Sparkles, ScanLine,
  CalendarDays, Mail, FileStack, ZoomIn, ChevronLeft, ChevronRight, ChevronUp, ChevronDown, SeparatorHorizontal, Stamp, SquareDashed,
  Focus, PanelRight, ArrowUpDown, AArrowUp, AArrowDown, Merge, Split, Table2, Accessibility, BookA, AlignVerticalSpaceAround, WrapText,
  RemoveFormatting, Users, UserLock, LockOpen, ShieldCheck, Move, Maximize, Square, SquareCheck, BringToFront, SendToBack, Group, Ungroup, RotateCw, Layers, LayoutGrid, AlignCenterHorizontal, Scaling, TextWrap, FileSearch, MessageSquareCheck, MessageSquareText, SlidersHorizontal,
  Box, Camera, Smile, Workflow, FilePlus2, Link2, Link2Off, Heading, Star, Pencil, TextSelect, EyeOff, BetweenHorizontalEnd, BetweenVerticalEnd, Home as HomeIc, Phone, MapPin, Clock, CircleCheck, TriangleAlert, Info, Lightbulb, Target, Award, Briefcase, Building2, Calendar, Flag, Heart, Leaf, Shield, TrendingUp, Users as UsersIc, Zap, Settings,
  BookUser, IdCard, MessageSquareQuote, Braces, ScanEye, ChevronFirst, ChevronLast, UserSearch, FileCheck2, MailCheck, FilePen, UserPlus, FolderOpen,
  PenLine, Droplet, WandSparkles } from 'lucide-react';
import { ScrollPages } from '../shell/page-slider';
import { FocusExit } from '../shell/focus-read';
import type { ShellProps } from '../shell/Shell';
import { PaneShell, SplitHost, SplitShell, SplitView, keepSplitDir, savedSplitDir, type SplitActs, type SplitDir } from './writer/split-pane';
import { APPS, big, ic, sel, sm, stack, type Cmd, type Tab } from '../shell/types';
import { symSpan } from '../shell/dingbats';
import { Dialog, SymbolDialog, VisualSelect, askChoice, notify, soon } from '../shell/ui';
import { placeFrames } from './writer/frame';
import { installCaret } from './writer/caret';
import { allStyles, applyStyle, autoLive, frameStyles, effective, isBuiltinId, stampSnTabs, stampStyleNums, styleNumStart, styleNumOf, setStyleNumLevel, blocksWithStyle, changedKeys, defFromBlock, directSeen, foldDirect, inheritChange, inspectBlock, freshName, keyCombo, kindOf, makeStyleId, parentOf, markCharStyle, refreshStyled, saveTemplateStyle, styleCss, styleMarker, styleOfEl, templateStyles, unwrapBare, type DirectSeen, type StyleDef, type StyleNum } from './writer/styles';
import { ManageStylesDialog, NumPosFields, StyleDialog, StylesPane, type StyleDlgTab, type StyleSaveOpts } from './writer/style-dialog';
import { SpellDialog } from '../shell/SpellDialog';
import { useSpellAsType } from '../shell/spellpref';
import type { Miss } from '../shell/spell';
import { PopupMenu, type MenuItem } from '../shell/Menu';
import { colorItems, FontColorIcon } from '../shell/colors';
import { ScopeCtx, ShownDocCtx, useActiveRef } from '../shell/docs';
import { useTwin } from '../shell/twin';
import { sbsRibbon, splitCmd, useSbs, useSelfSplit } from '../shell/side-by-side';
import { scopeCss } from '../shell/scope-css';
import { lockedNow, useViewOnly } from '../shell/license';
import { findShare, shareFind, useDocActivation } from '../shell/find-share';
import { adoptBlobs, blobsIn, breathe, dropBlobs, inlineBlobs, mediaSrc, type SharedBlob } from '../shell/blobs';
import { FT, OPEN_TYPES, openFile, openFiles, saveFile, withExt, type FileRef, type OpenedFile } from '../shell/files';
import { runPrint, type PrintJob } from '../shell/print';
import type { PageMeta, PrintOpts } from '../shell/print-opts';
import { TEMPLATES, templateById } from './writer/templates';
import { PrintPreview } from '../shell/PrintPreview';
import { useRecovery } from '../shell/recovery';
import { addRecent } from '../shell/recent';
import { isCfb } from './ooxml/cfb';
import { askPassword, useFileProt } from '../shell/FileProtUi';
import { checkModify } from '../shell/fileprot';
import { readDocx } from './writer/docx-read';
import { writeDocx } from './writer/docx-write';
import { hfDecoCss, type DocxModel, type FnOpts, type HF, type HfDeco } from './writer/docx-common';
import { BorderDialog, FRAME_PRESETS, FrameThumb, LINE_STYLES, NO_BORDER, PageFrame, WIDTHS, type BorderScope, type BorderTab, type PageBorder } from './writer/borders';
import { applyObj, initObj, type ObjCtx } from './writer/obj-borders';
import { HI_ZOOM, colZoomCss, hiZoomCss, lhZoomCss, splitThinBorders, preClear,
  brkLabel, DEFAULT_SETUP_BASE, GAP, MARGIN_PRESETS, MM, PAPERS, applySecCols, stripSecCols, ownMargins, changeCaseInSelection, clearPagination, unwrapJbk, softenNbspAtCaret, fmtNum, insertBreak, dropGapsAtCaret, lineTops, padPushes, pageSize, markRoom, paginate, lastShownChild, placeCaret, showTailPara, setComposing, isComposing, composingSplit,
  type CaseMode, type Margins, type PageSetup,
} from './writer/layout';
import { specOf, warmCharts } from '../shell/chart-clip';
import { ChartDialog, chartHtml, chartSvg, decodeSpec, encodeSpec, type ChartSpec } from './writer/chart';
import { renderToStaticMarkup } from 'react-dom/server';
import { DOM_WATCH, ownMarginTop, HEAD_QUERY, fmtNumber, headLevelOf, headText, FontDialog, HEAD_NUMS, NUM_LIB, NumFormatDialog, NumberPreview, numLabel, ParaDialog, SetValueDialog, TabsDialog, type DecoSet, readFontSpec, defaultFontSpec, readPara, fontCss, headNumCss, headNumbers, HeadNumDialog, setHang, BulletDialog, BULLETS, readBullets, setListBullets, setUlBullet, markListEdit, numCss, stripManualNumbers, TocDialog, readTocCfg, stampHeadNums, unwrapListsInP, renumberLists, restartNumbering, continueNumberingAt, enterOutOfOl, liGeo, setLiGeo, setTocPage, setRowLeader, tocLevel, tocHtml, tocKey, tocRows, tocRowFrom, type TocAdd, type TocOv, type TocRow, DEFAULT_TOC, extendSpec, splitOlAt, type HeadLevel, type TocCfg, type HeadNumSpec, type NumFmt, type ParaSpec, type TabStop } from './writer/textfmt';
import { openGroup, DN_OF, placeShapes, putWs, shapeHtml, type Anc as ShapeAnc, type SGeo, type Tx, type WLine, type WS } from './writer/wshape';
import { addText as addShapeText, fillColorOf, fillToGrad, hitsText, isLineShape, removeText as removeShapeText, setHAlign as setShapeHAlign, setTextColor as setShapeTextColor, setVAlign as setShapeVAlign, shapeTitle, txOf as shpTx, isTextBox } from './writer/shape-ops';
import { FillEffectsDialog } from './sheet/gradient-dialog';
import { blockUnder, moveTo as moveObj, ObjLayoutDialog, ObjTools, POSITIONS, SelectionPane, WRAPS, align, canUngroup, flip, group, isFloating, listObjects, objAlignOf, objOf, shapeTextBlocks, shapeTextFmt, shapeTexts, order, placeAt, rotate, setWrap, ungroup, wrapOf, growGroup, isGroupObj, isPart, partAt, partBlocks, rootObj, type AlignRel, type Geo as ObjGeo, setSize as setObjSize } from './writer/objects';
import { usedShape, type LibShape } from './slide/shape-lib';
import { TEXT_BOX, shapeOfLib, wordArt, type Look } from './slide/new-shape';
import { fxRecolor } from './slide/text-fx';
import { smartOf } from './slide/smart-art';
import { scaleKids } from './slide/ops';
import { SmartDialog } from '../shell/smart-dialog';
import { ScreenshotPanel, underButton } from '../shell/screenshot';
import { PT96, packShapes } from './slide/shape-carry';
import { drawByMouse, drawShape, type Drawn } from '../shell/draw-shape';
import type { Shape as DShape } from './slide/model';
import { packRange, shapeOfEl, shapesInto } from './writer/shape-clip';
import { gradWith, lineWith } from './slide/shape-style';
import { askNumber, readImage, shapeCtx, shapeGallery, shapeName, shapeTab, textBoxMenu, wordArtMenu, type ShapeHost } from '../shell/shape-fmt';
import { isMobileApp, openAppWindow } from '../shell/desktop';
import { fontsInHtml, useFontList } from '../shell/fonts';
import { IS_MAC } from '../shell/shortcuts';
import { fontLineFactor, fontVMetrics, lhCss, vmetricVars, fontTouched } from './writer/lineh';
import { brkBorder } from './writer/pgborders';
import { cutShade } from './writer/shade-cut';
import { exactZoom, fnPageMap, justifyNotes, layoutTabs, mirrorBlocks, pnPosSide, pageGeo, lastSecStarts, readSecGeo, geoOf, geoKeyOf, type PnPos, type SecGeo, type SecStart } from './writer/layout';
import { buildSecs, cloneHF, effHF, linkAll, pageNumbers, readSecData, setHfStyle, srcOf, styleSrcOf, writeSecData, type HfPart, type SecData, type SecPn } from './writer/sections';
import { applyCellFmt, applyObjFmt, applyParaFmt, blockOf, blocksIn, coversBlock, firstCharEl, readCellFmt, readCharFmt, readObjFmt, readParaFmt, stampChars, textBounds, type CharFmt, type PaintFmt } from './writer/painter';
import { DocHistory, cloneAway } from './writer/history';
import { busyThen } from './writer/busy';
import { FindReplaceDialog, clearMarks, lastFind, nextHit, selSpan, showHit, type FindTab } from './writer/find-dialog';
import { GOTO_KINDS, GOTO_SEL, buildIndex, findAll, gotoTarget, hitRange, type GotoKind } from './writer/find';
import { caretIn, clearParaFmt, expandToWord, moveUnits, nextFontSize, pxToPt, selectEls, setCss, shiftHanging, shiftIndents, typingSpan, underlineOf, wrapText } from './writer/charfmt';
import { WatermarkDialog, WmLayer, wmSize } from './writer/watermark-view';
import { clearDirectFonts, clearDirectSpacing, colorMap, fontPatches, recolor, recolorPatches, spacingPatches, styleSetPatches, type StylePatch } from './writer/design-apply';
import { newDesign, paletteOf, type DesignState, type DocFont } from './writer/design-state';
import { SpacingDialog } from './writer/spacing-dialog';
import { FONT_PAIRS, PAGE_COLORS, PALETTES, SPACINGS, STYLE_SETS, THEMES, WATERMARKS, type Watermark } from './writer/design';
import {
  TableTools, autofit, cellAt, clearCellSel, colIndex, deleteCols, deleteRows, distributeCols, gridOf, insertColAt, insertRowAt, markCells, mergeCells,
  rowsOf, selectCol, selectRow, selectTable, selectedCells, setCellBorders, splitCells, type CellBorderKind, beginColDrag, colEdges,
} from './writer/TableTools';
import { DrawTableLayer } from './writer/draw-table-layer';
import { cellPair, cellRect, cellRuns, cellsToClip, clearCell, cutLines, clipTable, installCellSelect, pasteCells, pasteTableBlock, rowSelCells, sameContent, syncRowSel, textTable, wholeLines } from './writer/cell-select';
import { TablePropsDialog, type TPTab } from './writer/table-props';
import { A11yPane, checkA11y } from './writer/a11y';
import { keepMesh, meshGeo, staleModel, viewModel } from './writer/model3d';
import { DEF_VIEW, lookFrom, modelPng, openModel, parseView, viewStr } from '../shell/model3d';
import { M3_MIME } from './writer/model3d-xml';
import { ThesPane, loadThes, wordAt, likeCase } from './writer/thesaurus';
import { altOf, setAlt } from './writer/alt';
import { isEditKey, lockTabs, lockedIntact, protectHash, readProtect, type Protect } from './writer/protect';
import { countText } from './writer/count';
import { WordsDialog } from './writer/words-dialog';
import { LOST, blockNum, blockText, captionsOf, dropAnchorsIn, ensureAnchor, refreshSeq, refreshXrefs, seqHtml, headNumeral, capNumOf, capLabelOf, setCapLabel, CAP_LABELS, setCapNum, CAP_FMTS, CAP_SEPS, type CapNum, xrefDest, xrefValue, type XrefTarget, type XrefWhat } from './writer/xref';
import { EQ_STRUCTS, EqEditor, EqIcons, EqSaveDialog, MathPrev, eqHtml, eqSigOf, loadMyEqs, renderEq, saveMyEqs, structMenu, symMenu, EQ_SYMBOLS, type EqApi, type EqJc, type MyEq } from './writer/equation';
import { BUILTIN_EQ } from './writer/math';
import { BIB_STYLES, BIB_TITLES, bibEntries, biblioHtml, citeInstr, citeOrder, citeText, isPlaceholder, loadMaster, parseCite, saveMaster, sourceLabel, type BibSource, type BibStyle, type CiteRef } from './writer/biblio';
import { CiteEditDialog, PlaceholderDialog, SourceDialog, SourceManager } from './writer/biblio-dialogs';
import { SplitCellsDialog, TextToTableDialog, TableToTextDialog, type TextToTableOpts } from './writer/convert-dialogs';
import { blockOf as trackBlock, extendForDelete, groupRevs, keepJoinSpace, leaveDel, plainDelete, plainJoin, listRevs, resolveRevs, trackComposed, trackDelete, trackHtml, trackRows, plainHtml, insertHtmlCmd, trackSplit, trackText, type RevItem, type Who } from './writer/track';
import { describePara, describeRun, enlist, fixStrut, indentLis, outdentLis, relist, trackFormats, unlist } from './writer/fmt-track';
import { isSheetHtml } from '../shell/clip-table';
import { PasteOptions } from './writer/paste-options';
import { PASTE_MODES, destHtml, keepLooks, looksOf, textLines as textAs, type DocBase, type PasteMode } from './writer/paste-mode';
import { borderOut, setIndent, setSideBorder } from './writer/pborder';
import { diagramSvg } from './writer/diagram';
import { diagramOf, fixSvg, gfxPng, setGfx, svgAttr, svgOf, svgText, tagDiagram, tintSvg, type DiagramKind, type DiagramSpec } from './writer/gfx';
import { CLIP_MIME, packClip, rasterSvg, readClip, selectionClip } from './writer/clip';
import { sheetPaste } from './writer/paste-excel';
import { fnrefBeside, leaveFnref, selectFnref, selectedFnref } from './writer/fnref-caret';
import { tableLook, wordTable, type TableLook } from './writer/new-table';
import { buildTable, replaceBlocks, tableToText, rememberSep, type Sep } from './writer/convert-table';
import { inkOn } from './writer/docx-common';
import { Contrast, Minus, RotateCcw } from 'lucide-react';
import { parseColor, withAlpha } from '../shell/color-alpha';
import { fadeText, hfPicEl, HfPicBox, type HfPicSel, type HfRect } from './writer/hf-pic';
import { designOf, faded, hfFrame, HfShapes, inkFor, mixOn, stOf, tidy, type HfCell, type HfPen, type HfShape, type HfTool } from './writer/hf-design';
import { fadeGroup, fadeMenu, hfDesignGroups, type FadeRow } from './writer/hf-ribbon';
import { HfDrawLayer } from './writer/hf-draw';
import { HF_TOK, MM_EMPTY, activeRows, applyPreview, dataFromGrid, decodeText, docFields, hfFields, mergeHf, mergedHtml, mfHtml, mfOfTok, mfTok, parseCsv, toCsv, valueOf, xlsxTables, type MMData, type MMState, type MMType } from './writer/mailmerge';
import { AddressBlockDialog, FindRecipientDialog, GreetingDialog, InsertFieldDialog, MergeRangeDialog, NewListDialog, RecipientsDialog, SelectTableDialog } from './writer/mailmerge-dialogs';
import { tocIcon as tocMenuIcon, alignToIcon, wrapIcon, breakIcon, colsIcon, fontPairIcon, gutterIcon, marginsIcon, multiPageIcon, paperIcon, vAlignIcon, headIcon, hfIcon, hyphenIcon, lineNumIcon, lucideMenuIcon, orientIcon, pageNumIcon, paraSetIcon, pnPosIcon, reviewerIcon, ulIcon } from '../shell/menu-icons';
import { offline } from './writer/offline';
import { clearNumMark, syncNumMark } from './writer/num-mark';
import { tocMenu } from './writer/toc-menu';
import { lineAt, lineNow, lineRects, setLine, type TLine, type TLineScope } from './writer/tline';
import { captionMenu, cellLook, headingMenu, hfPartMenu, paraKinds, picMenu, tableLineMenu } from './writer/object-menus';
import { cropOf, picLine, setCrop, setPicFade, setPicLine, swapPic } from './writer/pic-ops';
import { CropBox } from './writer/crop-box';
import { isolate, markAt, markBox, markOf, sameLevel, setLiKind, setLiSuff, setMarkFmt, type Mark } from './writer/mark';
import { markMenu, type MarkKindChange, type MarkScope } from './writer/mark-menu';
import { SEL_EACH, selLayer } from './writer/sel-band';
import { gridLayer } from './writer/grid-lines';
import { liveEl, liveOf, unfold } from './writer/table-fold';
import { clearRange, rangeAnyDeco, rangeHasDeco, rangeHasScript, rangeIs, clearRise, clearScale, clearHidden, selState, type SelState, setDeco, styleRange, toggleDeco, toggleRange, toggleScript, type DecoKind, type StyleResult } from './writer/runstyle';

export interface AppProps {
  theme: 'light' | 'dark';
  setTheme: (t: 'light' | 'dark') => void;
  onHome: () => void;
  /** tên tệp hiển thị trên thanh tiêu đề và tab tệp */
  fileName?: string;
  /** tệp cần mở ngay khi tạo tab */
  initialFile?: OpenedFile;
  /** báo cho khung ứng dụng khi tên tệp / trạng thái chưa lưu đổi */
  onFileName?: (name: string) => void;
  onDirty?: (dirty: boolean) => void;
  /** mở một tệp khác (khung ứng dụng chọn ứng dụng theo đuôi tệp, mở ở tab mới) */
  openExternal?: (f: OpenedFile | OpenedFile[]) => void;
  /** tạo tài liệu mới cùng loại ở tab mới (template: id mẫu văn bản, chỉ Writer) */
  newDoc?: (template?: string) => void;
  /** mở tài liệu mới từ mẫu văn bản (writer/templates.ts) */
  template?: string;
  /** tài liệu chuyển từ cửa sổ khác còn thay đổi chưa lưu → giữ trạng thái "chưa lưu" đến khi Lưu */
  startDirty?: boolean;
  /** mã tài liệu trong khung ứng dụng (khóa tự lưu phục hồi) */
  docId?: number;
  /** tài liệu mẫu có nội dung minh họa; không có = tài liệu mới trang trắng (như Word) */
  sample?: boolean;
  /** đây là vùng dưới của Chia đôi: cùng tài liệu với Writer đang chứa nó, không có khung riêng */
  pane?: SplitHost;
}

const SIZES = ['8', '9', '10', '11', '12', '13', '14', '16', '18', '20', '24', '28', '36', '48', '72'];
const ME = 'Bạn';
const AUTHORS = [ME, 'Nguyễn An', 'Trần Bình', 'Lê Chi'];
const auClass = (a: string) => { // màu theo người: tên có sẵn giữ màu cũ, tên khác chọn theo băm
  const i = AUTHORS.indexOf(a);
  if (i >= 0) return 'au-' + i;
  let h = 0; for (const ch of a) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
  return 'au-' + (1 + (h % 3));
};
const DOC_TITLE = 'Kế hoạch triển khai P.OFFICE';

type Comment = { id: string; quote: string; text: string; resolved: boolean; author: string; time: string };
type View = 'print' | 'web' | 'read' | 'outline' | 'draft';
type Slots = [string, string, string];
type HFAll = { def: HF; first: HF; even: HF };
type Variant = keyof HFAll;
type Rev = { el: HTMLElement; /** các dấu của một thay đổi (chữ và dấu đoạn liền nhau) */ items: RevItem[]; root: HTMLElement; id: string; kind: 'ins' | 'del' | 'fmt' | 'cmt'; author: string; time: string; text: string };

const INITIAL_COVER = `
<p class="cv-agency">ỦY BAN NHÂN DÂN TỈNH ABC<br/><b>SỞ KHOA HỌC VÀ CÔNG NGHỆ</b></p>
<p class="cv-kicker">THUYẾT MINH</p>
<h1 class="title">KẾ HOẠCH TRIỂN KHAI<br/>PHẦN MỀM VĂN PHÒNG P.OFFICE</h1>
<p class="cv-sub">Giai đoạn 2026 – 2028</p>
<p class="cv-place">Hà Nội, tháng 12 năm 2026</p>`;

const COVERS: { name: string; frame: number; html: string }[] = [
  { name: 'Hành chính', frame: 0, html: INITIAL_COVER },
  { name: 'Luận văn', frame: 1, html: `<p class="cv-agency">BỘ GIÁO DỤC VÀ ĐÀO TẠO<br/><b>TRƯỜNG ĐẠI HỌC ABC</b></p><p class="cv-kicker">LUẬN VĂN THẠC SĨ</p><h1 class="title">TÊN ĐỀ TÀI<br/>NGHIÊN CỨU</h1><p class="cv-sub">Chuyên ngành: …… · Mã số: ……</p><p class="cv-place">Hà Nội – 2026</p>` },
  { name: 'Báo cáo hiện đại', frame: 16, html: `<p class="cv-kicker" style="text-align:left">BÁO CÁO</p><h1 class="title" style="text-align:left">Tổng kết năm 2026</h1><p class="cv-sub" style="text-align:left">Đơn vị · Người lập · Ngày</p>` },
  { name: 'Giấy khen', frame: 4, html: `<p class="cv-agency"><b>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b><br/>Độc lập – Tự do – Hạnh phúc</p><h1 class="title">GIẤY KHEN</h1><p class="cv-sub">Tặng ông/bà: ……………………</p><p class="cv-place">Đã có thành tích xuất sắc trong năm 2026</p>` },
  { name: 'Đơn giản', frame: -1, html: `<h1 class="title">Tiêu đề tài liệu</h1><p class="cv-sub">Phụ đề</p><p class="cv-place">Tác giả · Ngày</p>` },
];
/** gõ cỡ chữ: 13 hoặc 13,5 (Word nhận từ 1 đến 1638, làm tròn nửa điểm) */
const parseSize = (v: string): number | null => { const n = /^\s*\d+(?:[.,]\d+)?\s*(?:pt)?\s*$/i.test(v) ? Math.round(parseFloat(v.replace(',', '.')) * 2) / 2 : NaN; return n >= 1 && n <= 1638 ? n : null; };
/** các mẫu ngày, giờ để chèn; cách viết ngày tháng theo thể thức văn bản hành chính (ngày dưới 10, tháng 1 và 2 thêm số 0) */
const dateForms = (d = new Date()): string[] => {
  const p = (n: number) => String(n).padStart(2, '0'), D = p(d.getDate()), M = p(d.getMonth() + 1), Y = d.getFullYear(), m = d.getMonth() < 2 ? M : String(d.getMonth() + 1);
  const w = ['Chủ Nhật', 'Thứ Hai', 'Thứ Ba', 'Thứ Tư', 'Thứ Năm', 'Thứ Sáu', 'Thứ Bảy'][d.getDay()], h = `${p(d.getHours())}:${p(d.getMinutes())}`;
  return [`${D}/${M}/${Y}`, `${D}/${M}/${String(Y).slice(2)}`, `${D}-${M}-${Y}`, `${D}.${M}.${Y}`, `${Y}-${M}-${D}`, `ngày ${D} tháng ${m} năm ${Y}`, `${w}, ${D}/${M}/${Y}`, `${w}, ngày ${D} tháng ${m} năm ${Y}`, `tháng ${m} năm ${Y}`, h, `${h}:${p(d.getSeconds())}`, `${D}/${M}/${Y} ${h}`];
};
const ICONS: Record<string, typeof Star> = { 'Ngôi sao': Star, 'Nhà': HomeIc, 'Điện thoại': Phone, 'Thư': Mail, 'Địa điểm': MapPin, 'Đồng hồ': Clock, 'Lịch': Calendar, 'Hoàn thành': CircleCheck, 'Cảnh báo': TriangleAlert, 'Thông tin': Info, 'Ý tưởng': Lightbulb, 'Mục tiêu': Target, 'Giải thưởng': Award, 'Công việc': Briefcase, 'Cơ quan': Building2, 'Cờ': Flag, 'Trái tim': Heart, 'Lá': Leaf, 'Bảo vệ': Shield, 'Tăng trưởng': TrendingUp, 'Nhóm': UsersIc, 'Năng lượng': Zap, 'Cài đặt': Settings, 'Máy ảnh': Camera };

const P = (t: string) => `<p>${t}</p>`;
const INITIAL_BODY = `
<h1>1. Mục tiêu</h1>
<p>Xây dựng bộ phần mềm văn phòng gồm <b>P.Office Writer</b>, <b>P.Office Sheet</b> và <b>P.Office Slide</b>, giao diện Ribbon quen thuộc, làm việc ngoại tuyến và trao đổi tài liệu hai chiều với các định dạng DOCX, XLSX, PPTX<ins class="tc au-1" data-author="Nguyễn An" data-time="2026-12-14T09:20">, bảo đảm hiển thị đúng tiếng Việt</ins>.</p>
<h2>1.1. Phạm vi</h2>
<p>Tập trung các chức năng văn phòng thông dụng, phân kỳ theo mức ưu tiên P1, P2, P3. Bản dựng này là <i>bản giao diện</i>: các lệnh định dạng cơ bản đã hoạt động, <del class="tc au-2" data-author="Trần Bình" data-time="2026-12-14T10:05">một số </del>các lệnh còn lại hiển thị thông báo.</p>
<h2>1.2. Định hướng</h2>
<ul><li>Giao diện tiếng Việt, gõ tiếng Việt ổn định.</li><li>Lưu trữ cục bộ, không bắt buộc tài khoản.</li><li>Nhận diện thương hiệu riêng.</li></ul>
<h1>2. Bảng số liệu</h1>
<p>Bảng dưới đây tổng hợp thời gian dự kiến. Rê chuột vào bảng để thấy nút chọn cả bảng ở góc trên trái, dấu <b>+</b> ở đầu các đường kẻ để chèn cột/hàng; rê lên mép trên một cột hoặc mép trái một hàng để chọn cả cột/hàng; bấm chuột phải để chèn hoặc xóa.</p>
<table class="tbl t-blue"><tbody>
<tr><th>STT</th><th>Hạng mục</th><th>Thời gian</th></tr>
<tr><td>1</td><td>Khảo sát và thiết kế</td><td>4–6 tuần</td></tr>
<tr><td>2</td><td>Nền tảng dùng chung</td><td><del class="tc au-1" data-author="Nguyễn An" data-time="2026-12-14T09:31">5–7</del><ins class="tc au-1" data-author="Nguyễn An" data-time="2026-12-14T09:31">6–8</ins> tuần</td></tr>
<tr><td>3</td><td>P.Office Writer</td><td>14–16 tuần</td></tr>
</tbody></table>
<h1>3. Giải pháp</h1>
${P('Ứng dụng dùng chung một khung giao diện Ribbon, ô tìm lệnh, trang Tệp và thanh trạng thái. Mỗi ứng dụng có các tab ngữ cảnh xuất hiện khi chọn đối tượng tương ứng như bảng, hình, ảnh hoặc đầu trang và chân trang.')}
${P('Bố cục trang được tính theo khổ giấy và lề thực tế: nội dung tự chia trang, mỗi trang có đầu trang, chân trang, số trang và viền trang riêng. Nhấp đúp vào vùng đầu trang hoặc chân trang để sửa, khi đó tab <b>Đầu trang &amp; Chân trang</b> xuất hiện.')}
<h2>3.1. Soạn thảo</h2>
${P('Các định dạng chữ, đoạn văn, kiểu tiêu đề, danh sách, bảng và ký hiệu đặc biệt dùng chung bộ máy với Sheet và Slide. Lệnh <b>Đổi kiểu chữ</b> có đủ năm chiều: viết hoa đầu câu, chữ thường, CHỮ HOA, Viết Hoa Mỗi Từ và đảo hoa/thường; Shift+F3 xoay vòng.')}
${P('Theo dõi thay đổi ghi lại người sửa và thời điểm sửa; tab Xem lại cho phép đi lần lượt từng thay đổi, chấp nhận hoặc từ chối từng mục, hoặc xử lý tất cả thay đổi đang hiển thị theo người rà soát.')}
<h2>3.2. Trình bày</h2>
${P('Tab Thiết kế cung cấp chủ đề, bộ kiểu, bảng màu, cặp phông, giãn đoạn, hình mờ, màu trang và viền trang. Viền trang có hơn hai mươi kiểu nét như đậm ngoài mảnh trong, mảnh ngoài đậm trong, nét ba, gợn sóng, nổi 3-D, cùng các viền họa tiết và họa tiết ở góc.')}
${P('Viền trang áp dụng theo section: trang bìa có khung riêng, phần nội dung có thể không viền hoặc dùng một khung khác. Hộp thoại Viền trang có thẻ Khung mẫu để chọn nhanh.')}
<h2>3.3. Xem và in</h2>
${P('Tab Xem có các chế độ Bố cục in, Đọc, Bố cục web, Dàn ý, Bản nháp và chế độ Tập trung; hiện thước, đường lưới kẻ dòng, ranh giới văn bản, vạch góc lề và ký tự định dạng; thu phóng một trang hoặc theo độ rộng trang.')}
${P('Bản xem trước khi in dùng đúng bố cục trang đang hiển thị, kể cả viền trang, hình mờ, đầu trang, chân trang và số trang.')}
<h1>4. Tiến độ</h1>
${P('Giai đoạn 1 khảo sát và thiết kế; giai đoạn 2 xây dựng nền tảng dùng chung; các giai đoạn 3 đến 5 phát triển song song ba ứng dụng; giai đoạn 6 tích hợp, kiểm thử và phát hành bản 1.0.')}
${P('Mỗi giai đoạn kết thúc bằng một bản dựng chạy được, có danh sách chức năng đã hoàn thành, lỗi còn tồn tại và kế hoạch cho giai đoạn sau.')}
<div class="brk" data-brk="page" contenteditable="false"><span>Ngắt trang</span></div>
<h1>Phụ lục. Danh mục khung viền mẫu</h1>
${P('Trang này bắt đầu sau một <b>ngắt trang</b>. Bật nút ¶ trên tab Trang đầu để thấy dấu ngắt. Vào <b>Bố cục › Ngắt</b> để chèn ngắt trang, ngắt cột, ngắt dòng bao quanh hoặc ngắt section (trang kế tiếp, liên tục, trang chẵn, trang lẻ).')}
${P('<mark class="cmt" data-cid="c-seed">Khung mẫu gồm khung hành chính nét đôi, khung luận văn, khung giấy khen có hoa văn góc, khung trống đồng, hoa sen, hoa mai</mark> và nhiều mẫu khác.')}
<h1>5. Kết luận</h1>
${P('Bấm vào bảng để thấy các tab ngữ cảnh <b>Thiết kế bảng</b> và <b>Bố cục bảng</b>. Chọn một đoạn chữ rồi bấm <b>Xem lại › Nhận xét mới</b> để thêm nhận xét.')}`;

const DEFAULT_SETUP: PageSetup = DEFAULT_SETUP_BASE;
const DEFAULT_HF: HFAll = {
  def: { hdr: ['', '', 'P.OFFICE | {TITLE}'], ftr: ['', 'Trang {PAGE}/{PAGES}', ''], hs: 'line', fs: 'plain' },
  first: { hdr: ['', '', ''], ftr: ['', '{PAGE}', ''], hs: 'plain', fs: 'plain' },
  even: { hdr: ['P.OFFICE | {TITLE}', '', ''], ftr: ['', 'Trang {PAGE}/{PAGES}', ''], hs: 'line', fs: 'plain' },
};
/** tài liệu mới: không đầu trang/chân trang (như Word) */
const BLANK_HF: HFAll = {
  def: { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' },
  first: { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' },
  even: { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' },
};
const HDR_PRESETS: { name: string; s: Slots; st: HF['hs']; ic: Parameters<typeof hfIcon>[1] }[] = [
  { name: 'Trống', s: ['', '', ''], st: 'plain', ic: 'blank' },
  { name: 'Trống (ba cột)', s: ['[Nhập văn bản]', '[Nhập văn bản]', '[Nhập văn bản]'], st: 'plain', ic: 'three' },
  { name: 'Tên tài liệu – căn phải, có đường kẻ', s: ['', '', 'P.OFFICE | {TITLE}'], st: 'line', ic: 'right-rule' },
  { name: 'Tên tài liệu – căn giữa', s: ['', '{TITLE}', ''], st: 'plain', ic: 'center' },
  { name: 'Cơ quan – ngày', s: ['SỞ KHOA HỌC VÀ CÔNG NGHỆ', '', '{DATE}'], st: 'line', ic: 'two' },
  { name: 'Dải màu', s: ['{TITLE}', '', 'Trang {PAGE}'], st: 'band', ic: 'band' },
];
const FTR_PRESETS: { name: string; s: Slots; st: HF['fs']; ic: Parameters<typeof hfIcon>[1] }[] = [
  { name: 'Trống', s: ['', '', ''], st: 'plain', ic: 'blank' },
  { name: 'Số trang ở giữa', s: ['', '{PAGE}', ''], st: 'plain', ic: 'num' },
  { name: 'Trang X/Y – ở giữa', s: ['', 'Trang {PAGE}/{PAGES}', ''], st: 'plain', ic: 'xy' },
  { name: 'Tên tài liệu và số trang, có đường kẻ', s: ['{TITLE}', '', 'Trang {PAGE}'], st: 'line', ic: 'title-num' },
  { name: 'Ba cột', s: ['{DATE}', '{TITLE}', '{PAGE}'], st: 'line', ic: 'three' },
  { name: 'Dải màu', s: ['', 'Trang {PAGE} / {PAGES}', ''], st: 'band', ic: 'band' },
];

/** Mẫu đầu/chân trang người dùng tự thiết kế (lưu trên máy) */
type HfTpl = { name: string; part: 'hdr' | 'ftr'; s: Slots; st: HF['hs']; x?: HfDeco };
/** Các khối cấp cao nằm quanh khoảng dọc y0–y1 (tọa độ màn hình): khối xếp từ trên xuống nên dò nhị phân, không đo cả nghìn khối mỗi lần gõ.
    Chừa biên 40 khối mỗi đầu cho khối nổi hoặc kéo lên chồng khối trước; khối ẩn không có vị trí thì lấy khối hiện kế tiếp. */
const childrenNear = (ed: HTMLElement, y0: number, y1: number): HTMLElement[] => {
  const l = Array.from(ed.children) as HTMLElement[], n = l.length;
  /** khối hiện đầu tiên từ i trở đi có chân (hoặc đỉnh) vượt qua y */
  const find = (y: number, edge: 'top' | 'bottom') => {
    let a = 0, b = n;
    while (a < b) { const m = (a + b) >> 1; let k = m, r = l[k].getBoundingClientRect(); while (!r.height && k + 1 < b) r = l[++k].getBoundingClientRect(); if (r.height && r[edge] < y) a = k + 1; else b = m; }
    return a;
  };
  return l.slice(Math.max(0, find(y0, 'bottom') - 40), Math.min(n, find(y1, 'top') + 40));
};
/** số khối cấp cao từ đó trở lên thì vạch khung đoạn chỉ kẻ quanh vùng đang xem (drawBounds) */
const BND_ALL = 400;
/** mã ô bảng trong đầu/chân trang (lastSlot.i) bắt đầu từ đây; chưa có hình thì dùng chung một danh sách rỗng */
const HF_CELL = 100, NO_SH: HfShape[] = [];
const HF_TPL_KEY = 'poffice.writer.hfTemplates';
const loadHfTpls = (): HfTpl[] => { try { const a = JSON.parse(localStorage.getItem(HF_TPL_KEY) ?? '[]'); return Array.isArray(a) ? a.filter((x) => x && x.name && Array.isArray(x.s)) : []; } catch { return []; } };
const saveHfTpls = (a: HfTpl[]) => { try { localStorage.setItem(HF_TPL_KEY, JSON.stringify(a)); } catch { notify('Không lưu được mẫu (bộ nhớ trình duyệt đầy?)'); } };
/** Con trỏ rơi vào trong trường (số trang, tên tài liệu – không sửa được) → đưa ra ngay sau trường để gõ tiếp */
function slotCaretFix() {
  const sl = getSelection();
  if (!sl || !sl.rangeCount || !sl.isCollapsed) return;
  const n = sl.anchorNode;
  const f = (n?.nodeType === 1 ? (n as Element) : n?.parentElement)?.closest('.fld');
  if (!f) return;
  const r = document.createRange();
  r.setStartAfter(f); r.collapse(true);
  sl.removeAllRanges(); sl.addRange(r);
}
/** số thứ tự tài liệu kết quả trộn thư (Word: Letters1, Letters2…) */
let mmSeq = 0;
let cmpSeq = 0;
/** React lưu/khôi phục vùng chọn quanh MỖI lần cập nhật giao diện khi phần tử đang focus có contentEditable === 'true': nó duyệt
    mọi nút chữ đứng trước con trỏ để tính vị trí – tài liệu vài trăm trang mất ~30 ms cho mỗi phím gõ. React không vẽ gì bên trong
    vùng soạn thảo nên che thuộc tính này khỏi React (thuộc tính HTML vẫn là true – trình duyệt vẫn cho sửa như cũ). */
function hideEditableFromReact(el: HTMLElement) {
  if (Object.prototype.hasOwnProperty.call(el, 'contentEditable')) return;
  Object.defineProperty(el, 'contentEditable', {
    configurable: true,
    get(this: HTMLElement) { return this.getAttribute('contenteditable') === 'false' ? 'false' : 'inherit'; },
    set(this: HTMLElement, v: string) { this.setAttribute('contenteditable', String(v)); },
  });
}
/** Vùng soạn thảo chỉ render một lần, React không ghi đè nội dung người dùng gõ */
const Editable = memo(function Editable(props: { html: string; className: string; innerRef: (el: HTMLDivElement | null) => void; label: string }) {
  const { innerRef } = props;
  const ref = useCallback((el: HTMLDivElement | null) => { if (el) hideEditableFromReact(el); innerRef(el); }, [innerRef]);
  return <div ref={ref} className={props.className} contentEditable suppressContentEditableWarning aria-label={props.label} dangerouslySetInnerHTML={{ __html: props.html }} />;
});

/** Gói đồng bộ giữa các cửa sổ/ngăn của cùng một tài liệu */
/** Số của chú thích cuối trang theo kiểu số (w:numFmt của w:footnotePr); chicago = * † ‡ § rồi lặp đôi */
const fnLabel = (n: number, fmt: string): string => {
  if (fmt === 'chicago') return ['*', '†', '‡', '§'][(n - 1) % 4].repeat(Math.floor((n - 1) / 4) + 1);
  if (fmt === 'lowerLetter' || fmt === 'upperLetter') { const s = String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1); return fmt === 'upperLetter' ? s.toUpperCase() : s; }
  if (fmt === 'lowerRoman' || fmt === 'upperRoman') {
    let r = '', x = n;
    for (const [v, t] of [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']] as const) while (x >= v) { r += t; x -= v; }
    return fmt === 'upperRoman' ? r.toUpperCase() : r;
  }
  return String(n);
};
const fnEsc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
/** Một chú thích ở chân trang: số (không sửa được) + nội dung */
/* chú thích ghi "(số)": trong tệp dấu ngoặc nằm hai bên số tự động, chữ chú thích bắt đầu bằng "()" → số đặt vào giữa hai ngoặc */
const fnNoteHtml = (label: string, text: string) => { const par = text.startsWith('()'); return `<div class="fn-note"><sup contenteditable="false"${par ? ' data-par="1"' : ''}>${par ? `(${fnEsc(label)})` : fnEsc(label)}</sup>${par ? '' : ' '}${fnEsc(par ? text.slice(2) : text)}${text.endsWith('\n') ? '\u200b' : ''}</div>`; }; // dấu xuống dòng cuối: thêm ký tự rỗng để dòng trống đó hiện ra
interface DocSync { t: 'doc'; html: string; cover?: string; setup: PageSetup; hf: HFAll; comments: Comment[]; footnotes: string[]; track: boolean; title: string; blobs?: SharedBlob[]; /** kiểu, phông, viền trang, chế độ tương thích…: thiếu thì hai vùng chia trang khác nhau */ env?: Record<string, unknown> }
const esc = (s: string) => s.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]!);
/* Dựng sẵn bộ định dạng ngày: slotHtml chạy cho mọi ô đầu/chân trang của mọi trang ở mỗi lần vẽ lại,
   tạo Intl mới mỗi lần (toLocaleDateString) làm gõ phím ở văn bản 100 trang chậm thêm ~70 ms */
const DATE_FMT = new Intl.DateTimeFormat('vi-VN', { day: '2-digit', month: '2-digit', year: 'numeric' });
function slotHtml(text: string, page: string, pages: string, title = DOC_TITLE) {
  if (!text.includes('{')) return /<\/span>$/.test(text) ? `\u200B${text}\u200B` : text;
  const val: Record<string, string> = { PAGE: page, PAGES: pages, DATE: text.includes('{DATE}') ? DATE_FMT.format(new Date()) : '', TITLE: title };
  // nội dung ô là HTML định dạng giới hạn (đậm, nghiêng, phông, cỡ, màu, xuống dòng, ảnh/logo) + mã trường {PAGE}…
  const html = text.split(HF_TOK).map((part) => {
    const mf = mfOfTok(part); if (mf) return mfHtml(mf); // trường trộn thư
    const m = part.match(/^\{(\w+)\}$/);
    return m ? `<span class="fld" data-f="${m[1]}" contenteditable="false">${esc(val[m[1]])}</span>` : part;
  }).join('');
  // trường đứng đầu/cuối ô: thêm ký tự rộng 0 để con trỏ đặt được trước/sau trường (gõ thêm chữ, Ctrl+A)
  // ô gồm các dòng có số đo riêng (div.hl, đọc từ tệp Word): ký tự rộng 0 nằm TRONG dòng – ở ngoài sẽ thành một dòng trống
  if (html.startsWith('<div class="hl"')) return html.replace(/(<div class="hl"[^>]*>)(?=<span class="fld")/g, '$1\u200B').replace(/<\/span>(?=<\/div>)/g, '</span>\u200B');
  return /^<span class="fld"/.test(html) || /<\/span>$/.test(html) ? `\u200B${html}\u200B` : html;
}
/* Dòng căn đều một dòng trong đầu/chân trang của tệp Word (div.hl mang text-align:justify, vd. "Điện thoại… [50 dấu cách] số trang"):
   Word 2013+ co các khoảng trắng của dòng để giữ từ cuối lại – số trang nằm cùng dòng, sát lề phải. Đo từng dòng ở dạng một dòng
   (styles.css: white-space pre); tràn mà mức co mỗi khoảng trắng còn trong luật của thân bài (layout.ts: tràn/n ≤ 0,5 × phần giãn nếu
   đưa từ xuống, và không quá 25 % dấu cách) thì co bằng word-spacing, không thì cho xuống dòng (data-jfc="w"). Mức co ghi qua quy tắc
   CSS theo data-jfc – KHÔNG ghi vào style của dòng (style được giữ nguyên văn khi lưu ô và khi so "ô có bị sửa không"). */
const JFC_RULES = new Set<string>(); let jfcSheet: HTMLStyleElement | null = null;
const jfcRule = (v: string) => {
  if (v === '0' || v === 'w' || JFC_RULES.has(v)) return;
  if (!jfcSheet) { jfcSheet = document.createElement('style'); document.head.appendChild(jfcSheet); }
  jfcSheet.sheet?.insertRule(`.hf .hl[data-jfc="${v}"]{word-spacing:${v}px}`); JFC_RULES.add(v);
};
/* Dòng "chữ [tab] số trang" của đầu/chân trang đọc từ tệp Word: chữ ở ô phải đứng đúng điểm dừng tab như Word, không sát lề phải.
   --tb: "dấu cách sau chữ đầu | dấu cách sau từng dấu tab | điểm dừng (tw + l/c/r) | bước tab mặc định" (docx-read hfRead). Khoảng cách tới
   lề phải đặt bằng quy tắc theo data-tbr (không ghi style: nội dung ô được đọc lại khi người dùng sửa). */
const TBR_RULES = new Set<string>();
function fitHfTabs(host: ParentNode) {
  const todo: { el: HTMLElement; key: string; left: HTMLElement; hf: HTMLElement; spec: string }[] = [];
  host.querySelectorAll<HTMLElement>('.hf:not(.hf-mode) .s2 > .hl[style*="--tb"]').forEach((el) => {
    const hf = el.closest<HTMLElement>('.hf')!, i = Array.from(el.parentElement!.children).indexOf(el);
    const left = hf.querySelector<HTMLElement>('.s0')?.children[i] as HTMLElement | undefined; if (!left) return;
    const key = `${hf.clientWidth}|${left.textContent}|${el.textContent}`;
    if (el.dataset.tbk !== key) todo.push({ el, key, left, hf, spec: el.style.getPropertyValue('--tb').replace(/['"]/g, '') });
  });
  if (!todo.length) return;
  for (const { el } of todo) delete el.dataset.tbr;
  const rg = document.createRange(), cv = document.createElement('canvas').getContext('2d');
  const res = todo.map(({ el, key, left, hf, spec }) => {
    const box = hf.getBoundingClientRect(), z = box.width / (hf.offsetWidth || 1) || 1, W = hf.clientWidth;
    rg.selectNodeContents(left); const lr = rg.getBoundingClientRect(); rg.selectNodeContents(el); const w = rg.getBoundingClientRect().width / z;
    const [tr, ld, st, df] = spec.split('|'); const cs = getComputedStyle(left.querySelector('span') ?? left);
    if (cv) cv.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
    const S = (cv ? cv.measureText(' ').width : parseFloat(cs.fontSize) / 4) + (parseFloat(cs.letterSpacing) || 0);
    const stops = st ? st.split(',').map((q) => ({ x: parseFloat(q) / 15, k: q[q.length - 1] })) : [], def = (parseFloat(df) || 720) / 15;
    const lead = ld.split(',').map(Number), txt = (e: HTMLElement) => (e.textContent ?? '').replace(/\u200b/g, '').replace(/\u00a0/g, ' ');
    // dấu cách nằm trong ô (đã tính trong bề rộng đo) thì không cộng lần nữa
    let x = lr.width / z + (+tr - (txt(left).length - txt(left).replace(/ +$/, '').length)) * S;
    lead[lead.length - 1] -= txt(el).length - txt(el).replace(/^ +/, '').length;
    lead.forEach((n, i) => {
      const nx = stops.find((q) => q.x > x + 0.05); const cw = n * S + (i === lead.length - 1 ? w : 0);
      if (nx) x = Math.max(x, nx.k === 'r' ? nx.x - cw : nx.k === 'c' ? nx.x - cw / 2 : nx.x); else x = (Math.floor((x + 0.05) / def) + 1) * def;
      x += n * S;
    });
    const pad = W - x - w, room = W - lr.width / z - w - 17; // 17: hai khe 8 px của lưới ô
    return { el, key, v: pad > 0.3 && pad < room ? pad.toFixed(2) : '0' };
  });
  for (const { el, key, v } of res) {
    if (v !== '0' && !TBR_RULES.has(v)) {
      if (!jfcSheet) { jfcSheet = document.createElement('style'); document.head.appendChild(jfcSheet); }
      jfcSheet.sheet?.insertRule(`.hf:not(.hf-mode) .hl[data-tbr="${v}"]{padding-right:${v}px}`); TBR_RULES.add(v);
    }
    el.dataset.tbr = v; el.dataset.tbk = key;
  }
}
function fitHfLines(host: ParentNode) {
  fitHfTabs(host);
  const ls = Array.from(host.querySelectorAll<HTMLElement>('.hf .hl[style*="justify"]'));
  if (!ls.length) return;
  const stale: { el: HTMLElement; key: string }[] = [];
  for (const el of ls) { const key = `${el.clientWidth}|${el.textContent}`; if (el.dataset.jfk !== key) stale.push({ el, key }); }
  if (!stale.length) return;
  for (const { el } of stale) delete el.dataset.jfc; // về dạng một dòng, chưa co → đo bề rộng tự nhiên
  const rg = document.createRange();
  const res = stale.map(({ el, key }) => {
    const box = el.getBoundingClientRect(); const z = box.width / (el.clientWidth || 1) || 1;
    rg.selectNodeContents(el);
    const ov = (rg.getBoundingClientRect().right - box.right) / z;
    if (ov <= 0.01) return { el, key, v: '0' };
    // dấu cách cuối cùng của dòng và dãy dấu cách liền trước từ cuối
    const tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); const ts: Text[] = [];
    for (let t = tw.nextNode() as Text | null; t; t = tw.nextNode() as Text | null) ts.push(t);
    // quét từ cuối dòng: 0 = đuôi dòng, 1 = trong từ cuối, 2 = dãy dấu cách ngay trước từ cuối (k dấu), 3 = phần còn lại
    let n = 0, k = 0, st = 0; let last: { t: Text; o: number } | null = null;
    for (let i = ts.length - 1; i >= 0; i--) for (let o = ts[i].data.length - 1; o >= 0; o--) {
      const ch = ts[i].data[o]; if (ch === '\u200b') continue;
      const sp = ch === ' ' || ch === '\u00a0';
      if (st === 0) { if (!sp) st = 1; }
      else if (st === 1) { if (sp) { st = 2; last = { t: ts[i], o }; k = 1; n = 1; } }
      else if (st === 2) { if (sp) { k++; n++; } else st = 3; }
      else if (sp) n++;
    }
    if (!n || !last) return { el, key, v: 'w' };
    rg.setStart(last.t, last.o); rg.setEnd(last.t, last.o + 1); const S = rg.getBoundingClientRect().width / z;
    rg.setStart(last.t, last.o + 1); rg.setEnd(el, el.childNodes.length); const w = rg.getBoundingClientRect().width / z;
    const gap = w + k * S - ov, rest = Math.max(1, n - k);
    const keep = ov / n <= 0.5 * gap / rest && ov / n <= 0.25 * S;
    return { el, key, v: keep ? (-ov / n).toFixed(3) : 'w' };
  });
  for (const { el, key, v } of res) { jfcRule(v); el.dataset.jfc = v; el.dataset.jfk = key; }
}
/** Nội dung ô đầu/chân trang → HTML gọn (chỉ giữ định dạng chữ, xuống dòng, ảnh) + mã trường */
const SLOT_TAGS = new Set(['B', 'STRONG', 'I', 'EM', 'U', 'S', 'STRIKE', 'SUB', 'SUP']);
const SLOT_CSS = ['font-family', 'font-size', 'color', 'background-color', 'font-weight', 'font-style', 'text-decoration', 'text-decoration-line', 'letter-spacing'];
function slotSer(el: Node): string {
  let s = '';
  el.childNodes.forEach((n, idx) => {
    if (n.nodeType === 3) { s += esc((n.textContent ?? '').replace(/\u200B/g, '')); return; }
    if (!(n instanceof HTMLElement)) return;
    const t = n.tagName;
    if (n.classList.contains('fld')) s += n.dataset.mf ? mfTok(n.dataset.mf) : `{${n.dataset.f}}`;
    else if (t === 'BR') s += '<br>';
    else if (t === 'IMG') { const src = n.getAttribute('src') ?? ''; if (/^(data:image\/|blob:)/.test(src)) s += `<img src="${src}" style="height:${Math.round(parseFloat(n.style.height) || +(n.getAttribute('height') ?? 0) || 40)}px${n.style.opacity && +n.style.opacity < 1 ? `;opacity:${+n.style.opacity}` : ''}">`; }
    else if (t === 'DIV' && n.classList.contains('hl')) { const st = n.getAttribute('style'); s += `<div class="hl"${st ? ` style="${st.replace(/"/g, "'")}"` : ''}>${slotSer(n) || '<br>'}</div>`; } // dòng có số đo riêng của tệp Word: giữ nguyên
    else if (t === 'DIV' || t === 'P') s += (idx > 0 && !/(<br>|<\/div>)$/.test(s) ? '<br>' : '') + slotSer(n);
    else if (SLOT_TAGS.has(t)) { const tag = t === 'STRONG' ? 'b' : t === 'EM' ? 'i' : t === 'STRIKE' ? 's' : t.toLowerCase(); const inner = slotSer(n); if (inner) s += `<${tag}>${inner}</${tag}>`; }
    else {
      const css = SLOT_CSS.map((k) => [k, n.style.getPropertyValue(k)]).filter(([, v]) => v).map(([k, v]) => `${k}:${v.replace(/"/g, "'")}`).join(';');
      const face = t === 'FONT' ? n.getAttribute('face') : null, col = t === 'FONT' ? n.getAttribute('color') : null;
      const all = [css, face ? `font-family:${face.replace(/"/g, "'")}` : '', col ? `color:${col}` : ''].filter(Boolean).join(';');
      const inner = slotSer(n);
      if (inner) s += all ? `<span style="${all}">${inner}</span>` : inner;
    }
  });
  return s;
}
function slotText(el: HTMLElement): string {
  return slotSer(el).replace(/\u00a0|&nbsp;/g, ' ').replace(/(\s|<br>)+$/, '').replace(/^(\s|<br>)+/, (m) => { const n = / *$/.exec(m)![0].length; return n >= 4 ? ' '.repeat(n) : ''; }); // giữ thụt đầu dòng (bốn dấu cách mỗi cấp)
}
const stripPageNo = (t: string) => t.replace(/Trang\s*\{PAGE\}\s*(\/\s*\{PAGES\})?/g, '').replace(/[–-]?\s*\{PAGE\}\s*[–-]?/g, '').replace(/\/?\s*\{PAGES\}/g, '').replace(/<(b|i|u|s|sub|sup|span)\b[^>]*>\s*<\/\1>/g, '').trim();

/** Lệnh định dạng chữ: với con trỏ không bôi đen chỉ đổi kiểu gõ tiếp theo */
/** lệnh soạn thảo của trình duyệt. Chỉ số trên/dưới phải ra thẻ <sup>/<sub> (cỡ nhỏ lại, dòng không cao thêm); để styleWithCSS thì trình duyệt
    chỉ đặt vertical-align, chữ vẫn nguyên cỡ và đẩy cao dòng cho tới khi mở lại tệp */
const runCmd = (cmd: string, val?: string) => {
  const tag = cmd === 'subscript' || cmd === 'superscript'; if (tag) document.execCommand('styleWithCSS', false, 'false');
  document.execCommand(cmd, false, val); if (tag) document.execCommand('styleWithCSS', false, 'true');
};
/** hộp Phông chữ đặt chỉ số trên/dưới kèm cỡ chữ trong cùng thẻ: chuyển thành <sup>/<sub> bên trong để chữ nhỏ lại đúng tỉ lệ của cỡ đang đặt */
const scriptTags = (root: Element | null) => root?.querySelectorAll<HTMLElement>('span[style*="vertical-align"]').forEach((e) => {
  const v = e.style.verticalAlign, tag = v === 'sub' ? 'sub' : v === 'super' ? 'sup' : ''; if (!tag || !e.style.fontSize || e.closest('sup, sub')) return;
  const s = window.getSelection(), r = s?.rangeCount ? s.getRangeAt(0) : null, k = r && [r.startContainer, r.startOffset, r.endContainer, r.endOffset] as const;
  e.style.verticalAlign = ''; const x = document.createElement(tag); x.append(...Array.from(e.childNodes)); e.append(x);
  if (k && root.contains(k[0]) && root.contains(k[2])) { const n = document.createRange(); try { n.setStart(k[0], k[1]); n.setEnd(k[2], k[3]); s!.removeAllRanges(); s!.addRange(n); } catch { /* giữ con trỏ trình duyệt đặt */ } }
});
const FAST_CSS: Record<string, (v: string) => Record<string, string>> = (() => { const bg = (v: string) => ({ 'background-color': /^(transparent|none)$/i.test(v) ? 'transparent' : v }); return { fontName: (v) => ({ 'font-family': v }), foreColor: (v) => ({ color: v }), hiliteColor: bg, backColor: bg }; })();
const DECO_CMD: Record<string, DecoKind> = { underline: 'underline', strikeThrough: 'line-through' };
const SCRIPT_CMD: Record<string, 'sub' | 'super'> = { subscript: 'sub', superscript: 'super' };
const TYPING_CMDS = new Set(['bold', 'italic', 'underline', 'strikeThrough', 'subscript', 'superscript', 'foreColor', 'hiliteColor', 'fontName', 'fontSize', 'backColor']);

/** nhãn Chữ bao quanh theo loại đối tượng (cùng thứ tự với WRAPS) */
const OBJ_WRAPS = {
  h: ['Hình cùng dòng với chữ', 'Chữ bao quanh hình (hình vuông)', 'Chữ bao khít theo hình', 'Chữ xuyên qua hình', 'Chữ ở trên và dưới hình', 'Hình nằm sau chữ', 'Hình nằm trước chữ (che chữ)'],
  o: ['Đối tượng cùng dòng với chữ', 'Chữ bao quanh đối tượng (hình vuông)', 'Chữ bao khít theo đối tượng', 'Chữ xuyên qua đối tượng', 'Chữ ở trên và dưới đối tượng', 'Đối tượng nằm sau chữ', 'Đối tượng nằm trước chữ (che chữ)'],
};
export default function Writer({ theme, setTheme, onHome, fileName, initialFile, onFileName, onDirty, openExternal, newDoc, template, docId, sample, startDirty, pane }: AppProps) {
  const splitRef = useRef<SplitHost | null>(null), tabRef = useActiveRef();
  // Chia đôi: phím tắt, vùng chọn chỉ vùng đang dùng xử lý
  const activeRef = useMemo(() => ({ get current() { return tabRef.current && (pane ? pane.low : !splitRef.current?.low); } }), []); // eslint-disable-line react-hooks/exhaustive-deps
  const docActive = useContext(ShownDocCtx); // hiện trên màn hình, kể cả khi là tài liệu kia của Xem song song
  const bodyRef = useRef<HTMLDivElement | null>(null);
  /* cửa sổ mới / chia đôi: cùng tài liệu, đồng bộ qua BroadcastChannel (#writer:Ten;sync=id) */
  const syncId = useMemo(() => pane?.id ?? /[;&]sync=([\w-]+)/.exec(location.hash)?.[1] ?? null, []); // eslint-disable-line react-hooks/exhaustive-deps
  const paneMode = !!pane;
  const chanRef = useRef<BroadcastChannel | null>(null);
  const fromPeer = useRef(false);
  /** đã gõ ở cửa sổ này sau khi nhận nội dung của cửa sổ kia: lần báo đổi gộp cả hai thì vẫn phải gửi đi, không thì chữ vừa gõ không sang cửa sổ kia */
  const typedSince = useRef(false);
  const pendingDoc = useRef<DocSync | null>(null), sentSig = useRef('');
  // bản sao (cửa sổ mới, ngăn chia đôi/xem song song): chờ nhận nội dung từ bản chính rồi mới phát thay đổi của mình
  const helloSent = useRef(false);
  const gotDoc = useRef(!syncId);
  const [split, setSplit0] = useState<SplitHost | null>(null), [splitPct, setSplitPct] = useState(50), [splitDir, setSplitDir0] = useState<SplitDir>(savedSplitDir);
  const setSplit = (h: SplitHost | null) => { splitRef.current = h; setSplit0(h); };
  const chanIdRef = useRef<string | null>(syncId);
  const [chanOn, setChanOn] = useState<string | null>(null);

  const coverRef = useRef<HTMLDivElement | null>(null);
  /** Vùng soạn trang bìa gần nhất: dạng xem Bố cục web, Dàn ý, Bản nháp không hiện trang bìa (vùng soạn bị gỡ) – giữ nội dung để lưu và hiện lại */
  const coverLast = useRef<HTMLDivElement | null>(null);
  const setCoverEl = useCallback((el: HTMLDivElement | null) => {
    if (el && el !== coverLast.current) { if (coverLast.current) el.innerHTML = coverLast.current.innerHTML; coverLast.current = el; }
    coverRef.current = el;
  }, []);
  const flowRef = useRef<HTMLDivElement | null>(null);
  useEffect(() => installCaret(), []);
  const [scrollEl, setScrollEl] = useState<HTMLDivElement | null>(null), scrollElRef = useRef(scrollEl); scrollElRef.current = scrollEl;
  const selLay = useRef<ReturnType<typeof selLayer> | null>(null); // lớp vẽ vùng bôi đen (writer/sel-band.ts)
  const gridLay = useRef<ReturnType<typeof gridLayer> | null>(null); // đường lưới bảng, ranh giới đoạn (writer/grid-lines.ts)
  // điện thoại, màn ngoài máy gập: trang A4 (794 px) vừa bề rộng màn hình
  const [zoom, setZoom] = useState(() => pane?.zoom0 ?? fitZoom(794, 100));
  const zoomRef = useRef(zoom); zoomRef.current = zoom;
  /* Xem nhiều trang (W18) như Word: thu nhỏ hoặc màn hình rộng đủ chỗ thì các trang xếp cạnh nhau thành lưới (cột CSS có
     column-wrap, vẫn soạn thảo được). mpOne = mức thu phóng người dùng chọn "Một trang" (ép một trang mỗi hàng ở đúng mức đó). */
  const MPG = 24; // khe ngang giữa hai trang (px ở 100%)
  /* lưới nhiều trang cần cột CSS có column-wrap/column-height (Chromium ≥ 145, WebView2 trên Windows). WebKit (bản macOS) chưa có:
     cột tràn ngang, trang chồng lệch lộn xộn (ảnh 21:56 17/12) → xem một cột thẳng hàng, ổn định như ở 100% */
  const MP_GRID = useMemo(() => { try { return CSS.supports('column-wrap', 'wrap') && CSS.supports('column-height', '1px'); } catch { return false; } }, []);
  const [mpCols, setMpCols] = useState(1);
  const [mpOne, setMpOne] = useState<number | null>(null);
  const mpRef = useRef<HTMLDivElement | null>(null);
  const mpColsRef = useRef(1); mpColsRef.current = mpCols;
  /* WebKit (Mac/iPhone) chưa có column-wrap → lưới nhiều trang dựng bằng BẢN SAO từng trang (mp-mirror): tài liệu thật vẫn chia
     trang một cột (ẩn đi, vẫn đo được), mỗi ô lưới là bản sao tĩnh của khung trang cắt đúng trang k. Bấm vào một trang → về
     xem một cột ở cùng mức thu phóng, đặt con trỏ đúng chỗ vừa bấm (như Word khi bấm vào trang ở chế độ nhiều trang). */
  const [mirN, setMirN] = useState(1);
  const [mirW, setMirW] = useState(0); // bề ngang lưới bản sao (px ở 100%) = khung nhìn – các trang tự xuống hàng
  const mirRef = useRef<HTMLDivElement | null>(null);
  const mirClick = useRef<{ k: number; x: number; y: number } | null>(null);
  const buildMirRef = useRef<() => void>(() => {});
  const mpFlat = useRef(0);
  /** chạy fn ở bố cục một cột (đo, chia trang theo tọa độ dọc liền mạch) rồi trả lại lưới nhiều trang, giữ nguyên chỗ cuộn */
  const withFlat = <T,>(fn: () => T): T => {
    const mp = mpRef.current;
    if (!mp || mpFlat.current || !mp.classList.contains('on')) return fn();
    const sc = mp.closest<HTMLElement>('.writer-scroll'); const st = sc?.scrollTop ?? 0, sl = sc?.scrollLeft ?? 0;
    mpFlat.current++;
    mp.classList.remove('on');
    try { return fn(); } finally {
      mp.classList.add('on'); mpFlat.current--;
      if (sc) { sc.scrollTop = st; sc.scrollLeft = sl; }
    }
  };
  const [view, setViewRaw] = useState<View>('print');
  const viewKeep = useRef(new ViewKeep());
  const setView = (v: View) => { if (v === 'read') { if (pane) { pane.act().read(); return; } setSplit(null); } if (v !== view) viewKeep.current.take(scrollEl, bodyRef.current); setViewRaw(v); };
  // màn cảm ứng: điện thoại đang thu nhỏ trang (~45 %) cho vừa bề rộng → vào Chế độ đọc chữ quá nhỏ; đọc ở 100 % (cột chữ rộng bằng màn,
  // như Word di động dàn lại chữ), thoát thì trả lại độ thu phóng cũ. Máy tính, màn trong (đã 100 %) không đổi.
  const readZoomBack = useRef<number | null>(null);
  useEffect(() => {
    if (currentFormFactor() === 'desktop') return;
    if (view === 'read') { if (zoomRef.current < 100) { readZoomBack.current = zoomRef.current; setZoom(100); } }
    else if (readZoomBack.current !== null) { setZoom(readZoomBack.current); readZoomBack.current = null; }
  }, [view]); // eslint-disable-line react-hooks/exhaustive-deps
  const viewSeen = useRef(view);
  useLayoutEffect(() => { if (viewSeen.current === view) return; viewSeen.current = view; viewKeep.current.restore(scrollEl, bodyRef.current); }, [view]); // eslint-disable-line react-hooks/exhaustive-deps
  /* Màn cảm ứng: tài liệu có trang ngang rộng hơn màn hình thì trang dọc nằm giữa vùng rộng ấy, mở ra bị cắt mép phải. Bề rộng vùng cuộn
     đổi (mở tệp, chia trang xong, thu phóng) → đưa trang đang xem vào giữa màn; trang rộng hơn màn thì giữ tâm đang xem. Tự cuộn ngang thì thôi. */
  useEffect(() => {
    const sc = scrollEl, body = bodyRef.current;
    if (!sc || !body || currentFormFactor() === 'desktop') return;
    let sw = 0, cw = 0, mid = 0.5, raf = 0;
    const onScroll = () => { if (sc.scrollWidth === sw) mid = (sc.scrollLeft + sc.clientWidth / 2) / sw; };
    const fit = () => {
      raf = 0;
      if (sc.scrollWidth === sw && sc.clientWidth === cw) return;
      sw = sc.scrollWidth; cw = sc.clientWidth;
      if (sw <= cw + 1) { mid = 0.5; return; }
      const b = sc.getBoundingClientRect(), y = b.top + b.height / 2;
      const pg = Array.from(body.querySelectorAll<HTMLElement>('.sheet')).map((e) => e.getBoundingClientRect()).find((r) => r.width > 0 && r.bottom > y);
      sc.scrollLeft = pg && pg.width <= cw ? sc.scrollLeft + pg.left + pg.width / 2 - b.left - cw / 2 : mid * sw - cw / 2;
    };
    const ro = new ResizeObserver(() => { if (!raf) raf = requestAnimationFrame(fit); });
    ro.observe(body); ro.observe(sc); sc.addEventListener('scroll', onScroll, { passive: true });
    return () => { ro.disconnect(); cancelAnimationFrame(raf); sc.removeEventListener('scroll', onScroll); };
  }, [scrollEl, view]);
  const [focusMode, setFocusMode] = useState(false), touchUi = useFormFactor().ff !== 'desktop';
  const [ppMode, setPpMode] = useState(false); // chế độ Xem trước khi in toàn màn hình (Ctrl+F2)
  const [showRuler, setShowRuler] = useState(() => currentFormFactor() === 'desktop');
  /** Con trỏ thụt lề trên thước của đoạn đang đặt con trỏ (px tính từ mép trái trang, chưa thu phóng) như Word:
      cl/cr = vùng chứa (lề trang hoặc ô bảng), first = dòng đầu, left = các dòng sau (thụt treo/lề trái), right = lề phải */
  const [rul, setRul] = useState<null | { cl: number; cr: number; first: number; left: number; right: number; w?: number; ml?: number; mr?: number; even?: boolean }>(null);
  const [rulCol, setRulCol] = useState(0); // xem nhiều trang: cột (trong hàng trang) của trang có con trỏ – thước đặt trên trang đó
  const [rulDrag, setRulDrag] = useState<null | { x: number; y: number; label: string }>(null);
  const [rulT, setRulT] = useState<number[] | null>(null); // mép các cột của bảng chứa con trỏ (con trỏ Di chuyển cột bảng trên thước)
  // điện thoại / màn ngoài máy gập: ngăn Dẫn hướng đóng sẵn như Word di động (mở lại ở Xem › Ngăn Dẫn hướng)
  const [navWant, setNavWant] = useState(() => currentFormFactor() === 'desktop');
  // Chia màn hình: vùng của tài liệu hẹp thì tạm cất ngăn Dẫn hướng cho trang đủ chỗ, thoát ra thì hiện lại; bấm nút vẫn mở được
  const sbs = useSbs(), [navNarrow, setNavNarrow] = useState(false), [navForce, setNavForce] = useState(false);
  const navTuck = sbs.on && navNarrow && !navForce, showNav = navWant && !navTuck;
  const toggleNav = () => { if (navWant && navTuck) setNavForce(true); else { setNavWant(!showNav); setNavForce(false); } };
  // Bề rộng ngăn Dẫn hướng: kéo cạnh phải để đổi, bấm đúp về mặc định (lưu cho lần sau)
  const [navW, setNavW] = useState(() => Math.max(180, Math.min(600, +(localStorage.getItem('poffice.writerNavW') ?? 0) || 240)));
  const navDragW = (e: React.PointerEvent) => {
    if (e.button !== 0) return;
    e.preventDefault();
    const x0 = e.clientX, w0 = navW; let w = w0;
    const mv = (ev: PointerEvent) => { w = Math.max(180, Math.min(Math.min(600, window.innerWidth * 0.5), w0 + ev.clientX - x0)); setNavW(w); };
    const up = () => { window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); localStorage.setItem('poffice.writerNavW', String(Math.round(w))); };
    window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up);
  };
  useEffect(() => {
    setNavForce(false); const ws = sbs.on && scrollEl?.closest('.workspace'); if (!ws) return;
    const ro = new ResizeObserver(() => setNavNarrow(ws.clientWidth < 760)); ro.observe(ws); setNavNarrow(ws.clientWidth < 760);
    return () => ro.disconnect();
  }, [sbs.on, scrollEl]);
  const showNavRef = useRef(showNav); showNavRef.current = showNav;
  const [findTab, setFindTab] = useState<FindTab>('find');
  const findSharedOpen = useRef(false);
  /* ngăn Dẫn hướng: Đề mục / Kết quả tìm (Ctrl+F như Word) */
  const [navQ, setNavQ] = useState('');
  const [navTab, setNavTab] = useState<'head' | 'page' | 'res'>('head');
  /** ngăn Dẫn hướng: số cấp đề mục hiện (0 = tất cả) – nhớ giữa các lần mở */
  const [navMax, setNavMax] = useState(() => Math.max(0, Math.min(9, +(localStorage.getItem('poffice.writerNavMax') ?? 0) || 0)));
  const [navFold, setNavFold] = useState<Set<number>>(() => new Set()); // đề mục đang thu gọn trong ngăn Dẫn hướng (theo thứ tự)
  /* đề mục đang tô ở ngăn Dẫn hướng: theo con trỏ khi vừa bấm hoặc gõ, theo trang đang xem khi cuộn (như Word). Giữ ngoài state, tô thẳng vào danh sách
     để cuộn tài liệu dài không phải vẽ lại cả màn hình. hold: tới lúc đó, cú cuộn là do lệnh đưa con trỏ vào tầm nhìn, không phải người dùng kéo */
  const navAt = useRef<{ cur: number; hold: number; byView: boolean; node: Node | null; off: number }>({ cur: -1, hold: 0, byView: true, node: null, off: 0 });
  const navListRef = useRef<HTMLDivElement | null>(null);
  useLayoutEffect(() => markNav(navListRef.current, navAt.current.cur));
  const [navDrop, setNavDrop] = useState<{ i: number; after: boolean } | null>(null);
  const navDrag = useRef<number | null>(null);
  const [headsN, setHeadsN] = useState(0);
  const [navRes, setNavRes] = useState<{ n: number; cur: number; list: { pre: string; hit: string; post: string }[] }>({ n: 0, cur: -1, list: [] });
  const navInput = useRef<HTMLInputElement | null>(null);
  const [grid, setGrid] = useState<{ on: boolean; mode: 'lines' | 'grid'; pitch: 'line' | '5' | '10' }>({ on: false, mode: 'lines', pitch: 'line' });
  const gridOnRef = useRef(false);
  gridOnRef.current = grid.on && grid.pitch === 'line' && grid.mode === 'lines';
  const [showMarks, setShowMarks] = useState(false);
  // Ranh giới văn bản: khung vùng soạn thảo của trang (như Word) hoặc khung từng đoạn; mặc định bật, ghi nhớ lựa chọn
  // Vẽ bảng bằng bút / Tẩy (như Word)
  const [drawTbl, setDrawTbl] = useState<'draw' | 'erase' | null>(null);
  // đường lưới của bảng không viền: luôn hiện khi mở phần mềm, tắt chỉ có tác dụng trong lần dùng đó (lỡ bấm tắt không mất hẳn); Không viền thì hiện lại
  const [tblGrid, setTblGrid] = useState(true);
  // Ranh giới văn bản: khung vùng soạn thảo của trang và khung từng đoạn văn tích riêng, bật được cả hai; on: nút trên Ribbon tắt/bật lại đúng lựa chọn đang có
  const [bounds, setBounds] = useState<{ on: boolean; area: boolean; para: boolean }>(() => {
    try {
      const v = localStorage.getItem('poffice.writer.bounds3'); if (v) return JSON.parse(v);
      const o = JSON.parse(localStorage.getItem('poffice.writer.bounds2') ?? 'null'); if (o) return { on: !!o.on, area: o.mode === 'area', para: o.mode !== 'area' };
      const old = localStorage.getItem('poffice.writer.bounds'); if (old) return { on: !!JSON.parse(old).on, area: false, para: true };
    } catch { /* bỏ qua */ }
    return { on: true, area: false, para: true }; // mặc định khung từng đoạn văn
  });
  useEffect(() => { try { localStorage.setItem('poffice.writer.bounds3', JSON.stringify(bounds)); } catch { /* bỏ qua */ } }, [bounds]);
  const showArea = bounds.on && bounds.area, showPara = bounds.on && bounds.para, showBounds = showArea || showPara;
  const tickBounds = (k: 'area' | 'para') => setBounds((b) => { const n = { ...b, [k]: !(b.on && b[k]) }; if (!b.on) n[k === 'area' ? 'para' : 'area'] = false; return { ...n, on: n.area || n.para, ...(n.area || n.para ? {} : { [k]: true }) }; });
  const [showCrop, setShowCrop] = useState(true);
  const [showComments, setShowComments] = useState(() => currentFormFactor() === 'desktop');
  const [fmtRaw, setFmt] = useState({ b: false, i: false, u: false, s: false, sub: false, sup: false, align: 'left', font: 'Times New Roman', size: '13', block: 'p', ps: 'Normal', psMix: false, cs: '', ul: false, ol: false, indL: '0', spB: '0', spA: '6' });
  let fmt = fmtRaw; // đang chọn cả hình: các nút theo hình đó (gán lại ở dưới, sau objGeo), không theo chữ quanh con trỏ
  const [inTable, setInTable] = useState(false);
  /** mục danh sách có con trỏ → thẻ ngữ cảnh Danh sách (kiểu, cấp, đánh số, thụt lề) */
  const [listInfo, setListInfo] = useState<null | { kind: 'ul' | 'ol'; sym: string; nf: string; level: number; start: number; num: number; gap: number }>(null);
  const [heads, setHeads] = useState<{ level: number; text: string; idx: number; num?: string; caps?: boolean; font?: string; italic?: boolean }[]>([]);
  if (headsN !== heads.length) { setHeadsN(heads.length); if (navFold.size) setNavFold(new Set()); } // thêm/bớt đề mục → thứ tự đổi, mở lại hết
  const [words, setWords] = useState(0);
  const [pagesN, setPagesN] = useState(2);
  const [curPage, setCurPage] = useState(1);
  /** trang đang nhìn thấy khi con trỏ không nằm trong khung nhìn (cuộn đi, chỉ xem): dải trạng thái theo chỗ đang xem như Word; null: theo con trỏ */
  const [viewPage, setViewPage] = useState<number | null>(null);
  useEffect(() => {
    if (!scrollEl) return; let t = 0;
    const upd = () => {
      t = 0; const v = scrollEl.getBoundingClientRect(), a = window.getSelection(), n = a?.rangeCount ? a.focusNode : null; if (!v.height) return;
      if (n && scrollEl.contains(n) && (bodyRef.current?.contains(n) || coverRef.current?.contains(n))) { const r = (n.nodeType === 1 ? (n as Element) : n.parentElement)!.getBoundingClientRect(); if (r.bottom > v.top && r.top < v.bottom) { setViewPage(null); return; } }
      const sh = scrollEl.querySelectorAll('.body-sec > .sheet'), mid = v.top + v.height / 2; let lo = 0, hi = sh.length - 1, k = -1;
      while (lo <= hi) { const m = (lo + hi) >> 1; if (sh[m].getBoundingClientRect().top <= mid) { k = m; lo = m + 1; } else hi = m - 1; }
      if (sh.length) setViewPage(k < 0 && !coverRef.current?.isConnected ? 1 : k + 1);
    };
    const go = () => { if (!t) t = window.setTimeout(upd, 120); };
    scrollEl.addEventListener('scroll', go, { passive: true }); document.addEventListener('selectionchange', go);
    return () => { clearTimeout(t); scrollEl.removeEventListener('scroll', go); document.removeEventListener('selectionchange', go); };
  }, [scrollEl]);
  const [lineNos, setLineNos] = useState<{ y: number; n: number }[]>([]);
  // mỗi trang thuộc section nào: viền trang của section (null = section cuối → viền tài liệu), có phải trang đầu section
  const [pageSecs, setPageSecs] = useState<{ b: PageBorder | null | 'final'; first: boolean; sec: number }[]>([]);
  const pageSecsRef = useRef(pageSecs); pageSecsRef.current = pageSecs;
  // dữ liệu đầu/chân trang + số trang của các section kết thúc bằng dấu ngắt (data-hf), section cuối dùng hf + setup
  const [brkData, setBrkData] = useState<(SecData | null)[]>([]);
  const brkSig = useRef('');
  const [textLines, setTextLines] = useState<number[]>([]); // đáy từng dòng chữ (px) – kẻ lưới theo dòng
  const [comments, setComments0] = useState<Comment[]>(sample ? [{ id: 'c-seed', quote: 'Khung mẫu gồm khung hành chính nét đôi…', text: 'Đề nghị bổ sung hình minh họa cho từng khung mẫu.', resolved: false, author: 'Lê Chi', time: '2026-12-14T11:02' }] : []);
  const [track, setTrack] = useState(false);
  const [trackLocked, setTrackLocked] = useState(false);
  const [trackFor, setTrackFor] = useState<'all' | 'me'>('all');
  const [markup, setMarkup] = useState(() => (currentFormFactor() === 'desktop' ? 'all' : 'simple')); // di động: Đánh dấu đơn giản – biểu tượng nhận xét bên lề, chạm mới mở ngăn
  const [showInsDel, setShowInsDel] = useState(true);
  const [showFmtMarks, setShowFmtMarks] = useState(true);
  const [showCmtMarks, setShowCmtMarks] = useState(true);
  // Ngăn Nhận xét theo Hiển thị đánh dấu (như Word): Tất cả → luôn hiện; Đơn giản → chỉ khi bật Hiện nhận xét
  // (không thì lề phải có biểu tượng nhận xét); Không đánh dấu / Bản gốc → ẩn
  // Người dùng tự bật/tắt ngăn (nút Nhận xét trên thanh tiêu đề, dấu × của ngăn): bật thì hiện cả khi chưa có nhận xét nào, tắt thì ẩn cả ở Tất cả đánh dấu
  const [cmtPick, setCmtPick] = useState<boolean | null>(null);
  const changeMarkup = (m: string) => { setMarkup(m); setShowComments(m === 'all'); setCmtPick(null); };
  const [cmtIcons, setCmtIcons] = useState<{ cid: string; y: number }[]>([]);
  const cmtPaneOn = showCmtMarks && (markup === 'all' || (markup === 'simple' && showComments));
  const cmtShown = cmtPick ?? (cmtPaneOn && (comments.length > 0 || track));
  const cmtIconsOn = showCmtMarks && ((markup === 'simple' && !showComments) || (markup === 'all' && cmtPick === false));
  const [hiddenAuthors, setHiddenAuthors] = useState<string[]>([]);
  const [reviewPane, setReviewPane] = useState(false);
  const [stylesPane, setStylesPane] = useState(false);
  // Kiểu (Style): kiểu dựng sẵn đã sửa + kiểu người dùng; kiểu đã xóa (bỏ khỏi styles.xml khi lưu)
  // tài liệu mới: lấy các kiểu đã lưu "Dùng cho cả tài liệu mới"; mở tệp thì thay bằng kiểu của tệp
  const [userStyles, setUserStylesState] = useState<StyleDef[]>(() => templateStyles());
  // bản hiện hành đọc được ngay (chưa đợi vẽ lại) – bộ Hoàn tác chụp kèm kiểu và đầu/chân trang (writer/history.ts)
  const stylesNow = useRef(userStyles);
  const setUserStyles = useCallback((v: StyleDef[] | ((cur: StyleDef[]) => StyleDef[])) => { stylesNow.current = typeof v === 'function' ? v(stylesNow.current) : v; setUserStylesState(stylesNow.current); }, []);
  const [stylesDeleted, setStylesDeleted] = useState<string[]>([]);
  const allSt = useMemo(() => allStyles(userStyles), [userStyles]);
  const allStRef = useRef(allSt); allStRef.current = allSt;
  const [styleDlg, setStyleDlg] = useState<{ init: StyleDef; isNew: boolean; from?: HTMLElement[]; tab?: StyleDlgTab; lvl?: number } | null>(null);
  /** Vị trí dấu đầu dòng/số và chữ của đoạn đang chọn (kiểu có đánh số) */
  const [numPos, setNumPos] = useState<{ blocks: HTMLElement[]; styleId: string; left: number; first: number; scope: 'para' | 'style' } | null>(null);
  const [manageSt, setManageSt] = useState(false);
  /* chính tả: các nút chữ trong thân tài liệu tại thời điểm mở hộp thoại */
  const spellNodes = useRef<Text[]>([]);
  const [spellSegs, setSpellSegs] = useState<{ id: string; text: string }[]>([]);
  const openSpell = () => {
    const ed = bodyRef.current; if (!ed) return;
    const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, { acceptNode: (n) => ((n.parentElement?.closest('.toc, .pg-gap, .fld, .kobj, del, .ln-layer, .obj-layer') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT)) });
    const nodes: Text[] = []; let n: Node | null;
    while ((n = walker.nextNode())) nodes.push(n as Text);
    spellNodes.current = nodes;
    setSpellSegs(nodes.map((t, i) => ({ id: String(i), text: t.nodeValue ?? '' })).filter((x) => /\p{L}/u.test(x.text)));
    setDialog('spell');
  };
  const spellReplace = (id: string, m: Miss, to: string) => {
    const t = spellNodes.current[+id]; if (!t || !t.isConnected) return;
    const v = t.nodeValue ?? ''; if (v.slice(m.start, m.end) !== m.word) return;
    t.nodeValue = v.slice(0, m.start) + to + v.slice(m.end);
    setSpellSegs((segs) => segs.map((sg) => (sg.id === id ? { ...sg, text: t.nodeValue ?? '' } : sg)));
    afterChange();
  };
  /* ---------- dấu trang, tham chiếu chéo, danh mục hình/bảng, căn đối tượng, bao quanh ---------- */
  const bookmarks = () => Array.from(bodyRef.current?.querySelectorAll<HTMLElement>('a.bm[id]') ?? []).map((a) => a.id);
  const addBookmark = (name: string) => { const id = name.trim().replace(/\s+/g, '_'); if (!id) return; if (bookmarks().includes(id)) return notify('Đã có dấu trang này.'); 
    // dấu trang đặt ở đầu vùng đang chọn, chữ đang chọn giữ nguyên (chèn bằng insertHTML sẽ thay mất chữ); chọn trọn đoạn thì dấu trang bao cả đoạn
    restore();
    const s = window.getSelection(), r = s?.rangeCount ? s.getRangeAt(0).cloneRange() : null, ed = r ? editorOf(r.startContainer) : null;
    if (!s || !r || !ed) return notify('Đặt con trỏ vào chỗ cần đánh dấu.');
    const blk = (r.startContainer.nodeType === 1 ? r.startContainer as HTMLElement : r.startContainer.parentElement)?.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li');
    const a = document.createElement('a'); a.id = id; a.className = 'bm';
    const whole = !!blk && !r.collapsed && r.toString().replace(/\s+/g, ' ').trim() === blockText(blk);
    const at = r.cloneRange(); at.collapse(true);
    if (whole) { a.dataset.span = '1'; blk!.insertBefore(a, blk!.firstChild); } else at.insertNode(a);
    const keep = document.createRange(); keep.setStartAfter(a); if (r.collapsed) keep.collapse(true); else keep.setEnd(r.endContainer, r.endOffset);
    s.removeAllRanges(); s.addRange(keep); afterChange(); notify(`Đã thêm dấu trang “${id}”.`); };
  const goBookmark = (id: string) => { const a = bodyRef.current?.querySelector<HTMLElement>(`a.bm[id="${CSS.escape(id)}"]`); if (!a) return; reveal(a, { block: 'center', behavior: 'smooth' }); const r = document.createRange(); r.setStartAfter(a); r.collapse(true); const s = window.getSelection(); s?.removeAllRanges(); s?.addRange(r); };
  const removeBookmark = (id: string) => { bodyRef.current?.querySelector(`a.bm[id="${CSS.escape(id)}"]`)?.remove(); afterChange(); };
  /** Mục tiêu tham chiếu: đề mục, chú thích (Bảng/Hình), dấu trang, chú thích cuối trang */
  const xrefTargets = (): XrefTarget[] => {
    const ed = bodyRef.current; if (!ed) return [];
    const out: XrefTarget[] = [];
    const short = (t: string) => (t.length > 90 ? t.slice(0, 90) + '…' : t);
    Array.from(ed.querySelectorAll<HTMLElement>(HEAD_QUERY)).filter((h) => !h.closest('.toc') && blockText(h)).forEach((h) => { const num = blockNum(h), text = blockText(h); out.push({ kind: 'Đề mục', id: '', num, text, label: short((h.dataset.sn ?? h.dataset.hn ? (h.dataset.sn ?? h.dataset.hn) + ' ' : '') + text), el: h }); });
    Array.from(ed.querySelectorAll<HTMLElement>('p')).filter((c) => !c.closest('.toc') && (c.classList.contains('caption') || /^(Bảng|Hình|Biểu đồ|Sơ đồ)\s/.test(c.dataset.sn ?? ''))).forEach((c) => { const num = blockNum(c), text = blockText(c); if (!text && !num) return; out.push({ kind: num.split(/\s/)[0] && /\s/.test(num) ? num.replace(/\s+\S+$/, '') : 'Chú thích', id: '', num, text, label: short((c.dataset.sn ? c.dataset.sn + ' ' : '') + text), el: c }); });
    Array.from(ed.querySelectorAll<HTMLElement>('a.bm[id]')).filter((a) => !/^_(Toc|Ref|Hlk|GoBack)/.test(a.id)).forEach((a) => out.push({ kind: 'Dấu trang', id: a.id, num: '', text: a.id, label: a.id, el: a }));
    Array.from(ed.querySelectorAll<HTMLElement>('sup.fnref')).forEach((f, i) => out.push({ kind: 'Chú thích cuối trang', id: f.id || `_fn${i + 1}`, num: (f.textContent ?? '').trim(), text: (f.textContent ?? '').trim(), label: t18('Chú thích ' + (f.dataset.fl || (f.textContent ?? '').trim())), el: f }));
    return out;
  };
  const xrLoop = useRef(0);
  const xrefPage = useRef<(el: HTMLElement) => string>(() => '1');
  const insertXref = (t: XrefTarget, what: 'text' | 'num' | 'page') => {
    const ed = bodyRef.current; if (!ed) return;
    restore(); // con trỏ về chỗ chèn trước khi đụng tới đích
    const sel = window.getSelection(); const keep = sel?.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
    // neo đích: đề mục/chú thích Bảng, Hình → dấu trang bao trọn đoạn (_Ref…, như Word); dấu trang có sẵn dùng tên của nó
    let id = t.id;
    if (t.el.matches('sup.fnref')) { if (!t.el.id) t.el.id = id; }
    else if (!t.el.matches('a.bm')) id = ensureAnchor(t.el, ed);
    if (keep) { sel!.removeAllRanges(); sel!.addRange(keep); }
    const w: XrefWhat = what;
    const v = xrefValue(ed, id, w, xrefPage.current) ?? (w === 'num' ? t.num : w === 'text' ? t.text : '') ?? '';
    if (!v) { notify(w === 'num' ? 'Mục này không có số để tham chiếu. Hãy chọn Văn bản hoặc Số trang.' : 'Không lấy được nội dung để tham chiếu.'); return; }
    insertHTML(`<a href="#${encodeURIComponent(id)}" class="xref" data-xref="${w}" data-xv="${v.replace(/&/g, '&amp;').replace(/"/g, '&quot;')}">${v.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</a>`);
  };
  /** nhảy tới đích của liên kết trong tài liệu (#tên dấu trang / id khối); liên kết ngoài mở bằng trình duyệt */
  const followLink = (a: HTMLElement) => {
    const h = a.getAttribute('href') ?? '';
    if (/^(https?:|mailto:)/i.test(h)) { window.open(h, '_blank', 'noopener'); return; }
    if (!h.startsWith('#')) return;
    let id = h.slice(1); try { id = decodeURIComponent(id); } catch { /* giữ nguyên */ }
    const d = bodyRef.current ? xrefDest(bodyRef.current, id) : null;
    if (!d) { notify('Không tìm thấy vị trí được liên kết (có thể đã bị xóa).'); return; }
    const el = d.block ?? d.anchor;
    bodyRef.current?.focus({ preventScroll: true });
    const r = document.createRange();
    if (d.anchor.tagName === 'A' && d.anchor.parentNode) r.setStartAfter(d.anchor); else r.selectNodeContents(el);
    r.collapse(true);
    const s2 = window.getSelection(); s2?.removeAllRanges(); s2?.addRange(r);
    reveal(el, { block: 'center' });
  };
  /** Cập nhật mọi tham chiếu chéo (như chọn tất cả rồi F9 trong Word) */
  const updateXrefs = () => { const ed = bodyRef.current; if (!ed) return; const n = refreshXrefs(ed, xrefPage.current, true); if (n) afterChange(); const lost = Array.from(ed.querySelectorAll<HTMLElement>('a.xref')).filter((a) => a.dataset.xv === LOST).length; if (lost) return notify(`${lost} tham chiếu mất đích (đề mục hoặc dấu trang đã bị xóa) – được ghi “${LOST}”.`); notify(n ? `Đã cập nhật ${n} tham chiếu.` : 'Các tham chiếu đã đúng, không có gì phải cập nhật.'); };
  /** Cập nhật trường (F9): số chú thích, tham chiếu chéo, mục lục, danh mục hình, bảng */
  const updateFields = (quiet = false) => {
    const ed = bodyRef.current; if (!ed) return;
    let n = refreshSeq(ed, fmtNumber, headLevelOf, HEAD_QUERY, true) + refreshXrefs(ed, xrefPage.current, true); const toc = ed.querySelectorAll('.toc[data-toc]').length;
    if (toc) { fillTocRef.current?.(true); n += refreshXrefs(ed, xrefPage.current, true); }
    if (n || toc) afterChange();
    if (!quiet) notify(!n && !toc ? 'Không có trường nào phải cập nhật.' : `Đã cập nhật${toc ? ' mục lục, danh mục' : ''}${toc && n ? ' và' : ''}${n ? ` ${n} trường` : ''}.`);
  };
  /** Chú thích Hình/Bảng như Word: đoạn riêng kiểu Caption, số là trường SEQ tự chạy theo thứ tự. Bảng: phía trên bảng; hình: phía dưới đoạn chứa hình */
  const capNum = useRef<CapNum | null>(null);
  /** cách đánh số chú thích đang dùng: vừa đặt, hoặc theo chú thích gần nhất trong tài liệu */
  const capNow = (label?: string): CapNum => { const ed = bodyRef.current, l = ed ? (label ? [label] : ['Hình', 'Bảng']).flatMap((x) => captionsOf(ed, x)) : []; return (l.length ? capNumOf(l[l.length - 1]) : null) ?? capNum.current ?? { f: 'ARABIC' }; };
  const applyCapNum = (n: CapNum) => {
    capNum.current = n; const ed = bodyRef.current; if (!ed) return;
    oneChange(() => { for (const l of CAP_LABELS) captionsOf(ed, l).forEach((p) => { if (!p.closest('.toc')) setCapNum(p, l, n); }); refreshSeq(ed, fmtNumber, headLevelOf, HEAD_QUERY); refreshXrefs(ed, xrefPage.current, false, 'other'); fillTocRef.current?.(); });
  };
  const insertCaption = (label: 'Bảng' | 'Hình') => {
    const ed = bodyRef.current; if (!ed) return;
    const obj = selObjs.find((o) => ed.contains(o));
    if (!obj) restore();
    const s = window.getSelection(), an = obj ?? s?.anchorNode ?? null;
    if (!an || !ed.contains(an)) return notify('Đặt con trỏ vào chỗ cần chú thích.');
    const capFmt = capNow(captionsOf(ed, label).length ? label : undefined);
    oneChange(() => {
      // chú thích của bản cũ ghi số bằng chữ thường → đổi thành số tự chạy để đánh chung một dãy
      ed.querySelectorAll<HTMLElement>('p.caption').forEach((c) => {
        if (c.querySelector('.fld') || c.closest('.toc')) return;
        const t = document.createTreeWalker(c, NodeFilter.SHOW_TEXT).nextNode() as Text | null, m = t && new RegExp(`^(\\s*${label}\\s+)(\\d+)(?=[.:\\s]|$)`).exec(t.data);
        if (!t || !m) return;
        const rest = t.splitText(m[1].length); rest.data = rest.data.slice(m[2].length);
        rest.parentNode!.insertBefore(document.createRange().createContextualFragment(seqHtml(label, m[2])), rest);
      });
      const el = (an.nodeType === 1 ? an : an.parentElement) as HTMLElement;
      const tb = !obj ? el.closest('table') : null;
      let p = document.createElement('p');
      const blk = el.closest<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6, blockquote, pre');
      if (tb && label === 'Bảng') tb.before(p);
      else if (tb) tb.after(p);
      else if (blk && ed.contains(blk)) {
        const li = blk.closest('ul, ol'), at = li ? (() => { let x: Element = li; while (x.parentElement?.closest('ul, ol')) x = x.parentElement.closest('ul, ol')!; return x as HTMLElement; })() : blk;
        const pre = document.createRange(); pre.setStart(blk, 0); if (s?.rangeCount && !obj) pre.setEnd(s.anchorNode!, s.anchorOffset);
        if (at === blk && blk.tagName === 'P' && !blockText(blk) && !blk.querySelector('img, svg, .kobj, .wsh, .chart')) { blk.replaceWith(p); }
        else if (!obj && at === blk && blockText(blk) && !pre.toString().replace(/\u200b/g, '')) blk.before(p);
        else at.after(p);
      } else ed.appendChild(p);
      p.innerHTML = `${label} ${seqHtml(label, '0', capFmt)}. Mô tả`;
      p = (applyStyle([p], 'Caption', allStRef.current)[0] ?? p) as HTMLParagraphElement;
      refreshSeq(ed, fmtNumber, headLevelOf, HEAD_QUERY);
      const t = p.lastChild as Text, i = t.data.indexOf('Mô tả');
      const r = document.createRange(); r.setStart(t, i); r.setEnd(t, t.length); setSelObjs([]);
      (p.closest('[contenteditable="true"]') as HTMLElement | null)?.focus({ preventScroll: true });
      s?.removeAllRanges(); s?.addRange(r); savedRange.current = r.cloneRange();
      reveal(p, { block: 'nearest' });
    });
  };
  /** Danh mục hình/bảng: khối .toc có data-tof, tự cập nhật như mục lục */
  const insertTof = (label: 'Bảng' | 'Hình') => { insertHTML(`<div class="toc tof" contenteditable="false" data-toc="1" data-tof="${label}" data-instr='TOC \\h \\z \\c &quot;${label}&quot;'></div><p><br></p>`); setTimeout(() => { fillTocRef.current?.(); afterChange(); }, 0); };
  const [curRev, setCurRev] = useState<string | null>(null);
  const [revTick, setRevTick] = useState(0);
  const [protect0, setProtect] = useState<Protect>('none');
  /** chưa có giấy phép: như Chỉ đọc nhưng không đổi thiết lập bảo vệ của tệp */
  const viewLock = useViewOnly();
  const protect: Protect = viewLock ? 'readonly' : protect0;
  /** sửa nhận xét từ ngăn bên phải */
  const setComments: typeof setComments0 = (v) => { if (!lockedNow()) setComments0(v); };
  /** thẻ w:documentProtection lúc mở tệp: giữ mã băm mật khẩu khi lưu, hỏi mật khẩu khi bỏ hạn chế */
  const [protectOrig, setProtectOrig] = useState<string | undefined>(undefined);
  const [a11yOn, setA11yOn] = useState(false);
  const [thes, setThes] = useState<{ w: string; n: number } | null>(null); // ngăn Từ đồng nghĩa: từ đang tra, null là đóng
  const locked = protect === 'readonly' || protect === 'comments';
  const lockedRef = useRef(locked); lockedRef.current = locked;
  const [chartEdit, setChartEdit] = useState<{ el: HTMLElement | null; spec?: ChartSpec } | null>(null);
  /** hộp Sơ đồ: el = sơ đồ đang sửa, null = chèn mới */
  const [diagram, setDiagram] = useState<{ el: HTMLElement | null } | null>(null);
  // Thuộc tính bảng / Viền và tô bóng: bảng và ô đích lấy lúc mở hộp thoại
  const [bdlg, setBdlg] = useState<null | { tab: BorderTab; obj: ObjCtx | null }>(null);
  const [tprops, setTprops] = useState<null | { t: HTMLTableElement; cells: HTMLTableCellElement[]; tab: TPTab }>(null);
  const [dialog, setDialog] = useState<null | 'spell' | 'xref' | 'bm' | 'symbol' | 'find' | 'table' | 'border' | 'link' | 'words' | 'font' | 'para' | 'setup' | 'pnum' | 'capnum' | 'pnpos' | 'wm' | 'pspace'>(null);
  const [setup, setSetupState] = useState<PageSetup>(() => { try { const v = localStorage.getItem('poffice.writer.setup'); if (v) return { ...DEFAULT_SETUP, ...JSON.parse(v) }; } catch { /* bỏ qua */ } return DEFAULT_SETUP; });
  const [hf, setHfState] = useState<HFAll>(sample ? DEFAULT_HF : BLANK_HF);
  // thiết lập trang (khổ, hướng, lề, số trang) nằm trong bước Hoàn tác như Word: giữ bản mới nhất ngay lúc đặt, không chờ vẽ lại
  const setupNow = useRef(setup);
  const setSetup = useCallback((u: PageSetup | ((x: PageSetup) => PageSetup)) => { const v = typeof u === 'function' ? u(setupNow.current) : u; if (v === setupNow.current) return; setupNow.current = v; setSetupState(v); }, []);
  const hfNow = useRef(hf);
  const setHf = useCallback((v: HFAll) => { hfNow.current = v; setHfState(v); }, []);
  const [hfEdit, setHfEdit] = useState<null | { k: number; part: 'hdr' | 'ftr' }>(null);
  const [borders, setBorders] = useState<{ cover: PageBorder; body: PageBorder }>({ cover: { ...FRAME_PRESETS[1].b }, body: { ...NO_BORDER } });
  const bordersNow = useRef(borders); bordersNow.current = borders;
  const [borderScope, setBorderScope] = useState<BorderScope>('all');
  /* tab Thiết kế: phần nằm ngoài kiểu (màu trang, hình mờ, màu chủ đề, phông và đoạn mặc định) – một đối tượng để Hoàn tác được,
     đổi trạng thái ngay (designNow) để bước Hoàn tác chốt đúng giá trị mới */
  const [design, setDesignState] = useState<DesignState>(() => newDesign());
  const designNow = useRef(design);
  const setDesign = useCallback((v: Partial<DesignState> | ((d: DesignState) => Partial<DesignState>)) => { designNow.current = { ...designNow.current, ...(typeof v === 'function' ? v(designNow.current) : v) }; setDesignState(designNow.current); }, []);
  const { pageColor, watermark, palette, accents, spacing, styleSet, docFont, paraDef } = design;
  // Chép định dạng: bấm một lần = áp dụng một lần; bấm đúp = chép hàng loạt (bôi đen đâu áp dụng ngay, Esc để dừng)
  const [painter, setPainter] = useState<null | (PaintFmt & { sticky: boolean })>(null);
  const [spellOn, setSpellOn] = useSpellAsType();
  // tên người nhận xét/người sửa (Tệp › Tùy chọn › Tên người dùng, hoặc Xem lại › Đổi tên người nhận xét)
  const [meName, setMeName] = useState(() => userName());
  const [authorDlg, setAuthorDlg] = useState<null | { cid?: string; author?: string }>(null);
  const fmtClip = useRef<PaintFmt | null>(null); // Ctrl+Shift+C / Ctrl+Shift+V như Word
  const painterAt = useRef(0);
  const [footnotes, setFootnotes] = useState<string[]>([]);
  /* Chú thích cuối trang ở chân từng trang (như Word): tùy chọn của tệp, chú thích của từng trang theo lần chia trang gần nhất */
  const [fnOpts, setFnOpts] = useState<FnOpts | null>(null);
  const fnOptsRef = useRef(fnOpts); fnOptsRef.current = fnOpts;
  const [fnPages, setFnPages] = useState<{ pg: number; items: { i: number; label: string }[] }[]>([]);
  const fnHCache = useRef(new Map<string, number>());
  const fnLoop = useRef(0);
  const [requestTab, setRequestTab] = useState<{ id: string; n: number }>();
  const [selObjs, setSelObjs] = useState<HTMLElement[]>([]);
  const [shpGrad, setShpGrad] = useState<HTMLElement[] | null>(null);
  const [lastClr, setLastClr] = useState({ hl: '#FFFF00', fg: '#C00000', bg: '#DEEBF7' });
  const [numFmts, setNumFmts] = useState<NumFmt[]>([]);
  const numFmtsRef = useRef(numFmts); numFmtsRef.current = numFmts;
  /* ---------- tệp DOCX ---------- */
  const [fileRef, setFileRef] = useState<FileRef | null>(null);
  const [docKeep, setDocKeep] = useState<Partial<DocxModel>>({});
  const docKeepRef = useRef(docKeep); docKeepRef.current = docKeep;
  const [unsupported, setUnsupported] = useState<string[]>([]);
  const [hasCover, setHasCover] = useState(!!sample);
  const hasCoverNow = useRef(hasCover); hasCoverNow.current = hasCover;
  const putCover = (html: string) => { if (coverRef.current) coverRef.current.innerHTML = html; else { const d = document.createElement('div'); d.innerHTML = html; coverLast.current = d; } };
  const clearCover = () => putCover('<p><br></p>');
  const [docTitle, setDocTitle] = useState(sample ? DOC_TITLE : (fileName ?? '').replace(/\.[^.]+$/, ''));
  const [changeTick, setChangeTick] = useState(0);
  const [savedTick, setSavedTick] = useState(0);
  const [loadStamp, setLoadStamp] = useState(0);
  const [loading, setLoading] = useState(!!initialFile);
  /* Hoàn tác / Làm lại như Word: lịch sử riêng cho thân văn bản và trang bìa (writer/history.ts) */
  const histRef = useRef<DocHistory | null>(null);
  if (!histRef.current) histRef.current = new DocHistory(() => [bodyRef.current, coverRef.current], {
    get: () => [stylesNow.current, hfNow.current, setupNow.current, hasCoverNow.current, bordersNow.current, designNow.current],
    // trang bìa phải có trên trang trước khi trả lại nội dung của nó
    pre: ([, , , c]) => { if (c !== hasCoverNow.current) flushSync(() => setHasCover(c as boolean)); },
    set: ([st, h, g, , b, ds]) => { if (ds !== designNow.current) { dirtyRef.current.all = true; designNow.current = ds as DesignState; setDesignState(designNow.current); } if (b !== bordersNow.current) setBorders(b as typeof borders); if (g !== setupNow.current) { dirtyRef.current.all = true; setSetup(g as PageSetup); } if (st !== stylesNow.current) setUserStyles(st as StyleDef[]); if (h !== hfNow.current) setHf(h as HFAll); },
  });
  const [, setHistTick] = useState(0);
  useEffect(() => { document.execCommand('defaultParagraphSeparator', false, 'p'); }, []); // Enter tạo <p>, không tạo <div>
  useEffect(() => { const h = histRef.current!; h.onChange = () => setHistTick((x) => x + 1); return () => h.detach(); }, []);
  useEffect(() => { histRef.current?.attach(); });
  useEffect(() => { const id = requestAnimationFrame(() => requestAnimationFrame(() => { histRef.current?.reset(); if (loadStamp) setLoading(false); })); return () => cancelAnimationFrame(id); }, [loadStamp]);
  // đổi thiết lập trang mà không qua afterChange (Số dòng, Gạch nối, hộp Thiết lập trang…) cũng là một bước Hoàn tác; mở tệp thì không
  const setupLoad = useRef(loadStamp);
  useEffect(() => { if (setupLoad.current !== loadStamp) { setupLoad.current = loadStamp; return; } histRef.current?.commitAux(); }, [setup, borders, design, loadStamp]);
  const changeTickRef = useRef(0);
  const savedMeta = useRef('');
  const tocFileRef = useRef(new Map<string, { sgs: Map<string, number[]>; rows: Map<string, { pg0: string; pf: string }> }>()); // mốc mục lục của tệp (fillToc)
  const loadTick = useRef(-1); // changeTick lúc vừa mở tệp: chưa soạn thảo gì thì mục lục giữ đúng như trong tệp
  const bumpAt = useRef(0), bumpT = useRef(0);
  /** báo tài liệu vừa đổi. Gõ liền tay: lần đầu vẽ ngay (dấu chưa lưu), các phím sau gom lại – vẽ lại cả khung mỗi phím làm chữ hiện chậm */
  const bumpChange = () => {
    changeTickRef.current++; clearTimeout(bumpT.current);
    const put = () => { bumpAt.current = performance.now(); setChangeTick(changeTickRef.current); };
    if (performance.now() - bumpAt.current > 300) put(); else bumpT.current = window.setTimeout(put, 150);
  };
  const [recentNum, setRecentNum] = useState<string[]>(['n1']);
  const [numDlg, setNumDlg] = useState<null | 'new' | 'value'>(null);
  const [tabsDlg, setTabsDlg] = useState(false);
  const [tocDlg, setTocDlg] = useState<HTMLElement | 'new' | null>(null);
  const [headNum, setHeadNum] = useState<HeadNumSpec | null>(null);
  // Xem song song hai tệp Writer: mỗi tệp giữ kiểu chữ riêng trong khung của nó
  const scope = useContext(ScopeCtx), scoped = (css: string) => (scope ? scopeCss(css, scope) : css);
  const docCss = useMemo(() => numCss([...NUM_LIB, ...numFmts]) + headNumCss(headNum) + styleCss(userStyles), [numFmts, headNum, userStyles]); // tệp nhiều kiểu: dựng lại mỗi lần vẽ mất 70 ms
  const framesRef = useRef<ReturnType<typeof frameStyles>>([]); framesRef.current = useMemo(() => frameStyles(userStyles), [userStyles]);
  const docCssIn = useMemo(() => (scope ? scopeCss(docCss, scope) : docCss), [docCss, scope]);
  /** chế độ tương thích Word của tệp đang mở (tài liệu mới của P.Office ghi 15 như Word 2013+) */
  const [compat, setCompat] = useState(15);
  const compatRef = useRef(15); compatRef.current = compat;
  const wcOffRef = useRef(false); // Normal của tệp tắt kiểm soát dòng mồ côi/góa
  const [feLay, setFeLay] = useState(false); // tệp ghi w:useFELayout
  const [hfWord, setHfWord] = useState<boolean | number>(false); // số: cỡ chữ của kiểu Header khi đầu/chân trang do P.Office dựng. tệp Word: chữ đầu/chân trang theo kiểu Header/Footer (dựa Normal) – cỡ chữ Normal, màu đen
  const [defTab, setDefTab] = useState(720); // w:defaultTabStop (twip) – layout.ts layoutTabs đọc biến --dtab
  const headNumRef = useRef(headNum); headNumRef.current = headNum;
  const [headDlg, setHeadDlg] = useState(false);
  const [lastBu, setLastBu] = useState('•');
  const [recentBu, setRecentBu] = useState<string[]>([]);
  const [buDlg, setBuDlg] = useState(false);
  const setDocFont = (v: DocFont | null | ((p: DocFont | null) => DocFont | null)) => setDesign((d) => ({ docFont: typeof v === 'function' ? v(d.docFont) : v }));
  const setParaDef = (v: ParaSpec | null) => setDesign({ paraDef: v });
  const [objTick, setObjTick] = useState(0);
  const [selPane, setSelPane] = useState(false);
  const [objDlg, setObjDlg] = useState<HTMLElement | null>(null);
  const [alignRel, setAlignRel] = useState<AlignRel>('margin');
  const [ctx, setCtx] = useState<null | { x: number; y: number; items: MenuItem[]; n?: number }>(null);
  const savedRange = useRef<Range | null>(null);
  /* Chọn nhiều vùng như Word: giữ Ctrl (⌘ trên macOS) rồi bôi đen thêm – các vùng trước giữ ở đây, tô màu chọn,
     lệnh định dạng áp cho mọi vùng (trình duyệt chỉ cho một vùng chọn thật) */
  const extraRanges = useRef<Range[]>([]);
  const applyingMulti = useRef(false);
  const [multiN, setMultiN] = useState(0);
  const [multiRects, setMultiRects] = useState<{ l: number; t: number; w: number; h: number }[]>([]);
  const fileInput = useRef<HTMLInputElement>(null);
  /** vẽ hình trong đầu/chân trang: công cụ, nét bút, hình đang chọn */
  const [hfPic, setHfPic] = useState<HfPicSel | null>(null);
  const [hfTool, setHfTool] = useState<HfTool>('sel'), [hfPen, setHfPen] = useState<HfPen>({ s: 'single', lw: 1, c: '#000000', f: '' }), [hfSel, setHfSel] = useState<null | { part: 'hdr' | 'ftr'; i: number }>(null);
  /** i: ô chữ 0–2; từ 100 trở lên là ô bảng: 100 + hàng × 20 + cột (HF_CELL) */
  const [hfCell, setHfCell] = useState<string | null>(null);
  const hfIdle = useRef<(ae: HTMLElement) => boolean>(() => false);
  const lastSlot = useRef<null | { sec: number; v: Variant; part: 'hdr' | 'ftr'; i: number; el: HTMLElement }>(null);
  const [hfTpls, setHfTpls] = useState<HfTpl[]>(loadHfTpls);
  const logoInput = useRef<HTMLInputElement | null>(null);

  const [pwMm, phMm] = pageSize(setup);
  const pw = pwMm * MM, ph = phMm * MM;
  const gTop = setup.gutterPos === 'top';
  const mt = (setup.m.t + (gTop ? setup.m.gutter : 0)) * MM, mb = setup.m.b * MM, ml = (setup.m.l + (gTop ? 0 : setup.m.gutter)) * MM, mr = setup.m.r * MM;
  const mirror = setup.multi === 'mirror' || setup.multi === 'book';
  /** số trang bắt đầu lại của từng section (đọc trong relayout) */
  const secsRef = useRef<{ pn: { restart: boolean; start: number } }[] | null>(null);
  const PITCH = ph + GAP;
  /* ---------- khổ trang theo section (W29: trang ngang xen trang dọc như Word) ----------
     Mỗi dấu ngắt section giữ khổ giấy, hướng, lề của section kết thúc tại đó (data-pg); section cuối = thiết lập chung.
     Trang của mỗi section đúng khổ đó, canh giữa theo bề ngang khung trang rộng nhất; chữ của section khác bề rộng
     được dời/giãn theo vùng chữ của trang mình (applySecCols). Tài liệu một khổ: mọi thứ như trước (k × PITCH). */
  type SecPx = { w: number; h: number; ml: number; mr: number; mt: number; mb: number; hd: number; fd: number };
  const basePx: SecPx = { w: pw, h: ph, ml, mr, mt, mb, hd: setup.hdrDist * MM, fd: setup.ftrDist * MM };
  const pxOfGeo = (g: SecGeo): SecPx => {
    const s = { ...setup, ...g };
    const [w, h] = pageSize(s);
    return { w: w * MM, h: h * MM, mt: (s.m.t + (gTop ? s.m.gutter : 0)) * MM, mb: s.m.b * MM, ml: (s.m.l + (gTop ? 0 : s.m.gutter)) * MM, mr: s.m.r * MM, hd: s.hdrDist * MM, fd: s.ftrDist * MM };
  };
  const [brkGeo, setBrkGeo] = useState<(SecGeo | null)[]>([]);
  const secPxOf = (geos: (SecGeo | null)[]): SecPx[] => [...geos.map((g) => (g ? pxOfGeo(g) : basePx)), basePx];
  const samePx = (a: SecPx, b: SecPx) => (['w', 'h', 'ml', 'mr', 'mt', 'mb', 'hd', 'fd'] as const).every((k) => Math.abs(a[k] - b[k]) < 0.5);
  const secPx = secPxOf(brkGeo);
  const mixed = secPx.some((g) => !samePx(g, basePx));
  const W_ALL = mixed ? Math.max(...secPx.map((g) => g.w)) : pw; // bề ngang khung trang (trang rộng nhất)
  const X_BASE = (W_ALL - pw) / 2; // mép trái trang khổ chung trong khung
  const [pgStarts, setPgStarts] = useState<SecStart[]>([{ pg: 0, sec: 0 }]);
  const pgSlotOf = (sp: SecPx[], mix: boolean) => (mpCols > 1 && mix ? Math.max(...sp.map((g) => g.h)) + GAP : undefined);
  const PG = useMemo(() => pageGeo({ pageH: ph, secs: mixed ? secPx.map((g) => ({ h: g.h, t: g.mt, b: g.mb })) : undefined, slot: pgSlotOf(secPx, mixed) }, pgStarts), [ph, mixed, JSON.stringify(secPx), pgStarts, mpCols]); // eslint-disable-line react-hooks/exhaustive-deps
  /** khổ (px) của trang k; mép trái trang k trong khung */
  const pgPx = (k: number): SecPx => (mixed ? secPx[Math.min(PG.sec(k), secPx.length - 1)] ?? basePx : basePx);
  /** như pgPx nhưng lề trái/phải đúng phía đang hiện: lề đối xứng thì trang chẵn đổi chỗ lề trong, lề ngoài */
  const sidePx = (k: number): SecPx & { even?: boolean } => { const g = pgPx(k); return mirror && evenPageRef.current(k) ? { ...g, ml: g.mr, mr: g.ml, even: true } : g; };
  const pageX = (k: number) => (W_ALL - pgPx(k).w) / 2;
  const pageTopOf = (k: number) => (mixed ? PG.top(k) : k * PITCH);
  const pageAtY = (y: number) => (mixed ? PG.at(y) : Math.floor(y / PITCH));
  /** như pageTopOf/pageAtY nhưng đọc thẳng từ tài liệu (khổ ở dấu ngắt, trang đầu mỗi section của lần chia trang vừa xong) –
      dùng ngay trong lượt chia trang, khi state khổ trang chưa kịp cập nhật (mục lục đánh số trang theo bố cục mới luôn,
      không đổi thêm lần nữa ở lượt vẽ sau – lần đổi đó thành một bước Hoàn tác thừa) */
  const liveGeo = (ed: HTMLElement) => {
    const sp = secPxOf(Array.from(ed.querySelectorAll<HTMLElement>(':scope > .brk[data-brk^="sec"]')).map(readSecGeo));
    const mix = sp.some((g) => !samePx(g, basePx));
    if (!mix) {
      // e = đáy dấu ngắt (đầu section sau): trang trắng Word chèn thêm (lề đối xứng, số trang lẻ) vẫn thuộc section trước – cùng luật với relayout
      const bs = Array.from(ed.querySelectorAll<HTMLElement>(':scope > .brk[data-brk^="sec"]')).map((x) => ({ y: x.offsetTop, e: x.offsetTop + x.offsetHeight }));
      return { top: (k: number) => k * PITCH, at: (y: number) => Math.floor(y / PITCH), sec: (k: number) => bs.filter((x) => x.y < k * PITCH && x.e - 2 < (k + 1) * PITCH - GAP).length };
    }
    const G = pageGeo({ pageH: ph, secs: sp.map((g) => ({ h: g.h, t: g.mt, b: g.mb })), slot: pgSlotOf(sp, true) }, lastSecStarts(ed));
    return { top: G.top, at: G.at, sec: G.sec };
  };
  /* Như Word: đầu trang (chân trang) cách mép + chiều cao đầu trang lớn hơn lề trên (dưới) thì chữ trong trang bị đẩy vào,
     số trang/đầu trang không đè lên chữ. effM = lề thật (px) từng trang ở lần chia trang gần nhất. */
  const [effM, setEffM] = useState<{ t: number[]; b: number[] }>({ t: [], b: [] });
  const effTop = (k: number) => Math.max(pgPx(k).mt, effM.t[k] ?? 0), effBot = (k: number) => Math.max(pgPx(k).mb, effM.b[k] ?? 0);
  const paged = view === 'print';
  /** mép trên vùng chữ trang đầu tiên trong .body-flow = gốc tọa độ của .body-ed */
  const edTop = paged ? effTop(0) : mt;
  const pal = useMemo(() => ({ c: accents }), [accents]); // giữ nguyên đối tượng: lớp trang (pageLayers) chỉ dựng lại khi màu thật sự đổi
  const palRef = useRef(accents); palRef.current = accents;
  /** cặp phông đang dùng: đề mục và nội dung */
  const fp = { head: allSt.find((x) => x.id === 'Heading1')?.font.family ?? docFont?.family ?? 'Times New Roman', body: docFont?.family ?? 'Times New Roman' };
  /* ô chọn phông: mọi phông đã cài trên máy + phông có trong tài liệu (như Word) */
  const [docFonts, setDocFonts] = useState<string[]>([]);
  const FONTS = useFontList(docFonts);
  const lhf = fontLineFactor(docFont?.family ?? fp.body); // hệ số dòng đơn của phông tài liệu (như Word)
  // vạch ngăn chú thích cuối trang: một đoạn kiểu Normal giãn dòng đơn (đo trên PDF Word: cỡ 12 → 18,4 px)
  const fnSepPx = Math.round((docFont?.size ?? 11) * (96 / 72) * lhf * 100) / 100;
  const sp = SPACINGS.find((s) => s.id === 'default')!;
  // giãn dòng mặc định của tài liệu (bội số theo Word)
  const docLh = paraDef && paraDef.ls === 'multiple' ? paraDef.at : paraDef?.ls === '1.5' ? 1.5 : paraDef?.ls === 'single' ? 1 : paraDef?.ls === 'double' ? 2 : sp.lh;

  /* ---------- trạng thái theo vùng chọn ---------- */
  const editorOf = (n: Node | null) => {
    while (n) {
      if (n === bodyRef.current || n === coverRef.current) return n as HTMLElement;
      // ô đầu/chân trang đang sửa: định dạng chữ (đậm, phông, cỡ, màu…) dùng chung các lệnh của tab Trang đầu
      if (n instanceof HTMLElement && n.classList.contains('slot') && n.isContentEditable && n.closest('.hf')) return n;
      n = n.parentNode;
    }
    return null;
  };
  /** xem nhiều trang: ô giấy (trang) gần điểm màn hình (x, y) nhất; null khi không xếp lưới */
  const sheetAt = (x: number, y: number): { k: number; el: HTMLElement } | null => {
    if (!mpRef.current?.classList.contains('on')) return null;
    let best: { k: number; el: HTMLElement } | null = null, bd = Infinity;
    flowRef.current?.parentElement?.querySelectorAll<HTMLElement>(':scope > .sheet').forEach((sh, k) => {
      const r = sh.getBoundingClientRect();
      const dx = x < r.left ? r.left - x : x > r.right ? x - r.right : 0, dy = y < r.top ? r.top - y : y > r.bottom ? y - r.bottom : 0;
      if (dx * dx + dy * dy < bd) { bd = dx * dx + dy * dy; best = { k, el: sh }; }
    });
    return best;
  };
  /** vị trí các con trỏ thụt lề của khối chứa el (theo mép trái trang) */
  const rulerOf = (el: HTMLElement) => {
    const blk = el.closest<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li,blockquote');
    const root = blk && (bodyRef.current?.contains(blk) || blk.closest('.po-live') ? bodyRef.current : coverRef.current?.contains(blk) ? coverRef.current : null);
    if (!blk || !root || blk.closest('.wsp, .hf')) return null;
    const bb0 = blk.getBoundingClientRect();
    const pb = root === bodyRef.current ? bodyPageBox(bb0) : (() => { const pg = root.closest<HTMLElement>('.page'); if (!pg) return null; const r = pg.getBoundingClientRect(); return { left: r.left, z: r.width / (pg.offsetWidth || 1) || 1, g: null as (SecPx & { even?: boolean }) | null }; })();
    if (!pb) return null;
    const { z } = pb; const pr = { left: pb.left };
    const box = blk.closest<HTMLElement>('td,th') ?? root;
    const cb = box.getBoundingClientRect(), ccs = getComputedStyle(box);
    const bb = blk.getBoundingClientRect(), cs = getComputedStyle(blk);
    const n = (v: string) => parseFloat(v) || 0;
    const r1 = (v: number) => Math.round(v * 10) / 10;
    const left = (bb.left - pr.left) / z + n(cs.paddingLeft) + n(cs.borderLeftWidth);
    // trang khác khổ (W29): vùng chữ của trang chứa đoạn, không phải của khung chung
    const g = pb.g, own = box === root && g;
    return {
      cl: r1(own ? g.ml : (cb.left - pr.left) / z + n(ccs.borderLeftWidth) + n(ccs.paddingLeft)), cr: r1(own ? g.w - g.mr : (cb.right - pr.left) / z - n(ccs.borderRightWidth) - n(ccs.paddingRight)),
      left: r1(left), first: r1(left + n(cs.textIndent)), right: r1((bb.right - pr.left) / z - n(cs.paddingRight) - n(cs.borderRightWidth)),
      ...(g ? { w: g.w, ml: g.ml, mr: g.mr, even: g.even } : {}),
    };
  };
  /** mép trái (màn hình) và thu phóng của trang chứa điểm r trong thân tài liệu; g = khổ trang khi tài liệu có trang khác khổ */
  const bodyPageBox = (r: { left: number; top: number }): { left: number; z: number; g: (SecPx & { even?: boolean }) | null } | null => {
    const sh = sheetAt(r.left + 1, r.top + 1);
    if (sh) { const pr = sh.el.getBoundingClientRect(); return { left: pr.left, z: pr.width / (sh.el.offsetWidth || 1) || 1, g: mixed || mirror ? sidePx(sh.k) : null }; }
    const fl = flowRef.current; if (!fl) return null;
    const fr = fl.getBoundingClientRect(); const z = fr.width / (fl.offsetWidth || 1) || 1;
    if (!mixed && !mirror) return { left: fr.left, z, g: null };
    const k = pageAtY((r.top - fr.top) / z);
    return { left: fr.left + pageX(k) * z, z, g: sidePx(k) };
  };
  /** mép các cột của bảng chứa con trỏ, theo mép trái trang (px ở thu phóng 100%) – như con trỏ "Di chuyển cột bảng" trên thước Word */
  const rulerTable = (el: HTMLElement): number[] | null => {
    const t = el.closest<HTMLElement>('td,th')?.closest<HTMLTableElement>('table');
    if (!t || t.closest('.wsp, .hf, .wsh, .pg-ovl')) return null;
    const inBody = !!bodyRef.current?.contains(t) || !!t.closest('.po-live');
    if (!inBody && !coverRef.current?.contains(t)) return null;
    const a0 = (el.closest('td,th') ?? el).getBoundingClientRect();
    const pb = inBody ? bodyPageBox(a0) : (() => { const pg = t.closest<HTMLElement>('.page'); if (!pg) return null; const r = pg.getBoundingClientRect(); return { left: r.left, z: r.width / (pg.offsetWidth || 1) || 1 }; })();
    if (!pb) return null;
    return colEdges(t, el.closest('tr')).map((x) => Math.round(((x - pb.left) / pb.z) * 10) / 10);
  };
  /** thụt trái, giãn trước, giãn sau của đoạn chứa con trỏ cho các ô trên tab Bố cục */
  const paraNow = (b: HTMLElement | null) => {
    if (!b) return { indL: '0', spB: '0', spA: '0' };
    const cs = getComputedStyle(b), own = b.dataset.push !== undefined, q = (n: number, k: number) => String(Math.round(n * k) / k).replace('.', ','), px = (v: string) => parseFloat(v) || 0;
    const bef = (own ? ownMarginTop(b) : px(cs.marginTop)) * 0.75;
    return { indL: q((px(cs.marginLeft) + borderOut(b, 'left')) * 2.54 / 96, 100), spB: q(bef, 10), spA: q(px(cs.marginBottom) * 0.75, 10) };
  };
  const refresh = useCallback(() => {
    const s = window.getSelection();
    if (!s || !s.rangeCount || !editorOf(s.anchorNode)) return;
    savedRange.current = s.getRangeAt(0).cloneRange();
    const el = (s.anchorNode?.nodeType === 1 ? s.anchorNode : s.anchorNode?.parentElement) as HTMLElement;
    const cs = getComputedStyle(el);
    const block = el.closest('h1,h2,h3,h4,h5,h6,p,li,td,th')?.tagName.toLowerCase() ?? 'p';
    /* Bôi đen, chọn ô, hàng, cột, cả bảng: nút theo TOÀN BỘ phần đang chọn – cả vùng cùng định dạng thì sáng, lẫn lộn thì tắt, nhiều phông hay cỡ thì để trống. Chỉ con trỏ
       đứng yên mới theo chữ tại con trỏ (kể cả kiểu vừa bấm chờ gõ, trình duyệt nhớ). */
    const r0 = s.getRangeAt(0), host = editorOf(r0.commonAncestorContainer), cs0 = selCells(), pick = cs0.length ? cs0.map((c) => { const r = document.createRange(); r.selectNodeContents(c); return r; }) : [...extraRanges.current.filter((r) => !r.collapsed), ...(r0.collapsed ? [] : [r0])];
    let many: SelState | null = null; for (const r of pick) { const h = editorOf(r.commonAncestorContainer) ?? host; if (h) many = selState(r, h, many); }
    // đoạn văn của vùng chọn: kiểu, thụt lề, giãn đoạn khác nhau thì để trống
    const PB = 'p,h1,h2,h3,h4,h5,h6,li,blockquote', pb = el.closest<HTMLElement>(PB), same = { ps: true, indL: true, spB: true, spA: true }, p0 = pick.length ? pick[0] : null;
    const near = (r: Range) => { const x = r.commonAncestorContainer, e = (x.nodeType === 1 ? x : x.parentElement) as HTMLElement, own = e.closest<HTMLElement>(PB); return own ? [own] : Array.from(e.querySelectorAll<HTMLElement>(PB)); };
    let first: HTMLElement | null = null, seen = 0;
    if (p0) { let v0: ReturnType<typeof paraNow> | null = null, st0 = '';
      out: for (const r of pick) for (const b of near(r)) { if (!r.intersectsNode(b) || b.closest('.pg-gap, .wsh, .obj-group')) continue; if (++seen > 400) break out;
        const v = paraNow(b), st = styleOfEl(b); if (!first) { first = b; v0 = v; st0 = st; continue; } if (st !== st0) same.ps = false; for (const k of ['indL', 'spB', 'spA'] as const) if (v[k] !== v0![k]) same[k] = false; if (!same.ps && !same.indL && !same.spB && !same.spA) break out; } }
    const pv = paraNow(first ?? pb);
    setFmt({
      ...(many ?? {
        b: document.queryCommandState('bold'), i: document.queryCommandState('italic'), u: document.queryCommandState('underline'),
        s: document.queryCommandState('strikeThrough'), sub: document.queryCommandState('subscript'), sup: document.queryCommandState('superscript'),
        ul: document.queryCommandState('insertUnorderedList'), ol: document.queryCommandState('insertOrderedList'),
        align: document.queryCommandState('justifyCenter') ? 'center' : document.queryCommandState('justifyRight') ? 'right' : document.queryCommandState('justifyFull') ? 'justify' : 'left',
      }),
      font: many ? many.font : cs.fontFamily.split(',')[0].replace(/["']/g, ''),
      size: many ? many.size : String(Math.round((parseFloat(cs.fontSize) * 72) / 96 * 2) / 2).replace('.', ','),
      indL: same.indL ? pv.indL : '', spB: same.spB ? pv.spB : '', spA: same.spA ? pv.spA : '',
      block: el.closest('h1.title') ? 'title' : block,
      ps: styleOfEl(first ?? pb), psMix: !same.ps,
      cs: el.closest<HTMLElement>('[data-cs]')?.dataset.cs ?? '',
    });
    setInTable(!!el.closest('table'));
    { const li = el.closest<HTMLElement>('li'); const lst = li?.parentElement;
      if (li && lst && (lst.tagName === 'UL' || lst.tagName === 'OL') && editorOf(li)) {
        const g = liGeo(li);
        setListInfo({ kind: lst.tagName === 'OL' ? 'ol' : 'ul', sym: lst.dataset.bu ?? '•', nf: lst.dataset.nf ?? (lst.classList.contains('ml-dec') ? '' : 'n1'), level: listLevel(li),
          start: Math.round(+(lst.style.getPropertyValue('--start') || 0)) + 1, num: g.num / 37.795, gap: (g.text - g.num) / 37.795 });
      } else setListInfo(null); }
    if (showNavRef.current && bodyRef.current?.contains(el) && (navAt.current.node !== s.anchorNode || navAt.current.off !== s.anchorOffset)) { // đề mục chứa con trỏ: tìm nhị phân theo thứ tự trong tài liệu
      const hs = bodyRef.current.querySelectorAll<HTMLElement>(HEAD_QUERY);
      let lo = 0, hi = hs.length - 1, at = -1;
      while (lo <= hi) { const m = (lo + hi) >> 1; const h = hs[m]; if (h === el || h.contains(el) || (h.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING)) { at = m; lo = m + 1; } else hi = m - 1; }
      Object.assign(navAt.current, { cur: at, hold: performance.now() + 900, byView: false, node: s.anchorNode, off: s.anchorOffset }); markNav(navListRef.current, at);
    }
    const nr = rulerOf(el);
    setRul((o) => (JSON.stringify(o) === JSON.stringify(nr) ? o : nr));
    const nt = rulerTable(el);
    setRulT((o) => (JSON.stringify(o) === JSON.stringify(nt) ? o : nt));
    const flow = flowRef.current;
    const rc0 = el.getBoundingClientRect();
    const shAt = flow && bodyRef.current?.contains(el) ? sheetAt(rc0.left + 1, rc0.top + 1) : null;
    if (shAt) {
      // xem nhiều trang: trang = ô giấy chứa con trỏ (tọa độ màn hình đã xếp lưới); thước đặt trên cột của trang đó
      setCurPage(shAt.k + 1);
      setRulCol((shAt.k + (coverRef.current?.isConnected ? 1 : 0)) % mpColsRef.current); // trang bìa chiếm ô đầu của lưới
    } else if (flow && bodyRef.current?.contains(el)) {
      const fr = flow.getBoundingClientRect();
      const z = fr.height / (flow.offsetHeight || 1) || 1;
      const y = (el.getBoundingClientRect().top - fr.top) / z;
      setCurPage(pageAtY(y) + 1);
    } else setCurPage(0);
  }, [PITCH, PG, mixed, mirror, ml, mr]); // eslint-disable-line react-hooks/exhaustive-deps

  const analyse = useCallback(() => {
    const b = bodyRef.current;
    if (!b) return;
    // ngăn Dẫn hướng hiện đề mục bằng đúng phông, nghiêng, in hoa của chữ trên trang (W77), riêng chữ đậm thì bỏ cho dễ đọc (W156) – lấy kiểu của chữ đầu tiên
    setHeads(Array.from(b.querySelectorAll<HTMLElement>(HEAD_QUERY)).map((h, idx) => {
      const t = document.createTreeWalker(h, NodeFilter.SHOW_TEXT, { acceptNode: (n) => ((n.textContent ?? '').trim() ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP) }).nextNode();
      const cs = getComputedStyle(t?.parentElement ?? h);
      return { level: headLevelOf(h), text: headText(h), idx, num: h.dataset.sn ?? h.dataset.hn, caps: cs.textTransform === 'uppercase' || getComputedStyle(h).textTransform === 'uppercase', font: cs.fontFamily, italic: cs.fontStyle === 'italic' };
    }));
    setWords(countText([coverRef.current, b], []).words);
    setRevTick((t) => t + 1);
  }, []);

  /* ---------- phân trang ---------- */
  /** Lề đối xứng (in hai mặt): trang mang số chẵn là mặt sau, lề trong nằm bên phải → dịch khối chữ sang.
      Theo SỐ TRANG (như Word), không theo thứ tự trang – khi in hai mặt phần mềm tự chèn trang trắng để trang số lẻ ở mặt trước. */
  const evenPageRef = useRef<(k: number) => boolean>(() => false);
  const mirrorRef = useRef<{ on: boolean; dx: (k: number) => number; at: (y: number) => number }>({ on: false, dx: () => 0, at: () => 0 });
  const applyMirror = () => {
    const ed = bodyRef.current; if (!ed) return;
    const m = mirrorRef.current;
    mirrorBlocks(ed, m.on, (k) => (evenPageRef.current(k) ? m.dx(k) : 0), m.at);
  };
  /** mép dưới đầu trang / mép trên chân trang (px tính từ mép giấy) của các trang đang vẽ */
  const hfEdges = () => {
    const host = flowRef.current?.parentElement;
    const ovs = host ? Array.from(host.querySelectorAll<HTMLElement>(':scope > .sheet-ov')) : [];
    if (host) fitHfLines(host); // trước khi đo: dòng căn đều co khoảng trắng như Word (không thì số trang rơi xuống dòng, chân trang cao thêm)
    return ovs.map((ov) => {
      const r = ov.getBoundingClientRect(); const z = exactZoom(r.height / (ov.offsetHeight || ph) || 1, zoomRef.current / 100);
      const h = ov.querySelector<HTMLElement>(':scope > .hf.hdr'), f = ov.querySelector<HTMLElement>(':scope > .hf.ftr');
      // đầu/chân trang trống (tệp không có đầu/chân trang) không đẩy lề như Word – khung trống vẫn cao tối thiểu để nhấp đúp
      const live = (x?: HTMLElement | null) => !!x && (!!x.textContent?.trim() || /\bst-(line|band|x)\b/.test(x.className) || !!x.querySelector('img, svg, table, canvas, .hl'));
      const hr = live(h) ? h!.getBoundingClientRect() : undefined, fr = live(f) ? f!.getBoundingClientRect() : undefined;
      return { t: hr && hr.height > 0 ? Math.ceil((hr.bottom - r.top) / z) : 0, b: fr && fr.height > 0 ? Math.ceil((r.bottom - fr.top) / z) : 0 };
    });
  };
  /** trang chưa vẽ (sau khi chia thêm trang): lấy theo trang cuối cùng chẵn/lẻ đã vẽ */
  const edgeAt = (es: { t: number; b: number }[], pg: number) => { if (!es.length) return null; const L = es.length - 1; if (pg <= L) return es[pg]; return (pg - L) % 2 === 0 || L < 2 ? es[L] : es[L - 1]; };
  /** hai khối liền nhau cùng mang khoảng đẩy sang trang (đoạn mới do Enter chép từ đoạn cũ) → khối sau trả lại lề gốc */
  const dedupePush = (ed: HTMLElement) => {
    ed.querySelectorAll<HTMLElement>('[data-push]').forEach((b) => {
      const prev = b.previousElementSibling as HTMLElement | null;
      if (prev?.dataset.push !== undefined && prev.dataset.push === b.dataset.push && prev.style.marginTop === b.style.marginTop) {
        b.style.marginTop = b.dataset.omt ?? ''; delete b.dataset.push; delete b.dataset.omt;
      }
    });
  };
  /** sau khi gõ/sửa mà chia trang đẩy chỗ đang gõ sang trang sau (ra khỏi màn hình) → cuộn vừa đủ để thấy con trỏ, như Word */
  const revealRef = useRef<boolean | 'cmd'>(false);
  /** chỗ đang xem ngay trước lệnh vừa bấm; movedRef: lệnh đã dời con trỏ (chèn, dán, ngắt trang) */
  const viewNote = useRef(new ViewNote()), movedRef = useRef(false);
  const revealCaret = (flow: HTMLElement) => {
    const sc = flow.closest<HTMLElement>('.writer-scroll'); const s = getSelection();
    if (!sc || !s?.rangeCount || !s.focusNode || !flow.contains(s.focusNode)) return;
    if (sc.querySelector('.obj-layer .obj-box')) return; // đang chọn ảnh/hình: con trỏ chữ có thể ở trang khác, cuộn về đó là màn hình nhảy khỏi vật vừa kéo
    const r = document.createRange(); r.setStart(s.focusNode, s.focusOffset); r.collapse(true);
    let rc: DOMRect | undefined = Array.from(r.getClientRects()).find((x) => x.height > 0);
    if (!rc) {
      const n = s.focusNode; const ch = n.nodeType === 1 ? n.childNodes[s.focusOffset] : null;
      const el = ch?.nodeType === 1 ? ch as Element : n.nodeType === 1 ? n as Element : n.parentElement;
      rc = el?.getBoundingClientRect();
    }
    if (!rc) return;
    const b = sc.getBoundingClientRect(), pad = Math.min(40, b.height / 6);
    if (rc.bottom > b.bottom - pad) sc.scrollTop += rc.bottom - (b.bottom - pad);
    else if (rc.top < b.top + pad) sc.scrollTop -= b.top + pad - rc.top;
  };
  /** hình học trang cho việc đặt hình vẽ theo neo (tọa độ vùng chữ .body-ed, đã bỏ thu phóng) */
  const sgeoOf = (flow: HTMLElement, t0: number, pg: boolean): SGeo => {
    const fr = flow.getBoundingClientRect();
    const g: SGeo = { z: fr.height / (flow.offsetHeight || 1) || 1, pitch: pg ? PITCH : 1e9, t0: pg ? t0 : mt, ph, pw, ml, mr, mt, mb, paged: pg };
    // trang ngang xen trang dọc: hình neo theo trang/lề lấy khổ, lề, vị trí của đúng trang chứa đoạn neo
    if (!pg && view === 'read') { const p = flow.parentElement!, cs = getComputedStyle(p); g.col = { step: parseFloat(cs.columnWidth) + parseFloat(cs.columnGap), h: p.clientHeight }; g.z = p.getBoundingClientRect().height / (p.offsetHeight || 1) || 1; }
    if (pg && mixed) { g.at = pageAtY; g.pg = (k) => { const p = pgPx(k); return { top: pageTopOf(k) - t0, x0: pageX(k) - X_BASE - ml, w: p.w, h: p.h, ml: p.ml, mr: p.mr, mt: p.mt, mb: p.mb }; }; }
    return g;
  };
  /* ---------- theo dõi phần bị sửa giữa hai lần chia trang (chia trang lại từng phần) ---------- */
  const dirtyRef = useRef<{ min: Node | null; max: Node | null; all: boolean }>({ min: null, max: null, all: true });
  const hiddenLayout = useRef(false);
  /* Kiểu của tài liệu đã nằm trong thẻ <style> và đang có hiệu lực (thẻ tệp hiện hành). Vừa mở tệp, phông nạp xong đúng lúc nội dung đã vào
     trang mà luật kiểu chưa ghi ra thì mọi số đo theo phông mặc định: tiêu đề phông Calibri thấp đi 3 px và giữ nguyên như vậy */
  const stylesShown = useRef<StyleDef[] | null>(null);
  useLayoutEffect(() => {
    stylesShown.current = docActive ? userStyles : null;
    if (!docActive || !hiddenLayout.current) return;
    const id = requestAnimationFrame(() => { if (!hiddenLayout.current) return; hiddenLayout.current = false; dirtyRef.current.all = true; relayoutRef.current(); });
    return () => cancelAnimationFrame(id);
  }, [userStyles, docActive]);
  const relaySane = useRef(0);
  const fullMs = useRef(0); // lần chia lại cả tài liệu gần nhất mất bao lâu
  const moRef = useRef<{ mo: MutationObserver; ed: HTMLElement } | null>(null);
  const lastLayout = useRef<{ geo: string; m: { t: number[]; b: number[] }; h?: number; geos?: string }>({ geo: '', m: { t: [], b: [] } });
  const noteDirty = (ed: HTMLElement, recs: MutationRecord[]) => {
    const d = dirtyRef.current;
    // ghi theo khối cấp cao chứa chỗ sửa, không ghi chính nút chữ: WebKit (bản Mac) thay nút chữ sau mỗi phím gõ, mỗi lệnh đậm/nghiêng → dấu
    // vết mất, tài liệu dài bị chia trang lại từ đầu (tệp 152 trang đứng 1,3 giây mỗi lần)
    const add = (n0: Node | null) => {
      let n = n0; if (!n || !n.isConnected || !ed.contains(n) || n === ed) return;
      while (n.parentNode && n.parentNode !== ed) n = n.parentNode;
      if (!d.min || !d.min.isConnected || (d.min !== n && (d.min.compareDocumentPosition(n) & Node.DOCUMENT_POSITION_PRECEDING))) d.min = n;
      if (!d.max || !d.max.isConnected || (d.max !== n && (d.max.compareDocumentPosition(n) & Node.DOCUMENT_POSITION_FOLLOWING))) d.max = n;
    };
    for (const r of recs) {
      if (d.all) return;
      if (r.type === 'attributes' && /^data-(push|omt|pl|tsig|z0?|pgva|flc|lr|lx|cut|hi|rsel|rid|xv|mb|nb|mirk)$/.test(r.attributeName ?? '')) continue;
      if (r.type === 'attributes' && r.target === ed && r.attributeName === 'class') continue; // lsh-off lúc chia trang
      if (r.target === ed) { // thêm/bớt khối cấp cao: khối vừa thêm và hai khối kề chỗ thêm/xóa
        const near = [...Array.from(r.addedNodes), r.previousSibling, r.nextSibling].filter((x) => x?.parentNode === ed);
        if (!near.length || near.length > 400) { d.all = true; return; } // nạp cả tài liệu: chia lại toàn bộ (so vị trí từng khối trong hàng nghìn khối rất chậm)
        near.forEach(add);
      } else add(r.target);
    }
  };
  /** đoạn bị sửa kể từ lần chia trang trước: khối đầu và khối cuối (null = chia lại toàn bộ) */
  const takeDirty = (ed: HTMLElement): { from: HTMLElement; to: HTMLElement } | null => {
    if (moRef.current?.ed !== ed) {
      moRef.current?.mo.disconnect();
      const mo = new MutationObserver((recs) => noteDirty(ed, recs));
      mo.observe(ed, { subtree: true, childList: true, characterData: true, attributes: true });
      moRef.current = { mo, ed };
      DOM_WATCH.set(ed, { flush: () => noteDirty(ed, mo.takeRecords()), skip: () => { mo.takeRecords(); } });
      dirtyRef.current = { min: null, max: null, all: true };
    }
    noteDirty(ed, moRef.current.mo.takeRecords());
    const d = dirtyRef.current;
    const el = (n: Node | null) => (n && n.isConnected ? (n.nodeType === 1 ? n as HTMLElement : n.parentElement) : null);
    const from = d.all ? null : el(d.min), to = d.all ? null : el(d.max);
    return from && to ? { from, to } : null;
  };
  /** phần vừa sửa trải rộng tới mức lần chia trang sắp tới sẽ lâu (đổi phông, cỡ chữ… cho cả tài liệu dài, rồi Hoàn tác) */
  const longLayout = (): boolean => {
    const ed = bodyRef.current; if (!ed || fullMs.current < 350) return false;
    const d = takeDirty(ed); if (!d) return dirtyRef.current.all;
    const at = Array.from(ed.children), top = (e: HTMLElement) => { let n: Element | null = e; while (n && n.parentElement !== ed) n = n.parentElement; return n ? at.indexOf(n) : -1; };
    return (top(d.to) - top(d.from) + 1) / at.length * fullMs.current > 350;
  };
  /** chạy ở khung hình kế tiếp như mọi lệnh; lệnh làm chia lại phần lớn tài liệu dài thì báo trước cho người dùng */
  const nextLayout = (job: () => void) => { if (longLayout()) busyThen(flowRef.current, job); else requestAnimationFrame(job); };
  const doneDirty = () => { moRef.current?.mo.takeRecords(); dirtyRef.current = { min: null, max: null, all: false }; };
  /** mọi thứ làm đổi chỗ chia trang, trừ số cột trang khi xem nhiều trang (mpCols) */
  const relayDeps = [fnSepPx, paged, ph, pw, mt, mb, setup.start, setup.lineNums, PITCH, mirror, ml, mr, brkGeo, setup.hdrDist, setup.ftrDist, setup.paper, setup.landscape, JSON.stringify(setup.custom), JSON.stringify(setup.m), setup.gutterPos];
  /** soft: lượt kiểm lại sau khi mở tệp – nội dung, khổ trang, mép đầu/chân trang vẫn như lần chia vừa xong thì thôi */
  const relayout = useCallback((soft?: boolean) => {
    const dragged = unfold(); // bảng dài vừa kéo xong: bỏ bảng đóng thế (writer/table-fold.ts)
    const flow = flowRef.current, ed = bodyRef.current, began = performance.now();
    if (!flow || !ed) return;
    if (stylesShown.current !== stylesNow.current) { hiddenLayout.current = true; return; } // luật kiểu chưa có hiệu lực: chia trang ngay sau khi có
    unwrapListsInP(ed); // <p><ol> do trình duyệt tạo → danh sách đứng riêng như Word
    renumberLists(ed); // danh sách bật lại sau đoạn thường: số chạy tiếp
    stampStyleNums(ed, allStRef.current); // số của kiểu nối danh sách nhiều cấp trong tệp Word (data-sn)
    stampHeadNums(ed, headNumRef.current); // số đề mục (data-hn) trước khi đo – cùng số ở trang, Dẫn hướng, mục lục
    // Tài liệu đang ẩn (tab tệp khác đang mở, cửa sổ thu nhỏ…): mọi phép đo trả 0 → chia trang sẽ gộp hết vào một trang ngắn,
    // nền trang mất, chữ tràn ra ngoài. Hoãn lại, chia trang lại toàn bộ khi tài liệu hiện ra (hiddenLayout + ResizeObserver).
    // (vừa kéo chuột trên bảng thì tài liệu chắc chắn đang hiện; đo ở đây là dàn cả bảng dài thêm một lần với chỗ sang trang cũ)
    if (dragged ? !ed.isConnected : !ed.getClientRects().length || !flow.offsetHeight) { hiddenLayout.current = true; return; }
    if (composingSplit(ed)) return; // gõ xong cụm (compositionend) sẽ chia trang
    if (hiddenLayout.current) { hiddenLayout.current = false; dirtyRef.current.all = true; } // lượt này chia lại toàn bộ, lượt đã hẹn khi còn ẩn không phải làm nữa
    if (!mpFlat.current && mpRef.current?.classList.contains('on')) { withFlat(() => relayoutRef.current(soft)); return; } // xem nhiều trang: đo ở bố cục một cột
    stampSnTabs(ed, allStRef.current); // chữ sau số theo kiểu bắt đầu ở điểm dừng tab kế tiếp
    if (ed.querySelector('.fld[data-instr*="SEQ" i]')) refreshSeq(ed, fmtNumber, headLevelOf, HEAD_QUERY); // số chú thích Hình, Bảng – trước tham chiếu chéo
    if (ed.querySelector('a.xref')) refreshXrefs(ed, xrefPage.current, false, 'other'); // tham chiếu chéo theo số đề mục/tên đề mục hiện hành; số trang: sau khi chia trang xong
    if (!paged) {
      clearPagination(ed); applySecCols(ed, null); markRoom(ed); // các chế độ không chia trang: chữ của trang ngang theo bề rộng chung, không dời/giãn
      if (ed.querySelector('.tabst:not([style*="width"])')) layoutTabs(ed, (blk) => !!blk.querySelector('.tabst:not([style*="width"])'));
      placeShapes(ed, sgeoOf(flow, 0, false));
      setLineNos((p) => (p.length ? [] : p));
      setTextLines((p) => (p.length ? [] : p));
      return;
    }
    // khối đầu tiên bị sửa kể từ lần chia trang trước → chia lại từng phần (tài liệu vài trăm trang: chỉ phần quanh chỗ sửa)
    fillTocRef.current(false, false); // mục lục đổi (sửa đề mục) → tính là sửa từ mục lục; số trang để sau khi chia trang (vị trí lúc này còn cũ)
    // khổ trang từng section (đọc thẳng từ dấu ngắt – đúng cả khi state chưa kịp cập nhật): chữ của section khác bề rộng dời/giãn
    const brkEls0 = Array.from(ed.querySelectorAll<HTMLElement>(':scope > .brk[data-brk^="sec"]'));
    const geos = brkEls0.map(readSecGeo);
    if (JSON.stringify(geos) !== JSON.stringify(brkGeo)) setBrkGeo(geos);
    const sp = secPxOf(geos);
    const mix = sp.some((g) => !samePx(g, basePx));
    const wAll = mix ? Math.max(...sp.map((g) => g.w)) : pw, xb = (wAll - pw) / 2 + ml;
    const colsChanged = applySecCols(ed, mix ? sp.map((g) => ({ sx: (wAll - g.w) / 2 + g.ml - xb, sw: g.w - g.ml - g.mr - (pw - ml - mr), tw: g.w - g.ml - g.mr })) : null);
    const dirty0 = takeDirty(ed), clean = !dirtyRef.current.all && !dirtyRef.current.min && !colsChanged;
    // dời/giãn theo section vừa đặt lại cho nhiều khối (đổi khổ trang, mở tệp) → chia lại toàn bộ; chỉ vài khối (khối vừa dán, vừa
    // Hoàn tác dựng lại – đã nằm trong dải bị sửa vì MutationObserver ghi nhận) → chia trang từng phần như thường
    const dirty = colsChanged > 40 ? null : dirty0;
    const quiet = <T,>(f: () => T): T => (histRef.current ? histRef.current.quiet(f) : f());
    if (!clean) quiet(() => preClear(ed, dirty?.from ?? null, dirty?.to ?? null));
    const es = hfEdges();
    // Mép đầu/chân trang đo trên các trang ĐANG VẼ (theo lần chia trang trước). Thêm/bớt một trang thì các trang phía sau dời số thứ tự:
    // trang k nay có thể thuộc section khác (trang ngang xen trang dọc, chân trang cách mép khác nhau) → lấy mép theo SECTION của trang:
    // đúng trang đó nếu nó vẫn thuộc section cũ, không thì trang gần nhất cùng section và cùng chẵn/lẻ (không phải trang đầu section).
    // Trước đây lấy theo số thứ tự trang: trang dọc nhận nhầm mép chân trang của trang ngang cũ → chia trang sai rồi phải chia lại CẢ
    // tài liệu (Tập 1: mỗi lần Enter làm thêm một trang mất hơn 1,5 giây).
    const oldSecs = pageSecsRef.current, edgeMemo = new Map<string, { t: number; b: number } | null>();
    const edgeFor = (pg: number, sec: number) => {
      if (!es.length || oldSecs.length !== es.length) return edgeAt(es, pg);
      if (pg >= 0 && pg < es.length && oldSecs[pg].sec === sec) return es[pg];
      const key = pg + '|' + sec;
      let e = edgeMemo.get(key);
      if (e === undefined) {
        let best = -1, any = -1;
        for (let k = 0; k < es.length; k++) {
          if (oldSecs[k].sec !== sec) continue;
          if (any < 0 || Math.abs(k - pg) < Math.abs(any - pg)) any = k;
          if (!oldSecs[k].first && (k - pg) % 2 === 0 && (best < 0 || Math.abs(k - pg) < Math.abs(best - pg))) best = k;
        }
        e = best >= 0 ? es[best] : any >= 0 ? es[any] : edgeAt(es, pg);
        edgeMemo.set(key, e);
      }
      return e;
    };
    const secMt = (sec: number) => (mix ? sp[Math.min(sec, sp.length - 1)].mt : mt), secMb = (sec: number) => (mix ? sp[Math.min(sec, sp.length - 1)].mb : mb);
    const topAt = (pg: number, sec = 0) => Math.max(secMt(sec), edgeFor(pg, sec)?.t ?? 0), bottomAt = (pg: number, sec = 0) => Math.max(secMb(sec), edgeFor(pg, sec)?.b ?? 0);
    const t0 = topAt(0, 0);
    flow.style.paddingTop = t0 + 'px';
    const slot = pgSlotOf(sp, mix);
    const geo = `${ph}|${mt}|${mb}|${pw}|${ml}|${mr}|${setup.start}|${mix ? sp.map((g) => [g.w, g.h, g.mt, g.mb].join(',')).join(';') : ''}|${slot ?? ''}`;
    // chú thích cuối trang: chiều cao từng chú thích khi dàn theo bề rộng vùng chữ của section (đo ở khối ẩn cùng phông, cùng cỡ)
    const fnRefs = fnState.current.length ? Array.from(ed.querySelectorAll<HTMLElement>('sup.fnref')) : [];
    const fnIdx = new Map(fnRefs.map((r, i) => [r, i] as const));
    const zf = zoomRef.current / 100;
    const fnSz = fnOptsRef.current?.size ?? 10;
    const fnApi = fnRefs.length ? {
      sep: fnSepPx,
      h: (ref: HTMLElement, sec: number) => {
        const i = fnIdx.get(ref) ?? -1; const text = fnState.current[i] ?? '';
        const g = mix ? sp[Math.min(sec, sp.length - 1)] : null;
        const w = g ? g.w - g.ml - g.mr : pw - ml - mr;
        const key = `${w.toFixed(2)}|${fnSz}|${text}`;
        let h = fnHCache.current.get(key);
        if (h === undefined) {
          const host = flow.closest('.doc') as HTMLElement | null; if (!host) return 0;
          let box = host.querySelector<HTMLElement>(':scope > .fn-meas');
          if (!box) { box = document.createElement('div'); box.className = 'fn-area fn-meas'; host.appendChild(box); }
          box.style.width = w + 'px'; box.style.setProperty('--fnsz', fnSz + 'pt');
          box.innerHTML = fnNoteHtml('1', text); justifyNotes(box);
          h = box.getBoundingClientRect().height / zf;
          if (fnHCache.current.size > 2000) fnHCache.current.clear();
          fnHCache.current.set(key, h);
        }
        return h;
      },
    } : undefined;
    const lm = lastLayout.current;
    const prevG = pageGeo({ pageH: ph, secs: mix ? sp.map((g) => ({ h: g.h, t: g.mt, b: g.mb })) : undefined, slot }, lastSecStarts(ed));
    const sameGeo = lm.geo === geo && lm.m.t.every((v, k) => Math.abs(v - topAt(k, prevG.sec(k))) < 0.01) && lm.m.b.every((v, k) => Math.abs(v - bottomAt(k, prevG.sec(k))) < 0.01);
    if (soft && sameGeo && clean) return;
    // không có gì đổi kể từ lần chia trước (lệnh không tác động, vd. đậm trên chữ đã đậm) và chiều cao vẫn vậy: chỉ đi lại khối đầu, không chia cả tài liệu
    const first = clean && lm.h !== undefined && Math.abs(ed.offsetHeight - lm.h) < 1 ? ed.firstElementChild as HTMLElement | null : null;
    const rg = sameGeo && !(window as unknown as { __pgFull?: boolean }).__pgFull ? dirty ?? (first ? { from: first, to: first } : null) : null;
    const po = { pageH: ph, top: mt, bottom: mb, startNum: setup.start, topAt, bottomAt, zoom: zoomRef.current / 100, secs: mix ? sp.map((g) => ({ h: g.h, t: g.mt, b: g.mb })) : undefined, slot,
      compat15: compatRef.current >= 15, wcOff: wcOffRef.current, fn: fnApi,
      mirror: setup.multi === 'mirror' || setup.multi === 'book', secRestart: (k: number) => { const d = secsRef.current?.[k]; return d?.pn.restart ? d.pn.start : null; } };
    const frs = framesRef.current, fsel = frs.map((x) => x.sel).join(',');
    if (fsel) ed.dataset.frsel = fsel; else delete ed.dataset.frsel;
    let n = quiet(() => paginate(flow, ed, { ...po, from: rg?.from, to: rg?.to }));
    // khung tính vị trí từ lề, mép trang: đặt theo trang vừa chia rồi chia lại vì chữ chạy quanh đổi theo
    if (fsel || ed.querySelector('[data-fry]')) for (let k = 0; k < 3; k++) {
      const G0 = pageGeo(po, lastSecStarts(ed)), z0 = (ed.getBoundingClientRect().top - flow.getBoundingClientRect().top) / (zoomRef.current / 100);
      if (!placeFrames(ed, frs, { zoom: zoomRef.current / 100, at: (y) => G0.at(y + z0), pg: (i) => { const s = mix ? sp[Math.min(G0.sec(i), sp.length - 1)] : null; return { top: G0.top(i) - z0, h: G0.h(i), t: topAt(i, G0.sec(i)), b: bottomAt(i, G0.sec(i)), ml: s ? s.ml : ml, mr: s ? s.mr : mr }; } })) break;
      n = quiet(() => paginate(flow, ed, po));
    }
    // mục lục dài ra/ngắn lại làm đề mục sang trang khác → tính lại số trang tới khi mục lục không đổi nữa (Tập 6: số trang từng thừa 1)
    // (lượt trên đã chia xong cả tài liệu nên chỉ cần chia lại từ mục lục đầu tới mục lục/danh mục cuối, phía sau dời theo)
    for (let k = 0; k < 3 && fillTocRef.current(); k++) { const tocs = ed.querySelectorAll<HTMLElement>(':scope > .toc'); n = quiet(() => paginate(flow, ed, { ...po, from: tocs[0] ?? null, to: tocs[tocs.length - 1] ?? null })); }
    setPagesN(n);
    // Tự kiểm: chữ dài hơn hẳn số trang vừa chia (đo hụt khi cửa sổ đang ẩn/đang vẽ dở – góp ý 18/12 trên Mac: nền trang mất,
    // chữ tràn ra ngoài trang) → chia lại toàn bộ ở khung hình sau, tối đa 3 lần liên tiếp.
    const hMax = Math.max(ph, ...(mix ? sp.map((g) => g.h) : [])) + GAP;
    if (ed.offsetHeight > n * hMax + ph * 0.5) {
      if (relaySane.current++ < 3) requestAnimationFrame(() => { dirtyRef.current.all = true; relayoutRef.current(); });
    } else relaySane.current = 0;
    const starts = lastSecStarts(ed);
    setPgStarts((p) => (JSON.stringify(p) === JSON.stringify(starts) ? p : starts));
    const Gl = pageGeo(po, starts);
    const nextM = { t: Array.from({ length: n }, (_, k) => topAt(k, Gl.sec(k))), b: Array.from({ length: n }, (_, k) => bottomAt(k, Gl.sec(k))) };
    lastLayout.current = { geo, m: nextM, h: ed.offsetHeight, geos: JSON.stringify(geos) };
    setEffM((p) => (p.t.join() === nextM.t.join() && p.b.join() === nextM.b.join() ? p : nextM));
    flow.dataset.margins = JSON.stringify(nextM); // lề thật từng trang (px) – bài kiểm thử soạn thảo đọc để kiểm chữ không tràn lề
    // section của từng trang (dấu ngắt section giữ sectPr gốc → viền trang riêng của section đó)
    const brkEls = Array.from(ed.querySelectorAll<HTMLElement>(':scope > .brk[data-brk^="sec"]'));
    // e = đáy dấu ngắt (đầu section sau): trang trắng Word chèn thêm (lề đối xứng, số trang lẻ) vẫn thuộc section trước
    const secBrks = brkEls.map((b) => ({ y: b.offsetTop, e: b.offsetTop + b.offsetHeight, b: brkBorder(b) }));
    let prev = -1;
    const nextSecs = Array.from({ length: n }, (_, k) => {
      const idx = mix ? Gl.sec(k) : secBrks.filter((x) => x.y < k * PITCH && x.e - 2 < (k + 1) * PITCH - GAP).length; // offsetTop tính từ đầu vùng chữ (.body-ed) = đầu vùng chữ trang 0
      const first = idx !== prev; prev = idx;
      return { b: idx < secBrks.length ? secBrks[idx].b : 'final' as const, first, sec: idx };
    });
    setPageSecs((p) => (JSON.stringify(p) === JSON.stringify(nextSecs) ? p : nextSecs));
    // chú thích của từng trang + số hiện ở chỗ tham chiếu (đánh lại mỗi trang/section, kiểu số riêng của section như Word)
    let fnRelabel = false;
    {
      const fm = fnPageMap(ed), fo = fnOptsRef.current;
      const by = new Map<number, { i: number; label: string }[]>();
      let secN = 0, secLast = -1;
      fnRefs.forEach((r, i) => {
        const pg = fm.get(r); if (pg === undefined) return;
        const sec = nextSecs[Math.min(pg, n - 1)]?.sec ?? 0, so = fo?.secs[sec];
        const restart = so?.restart ?? fo?.restart ?? 'cont', fmt = so?.fmt ?? fo?.fmt ?? 'decimal';
        if (sec !== secLast) { secLast = sec; secN = 0; }
        secN++;
        let list = by.get(pg); if (!list) by.set(pg, (list = []));
        const label = fnLabel(restart === 'page' ? list.length + 1 : restart === 'sect' ? secN : i + 1, fmt);
        list.push({ i, label });
        if (label !== r.textContent) {
          if (r.getAttribute('data-fl') !== label) {
            if (!r.hasAttribute('data-fl')) r.setAttribute('data-fz', String(Math.round(parseFloat(getComputedStyle(r).fontSize) * 100) / 100));
            r.setAttribute('data-fl', label); fnRelabel = true;
          }
        } else if (r.hasAttribute('data-fl')) { r.removeAttribute('data-fl'); r.removeAttribute('data-fz'); fnRelabel = true; }
      });
      const next = Array.from(by.entries()).sort((a, b) => a[0] - b[0]).map(([pg, items]) => ({ pg, items }));
      setFnPages((p) => (JSON.stringify(p) === JSON.stringify(next) ? p : next));
      if (fnRefs.length) {
        const host = flow.closest('.doc');
        const css = Array.from(new Set(fnRefs.map((r) => r.getAttribute('data-fz')).filter(Boolean))).map((z) => `.ed sup.fnref[data-fz="${z}"]::after{font-size:${z}px}`).join('');
        let st = host?.querySelector<HTMLStyleElement>(':scope > style.fn-fz');
        if (css && host && !st) { st = document.createElement('style'); st.className = 'fn-fz'; host.appendChild(st); }
        if (st && st.textContent !== css) st.textContent = css;
      }
    }
    syncBrkData(brkEls);
    applyMirror(); cutShade(flow, ed);
    placeShapes(ed, sgeoOf(flow, t0, true)); // hình vẽ/ảnh nổi đặt theo neo như Word (sau khi biết trang của đoạn neo)
    if (setup.lineNums !== 'none') {
      const tops = lineTops(flow, ed, false, zoomRef.current / 100);
      const secYs = Array.from(ed.querySelectorAll<HTMLElement>(':scope > .brk[data-brk^="sec"]')).map((b) => b.offsetTop + t0); // cùng hệ tọa độ với lineTops (vùng .body-flow)
      let n2 = 0, lastPage = -1, lastSec = -1;
      const next = tops.map((y) => {
        const pg = Gl.at(y);
        const sec = secYs.filter((s) => s < y).length;
        if ((setup.lineNums === 'page' && pg !== lastPage) || (setup.lineNums === 'section' && sec !== lastSec)) n2 = 0;
        lastPage = pg; lastSec = sec;
        return { y, n: ++n2 };
      });
      setLineNos((p) => (p.length === next.length && p.every((x, i) => x.y === next[i].y && x.n === next[i].n) ? p : next));
    } else setLineNos((p) => (p.length ? [] : p));
    // không đổi thì giữ mảng cũ – tránh vẽ lại cả trăm trang mỗi lần gõ
    const tl = gridOnRef.current ? lineTops(flow, ed, true, zoomRef.current / 100) : [];
    setTextLines((p) => (p.length === tl.length && p.every((y, i) => y === tl[i]) ? p : tl));
    if (mpFlat.current) padPushes(ed, zoomRef.current / 100); // lưới nhiều trang: lề trên bị cắt ở chỗ ngắt cột → đổi sang padding, vị trí dòng giữ nguyên
    // bản mới nhất (khổ từng trang có thể vừa đổi sau lượt chia trang trước); đang gõ trong tài liệu dài: kẻ sau khi ngừng tay một nhịp
    clearTimeout(bndLate.current);
    if (rg && !mpFlat.current && ed.children.length > BND_ALL) bndLate.current = window.setTimeout(() => drawBoundsRef.current(), 90);
    else drawBoundsRef.current();
    selLay.current?.ask(); gridLay.current?.ask(); // vùng bôi đen, đường lưới theo vị trí dòng mới
    if (mkSel.current || tlSel.current) drawMarksRef.current();
    if (tocHov.current || flow.querySelector(':scope > .toc-fr') || ed.querySelector('.toc[data-tedit]')) drawTocRef.current();
    if (mirRef.current) requestAnimationFrame(() => buildMirRef.current()); // lưới bản sao (WebKit) theo nội dung mới
    const typingAt = isComposing() ? window.getSelection()?.focusNode ?? null : null;
    doneDirty(); // thay đổi do chính lần chia trang này (khoảng trống, lề đẩy, vị trí hình) không tính là sửa
    if (!rg) fullMs.current = performance.now() - began;
    if (typingAt && ed.contains(typingAt)) dirtyRef.current.min = dirtyRef.current.max = typingAt; // đoạn đang gõ chưa ngắt dòng qua trang: gõ xong chia lại từ đây
    // số tham chiếu chú thích vừa đổi (rộng/hẹp hơn) → dàn lại một lượt cho khớp; tối đa 3 lượt liên tiếp
    if (fnRelabel) { if (fnLoop.current++ < 3) requestAnimationFrame(() => { dirtyRef.current.all = true; relayoutRef.current(); }); } else fnLoop.current = 0;
    // số trang ở tham chiếu chéo tính theo lần chia trang VỪA XONG (chờ React nhận trang mới); đổi thì dàn lại một lượt, tối đa 3 lượt
    if (ed.querySelector('a.xref[data-xref="page"]')) window.setTimeout(() => {
      const e2 = bodyRef.current; if (!e2 || !e2.getClientRects().length) return;
      const n = withFlat(() => refreshXrefs(e2, xrefPage.current, false, 'page'));
      if (n && xrLoop.current++ < 3) { dirtyRef.current.all = true; relayoutRef.current(); } else xrLoop.current = 0;
    }, 40);
    if (revealRef.current) {
      const nt = viewNote.current, sc = flow.closest<HTMLElement>('.writer-scroll'), cmd = revealRef.current === 'cmd' && nt.on && !!sc, hold = cmd && !movedRef.current; revealRef.current = false; // lệnh chèn ở con trỏ: phần phía trên vốn đứng yên
      if (hold) nt.restore(sc!, ed);
      requestAnimationFrame(() => {
        if (hold) nt.restore(sc!, ed);
        if (!cmd || (window.getSelection()?.isCollapsed && (nt.seen || movedRef.current))) revealCaret(flow);
      });
    }
  }, [...relayDeps, mpCols]); // eslint-disable-line react-hooks/exhaustive-deps
  /* W34: Ranh giới văn bản › Khung từng đoạn văn như Word: một vạch chấm mờ NGANG HẾT vùng chữ của trang ở ranh giới giữa hai đoạn
     (đỉnh đoạn dưới = chân đoạn trên), không vẽ khung theo thụt lề từng đoạn. Lớp phủ div.bnd-ovl ngoài .ed (không lẫn vào nội dung,
     không đổi bố cục); đo ở bố cục một cột (withFlat) nên lưới nhiều trang tự chia theo cột như chữ. */
  /** vùng (tọa độ .body-flow) đang có vạch khung đoạn khi chỉ kẻ quanh màn hình; null = đã kẻ cả tài liệu */
  const bndWin = useRef<[number, number] | null>(null);
  const bndLate = useRef(0), bndPrev = useRef('');
  // khổ từng trang (pgStarts) nằm trong khóa: lượt chia trang kẻ vạch TRƯỚC khi React nhận khổ trang mới → nhận xong phải kẻ lại,
  // không thì vạch trên trang ngang chỉ dài bằng trang dọc (góp ý 26/12)
  const bndKey = JSON.stringify([showPara, view, mpCols, secPx, pgStarts, mirror]);
  const drawBounds = () => {
    bndPrev.current = bndKey;
    const pairs: [HTMLElement | null | undefined, HTMLElement | null][] = [[flowRef.current, bodyRef.current], [coverRef.current?.parentElement, coverRef.current]];
    for (const [host, ed] of pairs) {
      if (!host || !ed) continue;
      let ov = host.querySelector<HTMLElement>(':scope > .bnd-ovl');
      if (!showPara || view === 'web' || view === 'outline' || view === 'draft' || view === 'read') { ov?.remove(); continue; }
      const lines: { y: number; x: number; w: number }[] = withFlat(() => {
        const hr = host.getBoundingClientRect(); const z = hr.height / (host.offsetHeight || 1) || 1;
        const er = ed.getBoundingClientRect();
        const SEL = 'p, h1, h2, h3, h4, h5, h6, li, blockquote, pre, .toc-row';
        // Tài liệu dài: chỉ kẻ vạch quanh vùng đang xem (màn hình ± 1,5 lần chiều cao), cuộn tới đâu kẻ tới đó (onBndScroll) – kẻ cả
        // tài liệu mất ~40 ms mỗi lần chia trang lại ở tài liệu 130 trang, tức mỗi phím gõ. Xem nhiều trang: kẻ cả tài liệu như cũ.
        const sc = host === flowRef.current ? host.closest<HTMLElement>('.writer-scroll') : null;
        let cand: HTMLElement[];
        bndWin.current = null;
        if (sc && ed.children.length > BND_ALL && !mpFlat.current) {
          const sr = sc.getBoundingClientRect(), pad = sr.height * 1.5;
          const y0 = sr.top - pad, y1 = sr.bottom + pad;
          bndWin.current = [(y0 - hr.top) / z, (y1 - hr.top) / z];
          cand = [];
          for (const c of childrenNear(ed, y0, y1)) {
            const r = c.getBoundingClientRect();
            if (!r.height || r.bottom < y0 || r.top > y1) continue;
            if (c.matches(SEL)) cand.push(c);
            c.querySelectorAll<HTMLElement>(SEL).forEach((e) => cand.push(e));
          }
        } else cand = Array.from(ed.querySelectorAll<HTMLElement>(SEL));
        let blocks = cand.filter((b) => !b.closest('td, th, .pg-gap, .shape, .txbox, [contenteditable="false"]') && !b.querySelector(SEL));
        const out: { y: number; x: number; w: number }[] = [];
        const x0 = (er.left - hr.left) / z + ed.clientLeft, w0 = ed.clientWidth;
        let lastBottom = -1, lastPg = -1, lastMb = 0;
        const pgOf = (y: number) => (host === flowRef.current ? pageAtY(y) : 0);
        // tài liệu có trang dọc xen trang ngang: vùng soạn rộng bằng trang rộng nhất → vạch phải theo đúng vùng chữ của trang chứa nó,
        // không thì vạch trên trang dọc tràn ra ngoài mép trang (góp ý 20/12, bản di động)
        const fit = (l: { y: number; x: number; w: number }) => {
          if (!((mixed || mirror) && host === flowRef.current)) return l;
          const k = pageAtY(l.y + 0.5), g = sidePx(k); // lề đối xứng: trang chẵn đổi phía lề
          return { y: l.y, x: x0 + pageX(k) - X_BASE - ml + g.ml, w: Math.max(0, g.w - g.ml - g.mr) };
        };
        const x = x0, w = w0;
        const inCols: { y: number; x: number; w: number }[] = [];
        /** vùng nhiều cột: vạch chỉ dài bằng cột, kẻ ở đỉnh đoạn, chân đoạn cuối cùng của mỗi cột (khúc đoạn sang cột sau không có vạch) */
        const colBounds = (c: HTMLElement, bs: HTMLElement[]) => {
          const cs = getComputedStyle(c), n = Math.max(1, parseInt(cs.columnCount, 10) || 1), gp = parseFloat(cs.columnGap) || 0, cr = c.getBoundingClientRect(), cw = (cr.width / z - gp * (n - 1)) / n, cx = (cr.left - hr.left) / z;
          const fr = bs.flatMap((b) => { const mb = parseFloat(getComputedStyle(b).marginBottom) || 0, rs = Array.from(b.getClientRects()).filter((r) => r.height >= 1); return rs.map((r, i) => ({ k: Math.max(0, Math.min(n - 1, Math.floor(((r.left - cr.left) / z + 1) / (cw + gp)))), t: (r.top - hr.top) / z, b: (r.bottom - hr.top) / z, first: !i, end: i === rs.length - 1, mb })); });
          fr.forEach((f, i) => {
            const pv = fr[i - 1], same = pv && pv.k === f.k && f.t >= pv.b - 0.5 && pgOf(f.t) === pgOf(pv.b - 0.5), nx = fr[i + 1], at = (y: number) => inCols.push({ y, x: cx + f.k * (cw + gp), w: cw });
            if (f.first) at(same ? Math.min(f.t, pv.b + pv.mb) : f.t);
            if (f.end && !(nx && nx.k === f.k && nx.t >= f.b - 0.5 && pgOf(nx.t) === pgOf(f.b - 0.5))) at(f.b);
          });
        };
        const colOf = new Map<HTMLElement, HTMLElement[]>();
        blocks = blocks.filter((b) => { const c = b.closest<HTMLElement>('.cols'); if (!c) return true; const a = colOf.get(c); if (a) a.push(b); else colOf.set(c, [b]); return false; });
        colOf.forEach((bs, c) => colBounds(c, bs));
        blocks.forEach((b, i) => {
          const r = b.getBoundingClientRect(); if (!r.height) return;
          const top = (r.top - hr.top) / z, bot = (r.bottom - hr.top) / z, pg = pgOf(top);
          // MỘT vạch giữa hai đoạn cùng trang, như Word: sát chân đoạn trên cộng đúng khoảng "Sau" của đoạn trên (khoảng "Trước"
          // của đoạn dưới nằm phía dưới vạch) – góp ý 18/12: đoạn dưới Trước 48 pt, đoạn trên Sau 6 pt → vạch cách chân đoạn trên 6 pt.
          // Đoạn đầu trang: vạch ở đỉnh đoạn, đoạn cuối trang: thêm vạch ở chân đoạn
          if (lastBottom >= 0 && pg === lastPg && top >= lastBottom - 0.5) out.push({ y: Math.min(top, lastBottom + lastMb), x, w });
          else { if (lastBottom >= 0) out.push({ y: lastBottom, x, w }); out.push({ y: top, x, w }); }
          lastBottom = bot; lastPg = pgOf(bot - 0.5); // đoạn vắt qua trang: tính theo trang của chân đoạn
          lastMb = parseFloat(getComputedStyle(b).marginBottom) || 0;
          if (i === blocks.length - 1) out.push({ y: bot, x, w });
        });
        return out.map(fit).concat(inCols);
      });
      if (!ov) { ov = document.createElement('div'); ov.className = 'bnd-ovl'; ov.setAttribute('aria-hidden', 'true'); host.appendChild(ov); }
      const html = lines.map((l) => `<i style="top:${l.y.toFixed(1)}px;left:${l.x.toFixed(1)}px;width:${l.w}px"></i>`).join('');
      if (ov.innerHTML !== html) ov.innerHTML = html;
    }
    gridLay.current?.ask();
  };
  const relayoutRef = useRef(relayout);
  // hiện lại sau khi ẩn (đã hoãn chia trang lúc ẩn) → chia trang lại toàn bộ
  useEffect(() => {
    const flow = flowRef.current; if (!flow) return;
    const ro = new ResizeObserver(() => {
      if (!hiddenLayout.current || !flow.offsetHeight || !bodyRef.current?.getClientRects().length) return;
      hiddenLayout.current = false; dirtyRef.current.all = true; relayoutRef.current();
    });
    ro.observe(flow);
    const onVis = () => { if (document.visibilityState === 'visible' && hiddenLayout.current && flow.offsetHeight) { hiddenLayout.current = false; dirtyRef.current.all = true; relayoutRef.current(); } };
    document.addEventListener('visibilitychange', onVis);
    return () => { ro.disconnect(); document.removeEventListener('visibilitychange', onVis); };
  }, []);
  const drawBoundsRef = useRef(drawBounds); drawBoundsRef.current = drawBounds;
  /* Số, ký tự đầu dòng đang được bấm: số ấy tô xám đậm, các số cùng cấp tô xám nhạt như Word – lớp phủ ngoài .ed, không ghi vào tài liệu */
  const mkSel = useRef<Mark | null>(null);
  const mkScope = useRef<MarkScope>('all');
  const markLvl = (el: HTMLElement) => { const i = styleNumOf(el, allStRef.current); return i ? { lvl: i.lvl, bullet: i.levels[i.lvl].fmt === 'bullet' } : null; };
  const markFrom = (el: HTMLElement | null) => markOf(el, markLvl);
  const drawMarks = () => {
    const host = flowRef.current, ed = bodyRef.current, m = mkSel.current; if (!host || !ed) return;
    const old = host.querySelector<HTMLElement>(':scope > .mk-hl');
    const own = m && m.el.isConnected ? editorOf(m.el) as HTMLElement | null : null;
    if (!m || !own) { mkSel.current = null; old?.remove(); return; }
    const hr = host.getBoundingClientRect(), z = hr.width / (host.offsetWidth || 1) || 1, sr = host.closest('.writer-scroll')?.getBoundingClientRect();
    const a = (sr?.top ?? 0) - (sr?.height ?? 900) * 0.5, b = (sr?.bottom ?? 900) + (sr?.height ?? 900) * 0.5, html: string[] = [];
    for (const e of mkScope.current === 'one' ? [m.el] : sameLevel(own, m, markFrom)) {
      const r = e.getBoundingClientRect(); if (r.bottom < a || r.top > b) continue; // tài liệu dài: chỉ tô quanh vùng đang xem
      const q = markBox(e); if (!q) continue;
      html.push(`<i${e === m.el ? ' class="me"' : ''} style="left:${((q.x - hr.left) / z - 2).toFixed(1)}px;top:${((q.y - hr.top) / z).toFixed(1)}px;width:${(q.w / z + 4).toFixed(1)}px;height:${(q.h / z).toFixed(1)}px"></i>`);
    }
    const ov = old ?? document.createElement('div'); if (!old) { ov.className = 'mk-hl'; ov.setAttribute('aria-hidden', 'true'); host.appendChild(ov); }
    ov.innerHTML = html.join('');
  };
  /* đường kẻ bảng đang chọn: tô đậm đúng đường đó (hoặc mọi đường theo phạm vi áp dụng) */
  const tlSel = useRef<{ l: TLine; scope: TLineScope } | null>(null);
  const drawTline = () => {
    const host = flowRef.current, q = tlSel.current; if (!host) return; const old = host.querySelector<HTMLElement>(':scope > .tl-hl');
    if (!q || !q.l.t.isConnected) { tlSel.current = null; old?.remove(); return; }
    const hr = host.getBoundingClientRect(), z = hr.width / (host.offsetWidth || 1) || 1, sr = host.closest('.writer-scroll')?.getBoundingClientRect(), a = (sr?.top ?? 0) - 600, b = (sr?.bottom ?? 900) + 600;
    const ov = old ?? document.createElement('div'); if (!old) { ov.className = 'tl-hl'; ov.setAttribute('aria-hidden', 'true'); host.appendChild(ov); }
    ov.innerHTML = lineRects(q.l, q.scope).filter((r) => r.y + r.h > a && r.y < b).map((r) => `<i style="left:${((r.x - hr.left) / z - 2).toFixed(1)}px;top:${((r.y - hr.top) / z - 2).toFixed(1)}px;width:${(r.w / z + 4).toFixed(1)}px;height:${(r.h / z + 4).toFixed(1)}px"></i>`).join('');
  };
  const drawAll = () => { drawMarks(); drawTline(); };
  const drawMarksRef = useRef(drawAll); drawMarksRef.current = drawAll;
  const pickMark = (m: Mark | null) => { if (!m && !mkSel.current && !tlSel.current) return; tlSel.current = null; mkSel.current = m; mkScope.current = 'all'; drawMarksRef.current(); };
  const pickMarkRef = useRef(pickMark); pickMarkRef.current = pickMark;
  useEffect(() => {
    let raf = 0;
    const sc = (e: Event) => { if ((mkSel.current || tlSel.current) && !raf && e.target instanceof Element && e.target.contains(flowRef.current)) raf = requestAnimationFrame(() => { raf = 0; drawMarksRef.current(); }); };
    const key = (e: KeyboardEvent) => { if ((mkSel.current || tlSel.current) && !/^(Tab|Shift|Control|Alt|Meta|AltGraph|CapsLock|Escape)$/.test(e.key) && !e.ctrlKey && !e.metaKey) pickMarkRef.current(null); };
    const out = (e: Event) => { if ((mkSel.current || tlSel.current) && e.target instanceof Element && !e.target.closest('.body-ed, .pop-menu, .ribbon, .t-bar, .modal, .dlg, .color-dlg-host, [role="dialog"]')) pickMarkRef.current(null); };
    document.addEventListener('scroll', sc, true); document.addEventListener('keydown', key, true); document.addEventListener('mousedown', out, true);
    return () => { cancelAnimationFrame(raf); document.removeEventListener('scroll', sc, true); document.removeEventListener('keydown', key, true); document.removeEventListener('mousedown', out, true); };
  }, []);
  /** Khung mục lục (đang trỏ vào, hoặc đang ở chế độ sửa mục lục): mỗi trang một khung bao đúng phần mục lục nằm trên trang đó, theo lề của
      trang – khung CSS quanh cả khối thì lề phản chiếu (trang chẵn đổi lề) làm khung cắt vào chữ (góp ý 27/12). Lớp phủ ngoài .ed. */
  const tocHov = useRef<HTMLElement | null>(null);
  const drawTocFrame = () => {
    const host = flowRef.current, ed = bodyRef.current; if (!host || !ed) return;
    const edit = ed.querySelector<HTMLElement>('.toc[data-tedit]'), toc = edit ?? (tocHov.current && ed.contains(tocHov.current) ? tocHov.current : null);
    const ov0 = host.querySelector<HTMLElement>(':scope > .toc-fr');
    if (!toc || mpFlat.current || !toc.offsetHeight) { ov0?.remove(); return; }
    const hr = host.getBoundingClientRect(), z = hr.height / (host.offsetHeight || 1) || 1, er = ed.getBoundingClientRect();
    const x0 = (er.left - hr.left) / z + ed.clientLeft, Y = (v: number) => (v - hr.top) / z, box: { x: number; w: number; a: number; b: number }[] = [];
    if (view === 'print') {
      const by = new Map<number, [number, number]>();
      for (const c of Array.from(toc.children)) {
        const q = c.getBoundingClientRect(); if (!q.height || c.classList.contains('pg-gap')) continue;
        const a = Y(q.top), b = Y(q.bottom);
        for (let k = pageAtY(a + 0.5), e = pageAtY(b - 0.5); k <= e; k++) { // dòng vắt trang: phần của mỗi trang dừng ở lề trên, lề dưới trang đó
          const t = Math.max(a, pageTopOf(k) + effTop(k)), u = Math.min(b, pageTopOf(k) + pgPx(k).h - effBot(k)); if (u - t < 1) continue;
          const o = by.get(k); if (o) { o[0] = Math.min(o[0], t); o[1] = Math.max(o[1], u); } else by.set(k, [t, u]);
        }
      }
      by.forEach(([a, b], k) => { const g = sidePx(k); box.push({ x: x0 + ((mixed || mirror) ? pageX(k) - X_BASE - ml + g.ml : 0), w: (mixed || mirror) ? g.w - g.ml - g.mr : ed.clientWidth, a, b }); });
    } else { const q = toc.getBoundingClientRect(); box.push({ x: (q.left - hr.left) / z, w: q.width / z, a: Y(q.top), b: Y(q.bottom) }); }
    const ov = ov0 ?? document.createElement('div');
    if (!ov0) { ov.setAttribute('aria-hidden', 'true'); host.appendChild(ov); }
    ov.className = 'toc-fr' + (edit ? ' edit' : '');
    const html = box.map((o) => `<i style="left:${(o.x - 4).toFixed(1)}px;top:${(o.a - 3).toFixed(1)}px;width:${(o.w + 8).toFixed(1)}px;height:${(o.b - o.a + 6).toFixed(1)}px"></i>`).join('');
    if (ov.innerHTML !== html) ov.innerHTML = html;
  };
  const drawTocRef = useRef(drawTocFrame); drawTocRef.current = drawTocFrame;
  useEffect(() => {
    const on = (e: Event) => {
      const t = e.target instanceof Element ? e.target.closest<HTMLElement>('.toc') : null, h = t && bodyRef.current?.contains(t) ? t : null;
      if (h !== tocHov.current) { tocHov.current = h; drawTocRef.current(); }
    };
    document.addEventListener('mouseover', on); return () => document.removeEventListener('mouseover', on);
  }, []);
  useEffect(() => { drawTocRef.current(); }, [bndKey]);
  useEffect(() => {
    // lượt chia trang vừa rồi đã kẻ, hoặc chỉ đổi mức thu phóng (tọa độ vạch tính theo cỡ 100 %): giữ nguyên, trừ khi chỉ kẻ quanh vùng đang xem
    if (!bndWin.current && bndKey === bndPrev.current) return;
    drawBounds();
  }, [bndKey, zoom]); // eslint-disable-line react-hooks/exhaustive-deps
  // vạch khung đoạn chỉ kẻ quanh vùng đang xem (tài liệu dài): cuộn/đổi cỡ cửa sổ ra gần mép vùng đã kẻ thì kẻ lại
  useEffect(() => {
    let raf = 0;
    const on = (e: Event) => {
      const w = bndWin.current, flow = flowRef.current;
      if (!w || raf || !flow) return;
      const sc = flow.closest<HTMLElement>('.writer-scroll');
      if (!sc || (e.type === 'scroll' && e.target !== sc)) return;
      const hr = flow.getBoundingClientRect(), z = hr.height / (flow.offsetHeight || 1) || 1, sr = sc.getBoundingClientRect(), keep = sr.height * 0.5;
      if ((sr.top - keep - hr.top) / z >= w[0] && (sr.bottom + keep - hr.top) / z <= w[1]) return;
      raf = requestAnimationFrame(() => { raf = 0; drawBoundsRef.current(); });
    };
    document.addEventListener('scroll', on, true);
    window.addEventListener('resize', on);
    return () => { document.removeEventListener('scroll', on, true); window.removeEventListener('resize', on); cancelAnimationFrame(raf); };
  }, []);
  /** đọc lại dữ liệu section trên các dấu ngắt (chỉ cập nhật state khi thay đổi) */
  function syncBrkData(els?: HTMLElement[]) {
    const list = els ?? Array.from(bodyRef.current?.querySelectorAll<HTMLElement>(':scope > .brk[data-brk^="sec"]') ?? []);
    const sig = list.map((b) => b.getAttribute('data-hf') ?? '').join('\u0001') + '#' + list.length;
    if (sig === brkSig.current) return;
    brkSig.current = sig;
    setBrkData(list.map(readSecData));
  }
  const fillTocRef = useRef<(force?: boolean, pages?: boolean) => boolean>(() => false);
  relayoutRef.current = relayout;
  const relayPrev = useRef<unknown[]>([]), loadLay = useRef(loadStamp);
  useLayoutEffect(() => {
    const now = [...relayDeps, lhf, docFont, paraDef, grid.on, grid.mode, grid.pitch], was = relayPrev.current; relayPrev.current = now;
    const ed = bodyRef.current, first = ed?.firstElementChild ?? null, d = dirtyRef.current;
    if (first && ed && moRef.current?.ed === ed) noteDirty(ed, moRef.current.mo.takeRecords());
    // chỉ đổi số cột trang (thu phóng, Nhiều trang): chỗ chia trang giữ nguyên, chia lại đúng khối đầu để đi hết các bước sau đó
    // khổ trang các section (brkGeo) vừa ghi lại đúng như lần chia trang đã dùng: cũng không phải chia lại cả tài liệu lần nữa
    const same = (x: unknown, i: number) => x === was[i] || (x === brkGeo && JSON.stringify(x) === lastLayout.current.geos);
    if (first && !d.all && !d.min && moRef.current?.ed === ed && now.length === was.length && now.every(same)) { d.min = d.max = first; } else d.all = true;
    // vừa nạp tệp: chia trang ở khung hình kế tiếp (đã hẹn trong loadFile, trước khi trang được vẽ ra) để không dồn dựng nội dung và chia trang vào một lần đứng
    if (loadLay.current !== loadStamp) { loadLay.current = loadStamp; if (loading) { hiddenLayout.current = true; return; } }
    relayout();
  }, [relayout, pw, ml, mr, lhf, docFont, paraDef, grid.on, grid.mode, grid.pitch, mpCols]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    document.execCommand('styleWithCSS', false, 'true');
    // gõ liền tay: con trỏ nhích từng chữ nhưng định dạng, thước, trang gần như giữ nguyên → chỉ nhớ vị trí, cập nhật thanh lệnh khi ngừng một nhịp
    let selT = 0, selLast = 0, typedAt = -1e9;
    const onSel = () => {
      clearTimeout(selT); const now = performance.now();
      if (now - typedAt > 60 || now - selLast > 400) { selLast = now; refresh(); return; }
      const s = window.getSelection(); if (s?.rangeCount && editorOf(s.anchorNode)) savedRange.current = s.getRangeAt(0).cloneRange();
      selT = window.setTimeout(() => { selT = 0; selLast = performance.now(); refresh(); }, 120);
    };
    document.addEventListener('selectionchange', onSel);
    let t = 0, laid = false;
    const inDoc = (t: EventTarget | null) => !!(bodyRef.current?.contains(t as Node) || coverRef.current?.contains(t as Node));
    const onBefore = (e: Event) => {
      if (!inDoc(e.target)) return;
      const ie = e as InputEvent;
      if (ie.inputType === 'historyUndo' || ie.inputType === 'historyRedo') { e.preventDefault(); undoRedoRef.current(ie.inputType === 'historyRedo'); return; }
      if (ie.inputType === 'insertText' || ie.inputType === 'insertCompositionText') typedAt = performance.now();
      histRef.current?.beforeTyping(ie.inputType);
      const root = bodyRef.current?.contains(e.target as Node) ? bodyRef.current : null, t0 = ie.inputType;
      if (root && t0.startsWith('insert')) showTailPara(root);
      if (!trackRef.current && !ie.defaultPrevented && root && !ie.isComposing) {
        const sl = window.getSelection(), r = sl?.rangeCount ? sl.getRangeAt(0) : null;
        const del = t0.startsWith('delete'), ends = r && !r.collapsed ? [r.startContainer, r.endContainer] : [];
        if (r && del && !r.collapsed) dropAnchorsIn(r, root);
        if (r && (del || t0 === 'insertText' || t0 === 'insertParagraph' || t0 === 'insertLineBreak') && !selectedCells().length && (r.collapsed ? del && plainJoin(t0, root) : plainDelete(r, root)) && del) {
          e.preventDefault(); (editorOf(sl!.anchorNode) ?? root).dispatchEvent(new InputEvent('input', { bubbles: true, inputType: t0 })); return;
        }
        // nút ở đầu hoặc cuối vùng chọn vừa bị xóa khỏi tài liệu: Safari bỏ luôn chữ đang gõ (Ctrl+A rồi gõ thì mất chữ đầu) → tự chèn tại con trỏ mới
        if (!del && ie.cancelable && ends.some((n) => !root.contains(n))) {
          e.preventDefault();
          if (t0 === 'insertText') document.execCommand('insertText', false, ie.data ?? ''); else document.execCommand(t0);
          return;
        }
        if (del) keepJoinSpace(t0, root);
      }
      // theo dõi thay đổi tự chèn ins/del rồi chặn sự kiện → không có 'input': vẫn tính là một lần gõ
      if (ie.cancelable) setTimeout(() => { if (ie.defaultPrevented) histRef.current?.typed(); }, 0);
    };
    document.addEventListener('beforeinput', onBefore, true);
    // Safari đã chốt chỗ chèn chữ trước khi báo beforeinput: phải cho đoạn ẩn cuối tệp hiện lại ngay từ lúc nhấn phím
    const onTailKey = (e: KeyboardEvent) => { const b = bodyRef.current; if (b?.isContentEditable && b.contains(e.target as Node) && (e.ctrlKey || e.metaKey ? /^v$/i.test(e.key) : e.key.length === 1 || e.key === 'Enter' || e.isComposing || e.keyCode === 229)) showTailPara(b); };
    document.addEventListener('keydown', onTailKey, true);
    const onInput = (e: Event) => {
      if ((e.target as HTMLElement)?.matches?.('input, select, textarea') && !inDoc(e.target)) return; // ô nhập của hộp thoại, thanh trượt thu phóng: không phải sửa tài liệu
      // xóa làm gộp hai đoạn: dấu cách không ngắt trình duyệt để lại ở chỗ nối trở về dấu cách thường (trước khi ghi bước Hoàn tác)
      if ((e as InputEvent).inputType?.startsWith('delete') && bodyRef.current?.contains(e.target as Node)) softenNbspAtCaret(bodyRef.current);
      if (inDoc(e.target)) histRef.current?.typed(e as InputEvent);
      if (bodyRef.current?.contains(e.target as Node) || coverRef.current?.contains(e.target as Node) || (e.target as HTMLElement)?.closest?.('.hf-block')) bumpChange();
      if (bodyRef.current?.contains(e.target as Node) && !/^format/.test((e as InputEvent).inputType ?? '')) revealRef.current = true; // đổi kiểu chữ (Safari báo như gõ chữ): không cuộn về con trỏ
      clearTimeout(t);
      // Enter tách đoạn: trình duyệt chép cả khoảng đẩy sang trang (margin của chia trang) sang đoạn mới → đoạn mới nhảy
      // xuống dưới, màn hình cuộn theo rồi mới về chỗ. Bỏ khoảng đẩy chép thừa và chia trang lại ngay (không chờ) như Word.
      laid = false;
      if ((e as InputEvent).inputType === 'insertParagraph' && bodyRef.current?.contains(e.target as Node)) {
        dedupePush(bodyRef.current);
        relayoutRef.current();
        laid = true; // đã chia trang ngay → lượt hẹn giờ không chia lại (tài liệu vài trăm trang: mỗi lần chia trang ~0,3 s)
      }
      t = window.setTimeout(() => { const fn = syncFnRef.current(); if (fn || !laid) relayoutRef.current(); laid = false; analyse(); }, 120);
    };
    document.addEventListener('input', onInput);
    const cs = () => { const sl = window.getSelection(); if (!trackRef.current && bodyRef.current && sl?.rangeCount && !sl.isCollapsed && bodyRef.current.contains(sl.anchorNode)) plainDelete(sl.getRangeAt(0), bodyRef.current); setComposing(true); histRef.current?.setComposing(true); }, ce = () => {
      if (!isComposing()) return;
      setComposing(false); histRef.current?.setComposing(false);
      clearTimeout(t); t = window.setTimeout(() => { syncFnRef.current(); relayoutRef.current(true); analyse(); }, 120);
    };
    // rời cửa sổ giữa lúc gõ (thu nhỏ, chuyển ứng dụng): bàn phím ảo có thể không báo gõ xong
    const away = () => { if (document.visibilityState === 'hidden') ce(); };
    const plain = (e: Event) => { if (!(e as InputEvent).isComposing) ce(); };
    document.addEventListener('compositionstart', cs); document.addEventListener('compositionend', ce);
    window.addEventListener('blur', ce); document.addEventListener('visibilitychange', away); document.addEventListener('input', plain);
    analyse();
    return () => {
      document.removeEventListener('selectionchange', onSel); if (selT) { clearTimeout(selT); requestAnimationFrame(refresh); }
      document.removeEventListener('input', onInput);
      document.removeEventListener('beforeinput', onBefore, true); document.removeEventListener('keydown', onTailKey, true);
      document.removeEventListener('compositionstart', cs); document.removeEventListener('compositionend', ce);
      window.removeEventListener('blur', ce); document.removeEventListener('visibilitychange', away); document.removeEventListener('input', plain);
    };
  }, [refresh, analyse]);
  // Phông chữ nạp xong: chia trang lại toàn bộ, mỗi đợt nạp một lần. (Trước đây nằm trong hiệu ứng trên – chạy lại mỗi khi số trang
  // đổi, tức mỗi lần Enter làm thêm/bớt một trang là cả tài liệu bị chia trang lại từ đầu: Tập 1 mất gần 1 giây.)
  useEffect(() => {
    const fs = document.fonts; if (!fs) return;
    let t = 0, live = true;
    const on = () => { if (!live) return; clearTimeout(t); t = window.setTimeout(() => { dirtyRef.current.all = true; relayoutRef.current(); }, 0); };
    fs.ready.then(on); fs.addEventListener?.('loadingdone', on); // phông nạp muộn (tệp vừa mở dùng phông chưa nạp): chữ đổi số đo → chia lại
    return () => { live = false; clearTimeout(t); fs.removeEventListener?.('loadingdone', on); };
  }, []);
  /* ---------- Chặn tác giả (Xem lại › Bảo vệ) như Word: đoạn đã chặn chỉ người chặn sửa được ---------- */
  const meRef = useRef(meName); meRef.current = meName;
  const BLK_LEAF = 'p, h1, h2, h3, h4, h5, h6, li, blockquote, pre, td, th';
  const blkLeaves = (r: Range | null): HTMLElement[] => {
    const body = bodyRef.current; if (!body || !r || !body.contains(r.commonAncestorContainer)) return [];
    return (Array.from(body.querySelectorAll(BLK_LEAF)) as HTMLElement[]).filter((el) => r.intersectsNode(el) && !el.querySelector(BLK_LEAF + ', table'));
  };
  const applyBlk = () => {
    bodyRef.current?.querySelectorAll<HTMLElement>('[data-blk]').forEach((el) => { if (el.dataset.blk === meRef.current) el.removeAttribute('contenteditable'); else el.contentEditable = 'false'; });
  };
  const blkRange = () => { restore(); const s = window.getSelection(); return s && s.rangeCount ? s.getRangeAt(0) : savedRange.current; };
  const blockAuthors = () => {
    const els = blkLeaves(blkRange());
    if (!els.length) { notify('Đặt con trỏ hoặc chọn các đoạn trong nội dung tài liệu cần chặn.'); return; }
    const other = els.find((el) => el.dataset.blk && el.dataset.blk !== meName);
    if (other) { notify(`Vùng chọn có đoạn đang bị ${other.dataset.blk} chặn – không chặn lại được.`); return; }
    els.forEach((el) => { el.dataset.blk = meName; });
    applyBlk(); afterChange();
    notify(`Đã chặn ${els.length} đoạn: tác giả khác không sửa được (Chặn tác giả › Bỏ chặn để mở lại).`);
  };
  const unblock = (all: boolean) => {
    const els = all ? Array.from(bodyRef.current?.querySelectorAll<HTMLElement>('[data-blk]') ?? []) : blkLeaves(blkRange());
    const mine = els.filter((el) => el.dataset.blk === meName);
    if (!mine.length) { notify(all ? 'Không có vùng nào do bạn chặn.' : els.some((el) => el.dataset.blk) ? `Vùng chọn do ${els.find((el) => el.dataset.blk)!.dataset.blk} chặn – chỉ người chặn bỏ chặn được.` : 'Vùng chọn không có đoạn bị chặn.'); return; }
    mine.forEach((el) => { delete el.dataset.blk; el.removeAttribute('contenteditable'); });
    afterChange();
    notify(`Đã bỏ chặn ${mine.length} đoạn.`);
  };
  useEffect(() => { applyBlk(); }, [changeTick, meName, loadStamp]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    // gõ, xóa, dán, cắt, kéo thả vào đoạn người khác chặn: không cho (cả khi xóa lan sang đoạn bị chặn)
    const lockedIn = (r: { startContainer: Node; startOffset: number; endContainer: Node; endOffset: number }) => {
      const body = bodyRef.current; if (!body || !body.contains(r.startContainer)) return null;
      const rg = document.createRange();
      try { rg.setStart(r.startContainer, r.startOffset); rg.setEnd(r.endContainer, r.endOffset); } catch { return null; }
      return Array.from(body.querySelectorAll<HTMLElement>('[data-blk]')).find((b) => b.dataset.blk !== meRef.current && rg.intersectsNode(b)) ?? null;
    };
    const selLocked = () => { const s = window.getSelection(); return s && s.rangeCount ? lockedIn(s.getRangeAt(0)) : null; };
    const stop = (e: Event, b: HTMLElement) => { e.preventDefault(); e.stopImmediatePropagation(); notify(`Đoạn này đang bị ${b.dataset.blk} chặn – bạn không sửa được.`); };
    const onBefore = (e: Event) => {
      if (!activeRef.current || !bodyRef.current?.querySelector('[data-blk]')) return;
      const ie = e as InputEvent;
      if (ie.inputType === 'historyUndo' || ie.inputType === 'historyRedo') return;
      const rs = ie.getTargetRanges?.() ?? [];
      const b = (rs.length ? rs.map(lockedIn).find(Boolean) : null) ?? selLocked();
      if (b) stop(e, b);
    };
    const onClip = (e: Event) => { if (!activeRef.current || !bodyRef.current?.querySelector('[data-blk]')) return; const b = selLocked(); if (b && (e.type !== 'copy')) stop(e, b); };
    window.addEventListener('beforeinput', onBefore, true);
    window.addEventListener('paste', onClip, true); window.addEventListener('cut', onClip, true); window.addEventListener('drop', onClip, true);
    return () => { window.removeEventListener('beforeinput', onBefore, true); window.removeEventListener('paste', onClip, true); window.removeEventListener('cut', onClip, true); window.removeEventListener('drop', onClip, true); };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  /** bề rộng (px) chỗ đặt bảng tại con trỏ: ô bảng hoặc vùng chữ */
  const availAt = (root: HTMLElement) => {
    const n = window.getSelection()?.anchorNode ?? null; const el = (n?.nodeType === 1 ? (n as HTMLElement) : n?.parentElement) ?? root;
    const b = el.closest<HTMLElement>('td, th') ?? el.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6') ?? root; const c = getComputedStyle(b);
    return b.clientWidth - (parseFloat(c.paddingLeft) || 0) - (parseFloat(c.paddingRight) || 0);
  };
  // Dán từ Word: giữ định dạng gốc nhưng bỏ mã riêng của Office (MsoNormal, mso-…, o:p) – như Word "Giữ định dạng gốc"
  /** chế độ của lần dán đang xử lý; null = Ctrl+V thường (trong tài liệu và từ Word: giữ kiểu gốc; giữa hai tài liệu: kiểu trùng tên theo tài liệu này) */
  const pasteMode = useRef<PasteMode | null>(null);
  /** bản chép gần nhất trong ứng dụng: nút Dán không đọc được bản riêng từ bộ nhớ tạm nên nhận lại theo chữ */
  const lastOwn = useRef<{ text: string; own: string } | null>(null);
  const docBase = useRef<DocBase>({ font: {}, para: {}, accent: '' });
  docBase.current = { accent: accents[0], font: { family: docFont?.family ?? 'Times New Roman', size: docFont?.size ?? 13, bold: false, italic: false, color: '#000000' }, para: { before: paraDef?.before ?? sp.before, after: paraDef?.after ?? sp.after, ls: docLh, align: (paraDef?.align ?? 'justify') as 'justify' } };
  type PasteData = { own: string; html: string; text: string };
  const [pasteUi, setPasteUi] = useState<{ key: number; data: PasteData; mode: PasteMode | null; x: number; at: () => HTMLElement | null } | null>(null);
  const pasteBlock = () => { const n = window.getSelection()?.focusNode ?? null; return ((n?.nodeType === 1 ? (n as HTMLElement) : n?.parentElement)?.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, td, th')) ?? null; };
  /** sau khi dán: hiện nút Tùy chọn dán cạnh con trỏ */
  const showPasteUi = (data: PasteData, mode: PasteMode | null) => {
    if (!data.html && !data.own) return;
    requestAnimationFrame(() => {
      const r = window.getSelection()?.rangeCount ? window.getSelection()!.getRangeAt(0).getBoundingClientRect() : null, b = pasteBlock(); if (!b) return;
      setPasteUi({ key: Date.now(), data, mode, x: r && r.left ? r.left : b.getBoundingClientRect().left, at: () => (b.isConnected ? b : pasteBlock()) });
    });
  };
  /** Dán dữ liệu đã có theo chế độ m, đi cùng đường với Ctrl+V */
  const pasteAs = (data: PasteData, m: PasteMode | null) => {
    const s = window.getSelection(), n = s?.focusNode, el = n?.nodeType === 1 ? (n as HTMLElement) : n?.parentElement; if (!el) return;
    const dt = new DataTransfer(); if (data.own) dt.setData(CLIP_MIME, data.own); if (data.html) dt.setData('text/html', data.html); if (data.text) dt.setData('text/plain', data.text);
    pasteMode.current = m;
    try {
      const ev = new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true });
      if (el.dispatchEvent(ev)) { insertHtmlCmd(data.html ? pastedBody(data.html) : textToHtml(data.text)); afterChangeRef.current(); } // không chỗ nào nhận: chèn thẳng
    } finally { pasteMode.current = null; }
  };
  const repaste = (m: PasteMode) => { const u = pasteUi; if (!u) return; setPasteUi(null); bodyRef.current?.focus({ preventScroll: true }); histRef.current?.flush(); if (!histRef.current?.undo()) return; requestAnimationFrame(() => pasteAs(u.data, m)); };
  const pasteFromClipboard = async (m: PasteMode | null) => {
    restore();
    try {
      const c = await readClipboard(), data: PasteData = { own: '', html: c.html, text: c.text };
      if (lastOwn.current && lastOwn.current.text.replace(/\r/g, '') === data.text.replace(/\r/g, '')) data.own = lastOwn.current.own;
      if (!data.html && !data.text) { notify('Bộ nhớ tạm không có chữ để dán. Ảnh: bấm vào trang rồi nhấn Ctrl+V.'); return; }
      pasteAs(data, m);
    } catch { notify('Chưa đọc được bộ nhớ tạm. Bấm vào trang rồi nhấn Ctrl+V; sau khi dán có nút Tùy chọn dán để đổi chế độ.'); }
  };
  useEffect(() => {
    const onPaste = (e: ClipboardEvent) => {
      if (!activeRef.current || e.defaultPrevented) return;
      const cells = bodyRef.current?.contains(e.target as Node) || coverRef.current?.contains(e.target as Node) ? selCellsRef.current() : [];
      const html = e.clipboardData?.getData('text/html') ?? '', text = e.clipboardData?.getData('text/plain') ?? '', one = isSheetHtml(html) ? sheetPaste(html, 600) : null;
      // không chọn ô nào, hoặc dán cả vùng ô: đường dán thường (vùng ô ghi đè từng ô ở pasteCells)
      if (!cells.length || (/<table/i.test(html) && !(one && 'inline' in one)) || (!html && !text)) { pasteInto(e); return; }
      // đang chọn các ô mà dán chữ: thay nội dung từng ô như Word, không ghép vào chữ đang có
      e.preventDefault();
      const n = text.replace(/\r?\n$/, '').split(/\r?\n/).length;
      if (!html && cells.length > 1 && (/\t/.test(text) || n === new Set(cells.map((c) => c.parentElement)).size) && (n > 1 || /\t/.test(text))) {
        histRef.current?.flush(); const got = pasteCells(textTable(text), cells, null); if (got) { markCells(got); afterChangeRef.current(); return; }
      }
      const put = (c: HTMLTableCellElement) => {
        const r = document.createRange(), s = window.getSelection()!, k = c.childElementCount === 1 && /^(P|H[1-6])$/.test(c.firstElementChild!.tagName) ? c.firstElementChild! : c;
        r.selectNodeContents(k); s.removeAllRanges(); s.addRange(r); pasteInto(e);
      };
      histRef.current?.flush();
      if (trackRef.current) { for (const c of cells) put(c); markCells(cells); return; } // theo dõi thay đổi: chữ cũ của từng ô phải thành dấu xóa
      holdChange.current++;
      try { put(cells[0]); for (const c of cells.slice(1)) sameContent(c, cells[0]); } finally { holdChange.current--; }
      markCells(cells); afterChangeRef.current();
    };
    const pasteInto = (e: ClipboardEvent) => {
      const t = e.target as Node;
      if (!bodyRef.current?.contains(t) && !coverRef.current?.contains(t)) return;
      const mode = pasteMode.current, data: PasteData = { own: e.clipboardData?.getData(CLIP_MIME) ?? '', html: e.clipboardData?.getData('text/html') ?? '', text: e.clipboardData?.getData('text/plain') ?? '' };
      const tx = txOf(t); // con trỏ trong hộp văn bản: dán vào hộp (writer/box-clip.ts)
      showPasteUi(data, mode);
      if (mode === 'text') {
        const rt = bodyRef.current?.contains(t) ? bodyRef.current : coverRef.current; e.preventDefault(); if (!rt || !data.text) return;
        histRef.current?.flush();
        const h = textAs(textToHtml(data.text), pasteBlock());
        const done = tx ? pasteInTx(textToHtml(data.text), tx) : trackRef.current ? trackHtml(h, rt, whoRef.current()) : plainHtml(h, rt, false);
        if (!done) insertHtmlCmd(h);
        afterChangeRef.current(); return;
      }
      const hasStyle = (id: string) => allStRef.current.some((y) => y.id === id);
      // hình vẽ chép từ Sheet, Slide: vẫn là hình sửa được, neo vào đoạn đang có con trỏ
      if (!data.own && !tx && data.html.includes('data-po-shapes') && !/data-po-chart/.test(data.html)) { const els = shapesInto(data.html); if (els.length && dropShapes.current(els)) { e.preventDefault(); return; } }
      // biểu đồ chép từ Sheet, Slide: dựng thành biểu đồ của Writer, sửa được
      if (!data.own && /data-po-chart/.test(data.html)) {
        const rt = bodyRef.current?.contains(t) ? bodyRef.current : coverRef.current, box = document.createElement('template'); box.innerHTML = pastedBody(data.html);
        box.content.querySelectorAll('img[data-po-chart]').forEach((im) => {
          const spec = specOf(im); if (!spec) { im.removeAttribute('data-po-chart'); return; }
          const wide = rt ? availAt(rt) : 640, k = Math.min(1, wide / spec.w), h = document.createElement('template');
          h.innerHTML = chartHtml({ ...spec, w: Math.round(spec.w * k), h: Math.round(spec.h * k) }, palRef.current); im.replaceWith(h.content);
        });
        const only = box.content.children.length === 1 && box.content.firstElementChild!.children.length === 1 && !(box.content.firstElementChild!.querySelector(':scope > .chart') === null);
        const h = only ? box.content.firstElementChild!.innerHTML : box.innerHTML;
        if (rt) { e.preventDefault(); histRef.current?.flush(); if (!(trackRef.current ? trackHtml(h, rt, whoRef.current()) : plainHtml(h, rt, false))) insertHtmlCmd(h); afterChangeRef.current(); return; }
      }
      const own = data.own;
      let cellHtml = '', cellDone = () => afterChangeRef.current();
      if (own) {
        const rt = bodyRef.current?.contains(t) ? bodyRef.current : coverRef.current, c = rt ? readClip(own, clipDoc.current, rt, allStRef.current, docKeepRef.current.fileStyles) : null;
        if (rt && c) {
          if (mode === 'dest') { c.html = destHtml(c.html, hasStyle); c.styles = []; }
          else if (mode === 'keep' && !c.same) c.html = keepLooks(c.html, c.looks, stylesNow.current, docBase.current, !!(pasteBlock()?.textContent ?? '').replace(/\u200b/g, '').trim());
          // kiểu tài liệu đích chưa có thì mang theo; đã có cùng mã thì chữ dán theo kiểu của tài liệu đích, như Word
          const add = c.styles;
          if (add.length) { setUserStyles((cur) => [...cur, ...add.filter((x) => !cur.some((y) => y.id === x.id))]); setStylesDeleted((cur) => cur.filter((id) => !add.some((x) => x.id === id))); }
          if (c.fmts.length) setNumFmts((x) => [...x, ...c.fmts.filter((f) => !x.some((y) => y.id === f.id))]);
          if (Object.keys(c.objs).length) setDocKeep((k) => ({ ...k, objs: { ...k.objs, ...c.objs }, xsrc: { ...k.xsrc, ...c.xsrc } }));
          histRef.current?.flush();
          const done = () => { adoptNotes(c.notes); if (add.length) requestAnimationFrame(() => afterChangeRef.current()); else afterChangeRef.current(); };
          if (c.cells && !tx) { cellHtml = c.html; cellDone = done; } // các ô: đi tiếp đường dán bảng bên dưới
          else {
            e.preventDefault();
            const ok = tx ? pasteInTx(c.html, tx) : trackRef.current ? trackHtml(c.html, rt, whoRef.current(), c.mark) : plainHtml(c.html, rt, c.mark);
            if (!ok) insertHtmlCmd(c.html);
            if (tx) c.notes = [];
            done(); rasterSvg(rt, () => afterChangeRef.current());
            return;
          }
        }
      }
      const html0 = cellHtml || (mode === 'dest' && data.html ? destHtml(isOfficeHtml(data.html) ? cleanPastedHtml(data.html) : pastedBody(data.html), hasStyle) : data.html);
      const root = bodyRef.current?.contains(t) ? bodyRef.current : coverRef.current;
      const fitted = html0 && root && !tx && !cellHtml && !isOfficeHtml(html0) && !isSheetHtml(html0) ? fitPastedTables(html0, availAt(root)) : null;
      const html = fitted ?? html0;
      if (tx) {
        const st = html && isSheetHtml(html) ? sheetPaste(html, tx.clientWidth) : null;
        const h = st ? ('inline' in st ? st.inline ?? '' : st.table.outerHTML) : html ? (mode === 'dest' ? html : isOfficeHtml(html) ? cleanPastedHtml(html) : pastedBody(html)) : textToHtml(data.text);
        if (!h) return;
        e.preventDefault(); histRef.current?.flush(); pasteInTx(h, tx); afterChangeRef.current(); return;
      }
      if (!html) {
        const tx = trackRef.current || !e.isTrusted || e.defaultPrevented ? textToHtml(e.clipboardData?.getData('text/plain') ?? '') : '';
        if (tx && root) { e.preventDefault(); if (!(trackRef.current ? trackHtml(tx, root, whoRef.current()) : plainHtml(tx, root, false))) insertHtmlCmd(tx); afterChangeRef.current(); }
        return;
      }
      // vùng ô chép từ Excel, Google Sheets, Sheet của P.Office
      const sh = isSheetHtml(html) && root ? sheetPaste(html, availAt(root)) : null;
      // vùng ô dán vào bảng: ghi đè từng ô hoặc chèn thành hàng mới, không lồng bảng vào trong ô
      const an = window.getSelection()?.anchorNode ?? null;
      const cc = (an?.nodeType === 1 ? (an as Element) : an?.parentElement)?.closest<HTMLTableCellElement>('td, th') ?? null;
      if (cc && (sh ? 'table' in sh : /<table/i.test(html))) {
        const src = sh ? ('table' in sh ? sh.table : null) : clipTable(isOfficeHtml(html) ? cleanPastedHtml(html) : html);
        const got = src && pasteCells(src, selectedCells().filter((c) => c.closest('table') === cc.closest('table')), cc);
        if (got) { e.preventDefault(); markCells(got); cellDone(); return; }
      }
      if (!cc && /data-po-cells/.test(html) && bodyRef.current?.contains(t)) {
        const src = clipTable(html), sl = window.getSelection();
        const nt = src && sl?.rangeCount ? pasteTableBlock(src, sl.getRangeAt(0), bodyRef.current) : null;
        if (nt) {
          e.preventDefault();
          const nx = nt.nextElementSibling; if (nx) placeCaret(nx as HTMLElement, false);
          cellDone(); return;
        }
      }
      if (sh && root) {
        e.preventDefault();
        const sl = window.getSelection()!; if (!sl.isCollapsed) { if (trackRef.current) trackDelete(sl.getRangeAt(0), root, whoRef.current(), false); else if (!plainDelete(sl.getRangeAt(0), root)) sl.deleteFromDocument(); }
        if ('inline' in sh) { if (sh.inline) { if (trackRef.current) trackHtml(sh.inline, root, whoRef.current()); else insertHtmlCmd(sh.inline); } }
        else {
          sh.table.dataset.poCells = 'part';
          const nt = pasteTableBlock(sh.table, sl.getRangeAt(0), root);
          if (nt) { const nx = nt.nextElementSibling; if (nx) placeCaret(nx as HTMLElement, false); } else insertHtmlCmd(sh.table.outerHTML);
        }
        afterChangeRef.current(); return;
      }
      if (trackRef.current && root && trackHtml(isOfficeHtml(html) ? cleanPastedHtml(html) : pastedBody(html), root, whoRef.current())) { e.preventDefault(); afterChangeRef.current(); return; }
      { const sl = window.getSelection(); if (root && sl?.rangeCount && !sl.isCollapsed) plainDelete(sl.getRangeAt(0), root); }
      if (!isOfficeHtml(html) && mode !== 'dest' && e.isTrusted && !fitted && !e.defaultPrevented) return;
      e.preventDefault();
      // theo kiểu đích: chèn bằng mã riêng, trình duyệt chèn sẽ tự ghi thêm cỡ chữ, màu nền vào từng đoạn chữ
      if (mode !== 'dest' || !root || !plainHtml(html, root, false)) insertHtmlCmd(isOfficeHtml(html) ? cleanPastedHtml(html) : mode === 'dest' ? html : pastedBody(html));
      afterChangeRef.current();
    };
    document.addEventListener('paste', onPaste);
    return () => document.removeEventListener('paste', onPaste);
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const autoUpdRef = useRef<() => void>(() => undefined);
  /** gộp nhiều lần afterChange trong fn thành một (một bước Hoàn tác, một lần chia trang) */
  const holdChange = useRef(0);
  const oneChange = (fn: () => void) => { holdChange.current++; try { fn(); } finally { holdChange.current--; } afterChange(); };
  const afterChange = () => {
    if (holdChange.current) return;
    splitThinBorders(bodyRef.current);
    syncFnRef.current();
    const at = histRef.current?.spot(); histRef.current?.commit(); movedRef.current = histRef.current?.spot() !== at && !!window.getSelection()?.isCollapsed;
    revealRef.current = 'cmd';
    bumpChange();
    // thay đổi tự động sau lệnh (mục lục, số trang, trường tự cập nhật) thuộc cùng bước Hoàn tác với lệnh – như Word
    nextLayout(() => { autoUpdRef.current(); relayoutRef.current(); analyse(); refresh(); histRef.current?.adopt(); });
  };
  const afterChangeRef = useRef(afterChange);
  afterChangeRef.current = afterChange;
  /* ---------- gỡ những gì đã chèn: liên kết, chú thích cuối trang ---------- */
  /** Bỏ liên kết: giữ chữ, gỡ thẻ a (một liên kết hoặc mọi liên kết trong vùng chọn) */
  const unwrapLink = (a: HTMLElement) => { const par = a.parentNode; if (!par) return; while (a.firstChild) par.insertBefore(a.firstChild, a); a.remove(); };
  const unlinkSelection = () => {
    const sel = window.getSelection(); const r = sel?.rangeCount ? sel.getRangeAt(0) : savedRange.current;
    const root = bodyRef.current; if (!r || !root) return;
    const anc = (r.commonAncestorContainer as Element).closest?.('a[href]') ?? (r.commonAncestorContainer.parentElement?.closest('a[href]') as HTMLElement | null);
    const list = new Set<HTMLElement>(); if (anc && root.contains(anc)) list.add(anc as HTMLElement);
    root.querySelectorAll<HTMLElement>('a[href]').forEach((a) => { if (r.intersectsNode(a)) list.add(a); });
    if (!list.size) { notify('Chữ đang chọn không có liên kết.'); return; }
    list.forEach(unwrapLink); afterChange(); notify(`Đã bỏ ${list.size} liên kết (giữ nguyên chữ).`);
  };
  /** Chú thích cuối trang như Word: xóa số chú thích trong bài thì nội dung chú thích bị xóa theo, các số còn lại đánh lại 1, 2, 3… */
  const fnState = useRef(footnotes); fnState.current = footnotes;
  /** chú thích cuối trang bị xóa mất dấu tham chiếu → đánh số lại; true nếu có thay đổi */
  const syncFootnotes = (): boolean => {
    const ed = bodyRef.current; const f = fnState.current; if (!ed || !f.length) return false;
    const refs = Array.from(ed.querySelectorAll<HTMLElement>('sup.fnref'));
    const at = refs.map((r) => parseInt(r.textContent ?? '', 10) || 0);
    // cùng số lượng nhưng khác thứ tự: đoạn có chú thích vừa được dời chỗ (kéo đề mục trong Dẫn hướng, dời đoạn) → nội dung đi theo, đánh số lại
    const moved = refs.length === f.length && at.some((n, i) => n !== i + 1) && new Set(at).size === f.length && at.every((n) => n >= 1 && n <= f.length);
    if (refs.length >= f.length && !moved) return false;
    const keep = refs.map((r, i) => f[(parseInt(r.textContent ?? '', 10) || 0) - 1] ?? `Nội dung chú thích ${i + 1}`);
    refs.forEach((r, i) => (r.textContent = String(i + 1)));
    fnState.current = keep; setFootnotes(keep);
    return true;
  };
  /** chữ vừa dán mang theo số chú thích (data-new): thêm nội dung chú thích đúng chỗ, đánh số lại theo thứ tự trong bài */
  const adoptNotes = (notes: string[]) => {
    const ed = bodyRef.current; if (!ed) return;
    const refs = Array.from(ed.querySelectorAll<HTMLElement>('sup.fnref')); if (!refs.some((r) => r.hasAttribute('data-new'))) return;
    let k = 0; const f = fnState.current;
    const next = refs.map((r) => (r.hasAttribute('data-new') ? notes[k++] ?? '' : f[(parseInt(r.textContent ?? '', 10) || 0) - 1] ?? ''));
    refs.forEach((r, i) => { r.removeAttribute('data-new'); if (r.textContent !== String(i + 1)) r.textContent = String(i + 1); });
    fnState.current = next; setFootnotes(next);
  };
  const clipDoc = useRef(Math.random().toString(36).slice(2)); // nhận ra phần chép là của chính tài liệu này
  /** Chèn chú thích cuối trang tại con trỏ: số theo thứ tự trong tài liệu (chèn trước chú thích cũ thì các số sau tăng lên như Word),
   *  rồi đưa con trỏ xuống chú thích ở chân trang để gõ nội dung */
  const insertFootnote = () => {
    const ed = bodyRef.current; if (!ed) return;
    const n = footnotes.length + 1;
    histRef.current?.flush();
    insertHTML(`<sup class="fnref" data-new="1">${n}</sup>\u200B`);
    const refs = Array.from(ed.querySelectorAll<HTMLElement>('sup.fnref'));
    let k = refs.findIndex((r) => r.hasAttribute('data-new'));
    refs.forEach((r, i) => { r.removeAttribute('data-new'); if (r.textContent !== String(i + 1)) r.textContent = String(i + 1); });
    if (k < 0 || refs.length !== n) k = Math.min(n - 1, Math.max(0, k));
    const text = 'Nội dung chú thích ' + n;
    setFootnotes((f) => [...f.slice(0, k), text, ...f.slice(k)]);
    afterChange();
    // con trỏ xuống chú thích ngay khi nó hiện ở chân trang (chờ lâu thì chữ gõ liền sau lệnh rơi vào thân bài);
    // chia trang lại có thể dựng lại chú thích ở trang khác → theo tiếp trong nửa giây
    const t0 = performance.now(); let put: HTMLElement | null = null;
    const step = () => {
      const note = (flowRef.current?.closest('.doc') ?? document).querySelector<HTMLElement>(`.sheet-ov .fn-note[data-i="${k}"]`), t = note?.lastChild;
      if (note && t?.nodeType === 3 && t.textContent?.includes(text) && note !== put && !(put && put.isConnected)) {
        put = note; note.focus();
        const r = document.createRange(); r.setStart(t, Math.min(1, t.textContent.length)); r.setEnd(t, t.textContent.length);
        const sl = getSelection(); sl?.removeAllRanges(); sl?.addRange(r);
      }
      if (performance.now() - t0 < (put ? 500 : 1500)) requestAnimationFrame(step);
    };
    requestAnimationFrame(step);
  };
  const syncFnRef = useRef(syncFootnotes); syncFnRef.current = syncFootnotes;
  // nội dung/tùy chọn chú thích đổi → chỗ chừa ở chân trang đổi: chia trang lại
  const fnSig = footnotes.join('\u0001') + '|' + JSON.stringify(fnOpts);
  const fnSig0 = useRef(fnSig);
  useEffect(() => { if (fnSig0.current === fnSig) return; fnSig0.current = fnSig; dirtyRef.current.all = true; relayoutRef.current(); }, [fnSig]);
  const removeFootnote = (sup: HTMLElement) => { histRef.current?.flush(); const nx = sup.nextSibling; if (nx?.nodeType === 3 && nx.textContent === '\u200B') nx.remove(); sup.remove(); syncFootnotes(); afterChange(); };
  /* ---------- mở / lưu DOCX ---------- */
  const displayName = fileRef?.name ?? fileName ?? 'Ke_hoach_2026.docx';
  const metaJson = JSON.stringify({ setup, hf, footnotes, track, comments, border: borders.body, headNum, userStyles, design });
  const [forceDirty, setForceDirty] = useState(!!startDirty);
  // bảo vệ tệp: mật khẩu mở/sửa, chế độ Chỉ đọc (Mục 7.11)
  const fprot = useFileProt('writer', () => setForceDirty(true));
  const dirty = forceDirty || changeTick !== savedTick || (savedMeta.current !== '' && savedMeta.current !== metaJson);
  useEffect(() => { onDirty?.(dirty); }, [dirty]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (loadStamp) { savedMeta.current = metaJson; setSavedTick(changeTickRef.current); } }, [loadStamp]); // eslint-disable-line react-hooks/exhaustive-deps
  const cleanHtml = (el: HTMLElement | null) => {
    if (!el) return '';
    const c = cloneAway(el);
    clearPagination(c);
    unwrapJbk(c);
    c.querySelectorAll('.pg-gap, .obj-layer, .ln-layer').forEach((x) => x.remove());
    c.querySelectorAll('sup.fnref[data-fl]').forEach((x) => { x.removeAttribute('data-fl'); x.removeAttribute('data-fz'); });
    c.querySelectorAll<HTMLElement>('[style]').forEach((x) => { if (!x.getAttribute('style')) x.removeAttribute('style'); });
    return stripSecCols(c.innerHTML); // bỏ phần dời/giãn chữ theo trang ngang (chỉ để hiển thị)
  };
  const dprops = useDocProps(sample ? DOC_TITLE : (fileName ?? '').replace(/\.[^.]+$/, ''));
  const blobs = useRef<string[]>([]), blobsSent = useRef(new Set<string>());
  // cửa sổ thứ hai của tài liệu có thể còn dùng ảnh: đã mở kênh đồng bộ thì không gỡ
  useEffect(() => { const l = blobs.current; return () => { if (!chanRef.current) dropBlobs(l); }; }, []);
  const loadFile = async (f: OpenedFile) => {
    setLoading(true); let ok = false;
    try {
      // tệp có mật khẩu: hỏi mật khẩu mở/sửa trước khi đọc
      { const u = await fprot.unlock(f); if (!u) { notify(`Đã hủy mở ${f.name}.`); return; } f = u; }
      // Word 97–2003 (.doc): dịch sang DOCX khi mở; lưu sẽ ghi ra tệp .docx mới cạnh tệp gốc (không ghi đè .doc)
      let legacy: string[] | null = null;
      if (isCfb(new Uint8Array(f.data, 0, Math.min(8, f.data.byteLength)))) {
        const { docToDocx } = await import('./writer/doc-read');
        const r = await docToDocx(f.data); legacy = r.notes;
        f = { ...f, data: r.docx, name: f.name.replace(/\.doc$/i, '') + '.docx', path: f.path?.replace(/\.doc$/i, '.docx'), handle: undefined };
      }
      // văn bản thuần: mỗi dòng một đoạn; Lưu sẽ hỏi nơi ghi tệp .docx mới
      if (/\.txt$/i.test(f.name)) f = { name: f.name.replace(/\.txt$/i, '') + '.docx', data: await (await import('./writer/txt')).txtToDocx(f.data) };
      void dprops.load(f.data);
      const d = await readDocx(f.data, blobs.current);
      // dựng cây nội dung trước, nhường một nhịp rồi mới đưa vào trang: tài liệu vài nghìn trang không dồn mọi việc vào một lần đứng
      const box = document.createElement('template'); box.innerHTML = d.html; await breathe();
      if (bodyRef.current) { bodyRef.current.replaceChildren(box.content); syncBrkData(); setBrkGeo(Array.from(bodyRef.current.querySelectorAll<HTMLElement>(':scope > .brk[data-brk^="sec"]')).map(readSecGeo)); }
      if (d.cover !== undefined) putCover(d.cover); else clearCover();
      setHasCover(!!d.hasCover);
      setSetup(d.setup); setHf(d.hf); setComments0(d.comments); setFootnotes(d.footnotes); setTrack(!!d.track); setProtect(d.protect ?? 'none'); setProtectOrig(d.protectOrig); setA11yOn(false); setThes(null);
      setNumFmts((p) => [...p.filter((n) => !d.numFmts.some((x) => x.id === n.id)), ...d.numFmts]);
      setDocFont({ family: d.defaults.font, size: d.defaults.size, ...(d.defaults.kern ? { kern: true } : {}) }); setHfWord(d.defaults.hfSize ?? true);
      setDocFonts([...new Set([d.defaults.font, ...fontsInHtml(d.html)].filter(Boolean))]);
      { const ti = d.defaults.ti ?? 0; setParaDef({ ...readPara(undefined, MM), before: d.defaults.before, after: d.defaults.after, ls: 'multiple', at: d.defaults.lh, special: ti > 0.5 ? 'first' : 'none', by: ti > 0.5 ? +((ti / 72) * 2.54).toFixed(2) : 1.27, align: d.defaults.align ?? 'left' }); }
      setDocKeep({ fileStyles: d.fileStyles, bibPart: d.bibPart, keep: d.keep, src: d.src, objs: d.objs, hfOrig: d.hfOrig, hfRefs: d.hfRefs, hfSig0: d.hfSig0, lastSect: d.lastSect, setupOrig: d.setupOrig, fnOrig: d.fnOrig, cmtOrig: d.cmtOrig, pageBorderOrig: d.pageBorderOrig ?? null, wmOrig: d.wmOrig, accentsOrig: d.accentsOrig });
      setDesign({ watermark: d.watermark ?? null, pageColor: d.pageColor ?? null, accents: d.accents ?? PALETTES[0].c, palette: paletteOf(d.accents ?? PALETTES[0].c), spacing: '', styleSet: '', themeFonts: undefined });
      setBorders((x) => ({ cover: d.hasCover ? d.coverBorder ?? { ...NO_BORDER } : x.cover, body: d.pageBorder ? { ...d.pageBorder } : { ...NO_BORDER } }));
      setHeadNum(d.headNum ?? null); setCompat(d.compat ?? 0); wcOffRef.current = !!d.wcOff; setFeLay(!!d.fe); setDefTab(d.defTab ?? 720); setFnOpts(d.fnOpts ?? null); fnHCache.current.clear();
      setUserStyles(d.styles ?? []); setStylesDeleted([]);
      { const b = { style: d.bibStyle ?? 'APA', sources: d.sources ?? [] } as const; bibRef.current = { ...b, sources: [...b.sources] }; setBib(bibRef.current); }
      setUnsupported(d.unsupported); setDocTitle(d.title || f.name.replace(/\.[^.]+$/, ''));
      // tài liệu mới do lệnh tạo ra (kết quả trộn thư): chưa có trên máy → không ghi Gần đây, Lưu hỏi chỗ lưu, còn thay đổi chưa lưu
      if (f.fresh) { setFileRef(null); onFileName?.(f.name); setForceDirty(true); }
      else { const ref = { name: f.name, path: f.path, handle: f.handle }; setFileRef(ref); onFileName?.(f.name); addRecent(f.name, 'writer', f.path); }
      if (f.then === 'print') setTimeout(() => setPrintReq(Date.now()), 300);
      loadTick.current = changeTickRef.current; tocFileRef.current.clear();
      setLoadStamp((x) => x + 1); ok = true; // nhận phím trở lại khi lịch sử Hoàn tác đã lấy nội dung tệp làm mốc
      requestAnimationFrame(() => { relayoutRef.current(true); analyse(); });
      if (legacy) { if (legacy.length) setUnsupported([...d.unsupported, `Tệp Word 97–2003 – chưa đọc: ${legacy.join(', ')}`]); notify(`Đã mở tệp Word 97–2003. Khi lưu sẽ ghi thành ${f.name}${legacy.length ? ` (chưa đọc được: ${legacy.join(', ')})` : ''}.`); }
      else if (d.unsupported.length) notify(`Đã mở ${f.name}. Có ${d.unsupported.length} loại thành phần P.Office chưa chỉnh sửa được, sẽ giữ nguyên khi lưu.`); else notify(`Đã mở ${f.name}`);
    } catch (e) { notify(`Không đọc được tệp ${f.name}: ${(e as Error).message}`); } finally { if (!ok) setLoading(false); }
  };
  useEffect(() => { if (initialFile) void loadFile(initialFile); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  /* mẫu văn bản hành chính (NĐ 30/2020): nạp nội dung, bỏ trang bìa, phông Times New Roman 14, lề hành chính */
  useEffect(() => {
    const t = templateById(template);
    if (!t || initialFile) return;
    // như Word: sau bảng cuối tài liệu luôn có một đoạn để đặt con trỏ và gõ tiếp
    if (bodyRef.current) { bodyRef.current.innerHTML = t.html; if (bodyRef.current.lastElementChild?.tagName === 'TABLE') bodyRef.current.insertAdjacentHTML('beforeend', '<p><br></p>'); }
    clearCover(); setHasCover(false);
    setSetup((x) => ({ ...x, paper: 'A4', landscape: false, m: { ...MARGIN_PRESETS[0].m }, start: 1, numFmt: '1' }));
    setHf({ def: { hdr: ['', '{PAGE}', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' }, first: { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' }, even: { hdr: ['', '{PAGE}', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' } });
    setDocFont({ family: 'Times New Roman', size: 14 }); setHfWord(false);
    setParaDef(null);
    // văn bản theo mẫu quy định thể thức: không lấy mặc định riêng của người dùng
    setDesign({ ...newDesign(true), docFont: { family: 'Times New Roman', size: 14 } }); setUserStyles((cur) => cur.filter((x) => !isBuiltinId(x.id)));
    setComments0([]); setFootnotes([]); setTrack(false);
    setDocTitle(t.name);
    setLoadStamp((x) => x + 1);
    requestAnimationFrame(() => { relayoutRef.current(); analyse(); });
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const snapshot = (): DocSync => { const html = cleanHtml(bodyRef.current), cover = hasCover ? cleanHtml(coverLast.current) : undefined; return { t: 'doc', html, cover, setup, hf, comments, footnotes, track, title: docTitle, env: { docFont, hfWord, docFonts, paraDef, numFmts, userStyles, design, borders, headNum, compat, wcOff: wcOffRef.current, feLay, defTab, fnOpts, protect: protect0, bib: bibRef.current }, blobs: blobsIn([html, cover ?? '', JSON.stringify(hf)].join('\n'), blobsSent.current) }; };
  const peerSeen = useRef(false);
  /* phần gắn với tệp (nơi lưu, gói gốc, mật khẩu, đã lưu hay chưa) của các cửa sổ cùng tài liệu */
  const [clean, setClean] = useState(0);
  useEffect(() => { if (clean) { savedMeta.current = metaJson; setSavedTick(changeTickRef.current); setForceDirty(false); } }, [clean]); // eslint-disable-line react-hooks/exhaustive-deps
  const twinFile = () => ({ ref: fileRef, name: displayName, keep: { keep: docKeep, stylesDeleted, protectOrig }, prot: fprot.api.prot, ro: fprot.readOnly, props: dprops.props, dirty });
  const twin = useTwin<{ keep: Partial<DocxModel>; stylesDeleted: string[]; protectOrig?: string }>({ app: 'writer', docId: pane ? undefined : docId, id: chanOn ?? syncId, file: twinFile, adopt: (f) => {
    setDocKeep(f.keep.keep); setStylesDeleted(f.keep.stylesDeleted); setProtectOrig(f.keep.protectOrig); setFileRef(f.ref); onFileName?.(f.name); fprot.adopt(f.prot, f.ro); dprops.setProps(f.props);
    if (f.dirty) setForceDirty(true); else setClean((x) => x + 1);
  } });
  const applyPeer = (m: DocSync) => {
    fromPeer.current = true; typedSince.current = false;
    if (bodyRef.current) bodyRef.current.innerHTML = m.html;
    putCover(m.cover ?? '<p><br></p>'); setHasCover(!!m.cover); setSetup(m.setup); setHf(m.hf); setComments0(m.comments); setFootnotes(m.footnotes); setTrack(m.track); setDocTitle(m.title);
    const v = m.env as { docFont: typeof docFont; hfWord: typeof hfWord; docFonts: string[]; paraDef: typeof paraDef; numFmts: typeof numFmts; userStyles: typeof userStyles; design: typeof design; borders: typeof borders; headNum: typeof headNum; compat: number; wcOff: boolean; feLay: boolean; defTab: number; fnOpts: typeof fnOpts; protect: Protect; bib: typeof bib } | undefined;
    if (v) {
      setDocFont(v.docFont); setHfWord(v.hfWord); setDocFonts(v.docFonts); setParaDef(v.paraDef); setNumFmts(v.numFmts); setUserStyles(v.userStyles); setDesign(v.design); setBorders(v.borders); setHeadNum(v.headNum);
      setCompat(v.compat); wcOffRef.current = v.wcOff; setFeLay(v.feLay); setDefTab(v.defTab); setFnOpts(v.fnOpts); setProtect(v.protect); bibRef.current = v.bib; setBib(v.bib);
    }
    if (!peerSeen.current) { peerSeen.current = true; if (!pane) twin.ask(); setLoadStamp((x) => x + 1); requestAnimationFrame(() => { relayoutRef.current(true); analyse(); if (pane && scrollEl) requestAnimationFrame(() => { scrollEl.scrollTop = pane.top0; }); }); } // Hoàn tác không được lùi về trước lúc nhận tài liệu
    afterChange();
  };
  const syncUrl = (id: string) => `${location.pathname}${location.search}#writer:${encodeURIComponent(displayName)};sync=${id}`;
  const ensureChan = () => {
    if (!chanIdRef.current) chanIdRef.current = Math.random().toString(36).slice(2, 10);
    if (!chanRef.current) chanRef.current = new BroadcastChannel('poffice-writer-' + chanIdRef.current);
    setChanOn(chanIdRef.current);
    return chanIdRef.current;
  };
  const openNewWindow = () => {
    if (pane) { pane.act().newWindow(); return; }
    const id = ensureChan();
    const w = openAppWindow(syncUrl(id), displayName + ' – P.Office Writer', 1200, 800);
    if (!w) return isMobileApp() ? undefined : notify('Trình duyệt chặn cửa sổ bật lên. Cho phép cửa sổ bật lên rồi thử lại.');
    notify('Đã mở cửa sổ thứ hai của tài liệu này. Thay đổi ở cửa sổ nào cũng hiện ở cửa sổ kia.');
  };
  const splitActs = useRef<SplitActs>(null!);
  splitActs.current = {
    save: (as) => void doSave(as), close: () => setSplit(null), focus: () => setFocusMode((v) => !v), unfocus: () => setFocusMode(false), newWindow: openNewWindow, dir: (d) => splitAs(d),
    read: () => setView('read'), preview: () => openPp(), print: (m, o) => doPrint(m, o),
  };
  /** chia theo kiểu đã chọn; đang chia sẵn thì chỉ đổi kiểu, hai vùng giữ chỗ đang xem */
  /** chia dọc: vùng hẹp hơn trang thì thu cho vừa bề ngang (chỉ đổi cách xem); bỏ chia thì về mức phóng cũ */
  const splitFit = useRef<{ from: number; to: number } | null>(null);
  const fitPane = () => { const w = (scrollEl?.clientWidth ?? 900) - 24, sheet = scrollEl?.querySelector<HTMLElement>('.body-sec > .sheet')?.getBoundingClientRect().width ?? 0; if (!sheet || sheet <= w) return; const to = Math.max(20, Math.floor((zoom * w) / sheet)); splitFit.current = { from: splitFit.current?.from ?? zoom, to }; setZoom(to); };
  const fitRef = useRef(fitPane); fitRef.current = fitPane;
  useEffect(() => { if (!pane) return; pane.fitLow = () => fitRef.current(); if (splitDir === 'side') setTimeout(() => fitRef.current(), 60); return () => { pane.fitLow = undefined; }; }, [pane]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (pane) return; const f = splitFit.current;
    if (!split) { if (f && zoom === f.to) setZoom(f.from); splitFit.current = null; return; }
    if (splitDir === 'side') { const t = setTimeout(() => { fitRef.current(); split.fitLow?.(); }, 60); return () => clearTimeout(t); }
  }, [split, splitDir]); // eslint-disable-line react-hooks/exhaustive-deps
  const splitAs = (d: SplitDir, sync?: boolean) => { if (pane) { pane.act().dir(d); return; } keepSplitDir(d); setSplitDir0(d); setSplitPct(50); if (!split) toggleSplit(); const h = splitRef.current; if (h && sync !== undefined && h.sync !== sync) h.toggleSync(); };
  // bảng Chia màn hình (shell/side-by-side.tsx) chọn “Cùng tệp này”
  useSelfSplit(docId, { start: (d, sync) => splitAs(d === 'lr' ? 'side' : 'stack', sync), stop: () => setSplit(null) });
  const toggleSplit = () => {
    if (pane) { pane.act().close(); return; }
    if (split) { setSplit(null); return; }
    setSplitPct(50); setSplit(new SplitHost(ensureChan(), () => splitActs.current, zoom, scrollEl?.scrollTop ?? 0));
  };
  useEffect(() => {
    if (!syncId && !chanRef.current) return;
    const ch = chanRef.current ?? (chanRef.current = new BroadcastChannel('poffice-writer-' + syncId));
    const onMsg = (ev: MessageEvent) => {
      const m = ev.data as { t: 'hello' } | DocSync;
      if (m.t === 'hello') { blobsSent.current.clear(); ch.postMessage(snapshot()); }
      else if (m.t === 'doc') {
        gotDoc.current = true; adoptBlobs(m.blobs);
        // đang gõ ở cửa sổ này thì chờ mất tiêu điểm mới áp dụng, tránh mất con trỏ
        if (document.hasFocus() && bodyRef.current?.contains(document.activeElement)) pendingDoc.current = m; else applyPeer(m);
      }
    };
    ch.addEventListener('message', onMsg);
    if (syncId && !helloSent.current) { helloSent.current = true; ch.postMessage({ t: 'hello' }); }
    return () => ch.removeEventListener('message', onMsg);
  }, [syncId, changeTick, metaJson, chanOn]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (!chanRef.current || !gotDoc.current) return; if (fromPeer.current) { fromPeer.current = false; sentSig.current = ''; if (!typedSince.current) return; }
    // dàn trang lại mà nội dung không đổi thì không gửi; sửa thật ở đây thì bản đang chờ đã cũ, áp vào sẽ mất phần vừa gõ
    const m = snapshot(), sig = m.html + '\u0001' + (m.cover ?? '') + '\u0001' + metaJson; if (sig === sentSig.current) return; sentSig.current = sig;
    pendingDoc.current = null; chanRef.current.postMessage(m); }, [changeTick, metaJson]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { const el = bodyRef.current; if (!el) return; const on = () => { typedSince.current = true; }; el.addEventListener('input', on); return () => el.removeEventListener('input', on); }); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { const onBlur = () => { const m = pendingDoc.current; if (m) { pendingDoc.current = null; applyPeer(m); } }; window.addEventListener('blur', onBlur); return () => window.removeEventListener('blur', onBlur); }); // eslint-disable-line react-hooks/exhaustive-deps
  const buildModel = (): DocxModel => ({
    html: cleanHtml(bodyRef.current), cover: hasCover ? cleanHtml(coverLast.current) : undefined, setup, hf, comments, footnotes, numFmts: [...NUM_LIB, ...numFmts], track, protect: protect0, protectOrig, title: docTitle, ...docKeep,
    pageBorder: borders.body, coverBorder: hasCover ? borders.cover : null, headNum, styles: userStyles, stylesDeleted, sources: bib.sources, bibStyle: bib.style,
    // mặc định tài liệu (phông, giãn đoạn, giãn dòng theo bội số Word) – dùng khi dựng styles.xml mới
    ...({ defaults: { font: docFont?.family ?? fp.body, size: docFont?.size ?? 13, before: paraDef ? paraDef.before : sp.before, after: paraDef ? paraDef.after : sp.after, lh: docLh, align: paraDef?.align ?? 'justify', ti: paraDef?.special === 'first' ? (paraDef.by / 2.54) * 72 : 0 } } as object),
    watermark, pageColor, accents, themeFonts: design.themeFonts,
  });
  const doSave = async (forceDialog = false) => {
    if (pane) { pane.act().save(forceDialog); return; }
    try { await withProgress(displayName, async () => {
      const wout: { lastSect?: string; hfSig0?: string; objs?: Record<string, string> } = {};
      syncShapes(); // hình vừa dời bằng phím mũi tên: cập nhật neo trước khi ghi
      progPart(0.02, 0.7); const model = buildModel(), tick0 = changeTickRef.current, made = await writeDocx(model, wout); progPart(0.7, 0.86);
      const bytes = await dprops.apply(made, { title: docTitle }); progPart(0.86, 0.93);
      // tệp mở Chỉ đọc: Lưu buộc lưu thành tệp mới như Word
      const sealed = await fprot.seal(bytes); progPart(0.93, 1);
      const ref = await saveFile(sealed, withExt(displayName, 'docx'), [FT.docx], fileRef ?? undefined, forceDialog || fprot.readOnly);
      if (!ref) return null;
      fprot.setReadOnly(false);
      setFileRef(ref); onFileName?.(ref.name); addRecent(ref.name, 'writer', ref.path);
      // tệp vừa ghi trở thành bản gốc: media, kiểu, đối tượng giữ nguyên ở lần lưu sau
      const kept: Partial<DocxModel> = { fileStyles: docKeep.fileStyles, bibPart: docKeep.bibPart, keep: bytes, src: docKeep.src, objs: wout.objs ?? docKeep.objs, hfOrig: JSON.parse(JSON.stringify(hf)), lastSect: wout.lastSect || undefined, hfSig0: wout.hfSig0, setupOrig: JSON.parse(JSON.stringify(setup)), fnOrig: [...footnotes], cmtOrig: JSON.parse(JSON.stringify(comments)), pageBorderOrig: JSON.parse(JSON.stringify(borders.body)), wmOrig: watermark, accentsOrig: accents };
      setDocKeep(kept); twin.saved({ ...twinFile(), ref, name: ref.name, keep: { keep: kept, stylesDeleted, protectOrig }, ro: false, dirty: false });
      savedMeta.current = metaJson; setSavedTick(changeTickRef.current !== tick0 && cleanHtml(bodyRef.current) !== model.html ? tick0 : changeTickRef.current); setForceDirty(false); // gõ thêm trong lúc đang ghi: phần đó vẫn là chưa lưu
      notify(`Đã lưu ${ref.name}`); return ref;
      });
    } catch (e) { notify(`Không lưu được: ${(e as Error).message}`); }
  };
  const exportTxt = async () => {
    try {
      const { docxToTxt } = await import('./writer/txt');
      syncShapes();
      const ref = await withProgress(displayName, async () => { progPart(0.02, 0.9); const b = await docxToTxt(await writeDocx(buildModel(), {})); progPart(0.9, 1); return saveFile(b, withExt(displayName, 'txt'), [FT.txt], undefined, true); });
      if (ref) notify(`Đã xuất văn bản thuần ra ${ref.name}.`);
    } catch (e) { notify(`Không xuất được TXT: ${(e as Error).message}`); }
  };
  const doOpen = async () => { const fs = await openFiles(OPEN_TYPES); if (!fs.length) return; if (openExternal) openExternal(fs); else void loadFile(fs[0]); };

  /* ---------- tự lưu phục hồi (AutoRecover): chụp DOCX định kỳ khi có thay đổi chưa lưu ---------- */
  useRecovery({ docId, app: 'writer', name: displayName, dirty, tick: changeTick, getBytes: async () => fprot.seal(await writeDocx(buildModel())), path: fileRef?.path });
  /* ---------- tự lưu (AutoSave): chỉ ghi khi đã có tệp trên máy ---------- */
  const [autoSave, setAutoSave] = useState(false);
  const autoSaveRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const canAutoSave = !!(fileRef?.handle || fileRef?.path);
  useEffect(() => {
    if (!autoSave || !dirty || !canAutoSave) return;
    if (autoSaveRef.current) clearTimeout(autoSaveRef.current);
    autoSaveRef.current = setTimeout(() => { void doSave(false); }, 2000);
    return () => { if (autoSaveRef.current) clearTimeout(autoSaveRef.current); };
  }, [autoSave, dirty, changeTick]); // eslint-disable-line react-hooks/exhaustive-deps
  const toggleAutoSave = () => { const v = !autoSave; setAutoSave(v); notify(v ? (canAutoSave ? 'Tự lưu: Bật' : 'Tự lưu đã bật: sẽ tự ghi sau khi tệp được lưu lên máy lần đầu (Ctrl+S).') : 'Tự lưu: Tắt'); };

  /* ---------- chọn nhiều vùng (Ctrl/⌘) ---------- */
  const multiKey = (e: { ctrlKey: boolean; metaKey: boolean }) => (IS_MAC ? e.metaKey : e.ctrlKey || e.metaKey);
  const paintExtras = () => {
    const rs = (extraRanges.current = extraRanges.current.filter((r) => !r.collapsed && !!editorOf(r.commonAncestorContainer)));
    setMultiN(rs.length);
    const reg = (CSS as unknown as { highlights?: Map<string, unknown> }).highlights;
    const HL = (window as unknown as { Highlight?: new (...r: Range[]) => unknown }).Highlight;
    if (reg && HL) { if (rs.length) reg.set('po-multi', new HL(...rs)); else reg.delete('po-multi'); setMultiRects([]); return; }
    // WebView chưa có CSS Custom Highlight: vẽ khung tô màu bằng lớp phủ trong vùng cuộn
    const host = scrollEl;
    if (!host || !rs.length) { setMultiRects([]); return; }
    const hb = host.getBoundingClientRect();
    setMultiRects(rs.flatMap((r) => Array.from(r.getClientRects()).filter((c) => c.width > 0.5).map((c) => ({ l: c.left - hb.left + host.scrollLeft, t: c.top - hb.top + host.scrollTop, w: c.width, h: c.height }))));
  };
  const editorOfRef = useRef(editorOf); editorOfRef.current = editorOf;
  useEffect(() => {
    if (!scrollEl) return;
    const HL = !!(window as unknown as { Highlight?: unknown }).Highlight;
    const l = (selLay.current = selLayer(scrollEl, (n) => editorOfRef.current(n), () => (HL ? extraRanges.current : []), (root, y0, y1) => (root === bodyRef.current && !mpRef.current?.classList.contains('on') ? childrenNear(root, y0, y1) : root.children)));
    return () => { l.stop(); selLay.current = null; };
  }, [scrollEl]);
  useEffect(() => {
    if (!scrollEl) return;
    const l = (gridLay.current = gridLayer(scrollEl, (root, y0, y1) => (root === bodyRef.current && !mpRef.current?.classList.contains('on') ? childrenNear(root, y0, y1) : root.children)));
    l.ask();
    return () => { l.stop(); gridLay.current = null; };
  }, [scrollEl]);
  useEffect(() => { selLay.current?.ask(); }, [zoom, mpCols, view, multiN]);
  useEffect(() => { gridLay.current?.ask(); }, [zoom, mpCols, view, tblGrid, showArea, showPara, ppMode]);
  const clearExtras = () => { if (extraRanges.current.length) { extraRanges.current = []; paintExtras(); } };
  /* ---------- các ô bảng đang chọn (writer/cell-select.ts): lệnh định dạng áp lên trọn từng ô như Word ---------- */
  /** đang chạy lệnh cho từng ô / gộp nhiều lần thay đổi thành một bước Hoàn tác */
  const inCells = useRef(false);
  const selCells = () => {
    if (inCells.current) return [];
    const cells = selectedCells().filter((c) => !!editorOf(c));
    // con trỏ/vùng bôi đen đã sang chỗ khác (Hoàn tác, Đi tới, chọn bằng lệnh) → vùng ô cũ hết hiệu lực
    const n = window.getSelection()?.anchorNode ?? null;
    if (cells.length && editorOf(n) && !cells.some((c) => c.contains(n))) { clearCellSel(); return []; }
    return cells;
  };
  const selCellsRef = useRef(selCells); selCellsRef.current = selCells;
  /** Chạy fn lần lượt với vùng chọn = nội dung từng ô có chữ; xong thì trả con trỏ về ô đầu, các ô vẫn được chọn */
  const eachCell = (cells: HTMLTableCellElement[], fn: () => void, empty = false) => {
    const sel = window.getSelection(); if (!sel) return;
    (cells[0].closest('[contenteditable="true"]') as HTMLElement | null)?.focus({ preventScroll: true });
    inCells.current = true; applyingMulti.current = true;
    try {
      // mỗi lần đặt vùng chọn trình duyệt dàn lại cả bảng: các ô liền nhau làm một vùng (chọn cả bảng 1500 hàng = một lần thay vì 7500 lần)
      for (const r of empty ? cells.map((c) => { const x = document.createRange(); x.selectNodeContents(c); return x; }) : cellRuns(cells)) {
        if (!r.startContainer.isConnected) continue;
        sel.removeAllRanges(); sel.addRange(r);
        fn();
      }
    } finally { inCells.current = false; applyingMulti.current = false; }
    markCells(cells.filter((c) => c.isConnected));
  };
  /** Ô chỉ có chữ trần (bảng mới chèn): bọc chữ thành một đoạn để nhận định dạng đoạn, không thêm khoảng cách */
  const wrapBareCells = () => selCells().forEach((c) => {
    if (c.querySelector('p,h1,h2,h3,h4,h5,h6,li,blockquote,table,div')) return;
    const p = document.createElement('p'); p.style.marginTop = '0'; p.style.marginBottom = '0';
    p.append(...Array.from(c.childNodes)); if (!p.childNodes.length) p.innerHTML = '<br>';
    c.appendChild(p);
  });
  /** Chạy một lệnh định dạng cho mọi vùng đang chọn (vùng thêm bằng Ctrl/⌘ + vùng chọn hiện tại).
      Làm từ cuối tài liệu lên đầu để việc tách/bọc chữ ở vùng sau không làm lệch vùng trước. */
  const forRanges = (fn: () => void) => {
    const cells = selCells();
    if (cells.length) { eachCell(cells, fn); return; }
    const extras = extraRanges.current.filter((r) => !r.collapsed && !!editorOf(r.commonAncestorContainer));
    if (!extras.length) { fn(); return; }
    const sel = window.getSelection()!;
    const cur = sel.rangeCount && editorOf(sel.anchorNode) ? sel.getRangeAt(0).cloneRange() : savedRange.current?.cloneRange() ?? null;
    const main = cur && !cur.collapsed ? cur : null;
    const all = [...extras, ...(main ? [main] : [])].sort((a, b) => b.compareBoundaryPoints(Range.START_TO_START, a));
    // lệnh định dạng bọc/di chuyển chữ nên vùng cũ có thể co lại → lấy lại vùng từ vùng chọn trình duyệt để lại sau lệnh
    const kept: Range[] = [];
    let mainNow: Range | null = null;
    // nhớ vùng theo khối + số ký tự: định dạng vùng sau trong cùng đoạn gộp/tách lại nút chữ, Range của vùng trước bị thu về một điểm
    type Pt = [HTMLElement, number];
    const pt = (n: Node, o: number): Pt | null => { const e = n.nodeType === 1 ? n as HTMLElement : n.parentElement, b = e?.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, td, th, .ed') ?? null; if (!b) return null; const q = document.createRange(); q.setStart(b, 0); q.setEnd(n, o); return [b, q.toString().length]; };
    const mark = (r: Range) => ({ r, a: pt(r.startContainer, r.startOffset), z: pt(r.endContainer, r.endOffset) });
    const node = ([b, k]: Pt, end: boolean): [Text, number] | null => { const tw = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); let left = k, l: Text | null = null; for (let t = tw.nextNode() as Text | null; t; t = tw.nextNode() as Text | null) { if (end ? left <= t.length : left < t.length) return [t, left]; left -= t.length; l = t; } return l && left === 0 ? [l, l.length] : null; };
    const unmark = (m: ReturnType<typeof mark>): Range | null => { const a = m.a && m.a[0].isConnected ? node(m.a, false) : null, z = m.z && m.z[0].isConnected ? node(m.z, true) : null; if (!a || !z) return m.r; const q = document.createRange(); q.setStart(a[0], a[1]); q.setEnd(z[0], z[1]); return q.collapsed ? m.r : q; };
    const ks: ReturnType<typeof mark>[] = [], mk: ReturnType<typeof mark>[] = [];
    applyingMulti.current = true; // execCommand phát sự kiện input – không coi là gõ chữ
    try {
      for (const m0 of all.map(mark)) {
        const r = unmark(m0) ?? m0.r;
        if (r.collapsed) continue;
        sel.removeAllRanges(); sel.addRange(r);
        fn();
        const now = sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
        const k = now && !now.collapsed && editorOf(now.commonAncestorContainer) ? now : r;
        (m0.r === main ? mk : ks).push(mark(k));
      }
      kept.push(...ks.map(unmark).filter((r): r is Range => !!r)); mainNow = mk.length ? unmark(mk[0]) : null;
    } finally { applyingMulti.current = false; }
    sel.removeAllRanges();
    if (mainNow) { sel.addRange(mainNow); savedRange.current = (mainNow as Range).cloneRange(); }
    extraRanges.current = kept;
    // vẽ lại sau khi chia trang lại (khung phủ khi WebView chưa có CSS Highlight)
    const kx = kept.map(mark); // chia trang lại tách/gộp nút chữ: vùng nào bị thu lại thì dựng lại theo vị trí đã nhớ
    requestAnimationFrame(() => requestAnimationFrame(() => { if (extraRanges.current === kept) extraRanges.current = kx.map((m) => unmark(m) ?? m.r); paintExtras(); }));
  };
  useEffect(() => {
    const host = scrollEl;
    if (!host) return;
    const down = (e: MouseEvent) => {
      const t = e.target as HTMLElement;
      if (e.button !== 0 || !editorOf(t) || t.closest('a[href], .toc, img, .chart, .obj-layer')) return;
      if (!multiKey(e)) { clearExtras(); return; }
      // giữ vùng đang bôi đen, trình duyệt bắt đầu vùng chọn mới
      const s = window.getSelection();
      if (s?.rangeCount && !s.isCollapsed && editorOf(s.anchorNode)) {
        const r = s.getRangeAt(0).cloneRange();
        // bôi lại đúng vùng đã có → bỏ chọn vùng đó (như Word)
        const same = extraRanges.current.findIndex((x) => x.compareBoundaryPoints(Range.START_TO_START, r) === 0 && x.compareBoundaryPoints(Range.END_TO_END, r) === 0);
        if (same < 0) extraRanges.current.push(r);
        paintExtras();
      }
    };
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') clearExtras(); };
    const input = () => { if (!applyingMulti.current) clearExtras(); };
    host.addEventListener('mousedown', down, true);
    host.addEventListener('input', input, true);
    window.addEventListener('keydown', key);
    return () => { host.removeEventListener('mousedown', down, true); host.removeEventListener('input', input, true); window.removeEventListener('keydown', key); };
  }, [scrollEl]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (extraRanges.current.length) requestAnimationFrame(paintExtras); }, [zoom, view]); // eslint-disable-line react-hooks/exhaustive-deps

  const cellOff = useRef(false);
  cellOff.current = ppMode || locked || view === 'read' || !!drawTbl;
  useEffect(() => { if (scrollEl) return installCellSelect(scrollEl, { editorOf, off: () => cellOff.current || !activeRef.current }); }, [scrollEl]); // eslint-disable-line react-hooks/exhaustive-deps
  // màn cảm ứng: thả tay cầm chọn chữ (formfactor installTouchSelect phát po-touch-select) mà hai đầu vùng chọn nằm ở hai ô
  // khác nhau của cùng bảng → chọn trọn các ô, như kéo chuột qua ô trên máy tính
  useEffect(() => {
    const on = () => {
      if (cellOff.current || !activeRef.current) return;
      const s = window.getSelection();
      if (!s || !s.rangeCount || s.isCollapsed || !editorOf(s.anchorNode)) return;
      const pr = cellPair(s.anchorNode, s.focusNode);
      if (pr) markCells(cellRect(pr[0], pr[1]));
    };
    document.addEventListener('po-touch-select', on);
    return () => document.removeEventListener('po-touch-select', on);
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    let raf = 0;
    const on = () => { cancelAnimationFrame(raf); raf = requestAnimationFrame(() => {
        if (!activeRef.current) return; if (!inCells.current) syncRowSel(bodyRef.current);
        const s = window.getSelection(); if (!s?.rangeCount || s.isCollapsed || !editorOf(s.anchorNode)) return;
        const r = s.getRangeAt(0), a = r.commonAncestorContainer; if (a.nodeType === 1) warmCharts(Array.from((a as Element).querySelectorAll('.chart[data-chart]')).filter((x) => r.intersectsNode(x)));
      }); };
    // sao chép/cắt các ô đang chọn: đưa vào bộ nhớ tạm một bảng gồm đúng các ô đó
    const clip = (e: ClipboardEvent) => {
      if (!activeRef.current || e.defaultPrevented || !e.clipboardData || !editorOf(window.getSelection()?.anchorNode ?? null)) return;
      const cells = selectedCells().filter((c) => !!editorOf(c));
      if (!cells.length) {
        const sl = window.getSelection()!, root = editorOf(sl.anchorNode); if (!root || !sl.rangeCount || sl.isCollapsed) return;
        const d = selectionClip(sl.getRangeAt(0), root, allStRef.current, fnState.current, clipDoc.current, { ...docKeepRef.current, numFmts: numFmtsRef.current }); if (!d) return;
        e.preventDefault();
        d.inner.looks = looksOf(d.inner.html, allStRef.current, docBase.current);
        lastOwn.current = { text: d.text, own: inlineBlobs(JSON.stringify(d.inner)) };
        e.clipboardData.setData(CLIP_MIME, lastOwn.current.own); e.clipboardData.setData('text/html', inlineBlobs(packRange(sl.getRangeAt(0), root as HTMLElement) + d.html)); e.clipboardData.setData('text/plain', d.text);
        if (e.type === 'cut') { // execCommand không phát beforeinput nên phải tự đi đường xóa chung: gộp đoạn, theo dõi thay đổi, một bước Hoàn tác
          const sl = window.getSelection(), rt = sl?.rangeCount ? editorOf(sl.anchorNode) as HTMLElement | null : null;
          if (rt && sl && !sl.isCollapsed && trackRef.current) { trackDelete(sl.getRangeAt(0), rt, whoRef.current(), false); afterChangeRef.current(); }
          else if (rt && sl && !sl.isCollapsed && (dropAnchorsIn(sl.getRangeAt(0), rt), plainDelete(sl.getRangeAt(0), rt))) afterChangeRef.current();
          // lệnh Cắt trên thanh lệnh/menu chạy qua execCommand('cut'): trình duyệt từ chối execCommand lồng nhau → xóa ngay sau khi lệnh cắt xong
          else if (!document.execCommand('delete')) setTimeout(() => { document.execCommand('delete'); afterChangeRef.current(); }, 0);
        }
        return;
      }
      e.preventDefault();
      const d = cellsToClip(cells, e.type === 'cut'), box = document.createElement('template'); box.innerHTML = d.html;
      const fn = Array.from(box.content.querySelectorAll('sup.fnref')).map((s) => fnState.current[(parseInt(s.textContent ?? '', 10) || 0) - 1] ?? '');
      lastOwn.current = null;
      e.clipboardData.setData(CLIP_MIME, inlineBlobs(JSON.stringify(packClip(d.html, allStRef.current, fn, clipDoc.current, { ...docKeepRef.current, numFmts: numFmtsRef.current }, { cells: true }))));
      e.clipboardData.setData('text/html', inlineBlobs(d.html)); e.clipboardData.setData('text/plain', d.text);
      const lines = e.type === 'cut' ? wholeLines(cells) : null;
      if (lines && !(trackRef.current && lines === 'col')) {
        // trọn hàng, trọn cột, cả bảng: cắt luôn hàng/cột/bảng. Đợi lệnh cắt của trình duyệt xong mới gỡ, vùng chọn đang nằm trong ô sắp mất
        setTimeout(() => {
          histRef.current?.flush(); clearCellSel();
          if (trackRef.current) { const t = cells[0].closest('table') as HTMLTableElement; trackRows(rowsOf(t).filter((r) => Array.from(r.cells).some((c) => cells.includes(c))), editorOf(t) as HTMLElement, whoRef.current()); }
          else { const at = cutLines(cells); if (at?.isConnected) placeCaret(at, false); }
          afterChangeRef.current();
        }, 0);
        return;
      }
      if (e.type === 'cut') { wipeCells(cells); setTimeout(() => { markCells(cells.filter((c) => c.isConnected)); afterChangeRef.current(); }, 0); }
    };
    document.addEventListener('selectionchange', on); document.addEventListener('copy', clip); document.addEventListener('cut', clip);
    return () => { cancelAnimationFrame(raf); document.removeEventListener('selectionchange', on); document.removeEventListener('copy', clip); document.removeEventListener('cut', clip); };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  /* ---------- thực thi lệnh ---------- */
  const restore = () => {
    // vùng chọn hiện tại vẫn nằm trong vùng soạn thảo → dùng luôn (phím tắt bấm ngay sau khi đặt con trỏ)
    const cur = window.getSelection();
    if (cur?.rangeCount && editorOf(cur.anchorNode)) { savedRange.current = cur.getRangeAt(0).cloneRange(); return; }
    const r = savedRange.current;
    if (!r) { bodyRef.current?.focus(); return; }
    const s = window.getSelection()!;
    s.removeAllRanges();
    s.addRange(r);
  };
  /** bảng đang được chọn TRỌN (nút chọn bảng ở góc trên trái, Chọn bảng) – như Word, lệnh căn trái/giữa/phải khi đó căn cả bảng trên trang */
  const wholeTableSel = (): HTMLTableElement | null => {
    const sc = selectedCells(); if (!sc.length) return null;
    const t = sc[0].closest('table') as HTMLTableElement | null; if (!t) return null;
    const all = rowsOf(t).flatMap((r) => Array.from(r.cells));
    return all.length === sc.length && all.every((c) => c.classList.contains('tsel')) ? t : null;
  };
  const tableAlignOf = (t: HTMLTableElement) => (t.style.marginLeft === 'auto' ? (t.style.marginRight === 'auto' ? 'center' : 'right') : 'left');
  /** Nút căn khi đang chọn hình: đúng một đối tượng được căn và nút sáng theo đúng nó. Con trỏ trong chữ của hộp văn bản → chữ trong hộp; chọn hình, ảnh, sơ đồ → hình đó */
  const JUST = { justifyLeft: 'left', justifyCenter: 'center', justifyRight: 'right', justifyFull: 'justify' } as Record<string, string>;
  const alignNow = (): string => {
    const wt = wholeTableSel(); if (wt) return tableAlignOf(wt);
    const os = selObjs.filter((o) => o.isConnected); if (!os.length || shapeTextBlocks(os)) return fmt.align; const pb = partBlocks(os); if (pb) { const v = new Set(pb.map((b) => getComputedStyle(b).textAlign)); return v.size === 1 ? [...v][0].replace('start', 'left') : ''; }
    const a = os.map((o) => objAlignOf(o, objGeo())); return a.every((x) => x === a[0]) ? a[0] : '';
  };
  /** Chọn cả hình, sơ đồ rồi bấm lệnh chữ: làm trên mọi chữ của hình (một lần Hoàn tác). on: chỗ nào đã có định dạng rồi thì chỉ bật những chỗ chưa có */
  const viaObjText = (run: () => void, on?: (r: Range) => boolean): boolean => {
    const os = selObjs.filter((o) => o.isConnected); if (!os.length || selCells().length || extraRanges.current.length || shapeTextBlocks(os)) return false;
    let rs = shapeTexts(os).map((t) => { const r = document.createRange(); r.selectNodeContents(t); return r; }); if (!rs.length) return false;
    if (on && !rs.every(on)) rs = rs.filter((r) => !on(r));
    const s = window.getSelection()!, main = rs.pop()!; extraRanges.current = rs; s.removeAllRanges(); s.addRange(main); savedRange.current = main.cloneRange();
    run(); extraRanges.current = []; caretAtObj(os[0]); refresh(); return true;
  };
  /** con trỏ chữ về đoạn chứa hình: lệnh đoạn văn, kiểu làm đúng đoạn đó, không làm chỗ con trỏ đứng trước đây */
  const caretAtObj = (o: HTMLElement) => {
    const g = o.parentElement?.closest<HTMLElement>('.obj-group, .wsh') ?? o; if (!g.parentNode || !editorOf(g)) return;
    const r = document.createRange(); r.setStartBefore(g); r.collapse(true); const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r); savedRange.current = r.cloneRange();
  };
  const alignSel = (cmd: string): boolean => {
    const want = JUST[cmd]; if (!want || selCells().length) return false;
    const os = selObjs.filter((o) => o.isConnected), tx = shapeTextBlocks(os) ?? partBlocks(os);
    if (tx) { const same = want !== 'left' && tx.every((b) => getComputedStyle(b).textAlign === want); tx.forEach((b) => { b.style.textAlign = same ? 'left' : want; }); refresh(); afterChange(); return true; }
    if (!os.length) return false;
    const inl = [...new Set(os.filter((o) => wrapOf(o) === 'inline').map((o) => o.closest<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li,td,th')).filter((b): b is HTMLElement => !!b))], fl = os.filter((o) => wrapOf(o) !== 'inline');
    const on = want !== 'left' && !fl.length && inl.every((b) => getComputedStyle(b).textAlign === want); inl.forEach((b) => { b.style.textAlign = on ? 'left' : want; });
    if (want !== 'justify') fl.forEach((o) => align([o], want === 'left' ? 'l' : want === 'center' ? 'c' : 'r', 'margin', objGeo()));
    objChanged(); return true;
  };
  const exec = (cmd: string, val?: string) => () => {
    if (cmd in JUST && alignSel(cmd)) return;
    if (TYPING_CMDS.has(cmd) || cmd === 'removeFormat') {
      const kind = cmd === 'bold' || cmd === 'italic' ? cmd : null, deco = DECO_CMD[cmd], scr = SCRIPT_CMD[cmd], is = (r: Range) => (kind ? rangeIs(r, kind) : deco ? rangeHasDeco(r, deco) : rangeHasScript(r, scr));
      if (viaObjText(() => exec(cmd, val)(), kind || deco || scr ? is : undefined)) return;
    }
    const wt = /^justify(Left|Center|Right)$/.test(cmd) ? wholeTableSel() : null;
    if (wt) {
      const st = wt.style;
      if (cmd === 'justifyCenter') { st.marginLeft = 'auto'; st.marginRight = 'auto'; }
      else if (cmd === 'justifyRight') { st.marginLeft = 'auto'; st.marginRight = ''; }
      else { st.marginLeft = ''; st.marginRight = ''; }
      if (st.float) st.float = cmd === 'justifyRight' ? 'right' : cmd === 'justifyLeft' ? 'left' : '';
      if (wt.dataset.fx) wt.dataset.fx = cmd === 'justifyRight' ? 'right' : cmd === 'justifyCenter' ? 'center' : 'left';
      refresh(); afterChange();
      return;
    }
    // con trỏ không bôi đen + lệnh định dạng chữ: trình duyệt chỉ ghi nhớ "gõ tiếp theo kiểu này", văn bản chưa đổi →
    // không chia trang lại (chia trang lại làm trình duyệt quên kiểu đang gõ, Ctrl+B rồi gõ chữ không đậm)
    let changed = false;
    if (!/^(undo|redo|copy|cut|paste|selectAll)$/.test(cmd)) repeatRef.current = exec(cmd, val);
    const cells = selCells();
    if (cells.length && !/^(undo|redo|paste|selectAll)$/.test(cmd)) {
      if (cmd === 'copy' || cmd === 'cut') { eachCell(cells.slice(0, 1), () => document.execCommand(cmd), true); if (cmd === 'copy') markCells(cells); return; }
      if (/^justify/.test(cmd)) { wrapBareCells(); alignBlocks(cmd); }
      else {
        // bật/tắt theo CẢ vùng: mọi ô đã có thì bỏ, còn ô nào chưa có thì bật hết
        const kind = cmd === 'bold' || cmd === 'italic' ? cmd : null, deco = DECO_CMD[cmd], scr = SCRIPT_CMD[cmd];
        const flag = /^(underline|strikeThrough|subscript|superscript|insertUnorderedList|insertOrderedList)$/.test(cmd);
        let all = true;
        const state = () => document.queryCommandState(cmd), runs = cellRuns(cells);
        // định dạng chữ: làm thẳng trên từng vùng, không đặt vùng chọn (chọn một cột 1500 hàng là 1500 lần dàn lại bảng)
        if (kind || deco || scr) {
          all = runs.every((r) => (kind ? rangeIs(r, kind) : deco ? rangeHasDeco(r, deco) : rangeHasScript(r, scr)));
          runs.forEach((r) => { const x = kind ? toggleRange(r, kind, !all) : deco ? toggleDeco(r, deco, !all) : toggleScript(r, scr, !all); if (x?.range) syncNumMark(x.range, [kind === 'bold' ? 'font-weight' : kind ? 'font-style' : '']); });
        } else if (FAST_CSS[cmd] && val) {
          const css = FAST_CSS[cmd](val); runs.forEach((r) => { const x = styleRange(r, css); if (x?.range) syncNumMark(x.range, cmd === 'foreColor' ? ['color'] : ['']); }); if (cmd === 'foreColor') fxRecolor(editorOf(runs[0]?.startContainer ?? null));
        } else {
          if (flag) eachCell(cells, () => { if (!state()) all = false; });
          eachCell(cells, () => {
            if (flag) { if (state() === all) runCmd(cmd, val); }
            else if (!fastRun(cmd, val)) runCmd(cmd, val);
          }, flag && cmd.startsWith('insert'));
        }
      }
      refresh(); afterChange();
      return;
    }
    forRanges(() => {
      restore();
      if (!(window.getSelection()?.isCollapsed && TYPING_CMDS.has(cmd))) changed = true;
      if (cmd === 'outdent') { const bs = selBlocks(); if (bs.length && bs.every((b) => b.tagName === 'LI' && !b.parentElement?.parentElement?.closest('ul, ol'))) { dropList(bs); return; } if (offline(editorOf(bs[0]) as HTMLElement | null, bs.length, () => outdentLis(bs))) return; if (bs.length > 1) { shiftMany(bs, -1); return; } } // cấp ngoài cùng: ra khỏi danh sách
      if (cmd === 'indent') { const bs = selBlocks(); if (bs.length > 1) { shiftMany(bs, 1); return; } }
      if (alignBlocks(cmd)) return;
      if (fastRun(cmd, val)) return;
      runCmd(cmd, val);
    });
    refresh();
    if (changed) afterChange();
  };
  const dropList = (bs: HTMLElement[]) => offline(editorOf(bs[0] ?? null) as HTMLElement | null, bs.length, () => unlist(bs));
  /** Tăng/Giảm thụt lề vùng chọn vừa có mục danh sách vừa có đoạn văn: mục đổi cấp (mục đang ở cấp ngoài cùng giữ nguyên khi giảm), đoạn văn dời lề */
  const shiftMany = (bs: HTMLElement[], dir: 1 | -1) => {
    const lis = bs.filter((b) => b.tagName === 'LI');
    offline(editorOf(bs[0]) as HTMLElement | null, lis.length, () => { if (dir > 0) indentLis(lis); else outdentLis(lis.filter((b) => b.parentElement?.parentElement?.closest('ul, ol'))); });
    shiftIndents(bs.filter((b) => b.tagName !== 'LI'), dir);
  };
  /** Căn trái/giữa/phải/đều: đặt thẳng lên các đoạn đang chọn, không qua execCommand – đoạn vắt qua hai trang có khoảng chia trang
   *  (phần tử không sửa được) nằm giữa, trình duyệt chỉ căn nửa trên và lồng thêm một thẻ <p> vào trong đoạn. Như Word: bấm lại
   *  Căn giữa/Căn phải/Căn đều trên đoạn đang căn như thế → về căn trái. Trả về false khi không có đoạn nào (để trình duyệt xử lý). */
  const alignBlocks = (cmd: string): boolean => {
    const want = ({ justifyLeft: 'left', justifyCenter: 'center', justifyRight: 'right', justifyFull: 'justify' } as Record<string, string>)[cmd];
    if (!want) return false;
    const bs = selParas();
    if (!bs.length) return false;
    const cur = (b: HTMLElement) => { const a = getComputedStyle(b).textAlign; return a === 'start' ? 'left' : a === 'end' ? 'right' : a; };
    const on = want !== 'left' && bs.every((b) => cur(b) === want);
    bs.forEach((b) => { b.style.textAlign = on ? 'left' : want; });
    return true;
  };
  /** Định dạng chữ trên vùng bôi đen bằng runstyle.ts thay cho execCommand (Chromium chậm trên vùng lớn: cả tài liệu 44 trang
   *  đổi phông 10 s, cỡ chữ 23 s – W26). Con trỏ không bôi đen: để trình duyệt ghi nhớ kiểu gõ tiếp theo như cũ. */
  const fastRun = (cmd: string, val?: string): boolean => {
    const s = window.getSelection();
    if (!s?.rangeCount || s.isCollapsed) return false;
    const r = s.getRangeAt(0);
    let res: StyleResult | null = null;
    if (FAST_CSS[cmd] && val) { res = styleRange(r, FAST_CSS[cmd](val)); if (cmd === 'foreColor') fxRecolor(editorOf(r.startContainer)); }
    else if (cmd === 'bold' || cmd === 'italic') res = toggleRange(r, cmd);
    else if (DECO_CMD[cmd]) res = toggleDeco(r, DECO_CMD[cmd]);
    else if (SCRIPT_CMD[cmd]) res = toggleScript(r, SCRIPT_CMD[cmd]);
    else if (cmd === 'removeFormat') {
      res = clearRange(r); reselect(res); const r1 = res.range; if (!r1) return false;
      editorOf(r1.startContainer)?.querySelectorAll<HTMLElement>('[data-nmk], [data-mrpr]').forEach((b) => { if (r1.intersectsNode(b) && coversBlock(r1, b)) clearNumMark(b); }); // số, dấu đầu đoạn của đoạn chọn trọn cũng về mặc định
      return true;
    }
    else return false;
    reselect(res, [cmd === 'bold' ? 'font-weight' : cmd === 'italic' ? 'font-style' : cmd === 'foreColor' ? 'color' : cmd === 'underline' ? 'text-decoration-line' : '']);
    return true;
  };
  /** Chọn tất cả (Ctrl+A) như Word: con trỏ trong hộp văn bản → cả chữ của hộp; còn lại → cả thân bài. Không dùng selectAll của
   *  trình duyệt: thân bài có hình (contenteditable=false) chứa hộp văn bản sửa được thì Chromium thu vùng chọn về một điểm. */
  const selectAllDoc = () => {
    const s = window.getSelection();
    const fn = s?.focusNode ?? null; const fe = fn ? (fn.nodeType === 1 ? (fn as Element) : fn.parentElement) : null;
    const root = (fe?.closest('.wsh-tx') as HTMLElement | null) ?? editorOf(fn) ?? bodyRef.current;
    if (!root || !s) return;
    if (document.activeElement !== root && !root.contains(document.activeElement)) root.focus();
    // hai đầu vùng chọn phải là chữ của chính vùng soạn thảo này: đầu tài liệu là hình có hộp văn bản (ô soạn thảo lồng) thì
    // Chromium đưa điểm (thân bài, 0) vào trong hộp văn bản → hai đầu khác ô soạn thảo → thu vùng chọn về một điểm
    const own = (n: Node) => { const h = (n.parentElement?.closest('[contenteditable="true"], [contenteditable=""], [contenteditable="false"]')); return h === root || !h || (h.getAttribute('contenteditable') === 'false' && h.closest('[contenteditable="true"], [contenteditable=""]') === root && !h.closest('.wsh')); };
    const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    let first: Text | null = null, last: Text | null = null;
    for (let n = tw.nextNode() as Text | null; n; n = tw.nextNode() as Text | null) if (n.data.length && !n.parentElement?.closest('.wsh, .pg-gap') && own(n)) { first ??= n; last = n; }
    const r = document.createRange();
    if (first && last) { r.setStart(first, 0); r.setEnd(last, last.length); } else r.selectNodeContents(root);
    // ảnh đứng trước chữ đầu tiên hoặc sau chữ cuối cùng cũng thuộc vùng chọn
    if (first && last) {
      const im = Array.from(root.querySelectorAll<HTMLElement>('img')).filter((x) => !x.closest('.wsh, .pg-gap, .obj-layer') && x.parentElement?.closest('[contenteditable="true"], [contenteditable=""], [contenteditable="false"]') === root);
      const a = im[0], z = im[im.length - 1];
      if (a && a.compareDocumentPosition(first) & Node.DOCUMENT_POSITION_FOLLOWING) r.setStartBefore(a);
      if (z && z.compareDocumentPosition(last) & Node.DOCUMENT_POSITION_PRECEDING) r.setEndAfter(z);
    }
    // các đoạn trống sau chữ cuối cùng cũng thuộc vùng chọn: căn lề, đổi kiểu cả tài liệu không bỏ sót
    let end = root.lastElementChild; while (end && end.matches('.pg-gap, .hid')) end = end.previousElementSibling;
    if (last && end?.matches('p') && !end.textContent && !end.querySelector('img, svg, .kobj, .eq') && last.compareDocumentPosition(end) & Node.DOCUMENT_POSITION_FOLLOWING) r.setEnd(end, 0);
    // chữ đầu hoặc cuối nằm trong biểu đồ, phương trình…: lấy trọn đối tượng, không thì lệnh Xóa bỏ sót nó
    const atom = (n: Node) => { let hit: Element | null = null; for (let e = n.nodeType === 1 ? (n as Element) : n.parentElement; e && e !== root; e = e.parentElement) if (e.getAttribute('contenteditable') === 'false') hit = e; return hit; };
    const a0 = atom(r.startContainer), z0 = atom(r.endContainer); if (a0) r.setStartBefore(a0); if (z0) r.setEndAfter(z0);
    s.removeAllRanges(); s.addRange(r); savedRange.current = r.cloneRange();
    refresh();
  };
  /** props: thuộc tính chữ vừa đổi – số/dấu của đoạn được chọn trọn đổi theo (num-mark.ts) */
  const reselect = (res: StyleResult | null, props: string[] = []) => {
    if (!res?.range) return;
    syncNumMark(res.range, props);
    const s = window.getSelection(); if (!s) return;
    s.removeAllRanges(); s.addRange(res.range); savedRange.current = res.range.cloneRange();
  };
  const insertHTML = (html: string) => {
    restore();
    // theo dõi thay đổi: nội dung nội dòng chèn bằng lệnh (trường, chú thích, liên kết, ký hiệu…) cũng là chữ thêm
    const ed0 = track ? editorOf(window.getSelection()?.anchorNode ?? null) as HTMLElement | null : null;
    if (ed0 && !/<(table|p|h[1-6]|ul|ol|div)\b/i.test(html) && trackHtml(html, ed0, who())) { afterChange(); return; }
    insertHtmlCmd(html);
    afterChange();
  };
  /** Tra từ đồng nghĩa: con trỏ đứng trong một từ thì chọn luôn từ đó, để nút Chèn thay đúng từ */
  const openThes = async () => {
    const d = await loadThes(); restore();
    const s = window.getSelection(); let w = '';
    if (s?.rangeCount && editorOf(s.anchorNode)) {
      const rg = s.getRangeAt(0), t = s.toString().trim();
      if (!rg.collapsed && t.length <= 60 && !t.includes('\n')) w = t;
      else if (rg.startContainer.nodeType === 3) {
        const n = rg.startContainer as Text, at = wordAt(d, n.data, rg.startOffset);
        if (at) { const x = document.createRange(); x.setStart(n, at[0]); x.setEnd(n, at[1]); s.removeAllRanges(); s.addRange(x); savedRange.current = x.cloneRange(); w = n.data.slice(at[0], at[1]); }
      }
    }
    setThes({ w, n: Date.now() });
  };
  /** Chèn từ của ngăn Từ đồng nghĩa: thay từ đang chọn (giữ dấu cách hai đầu và kiểu viết hoa), rồi chọn từ vừa chèn để bấm từ khác là đổi tiếp */
  const thesInsert = (w: string) => {
    if (lockedNow()) return;
    restore();
    const s = window.getSelection(); if (!s?.rangeCount || !editorOf(s.anchorNode)) return notify('Đặt con trỏ vào chỗ cần chèn từ trước.');
    const old = s.toString(), t = likeCase(w, old), pre = old.match(/^\s*/)![0], post = old.trim() ? old.match(/\s*$/)![0] : '';
    insertText(pre + t + post);
    const c = s.anchorNode, o = s.anchorOffset - post.length;
    if (c?.nodeType === 3 && (c as Text).data.slice(o - t.length, o) === t) { const x = document.createRange(); x.setStart(c, o - t.length); x.setEnd(c, o); s.removeAllRanges(); s.addRange(x); savedRange.current = x.cloneRange(); }
  };
  /** Chèn ảnh như Word: ảnh lớn hơn chỗ trống thì thu đúng tỉ lệ cho vừa bề rộng đoạn (ô bảng) và chiều cao trang. Cỡ ghi ngay vào ảnh –
   *  cỡ đang thấy là cỡ lưu trong tệp */
  const insertImage = async (url: string, alt = '') => {
    if (url.startsWith('data:image/svg')) { const t = await svgText(url).catch(() => ''); if (t && await insertGfx(t, alt)) return; }
    const im = new window.Image(); im.src = url;
    try { await im.decode(); } catch { /* SVG không ghi cỡ… → dùng cỡ mặc định */ }
    restore();
    const n = window.getSelection()?.anchorNode ?? null, blk = (n?.nodeType === 1 ? n as HTMLElement : n?.parentElement)?.closest<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6, td, th, .ed');
    let mw = pw - ml - mr;
    if (blk) { const cs = getComputedStyle(blk); mw = blk.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight) - (parseFloat(blk.dataset.mirw ?? '') || 0) || mw; }
    const sec = secGeoAt(caretSec()), mh = pageSize({ ...setup, ...sec })[1] * MM - (sec.m.t + sec.m.b) * MM - 40;
    const w0 = im.naturalWidth || 400, h0 = im.naturalHeight || 300, k = Math.min(1, Math.floor(mw) / w0, mh / h0);
    insertHTML(`<img src="${url}"${alt ? ` alt="${alt}"` : ''} style="width:${Math.round(w0 * k)}px;height:${Math.round(h0 * k)}px;max-width:100%" />`);
  };
  /** Biểu tượng, sơ đồ, ảnh SVG: chèn như ảnh (kéo cỡ, bao chữ, xoay như ảnh), kèm bản vector để đổi màu và sửa tiếp */
  /** Chèn › Mô hình 3D: vẽ thành ảnh ngay trên trang, nội dung mô hình đi kèm để xoay tiếp và lưu vào tệp */
  const m3Input = useRef<HTMLInputElement>(null);
  const insertModel = async (f: File) => {
    if (lockedNow()) return;
    if (f.size > 60 * 1024 * 1024) return notify('Tệp mô hình quá lớn (trên 60 MB).');
    try {
      const { mesh, glb } = await openModel(f.name, new Uint8Array(await f.arrayBuffer())), key = mediaSrc(M3_MIME, glb, blobs.current);
      keepMesh(key, mesh); restore();
      const n = window.getSelection()?.anchorNode ?? null, blk = (n?.nodeType === 1 ? n as HTMLElement : n?.parentElement)?.closest<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6, td, th, .ed');
      let mw = pw - ml - mr; if (blk) { const cs = getComputedStyle(blk); mw = blk.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight) || mw; }
      const w = Math.max(60, Math.min(300, Math.floor(mw))), h = Math.round((w * 220) / 300), alt = `Mô hình 3D ${f.name.replace(/\.[^.]+$/, '')}`.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
      insertHTML(`<img src="${modelPng(mesh, DEF_VIEW, w, h)}" data-m3="${key}" data-m3v="${viewStr(DEF_VIEW)}" data-m3g="${meshGeo(mesh)}" data-m3r="${w},${h}" data-m3n="1" alt="${alt}" style="width:${w}px;height:${h}px;max-width:100%" />`);
      const el = bodyRef.current?.querySelector<HTMLElement>('img[data-m3n]') ?? document.querySelector<HTMLElement>('.doc-host:not([hidden]) img[data-m3n]'); el?.removeAttribute('data-m3n');
      if (el) { setSelObjs([el]); setRequestTab({ id: 'objfmt', n: Date.now() }); }
    } catch (e) { notify(t18(e instanceof Error && /[à-ỹ]/i.test(e.message) ? e.message : 'Không đọc được mô hình này.')); }
  };
  const modelViews = (els: HTMLElement[]): MenuItem[] => {
    const to = (y: number, x: number) => () => { void Promise.all(els.map((o) => viewModel(o, lookFrom(y, x, parseView(o.dataset.m3v)[3])))).then(objChanged, () => notify('Không đọc được mô hình này.')); };
    return [
      { label: 'Từ phía trước', onClick: to(0, 0) }, { label: 'Từ phía sau', onClick: to(180, 0) }, { label: 'Từ bên trái', onClick: to(90, 0) }, { label: 'Từ bên phải', onClick: to(-90, 0) },
      { label: 'Từ trên xuống', onClick: to(0, 90) }, { label: 'Từ dưới lên', onClick: to(0, -90) }, { label: 'Chếch bên trái, từ trên', onClick: to(40, 17.5) }, { label: 'Chếch bên phải, từ trên', onClick: to(-40, 17.5) },
    ];
  };
  const insertGfx = async (svg: string, alt: string): Promise<boolean> => {
    const f = fixSvg(svg); if (!f) return false;
    let png = ''; try { png = await gfxPng(f.svg, f.w, f.h); } catch { return false; }
    restore();
    const n = window.getSelection()?.anchorNode ?? null, blk = (n?.nodeType === 1 ? n as HTMLElement : n?.parentElement)?.closest<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6, td, th, .ed');
    let mw = pw - ml - mr; if (blk) { const cs = getComputedStyle(blk); mw = blk.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight) || mw; }
    const k = Math.min(1, Math.floor(mw) / f.w);
    insertHTML(`<img src="${png}"${svgAttr(f.svg)} alt="${alt.replace(/&/g, '&amp;').replace(/"/g, '&quot;')}" style="width:${Math.round(f.w * k)}px;height:${Math.round(f.h * k)}px;max-width:100%" />`);
    return true;
  };
  /** đổi hình của biểu tượng, sơ đồ đang chọn (màu, nội dung) */
  const editGfx = async (el: HTMLElement, svg: string) => { try { if (await setGfx(el, svg)) objChanged(); } catch { notify('Không vẽ lại được hình này.'); } };
  const gfxColor = (c: string) => selObjs.filter((o) => o.dataset.svg).forEach((o) => { const d = diagramOf(o), col = c || '#000000'; void editGfx(o, d ? tagDiagram(diagramSvg(d.k, d.t, col), { ...d, c: col }) : tintSvg(svgOf(o), col)); });
  /** Áp dụng CSS lên vùng chọn qua một phông đánh dấu tạm */
  const styleSelection = (css: Partial<CSSStyleDeclaration>, cls?: string, deco?: DecoSet) => {
    if (viaObjText(() => styleSelection(css, cls, deco))) return;
    repeatRef.current = () => styleSelection(css, cls, deco);
    if (extraRanges.current.length || selCells().length) { forRanges(() => styleSelection1(css, cls, deco)); if (css.verticalAlign) edRoots().forEach(scriptTags); refresh(); afterChange(); return; }
    styleSelection1(css, cls, deco);
    if (css.verticalAlign) scriptTags(editorOf(window.getSelection()?.anchorNode ?? null));
    refresh();
    afterChange();
  };
  /** vùng chọn chỗ có gạch ngang, chỗ không: ô Gạch ngang của hộp Phông chữ hiện dấu lưng chừng như Word */
  const mixedStrike = (): boolean => {
    const cells = selCells(), rs = cells.length ? cells.map((c) => { const r = document.createRange(); r.selectNodeContents(c); return r; }) : [window.getSelection()?.rangeCount && editorOf(window.getSelection()!.anchorNode) ? window.getSelection()!.getRangeAt(0) : savedRange.current].filter((r): r is Range => !!r && !r.collapsed);
    const st = rs.filter((r) => r.toString().trim()).map((r) => [rangeHasDeco(r, 'line-through'), rangeAnyDeco(r, 'line-through')]);
    return st.some((x) => x[1]) && !st.every((x) => x[0]);
  };
  const fontAtSel = () => {
    const c = selCells()[0], r = c ? null : window.getSelection()?.rangeCount && editorOf(window.getSelection()!.anchorNode) ? window.getSelection()!.getRangeAt(0) : savedRange.current;
    let n: Node | null = c ?? r?.startContainer ?? null; if (!n || !editorOf(n)) return {};
    if (r && n.nodeType === 3 && !r.collapsed && r.startOffset >= (n as Text).length || n.nodeType === 1) { const w = document.createTreeWalker(c ?? editorOf(n)!, NodeFilter.SHOW_TEXT); w.currentNode = n; let x = w.nextNode(); while (x && (!(x as Text).data.trim() || x.parentElement?.closest('.pg-gap'))) x = w.nextNode(); if (x && (c || !r || r.intersectsNode(x))) n = x; }
    const e = n.nodeType === 1 ? n as Element : n.parentElement; return e ? { ...(r && !r.collapsed && r.toString().trim() && rangeHasDeco(r, 'line-through') ? { strike: true } : null), ...readFontSpec(e) } : {}; // vùng chọn bắt đầu ở cuối đoạn trên (Shift+mũi tên): trạng thái là của chữ được chọn
  };
  const styleSelection1 = (css: Partial<CSSStyleDeclaration>, cls?: string, deco?: DecoSet) => {
    restore();
    const root = editorOf(window.getSelection()?.anchorNode ?? null);
    if (!root) return notify('Hãy chọn đoạn chữ.');
    const s0 = window.getSelection()!;
    if (s0.rangeCount && !s0.isCollapsed) {
      if (css.verticalAlign) reselect(clearRise(s0.getRangeAt(0)));
      if ('transform' in css) reselect(clearScale(s0.getRangeAt(0)));
      if (deco?.hidden === false) { reselect(clearHidden(s0.getRangeAt(0))); if (!Object.keys(css).length) return; }
    }
    if (s0.rangeCount && !s0.isCollapsed && deco && (deco.ul !== undefined || deco.strike !== undefined)) { // gạch chân, gạch ngang: đường gạch vẽ từ thẻ bọc ngoài nên phải gỡ ở đúng thẻ mang nó, không chỉ đặt lên chữ (W166)
      css = Object.fromEntries(Object.entries(css).filter(([k]) => !k.startsWith('textDecoration'))) as Partial<CSSStyleDeclaration>;
      if (deco.ul !== undefined) reselect(setDeco(s0.getRangeAt(0), 'underline', deco.ul, deco.ulWords ? 'ulw' : undefined));
      if (deco.strike !== undefined && s0.rangeCount) reselect(setDeco(s0.getRangeAt(0), 'line-through', deco.strike));
      if (!Object.keys(css).length && !cls) return;
    }
    if (s0.rangeCount && !s0.isCollapsed) { reselect(styleRange(s0.getRangeAt(0), css as Record<string, string>, cls), Object.keys(css).map((k) => k.replace(/[A-Z]/g, (x) => '-' + x.toLowerCase()))); return; }
    document.execCommand('fontName', false, 'pofmark');
    root.querySelectorAll<HTMLElement>('[style*="pofmark"], font[face="pofmark"]').forEach((el) => {
      if (el.tagName === 'FONT') {
        const span = document.createElement('span');
        span.innerHTML = el.innerHTML;
        el.replaceWith(span);
        Object.assign(span.style, css);
        if (cls) span.classList.add(cls);
      } else {
        el.style.fontFamily = '';
        Object.assign(el.style, css);
        if (cls) el.classList.add(cls);
      }
    });
  };
  const setBlock = (tag: string) => () => {
    restore();
    document.execCommand('formatBlock', false, tag === 'title' ? 'H1' : tag.toUpperCase());
    const s = window.getSelection();
    const el = (s?.anchorNode?.nodeType === 1 ? s.anchorNode : s?.anchorNode?.parentElement) as HTMLElement | undefined;
    el?.closest('h1,h2,h3,h4,h5,h6,p')?.classList.toggle('title', tag === 'title');
    refresh();
    afterChange();
  };
  /* ---------- Kiểu (Style) như Word ---------- */
  const edRoots = () => [coverRef.current, bodyRef.current].filter((x): x is HTMLDivElement => !!x);
  const countStyle = (id: string) => { const k = kindOf(allStRef.current.find((x) => x.id === id)); return edRoots().reduce((n, r) => n + blocksWithStyle(r, id, k).length, 0); };
  /** Kiểu ký tự: bọc chữ đang bôi đen (con trỏ trong một từ → cả từ) bằng span[data-cs] */
  const applyCharStyle = (id: string | null) => {
    restore();
    const s = window.getSelection();
    const root = editorOf(s?.anchorNode ?? null);
    if (!s || !s.rangeCount || !root) return;
    if (s.isCollapsed) { const mod = (s as Selection & { modify?: (a: string, d: string, g: string) => void }).modify; if (mod) { mod.call(s, 'move', 'backward', 'word'); mod.call(s, 'extend', 'forward', 'word'); } }
    if (s.isCollapsed || !s.toString().trim()) { notify('Bôi đen chữ cần áp dụng kiểu ký tự.'); return; }
    const spans = wrapText(s.getRangeAt(0)); selectEls(spans);
    markCharStyle(spans, id);
    refresh(); afterChange();
  };
  /** Áp kiểu cho vùng chọn – mọi vùng nếu đang chọn nhiều vùng bằng Ctrl/⌘ */
  const applyStyleId = (id: string) => { repeatRef.current = () => applyStyleId(id); if (extraRanges.current.length) forRanges(() => applyStyleId1(id)); else applyStyleId1(id); };
  const applyStyleId1 = (id: string) => {
    const def = allStRef.current.find((x) => x.id === id);
    if (kindOf(def) === 'char') { if (selCells().length) oneChange(() => forRanges(() => applyCharStyle(id))); else applyCharStyle(id); return; }
    wrapBareCells();
    // kiểu liên kết: bôi đen một phần đoạn → áp như kiểu ký tự (như Word)
    if (kindOf(def) === 'linked') {
      restore();
      const s0 = window.getSelection();
      if (s0?.rangeCount && !s0.isCollapsed && s0.toString().trim()) {
        const r0 = s0.getRangeAt(0);
        const bl = selBlocks();
        if (bl.length === 1 && !coversBlock(r0, bl[0])) { applyCharStyle(id); return; }
      }
    }
    const blocks = selParas();
    if (!blocks.length) { notify('Đặt con trỏ vào đoạn cần áp dụng kiểu.'); return; }
    const s = window.getSelection()!;
    const keep = s.rangeCount ? textBounds(s.getRangeAt(0)) : null;
    const out = offline(editorOf(blocks[0]) as HTMLElement | null, blocks.length, () => applyStyle(blocks, id, allStRef.current));
    if (keep && keep.every((x) => x[0].isConnected && x[0].nodeType === 3)) { const r = document.createRange(); r.setStart(keep[0][0], keep[0][1]); r.setEnd(keep[1][0], keep[1][1]); s.removeAllRanges(); s.addRange(r); }
    else if (out[0]?.isConnected) { const r = document.createRange(); r.selectNodeContents(out[0]); r.collapse(true); s.removeAllRanges(); s.addRange(r); }
    refresh(); afterChange();
  };
  const editStyle = (id: string) => { const s = allSt.find((x) => x.id === id); if (s) setStyleDlg({ init: s, isNew: false }); };
  /** Kiểu ở vị trí con trỏ: kiểu ký tự (nếu có) hoặc kiểu đoạn */
  const curStyleId = () => fmt.cs && allSt.some((x) => x.id === fmt.cs) ? fmt.cs : fmt.ps;
  const newStyle = () => {
    const blocks = selBlocks();
    const init = blocks[0] ? defFromBlock(blocks[0], allSt) : { id: '', name: 'Kiểu mới', base: 'Normal', font: {}, para: {}, quick: true };
    setStyleDlg({ init, isNew: true, from: blocks });
  };
  /** Đoạn đang chọn có dấu đầu dòng/số theo kiểu → mở "Vị trí dấu và chữ" (như Điều chỉnh thụt lề danh sách của Word) */
  const numPosTarget = () => {
    const lis = selBlocks().filter((x) => x.tagName === 'LI' && x.parentElement);
    if (lis.length) return { b: lis, id: '' };
    const b = selBlocks().filter((x) => x.tagName !== 'LI'); const id = b[0] ? styleOfEl(b[0]) : ''; return b.length && styleMarker(id, allSt) ? { b, id } : null; };
  const openNumPos = () => {
    const t = numPosTarget(); if (!t) return;
    if (!t.id) { // mục danh sách: vị trí số + khoảng cách số tới chữ (tính từ mép trái vùng chữ)
      const g = liGeo(t.b[0]);
      const cm = (px: number) => Math.round((px / 37.795) * 100) / 100;
      setNumPos({ blocks: t.b, styleId: '', left: cm(g.text), first: -cm(g.text - g.num), scope: 'para' });
      return;
    }
    const cs = getComputedStyle(t.b[0]), cmOf = (px: string) => Math.round((parseFloat(px) / 37.795) * 100) / 100;
    setNumPos({ blocks: t.b, styleId: t.id, left: cmOf(ownMargins(t.b[0]).l + 'px'), first: cmOf(cs.textIndent), scope: 'para' });
  };
  const applyNumPos = () => {
    if (!numPos) return;
    const { left, first } = numPos;
    if (numPos.scope === 'style') {
      const d = allSt.find((x) => x.id === numPos.styleId);
      if (d) { numPos.blocks.forEach((b) => { b.style.removeProperty('margin-left'); b.style.removeProperty('text-indent'); setHang(b, undefined); }); setNumPos(null); saveStyle({ ...d, para: { ...d.para, left, first } }, false); return; }
    }
    if (!numPos.styleId) {
      numPos.blocks.forEach((li) => setLiGeo(li, (left + Math.min(0, first)) * 37.795, left * 37.795));
      setNumPos(null); restore(); refresh(); afterChange();
      notify(`Đã đặt vị trí số và chữ cho ${numPos.blocks.length} mục.`);
      return;
    }
    numPos.blocks.forEach((b) => { b.style.marginLeft = left + 'cm'; b.style.textIndent = first ? first + 'cm' : ''; b.style.paddingLeft = ''; setHang(b, first < 0 ? -first : 0); });
    setNumPos(null); restore(); refresh(); afterChange();
    notify(`Đã đặt vị trí dấu và chữ cho ${numPos.blocks.length} đoạn.`);
  };
  const saveStyle = (d: StyleDef, isNew: boolean, from?: HTMLElement[], o?: StyleSaveOpts) => {
    const def: StyleDef = { ...d, id: d.id || makeStyleId(d.name, allSt), mod: true };
    if (o?.template) saveTemplateStyle(def);
    // phím tắt chỉ thuộc một kiểu: gỡ khỏi kiểu khác đang dùng
    const others = def.key ? userStyles.map((x) => (x.key === def.key && x.id !== def.id ? { ...x, key: undefined, mod: true } : x)) : userStyles;
    const old = allSt.find((x) => x.id === def.id);
    const keys = changedKeys(old, def);
    const { user: next, keys: per } = inheritChange([...others.filter((x) => x.id !== def.id), def], def, keys);
    const nextAll = allStyles(next);
    setUserStyles(next);
    setStylesDeleted((x) => x.filter((i) => i !== def.id));
    setStyleDlg(null);
    if (isNew) {
      const bl = kindOf(def) === 'char' ? [] : (from ?? []).filter((b) => b.isConnected);
      if (bl.length) applyStyle(bl, def.id, nextAll);
      notify(`Đã tạo kiểu “${def.name}”${bl.length ? ` và áp dụng cho ${bl.length} đoạn đang chọn` : ''}.`);
    } else {
      const n = refreshStyled(edRoots(), def.id, keys, nextAll, per);
      notify(`Đã sửa kiểu “${def.name}”${n ? `, cập nhật ${n} đoạn` : ''}.`);
    }
    restore(); refresh(); // đưa con trỏ về đoạn cũ (hộp thoại đã lấy tiêu điểm) để bộ Kiểu tô đúng kiểu vừa áp
    afterChange();
  };
  /* ---------- tab Thiết kế: đổi thẳng vào kiểu của tài liệu (writer/design-apply.ts) ---------- */
  /** Sửa nhiều kiểu một lượt: kiểu dựa trên đổi theo, bỏ định dạng trực tiếp của đoạn ở những thuộc tính vừa đổi */
  const putStyles = (ps: StylePatch[]) => {
    dirtyRef.current.all = true; // bảng màu, giãn cách, phông đổi ở mọi trang
    let u = stylesNow.current;
    const jobs: [string, string[], Map<string, string[]>][] = [];
    for (const x of ps) {
      const old = allStyles(u).find((y) => y.id === x.id); if (!old) continue;
      const def: StyleDef = { ...old, font: { ...old.font, ...x.font }, para: { ...old.para, ...x.para }, ...(old.own ? { own: [...new Set([...old.own, ...Object.keys(x.font ?? {}), ...Object.keys(x.para ?? {})])] } : {}), mod: true };
      const keys = changedKeys(old, def); if (!keys.length) continue;
      const r = inheritChange([...u.filter((y) => y.id !== def.id), def], def, keys); u = r.user; jobs.push([def.id, keys, r.keys]);
    }
    if (!jobs.length) return;
    const nextAll = allStyles(u);
    const roots = edRoots(), idx = new Map();
    for (const [id, keys, per] of jobs) refreshStyled(roots, id, keys, nextAll, per, idx);
    setUserStyles(u); setStylesDeleted((x) => x.filter((i) => !jobs.some(([id]) => id === i)));
  };
  const applyPalette = (id: string, c: string[]) => {
    const m = colorMap(designNow.current.accents, c);
    putStyles(recolorPatches(stylesNow.current, m)); recolor(edRoots(), m);
    setDesign({ palette: id, accents: c });
    for (const r of edRoots()) r.querySelectorAll<HTMLElement>('.chart[data-chart]').forEach((e) => { const spec = decodeSpec(e.dataset.chart ?? ''); if (spec) e.innerHTML = chartSvg(spec, c); });
  };
  const touchFonts = () => edRoots().forEach((r) => r.querySelectorAll<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6').forEach((e) => fontTouched.add(e)));
  const applyFonts = (head: string, body: string) => {
    putStyles(fontPatches(stylesNow.current, head, body)); clearDirectFonts(edRoots());
    const slot = (x: string) => { if (!/font-family/i.test(x)) return x; const t = document.createElement('div'); t.innerHTML = x; return clearDirectFonts([t]) ? t.innerHTML : x; };
    const h = hfNow.current, tb = (x?: HfDeco) => (x?.tb ? { ...x, tb: { ...x.tb, t: x.tb.t.map((q) => q.map((e) => ({ ...e, t: slot(e.t) }))) } } : x), mp = (v: HF): HF => ({ ...v, hdr: v.hdr.map(slot) as HF['hdr'], ftr: v.ftr.map(slot) as HF['ftr'], ...(v.hx ? { hx: tb(v.hx) } : {}), ...(v.fx ? { fx: tb(v.fx) } : {}) }), nh: HFAll = { def: mp(h.def), first: mp(h.first), even: mp(h.even) };
    if (JSON.stringify(nh) !== JSON.stringify(h)) setHf(nh);
    setDesign((d) => ({ docFont: { size: 13, ...d.docFont, family: body }, themeFonts: { head, body } }));
    setDocFonts((l) => [...new Set([body, head, ...l])]);
    touchFonts();
  };
  const applySpacing = (v: { before: number; after: number; ls: number }, id: string) => {
    putStyles(spacingPatches(stylesNow.current, v)); clearDirectSpacing(edRoots(), allStyles(stylesNow.current));
    setDesign((d) => ({ spacing: id, paraDef: { ...(d.paraDef ?? { ...readPara(undefined, MM), align: 'justify' as const }), before: v.before, after: v.after, ls: 'multiple', at: v.ls } }));
  };
  const applyStyleSet = (id: string) => {
    const s = styleSetPatches(id, designNow.current.accents);
    putStyles(s.patches); applySpacing(s.body, ''); setDesign({ styleSet: id });
  };
  const applyTheme = (t: (typeof THEMES)[number], reset = false) => oneChange(() => {
    applyPalette(t.palette, PALETTES.find((x) => x.id === t.palette)!.c);
    const f = FONT_PAIRS.find((x) => x.id === t.fonts)!; applyFonts(f.head, f.body);
    applyStyleSet(t.styleSet);
    if (reset) { const d = SPACINGS.find((x) => x.id === 'default')!; applySpacing({ before: d.before, after: d.after, ls: d.lh }, 'default'); }
  });
  const applyWatermark = (w: Watermark | null) => setDesign({ watermark: w && !(w.w && w.h) ? { ...w, ...wmSize(w, wmArea) } : w });
  const saveDesignDefault = () => {
    const n = effective('Normal', allSt), font: DocFont = { family: n?.font.family ?? fp.body, size: n?.font.size ?? docFont?.size ?? 13 };
    const para: ParaSpec = { ...(paraDef ?? { ...readPara(undefined, MM), align: 'justify' as const }), before: n?.para.before ?? paraDef?.before ?? sp.before, after: n?.para.after ?? paraDef?.after ?? sp.after, ls: 'multiple', at: n?.para.ls ?? docLh };
    try {
      localStorage.setItem('poffice.writer.font', JSON.stringify(font)); localStorage.setItem('poffice.writer.para', JSON.stringify(para));
      localStorage.setItem('poffice.writer.design', JSON.stringify({ palette, accents, spacing, styleSet }));
      // kiểu dựng sẵn đã sửa: định nghĩa cho tài liệu mới (đánh số theo tệp thì không mang theo)
      for (const s of allSt) if (s.builtin) { const u = userStyles.find((x) => x.id === s.id); saveTemplateStyle(u ? { ...u, up: undefined, own: undefined, key: undefined, para: { ...u.para, num: undefined } } : null, s.id); }
    } catch { notify('Không lưu được mặc định: bộ nhớ của ứng dụng đã đầy.'); return; }
    notify('Đã đặt phông, cỡ chữ, giãn đoạn, bộ kiểu và màu hiện tại làm mặc định cho tài liệu mới.');
  };
  const deleteStyle = async (id: string) => {
    const s = allSt.find((x) => x.id === id);
    if (!s || s.builtin) return;
    const n = countStyle(id);
    const kind = kindOf(s);
    const base = s.base && allSt.some((x) => x.id === s.base) ? s.base : kind === 'char' ? '' : 'Normal';
    const baseName = allSt.find((x) => x.id === base)?.name ?? (kind === 'char' ? 'phông của đoạn' : 'Normal');
    const ok = await askChoice(<>Xóa kiểu <b>{raw(s.name)}</b>?{n ? <> {n} chỗ đang dùng kiểu này sẽ chuyển về <b>{raw(baseName)}</b>.</> : null}</>, [{ id: 'del', label: 'Xóa kiểu', primary: true }, { id: 'cancel', label: 'Hủy' }], 'Xóa kiểu');
    if (ok !== 'del') return;
    // các kiểu dựa trên kiểu bị xóa chuyển sang dựa trên kiểu gốc của nó
    const next = userStyles.filter((x) => x.id !== id).map((x) => (parentOf(x) === id ? { ...x, base: x.up ? x.base : base || undefined, up: x.up ? s.up : undefined, mod: true } : x));
    const nextAll = allStyles(next);
    for (const r of edRoots()) {
      // chữ gắn kiểu ký tự/liên kết: chuyển sang kiểu ký tự gốc (nếu có) hoặc bỏ
      r.querySelectorAll<HTMLElement>(`[data-cs="${id.replace(/["\\]/g, '')}"]`).forEach((el) => { if (kind === 'char' && base) el.dataset.cs = base; else { el.removeAttribute('data-cs'); unwrapBare(el); } });
      if (kind !== 'char') { const bl = blocksWithStyle(r, id); if (bl.length) applyStyle(bl, base, nextAll); }
    }
    saveTemplateStyle(null, id);
    setUserStyles(next);
    setStylesDeleted((x) => [...x.filter((i) => i !== id), id]);
    notify(`Đã xóa kiểu “${s.name}”.`);
    afterChange();
  };
  const toggleQuick = (id: string) => {
    const s = allSt.find((x) => x.id === id); if (!s) return;
    setUserStyles((cur) => [...cur.filter((x) => x.id !== id), { ...s, quick: !s.quick, mod: true }]);
  };
  const selectStyled = (id: string) => {
    const bl = edRoots().flatMap((r) => blocksWithStyle(r, id));
    if (!bl.length) { notify('Không có đoạn nào dùng kiểu này.'); return; }
    // vùng chọn trải từ đoạn đầu tới đoạn cuối; đánh dấu từng đoạn để thấy rõ
    const s = window.getSelection()!;
    const r = document.createRange(); r.setStartBefore(bl[0]); r.setEndAfter(bl[bl.length - 1]);
    s.removeAllRanges(); s.addRange(r);
    const v = scrollEl?.getBoundingClientRect(); // đang thấy một đoạn trong số đó thì trang đứng yên
    if (!v || !bl.some((b) => { const q = b.getBoundingClientRect(); return q.height > 0 && q.bottom > v.top && q.top < v.bottom; })) reveal(bl[0], { block: 'center' });
    notify(`Có ${bl.length} đoạn dùng kiểu “${allSt.find((x) => x.id === id)?.name ?? id}”.`);
  };
  /** Tự động cập nhật: sau khi định dạng trực tiếp một đoạn dùng kiểu có "Tự động cập nhật" → gom vào kiểu */
  const autoUpdateStyle = () => {
    const s = window.getSelection();
    const a = s?.anchorNode;
    const b = (a?.nodeType === 1 ? (a as Element) : a?.parentElement)?.closest<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li,blockquote');
    if (!b || !editorOf(b)) return;
    const seen = autoSeen.current?.el === b ? autoSeen.current.d : null;
    const def = foldDirect(b, allStRef.current, seen);
    if (!def) { noteAutoSeen(true); return; }
    const old = allStRef.current.find((x) => x.id === def.id);
    const keys = changedKeys(old, def);
    const { user: next, keys: per } = inheritChange([...userStyles.filter((x) => x.id !== def.id), def], def, keys);
    const nextAll = allStyles(next);
    setUserStyles(next);
    refreshStyled(edRoots(), def.id, keys, nextAll, per);
    noteAutoSeen(true);
  };
  autoUpdRef.current = autoUpdateStyle;
  /** định dạng trực tiếp của đoạn đang đứng (kiểu có Tự động cập nhật) – mốc để biết lệnh kế tiếp vừa đặt thêm gì */
  const autoSeen = useRef<{ el: HTMLElement; d: DirectSeen | null } | null>(null);
  const noteAutoSeen = (force = false) => {
    const a = window.getSelection()?.anchorNode;
    const b = (a?.nodeType === 1 ? (a as Element) : a?.parentElement)?.closest<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li,blockquote');
    if (!b || !editorOf(b)) return;
    if (!force && autoSeen.current?.el === b) return;
    autoSeen.current = { el: b, d: autoLive(allStRef.current.find((x) => x.id === styleOfEl(b))) ? directSeen(b) : null };
  };
  const noteAutoSeenRef = useRef(noteAutoSeen); noteAutoSeenRef.current = noteAutoSeen;
  useEffect(() => { const on = () => noteAutoSeenRef.current(); document.addEventListener('selectionchange', on); return () => document.removeEventListener('selectionchange', on); }, []);
  /** cấp đề mục sâu nhất đang có trong nội dung (0 nếu chưa có đề mục) */
  const docHeadDepth = () => Math.max(0, ...Array.from(bodyRef.current?.querySelectorAll<HTMLElement>(HEAD_QUERY) ?? []).filter((h) => !h.closest('.toc')).map((h) => headLevelOf(h) ?? 0));
  /** Đề mục cấp 4–9 và đề mục tự tạo (chọn cấp 1–9) */
  const headMenu = () => [
    { header: true, label: 'Đề mục dựng sẵn' },
    ...[4, 5, 6, 7, 8, 9].map((n) => ({ label: `Heading ${n}`, icon: headIcon(n), checked: fmt.ps === 'Heading' + n, onClick: () => applyStyleId('Heading' + n) })),
    ...allSt.filter((x) => !x.builtin && x.para.outline).map((x) => ({ label: `${x.name} (cấp ${x.para.outline})`, icon: headIcon(x.para.outline!), checked: fmt.ps === x.id, onClick: () => applyStyleId(x.id) })),
    { sep: true },
    { label: 'Tạo đề mục mới (đặt tên, chọn cấp, định dạng)…', onClick: () => {
      const used = Math.max(3, ...allSt.filter((x) => x.para.outline).map((x) => x.para.outline ?? 0));
      setStyleDlg({ isNew: true, from: selBlocks(), init: { id: '', name: freshName(allSt, 'Đề mục'), type: 'para', base: 'Normal', next: 'Normal', quick: true, font: { bold: true, size: 13 }, para: { outline: Math.min(9, used + 1), keepNext: true, before: 6, after: 3 } } });
    } },
    { label: 'Hiện Heading 4–6 trong bộ sưu tập Kiểu', onClick: () => setUserStyles((cur) => [...cur.filter((x) => !/^Heading[4-6]$/.test(x.id)), ...[4, 5, 6].map((n) => ({ ...(allSt.find((x) => x.id === 'Heading' + n)!), quick: true, mod: true }))]) },
  ];
  const styleMenu = (id: string) => [
    { label: 'Sửa kiểu…', icon: lucideMenuIcon(Pencil), onClick: () => editStyle(id) },
    { label: `Chọn các đoạn dùng kiểu (${countStyle(id)})`, icon: lucideMenuIcon(TextSelect), onClick: () => selectStyled(id) },
    { label: allSt.find((x) => x.id === id)?.quick ? 'Bỏ khỏi bộ sưu tập Kiểu' : 'Thêm vào bộ sưu tập Kiểu', icon: lucideMenuIcon(allSt.find((x) => x.id === id)?.quick ? EyeOff : Eye), onClick: () => toggleQuick(id) },
    ...(allSt.find((x) => x.id === id)?.builtin ? [] : [{ label: 'Xóa kiểu…', icon: lucideMenuIcon(Trash2), onClick: () => void deleteStyle(id) }]),
  ];
  const fontSize = (v: string) => { const pt = parseSize(v); if (!pt) { notify('Cỡ chữ là số từ 1 đến 1638, ví dụ 13 hoặc 13,5.'); return; } styleSelection({ fontSize: pt + 'pt' }); };
  const changeCase = (mode: CaseMode | 'cycle') => () => {
    restore();
    if (changeCaseInSelection(mode)) afterChange(); else notify('Hãy chọn đoạn chữ cần đổi kiểu chữ.');
    refresh();
  };
  const readPaintFmt = (): PaintFmt | null => {
    // đang chọn hình/ảnh → chép định dạng hình
    if (selObjs.length) return { char: null, para: null, cell: null, obj: { ...readObjFmt(selObjs[0]), src: selObjs[0] } };
    const sel = window.getSelection();
    if (!sel?.rangeCount || !editorOf(sel.anchorNode)) return null;
    const r = sel.getRangeAt(0);
    const el = firstCharEl(r);
    const blk = blockOf(el);
    const cells = selectedCells();
    const cell = (cells[0] ?? el.closest('td,th')) as HTMLElement | null;
    // như Word: con trỏ không bôi đen hoặc bôi đen trọn đoạn → chép cả định dạng đoạn (kiểu, đề mục, thụt lề, giãn cách, đánh số…)
    const whole = !!blk && (r.collapsed || cells.length > 0 || coversBlock(r, blk));
    return { char: readCharFmt(el, blk), para: whole && blk ? readParaFmt(blk) : null, cell: cell && (cells.length || r.collapsed) ? readCellFmt(cell) : null, obj: null };
  };
  const startPainter = () => {
    restore();
    // bấm lại khi đang bật (không phải cú bấm thứ hai của bấm đúp) → tắt
    if (painter && Date.now() - painterAt.current > 450) { setPainter(null); notify('Đã tắt chép định dạng.'); return; }
    const f = readPaintFmt();
    if (!f) return notify('Đặt con trỏ hoặc bôi đen chữ có định dạng cần chép.');
    painterAt.current = Date.now();
    setPainter({ ...f, sticky: false });
    notify(f.obj ? 'Chép định dạng hình: bấm vào hình cần áp dụng.' : 'Chép định dạng: bôi đen (hoặc bấm vào) chỗ cần áp dụng. Bấm đúp nút để chép hàng loạt.');
  };
  const stickyPainter = () => {
    const f = painter ?? readPaintFmt();
    if (!f) return;
    painterAt.current = Date.now();
    setPainter({ ...f, sticky: true });
    notify('Chép định dạng hàng loạt: bôi đen chỗ nào áp dụng ngay chỗ đó. Bấm lại nút, nhấn Esc hoặc phím bất kỳ để dừng.');
  };
  /** Áp dụng định dạng chữ đã chép cho vùng đang bôi đen */
  const applyChars = (c: CharFmt) => {
    const s = window.getSelection();
    const root = editorOf(s?.anchorNode ?? null);
    if (!s || !s.rangeCount || !root) return;
    const r0 = s.getRangeAt(0);
    const any = (sel: string) => {
      const w = document.createTreeWalker(r0.commonAncestorContainer, NodeFilter.SHOW_TEXT);
      for (let n = w.nextNode(); n; n = w.nextNode()) if (r0.intersectsNode(n) && n.parentElement?.closest(sel) && root.contains(n.parentElement.closest(sel))) return true;
      return r0.commonAncestorContainer.nodeType === 3 && !!r0.commonAncestorContainer.parentElement?.closest(sel);
    };
    // bật/tắt theo nguồn; vùng chọn lẫn lộn (một phần có) → bấm hai lần để xóa hết
    const ensure = (k: string, want: boolean, sel: string) => {
      const st = document.queryCommandState(k);
      if (want) { if (!st) document.execCommand(k); return; }
      if (st) { document.execCommand(k); return; }
      if (any(sel)) { document.execCommand(k); if (document.queryCommandState(k)) document.execCommand(k); }
    };
    if (document.queryCommandState('bold') !== c.b) document.execCommand('bold');
    if (document.queryCommandState('italic') !== c.i) document.execCommand('italic');
    ensure('underline', c.u && !c.deco, 'u');
    ensure('strikeThrough', c.s && !c.deco, 's, strike');
    ensure('superscript', c.sup, 'sup:not([class])');
    ensure('subscript', c.sub, 'sub:not([class])');
    const curBg = document.queryCommandValue('backColor');
    if (c.bg) document.execCommand('hiliteColor', false, c.bg);
    else if (curBg && !/rgba\(0, 0, 0, 0\)|transparent/.test(curBg)) document.execCommand('hiliteColor', false, 'transparent');
    document.execCommand('fontName', false, 'pofmark');
    root.querySelectorAll<HTMLElement>('[style*="pofmark"], font[face="pofmark"]').forEach((el0) => {
      let el = el0;
      if (el.tagName === 'FONT') { const span = document.createElement('span'); while (el.firstChild) span.appendChild(el.firstChild); el.replaceWith(span); el = span; }
      else el.style.fontFamily = '';
      stampChars(el, c);
    });
  };
  const applyPaint = (f: PaintFmt): boolean => {
    if (f.obj) return false;
    const s = window.getSelection();
    if (!s || !s.rangeCount) return false;
    const root = editorOf(s.anchorNode);
    if (!root) return false;
    const cells = selectedCells().filter((c) => root.contains(c));
    if (cells.length) { // bôi đen nhiều ô: định dạng ô + chữ + đoạn trong từng ô
      for (const c of cells) {
        if (f.cell) applyCellFmt(c, f.cell);
        const r = document.createRange(); r.selectNodeContents(c);
        const blocks = f.para ? blocksIn(r, c).filter((b) => c.contains(b)) : [];
        if (f.char && r.toString().trim()) { s.removeAllRanges(); s.addRange(r); applyChars(f.char); }
        if (f.para && blocks.length) applyParaFmt(blocks, f.para);
      }
      return true;
    }
    const blocks = f.para ? blocksIn(s.getRangeAt(0), root) : [];
    if (s.isCollapsed) {
      // bấm vào giữa một từ (như Word): áp dụng định dạng chữ cho cả từ đó
      const mod = (s as Selection & { modify?: (a: string, d: string, g: string) => void }).modify;
      if (mod) { mod.call(s, 'move', 'backward', 'word'); mod.call(s, 'extend', 'forward', 'word'); }
    }
    let did = false;
    const hasText = !s.isCollapsed && !!s.toString().trim();
    // định dạng đoạn trước (đổi thẻ/đưa vào danh sách), rồi mới định dạng chữ – chỉ ghi phần khác với kiểu đoạn mới
    const keep = hasText ? textBounds(s.getRangeAt(0)) : null;
    if (f.para && blocks.length) {
      const out = applyParaFmt(blocks, f.para);
      did = true;
      const last = out[out.length - 1];
      const r = keep && keep.every((x) => x[0].isConnected) ? document.createRange() : null;
      if (r && keep) { r.setStart(keep[0][0], keep[0][1]); r.setEnd(keep[1][0], keep[1][1]); }
      else if (last?.isConnected) { const x = document.createRange(); x.selectNodeContents(last); x.collapse(false); s.removeAllRanges(); s.addRange(x); }
      if (r) { s.removeAllRanges(); s.addRange(r); }
    }
    if (f.char && hasText && !s.isCollapsed) { applyChars(f.char); did = true; }
    return did;
  };
  useEffect(() => {
    if (!painter) return;
    const up = (e: MouseEvent) => {
      if (painter.obj || !editorOf(e.target as Node) || objOf(e.target)) return;
      setTimeout(() => {
        const s = window.getSelection();
        if (!s || !editorOf(s.anchorNode)) return;
        if (!applyPaint(painter)) return;
        if (!painter.sticky) setPainter(null);
        afterChange(); refresh();
      }, 0);
    };
    // như Word: Esc hoặc nhấn phím bất kỳ (trừ phím bổ trợ) → tắt chép định dạng
    const key = (e: KeyboardEvent) => {
      if (['Shift', 'Control', 'Alt', 'Meta', 'CapsLock', 'Fn', 'AltGraph'].includes(e.key)) return;
      if (e.key === 'Escape') e.preventDefault();
      setPainter(null);
      notify('Đã tắt chép định dạng.');
    };
    document.addEventListener('mouseup', up);
    window.addEventListener('keydown', key, true);
    return () => { document.removeEventListener('mouseup', up); window.removeEventListener('keydown', key, true); };
  }, [painter, refresh]); // eslint-disable-line react-hooks/exhaustive-deps
  // chép định dạng hình: bấm chọn hình khác → áp dụng
  useEffect(() => {
    const o = painter?.obj;
    if (!o || !selObjs.length || selObjs.includes(o.src)) return;
    selObjs.forEach((el) => applyObjFmt(el, o));
    if (!painter.sticky) setPainter(null);
    objChanged();
  }, [selObjs]); // eslint-disable-line react-hooks/exhaustive-deps

  /** Các khối đoạn văn trong vùng chọn */
  /** như selBlocks nhưng kể cả mục cấp con của danh sách đang chọn: mỗi mục là một đoạn riêng, có căn lề, giãn dòng, kiểu riêng nên lệnh
   *  phải đặt lên từng mục, đặt ở mục cha thì mục con tự ghi sẵn căn lề sẽ không đổi (W168) */
  const selParas = (): HTMLElement[] => {
    const bs = selBlocks(), s = window.getSelection(), r = !selCells().length && s?.rangeCount ? s.getRangeAt(0) : null;
    return bs.flatMap((b) => (b.tagName === 'LI' ? [b, ...Array.from(b.querySelectorAll<HTMLElement>('li')).filter((x) => (!r || r.intersectsNode(x)) && !bs.includes(x) && !x.closest('.pg-gap'))] : [b]));
  };
  const selBlocks = (): HTMLElement[] => {
    const cells = selCells();
    if (cells.length) {
      const bs = cells.flatMap((c) => Array.from(c.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li,blockquote')).filter((b) => !b.closest('.pg-gap')));
      return bs.filter((b, i) => bs.indexOf(b) === i && !(bs[i + 1] && b !== bs[i + 1] && b.contains(bs[i + 1])));
    }
    restore();
    const s = window.getSelection();
    if (!s || !s.rangeCount) return [];
    const r = s.getRangeAt(0);
    const root = editorOf(r.startContainer);
    if (!root) return [];
    const all = Array.from(root.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li,blockquote'));
    // mục danh sách chỉ bị chạm vì chứa danh sách con đang chọn (không chạm chữ của chính nó) thì không tính
    const subOnly = (b: HTMLElement) => b.tagName === 'LI' && !!b.querySelector('ul, ol') && !Array.from(b.childNodes).some((k) => !/^(UL|OL)$/.test(k.nodeName) && r.intersectsNode(k));
    const hit = all.filter((b) => r.intersectsNode(b) && !subOnly(b));
    if (hit.length) { // bỏ khối nằm trong khối khác cũng được chọn (tra theo thẻ cha: Ctrl+A ở tài liệu vài trăm trang có hàng nghìn khối)
      const set = new Set<Node>(hit);
      return hit.filter((b) => { for (let e: Node | null = b.parentNode; e && e !== root; e = e.parentNode) if (set.has(e)) return false; return true; });
    }
    const el = (r.startContainer.nodeType === 1 ? r.startContainer : r.startContainer.parentElement) as HTMLElement;
    const b = el.closest<HTMLElement>('p,h1,h2,h3,h4,li');
    return b ? [b] : [];
  };
  /** Tô nền như Word: các ô đang chọn (hoặc ô có con trỏ, ô bôi đen trọn chữ, các hàng nằm trong vùng bôi đen đi qua bảng) → tô cả ô;
   *  bôi đen một phần chữ trong ô, hoặc ngoài bảng → tô nền đoạn. onlyCells: nút Tô nền ô ở tab Thiết kế bảng */
  const shade = (color: string, onlyCells = false) => () => {
    let cells = selCells();
    const bs: HTMLElement[] = [];
    if (!cells.length) {
      restore();
      const s = window.getSelection();
      const r = s?.rangeCount && editorOf(s.anchorNode) ? s.getRangeAt(0) : null;
      const cc = r ? curCell() : null;
      const oneCell = !!cc && cc.contains(r!.endContainer);
      if (oneCell && (onlyCells || r!.collapsed || !s!.toString().trim() || s!.toString().replace(/\s+/g, '') === (cc!.innerText ?? '').replace(/\s+/g, ''))) cells = [cc!];
      else if (!oneCell && bodyRef.current) {
        syncRowSel(bodyRef.current);
        cells = rowSelCells(bodyRef.current);
        if (!onlyCells) bs.push(...selBlocks().filter((b) => !cells.some((c) => c.contains(b))));
      } else bs.push(...selBlocks());
    }
    if (!cells.length && !bs.length) return notify(onlyCells ? 'Đặt con trỏ trong bảng.' : 'Đặt con trỏ vào đoạn văn.');
    cells.forEach((c) => { c.style.background = ''; });
    const bare = color ? [] : cells.map((c) => getComputedStyle(c).backgroundColor === 'rgba(0, 0, 0, 0)'); // đọc hết rồi mới ghi
    cells.forEach((c, i) => {
      c.style.backgroundColor = color || (bare[i] ? '' : 'transparent');
      // nền riêng của đoạn trong ô (tô trước đó) che màu ô → bỏ
      c.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li').forEach((b) => { if (b.closest('td,th') === c && b.style.backgroundColor) { b.style.background = ''; b.style.backgroundColor = ''; } });
    });
    bs.forEach((b) => { b.style.background = color; });
    repeatRef.current = shade(color, onlyCells);
    afterChange();
  };
  const blockStyle = (css: Partial<CSSStyleDeclaration>) => () => {
    wrapBareCells();
    const bs = css.marginLeft !== undefined ? selBlocks() : selParas(); // thụt trái của mục cha đã kéo theo mục con
    if (!bs.length) return notify('Đặt con trỏ vào đoạn văn.');
    bs.forEach((b) => { if (css.marginTop !== undefined && b.dataset.push !== undefined) { delete b.dataset.push; delete b.dataset.omt; } Object.assign(b.style, css); if (css.marginLeft !== undefined && borderOut(b, 'left')) setIndent(b, 'left', parseFloat(getComputedStyle(b).marginLeft) || 0); });
    repeatRef.current = blockStyle(css);
    afterChange();
  };

  /* ---------- định dạng ký tự/đoạn kiểu Word: phím tắt, Tăng/Giảm cỡ chữ, thụt lề (writer/charfmt.ts) ---------- */
  /** F4: lặp lại lệnh định dạng vừa dùng */
  const repeatRef = useRef<(() => void) | null>(null);
  const caretEl = (s: Selection) => ((s.anchorNode?.nodeType === 1 ? s.anchorNode : s.anchorNode?.parentElement) ?? bodyRef.current) as HTMLElement;
  /** Áp định dạng ký tự: vùng chọn → bọc từng khúc chữ; con trỏ trong từ → cả từ (giữ chỗ con trỏ); con trỏ ngoài từ → chữ gõ tiếp theo */
  const charCmd = (apply: (els: HTMLElement[]) => void, typing?: (s: Selection) => void) => {
    let did = false;
    const cells = selCells();
    if (cells.length) { // các ô đang chọn: gom chữ của mọi ô rồi áp một lần (bật/tắt theo cả vùng)
      const els: HTMLElement[] = [];
      cellRuns(cells).forEach((r) => els.push(...wrapText(r)));
      if (els.length) { apply(els); refresh(); afterChange(); }
      return;
    }
    forRanges(() => {
      restore();
      const s = window.getSelection();
      if (!s?.rangeCount || !editorOf(s.anchorNode)) return;
      let k = -1;
      if (s.isCollapsed) {
        k = expandToWord(s);
        if (k < 0) { if (typing) { typing(s); did = true; } return; }
      }
      const els = wrapText(s.getRangeAt(0));
      if (!els.length) return;
      apply(els);
      did = true;
      if (k >= 0) caretIn(els, k); else selectEls(els);
    });
    if (did) { refresh(); afterChange(); }
  };
  const remember = (run: () => void) => { repeatRef.current = run; run(); };
  const ptOf = (el: HTMLElement) => pxToPt(parseFloat(getComputedStyle(el).fontSize) || 16);
  const sizeBy = (f: (pt: number) => number) => remember(() => charCmd(
    (els) => { const v = els.map((e) => f(ptOf(e))); els.forEach((e, i) => { e.style.fontSize = v[i] + 'pt'; }); if (els.length) { const r = document.createRange(); r.setStartBefore(els[0]); r.setEndAfter(els[els.length - 1]); syncNumMark(r, ['font-size']); } },
    (s) => { typingSpan(s, { fontSize: f(ptOf(caretEl(s))) + 'pt' }); },
  ));
  const growFont = (dir: 1 | -1) => sizeBy((pt) => nextFontSize(pt, dir));
  const bumpFont = (d: number) => sizeBy((pt) => Math.max(1, Math.min(1638, pt + d)));
  const toggleChar = (isOn: (el: HTMLElement) => boolean, set: (els: HTMLElement[], on: boolean) => void) => remember(() => charCmd(
    (els) => { const on = !isOn(els[0]); set(els, on); },
    (s) => { const on = !isOn(caretEl(s)); const sp = typingSpan(s, {}); if (sp) set([sp], on); },
  ));
  const toggleAllCaps = () => toggleChar((e) => getComputedStyle(e).textTransform === 'uppercase', (e, on) => {
    setCss(e, 'text-transform', on ? 'uppercase' : 'none');
    if (on) setCss(e, 'font-variant', 'normal', (cs) => cs.fontVariantCaps);
  });
  const toggleSmallCaps = () => toggleChar((e) => getComputedStyle(e).fontVariantCaps === 'small-caps', (e, on) => {
    setCss(e, 'font-variant', on ? 'small-caps' : 'normal', (cs) => cs.fontVariantCaps);
    if (on) setCss(e, 'text-transform', 'none');
  });
  const setUnderline = (els: HTMLElement[], on: boolean, style: 'double' | 'solid', words: boolean) => { const st = els.map((e) => getComputedStyle(e).textDecorationLine.includes('line-through')); els.forEach((e, i) => setUnderline1(e, on, style, words, st[i])); };
  const setUnderline1 = (e: HTMLElement, on: boolean, style: 'double' | 'solid', words: boolean, strike: boolean) => {
    e.classList.toggle('ulw', on && words);
    if (on) { e.style.textDecorationLine = strike ? 'underline line-through' : 'underline'; if (style === 'double') e.style.textDecorationStyle = 'double'; else e.style.removeProperty('text-decoration-style'); }
    else { e.style.textDecorationLine = strike ? 'line-through' : 'none'; e.style.removeProperty('text-decoration-style'); }
    if (!e.className) e.removeAttribute('class');
  };
  const toggleDblUnderline = () => toggleChar((e) => { const u = underlineOf(e); return u.on && u.style === 'double'; }, (e, on) => setUnderline(e, on, 'double', false));
  const toggleWordUnderline = () => toggleChar((e) => underlineOf(e).words, (e, on) => setUnderline(e, on, 'solid', true));
  const toggleHidden = () => toggleChar((e) => !!e.closest('.hid'), (els, on) => els.forEach((e) => { e.classList.toggle('hid', on); if (!e.className) e.removeAttribute('class'); }));
  /** Ctrl+Space: bỏ định dạng ký tự trực tiếp (chữ về theo kiểu đoạn) */
  const clearCharFmt = () => remember(() => {
    forRanges(() => {
      restore();
      const s = window.getSelection();
      if (!s?.rangeCount || !editorOf(s.anchorNode)) return;
      const k = s.isCollapsed ? expandToWord(s) : -1;
      if (s.isCollapsed) return;
      fastRun('removeFormat');
      if (k >= 0) { s.collapseToStart(); for (let i = 0; i < k; i++) (s as Selection & { modify: (a: string, d: string, g: string) => void }).modify('move', 'forward', 'character'); }
    });
    refresh(); afterChange();
  });
  const paraCmd = (fn: (b: HTMLElement) => void) => parasCmd(() => selParas().forEach(fn));
  const parasCmd = (fn: (bs: HTMLElement[]) => void) => remember(() => {
    wrapBareCells();
    const bs = selBlocks();
    if (!bs.length) { notify('Đặt con trỏ vào đoạn văn.'); return; }
    fn(bs); refresh(); afterChange();
  });
  /** Tăng/Giảm thụt lề như Word: đoạn thường dời lề trái theo điểm dừng tab 1,27 cm; mục danh sách đổi cấp */
  /** Tăng/Giảm cấp các đoạn đánh số theo kiểu đang chọn (Word: Tăng/Giảm thụt lề, Tab/Shift+Tab ở đầu đoạn danh sách) */
  const snLevel = (dir: 1 | -1): boolean => {
    restore();
    const all = selBlocks();
    const bs = all.filter((b) => styleNumOf(b, allStRef.current));
    if (!bs.length || bs.length !== all.length) return false;
    let ch = false;
    bs.forEach((b) => { if (setStyleNumLevel(b, allStRef.current, styleNumOf(b, allStRef.current)!.lvl + dir)) ch = true; });
    if (ch) { relayoutRef.current(); afterChange(); }
    return true;
  };
  const indentPara = (dir: 1 | -1) => {
    if (snLevel(dir)) return;
    if (selBlocks().some((b) => b.tagName === 'LI')) { exec(dir > 0 ? 'indent' : 'outdent')(); return; }
    parasCmd((bs) => shiftIndents(bs, dir));
  };
  /** Alt+Shift+↑/↓: đưa đoạn đang chọn lên/xuống; trong bảng: đưa hàng lên/xuống */
  const moveParas = (dir: -1 | 1) => {
    restore();
    const cell = curCell();
    if (cell && !selectedCells().length) {
      const tr = cell.parentElement as HTMLElement;
      if (moveUnits([tr], dir)) afterChange();
      return;
    }
    const bs = selBlocks();
    if (!bs.length) return;
    const root = editorOf(bs[0]);
    const par = bs[0].parentElement;
    const units = bs.every((b) => b.parentElement === par) ? bs : [...new Set(bs.map((b) => { let x: HTMLElement = b; while (x.parentElement && x.parentElement !== root) x = x.parentElement; return x; }))];
    if (moveUnits(units, dir)) { refresh(); afterChange(); }
  };
  /** Alt+Shift+←/→: nâng/hạ cấp đề mục (Đề mục 1…9); mục danh sách đổi cấp */
  const outlineLevel = (dir: -1 | 1) => {
    const bs = selBlocks();
    if (!bs.length) return;
    if (bs.some((b) => b.tagName === 'LI')) { exec(dir > 0 ? 'indent' : 'outdent')(); return; }
    if (snLevel(dir < 0 ? -1 : 1)) return;
    const b0 = bs[0];
    const lvl = b0.matches(HEAD_QUERY) ? headLevelOf(b0) : 0;
    let to = 0;
    if (lvl) to = Math.max(1, Math.min(9, lvl + dir));
    else if (dir < 0) { // đoạn thường → đề mục cùng cấp với đề mục đứng trước
      const heads = Array.from(bodyRef.current?.querySelectorAll<HTMLElement>(HEAD_QUERY) ?? []).filter((h) => h.compareDocumentPosition(b0) & Node.DOCUMENT_POSITION_FOLLOWING);
      to = heads.length ? headLevelOf(heads[heads.length - 1]) : 1;
    }
    if (!to || to === lvl) return;
    applyStyleId('Heading' + to);
  };
  /** Chèn ký tự tại con trỏ bằng DOM (execCommand đổi dấu cách không ngắt thành dấu cách thường); theo dõi thay đổi → bọc ins */
  const insertText = (t: string, html?: string) => {
    // html: thẻ cùng dòng thay cho ký tự vừa chèn (ký hiệu của phông Wingdings… – insertHTML của trình duyệt đẩy thẻ này ra ngoài đoạn)
    const swap = () => {
      const s = window.getSelection(), n = s?.anchorNode, o = s?.anchorOffset ?? 0; if (!html || !s || n?.nodeType !== 3 || (n as Text).data.slice(o - t.length, o) !== t) return;
      const x = (n as Text).splitText(o - t.length); x.splitText(t.length); const b = document.createElement('span'); b.innerHTML = html; const el = b.firstElementChild!; x.replaceWith(el); caretAfter(el as HTMLElement);
    };
    restore();
    const s = window.getSelection();
    if (!s?.rangeCount || !editorOf(s.anchorNode)) return;
    const r = s.getRangeAt(0);
    if (track) { trackText(t, editorOf(s.anchorNode) as HTMLElement, who()); swap(); afterChange(); return; }
    if (!r.collapsed) r.deleteContents();
    if (r.startContainer.nodeType === 3) {
      const n = r.startContainer as Text, o = r.startOffset;
      n.insertData(o, t); r.setStart(n, o + t.length);
    } else { const tn = document.createTextNode(t); r.insertNode(tn); r.setStart(tn, t.length); }
    r.collapse(true); s.removeAllRanges(); s.addRange(r); swap();
    afterChange();
  };

  /* ---------- ngắt trang / section / cột ---------- */
  /** dấu ngắt trang/cột đứng ngay trước đoạn có con trỏ ở đầu đoạn (để Backspace xóa như Word) */
  const breakBeforeCaret = (ed: HTMLElement): HTMLElement | null => {
    const s = window.getSelection(); if (!s?.rangeCount || !s.isCollapsed || !ed.contains(s.anchorNode)) return null;
    let b: Node | null = s.anchorNode;
    while (b && b.parentNode !== ed && !(b.parentNode as HTMLElement | null)?.classList?.contains('cols')) b = b.parentNode;
    if (!b || b.nodeType !== 1) return null;
    const prev = (b as HTMLElement).previousElementSibling as HTMLElement | null;
    if (!prev?.classList.contains('brk') || !['page', 'col'].includes(prev.dataset.brk ?? '')) return null;
    const pre = document.createRange(); pre.setStart(b, 0); pre.setEnd(s.anchorNode!, s.anchorOffset);
    const f = pre.cloneContents();
    return (f.textContent ?? '').replace(/\u200B/g, '') || f.querySelector('img, table, .kobj, .eq, .tabst') ? null : prev;
  };
  const doBreak = (kind: string) => () => {
    restore();
    const ed = editorOf(window.getSelection()?.anchorNode ?? null);
    if (!ed || ed !== bodyRef.current) return notify('Đặt con trỏ trong phần nội dung để chèn ngắt.');
    if (kind === 'wrap') {
      insertHtmlCmd('<br class="brk-wrap" style="clear:both">');
    } else if (kind === 'col' && !(window.getSelection()?.anchorNode?.parentElement?.closest('.cols'))) {
      notify('Ngắt cột dùng trong vùng nhiều cột. Hãy chọn đoạn văn rồi vào Bố cục › Cột trước.');
      return;
    } else {
      const brk = insertBreak(ed, kind);
      if (brk && kind.startsWith('sec')) initSecBreak(brk);
    }
    afterChange();
  };
  /** Dấu ngắt section mới: phần trước giữ đầu/chân trang + số trang đang có; phần sau "Liên kết với trước" và đánh số tiếp (như Word, nhưng không tự đánh lại từ 1) */
  const initSecBreak = (brk: HTMLElement) => {
    const list = Array.from(bodyRef.current?.querySelectorAll<HTMLElement>(':scope > .brk[data-brk^="sec"]') ?? []);
    const idx = list.indexOf(brk);
    if (idx < 0) return;
    const s0 = Math.min(idx, lastSec);
    const old = secs[s0];
    writeSecData(brk, { hf: effHF(secs, s0), link: JSON.parse(JSON.stringify(old.link)), pn: { ...old.pn }, first: old.first });
    const cont: SecPn = { restart: false, start: 1, fmt: old.pn.fmt };
    const next = list[idx + 1];
    const pgb = next ? brkBorder(next) : bordersNow.current.body; // phần tách ra giữ viền trang của section cũ
    if (pgb && pgb.setting !== 'none') brk.dataset.pgb = JSON.stringify(pgb);
    if (next?.dataset.pg && !brk.dataset.pg) brk.dataset.pg = next.dataset.pg; // chèn giữa section có khổ giấy riêng: phần trước giữ khổ đó
    if (next) writeSecData(next, { hf: cloneHF(old.hf), link: linkAll(), pn: cont, first: old.first });
    else setSetup((x) => ({ ...x, hfLink: linkAll(), pnLast: cont }));
    syncBrkData();
  };
  /* ---------- khổ giấy, hướng, lề theo section (W29) và cho mọi trang dọc / mọi trang ngang (W30) ----------
     Như Word: tài liệu nhiều section thì lệnh Lề/Hướng/Khổ giấy tác động section chứa con trỏ; hộp Thiết lập trang chọn
     Áp dụng cho: Toàn bộ tài liệu / Section này / Từ điểm này trở đi (chèn ngắt section trang kế tiếp). Thêm (theo góp ý):
     Mọi trang dọc / Mọi trang ngang – đặt một lần cho mọi section cùng hướng giấy. Section cuối = thiết lập chung (setup);
     section trước mang khổ riêng trên dấu ngắt (data-pg) khi khác section cuối. */
  const secBrkEls = () => Array.from(bodyRef.current?.querySelectorAll<HTMLElement>(':scope > .brk[data-brk^="sec"]') ?? []);
  /** section chứa con trỏ (0 … số dấu ngắt section) */
  const caretSec = (): number => {
    const ed = bodyRef.current; if (!ed) return 0;
    const sel = window.getSelection();
    const n = sel?.rangeCount && ed.contains(sel.anchorNode) ? sel.anchorNode : savedRange.current && ed.contains(savedRange.current.startContainer) ? savedRange.current.startContainer : null;
    const brks = secBrkEls();
    if (!n) return Math.min(brks.length, secOfPage(Math.max(0, curPage - 1)));
    let b: Node | null = n; while (b && b.parentNode !== ed) b = b.parentNode;
    if (!b) return 0;
    return brks.filter((x) => x !== b && !!(x.compareDocumentPosition(b!) & Node.DOCUMENT_POSITION_FOLLOWING)).length;
  };
  const isLand = (g: SecGeo) => { const [w, h] = pageSize({ ...setup, ...g }); return w > h; };
  /** khổ của section i (dấu ngắt không mang khổ riêng = thiết lập chung) */
  const secGeoAt = (i: number): SecGeo => readSecGeo(secBrkEls()[i]) ?? geoOf(setup);
  /** đổi hướng giấy như Word: lề xoay theo trang (dọc → ngang: trên ← trái, dưới ← phải, trái ← dưới, phải ← trên) */
  const orientGeo = (g: SecGeo, land: boolean): SecGeo => {
    if (isLand(g) === land) return { ...g, landscape: land };
    const m = g.m;
    return { ...g, landscape: land, m: land ? { ...m, t: m.l, b: m.r, l: m.b, r: m.t } : { ...m, t: m.r, b: m.l, l: m.t, r: m.b } };
  };
  type GeoScope = 'all' | 'sec' | 'fwd' | 'portrait' | 'landscape';
  const applyGeo = (f: (g: SecGeo) => SecGeo, scope: GeoScope, extra?: Partial<PageSetup>) => {
    const ed = bodyRef.current; if (!ed) return;
    const base = geoOf(setup);
    let brks = secBrkEls();
    let cur = caretSec();
    if (scope === 'fwd') {
      restore();
      const sel = window.getSelection();
      if (!sel?.rangeCount || !ed.contains(sel.anchorNode)) { notify('Đặt con trỏ trong phần nội dung tại chỗ bắt đầu section mới.'); return; }
      const old = cur < brks.length ? readSecGeo(brks[cur]) ?? base : base;
      const brk = insertBreak(ed, 'sec-next');
      if (!brk) return;
      initSecBreak(brk);
      brk.setAttribute('data-pg', JSON.stringify(old)); // phần trước con trỏ giữ khổ cũ của section
      brks = secBrkEls(); cur = brks.indexOf(brk) + 1;
    }
    const n = brks.length;
    const geos = [...brks.map((b) => readSecGeo(b) ?? base), base];
    const hit = (j: number) => scope === 'all' || (scope === 'sec' ? j === cur : scope === 'fwd' ? j >= cur : scope === 'portrait' ? !isLand(geos[j]) : isLand(geos[j]));
    if (!geos.some((_g, j) => hit(j))) { notify(scope === 'landscape' ? 'Tài liệu chưa có trang ngang nào.' : 'Tài liệu chưa có trang dọc nào.'); return; }
    const next = geos.map((g, j) => (hit(j) ? geoOf(f(g)) : g));
    const nb = next[n];
    brks.forEach((b, j) => { if (geoKeyOf(next[j]) === geoKeyOf(nb)) b.removeAttribute('data-pg'); else b.setAttribute('data-pg', JSON.stringify(next[j])); });
    setSetup((x) => ({ ...x, ...extra, ...nb }));
    dirtyRef.current.all = true;
    afterChange();
  };
  /** lệnh trên Ribbon (Lề, Hướng, Khổ giấy): section chứa con trỏ – tài liệu một section thì cả tài liệu */
  const geoCmd = (f: (g: SecGeo) => SecGeo) => () => applyGeo(f, secBrkEls().length ? 'sec' : 'all');
  const curGeo = (): SecGeo => secGeoAt(caretSec());
  const applyCols = (n: number, rule?: boolean) => () => {
    restore();
    const s = window.getSelection();
    const ed = bodyRef.current!;
    if (!s || !s.rangeCount || !ed.contains(s.anchorNode)) return notify('Chọn đoạn văn cần chia cột.');
    const anchorEl = (s.anchorNode!.nodeType === 1 ? s.anchorNode : s.anchorNode!.parentElement) as HTMLElement;
    const existing = anchorEl.closest<HTMLElement>('.cols');
    if (existing) {
      if (n === 1) existing.replaceWith(...Array.from(existing.childNodes));
      else {
        existing.style.columnCount = String(n);
        if (rule !== undefined) existing.style.columnRule = rule ? '1px solid #000000' : '';
      }
      return afterChange();
    }
    if (n === 1) return;
    const r = s.getRangeAt(0);
    const tops = Array.from(ed.children).filter((c) => r.intersectsNode(c) && !c.classList.contains('brk')) as HTMLElement[];
    if (!tops.length) return;
    const box = document.createElement('div');
    box.className = 'cols';
    box.style.columnCount = String(n);
    if (rule) box.style.columnRule = '1px solid #000000';
    ed.insertBefore(box, tops[0]);
    tops.forEach((t) => box.appendChild(t));
    // vùng nhiều cột là một section riêng: thêm ngắt section Liên tục ở phía nào chưa có
    const cont = (before: Element | null) => { const b = document.createElement('div'); b.className = 'brk'; b.dataset.brk = 'sec-cont'; b.contentEditable = 'false'; b.innerHTML = `<span>${brkLabel('sec-cont')}</span>`; ed.insertBefore(b, before); initSecBreak(b); };
    const real = (e: Element | null) => !!e && !e.matches('.footnotes, .obj-layer');
    if (!real(box.nextElementSibling)) { const p = document.createElement('p'); p.innerHTML = '<br>'; box.after(p); }
    if (!box.nextElementSibling!.matches('.brk[data-brk^="sec"]')) cont(box.nextElementSibling);
    if (real(box.previousElementSibling) && !box.previousElementSibling!.matches('.brk[data-brk^="sec"]')) cont(box); // sau cùng: initSecBreak tra section theo danh sách trước khi chèn
    notify(`Đã chia ${n} cột cho văn bản đã chọn (tạo section liên tục trước và sau).`);
    afterChange();
  };

  /* ---------- bảng ---------- */
  const curCell = () => {
    const s = window.getSelection();
    const el = (s?.anchorNode?.nodeType === 1 ? s.anchorNode : s?.anchorNode?.parentElement) as HTMLElement | undefined;
    return el?.closest('td,th') as HTMLTableCellElement | null;
  };
  const isHdrRow = (r: HTMLTableRowElement) => r.parentElement?.tagName === 'THEAD' || (r.cells.length > 0 && Array.from(r.cells).every((x) => x.dataset.hdr === '1'));
  const openTableProps = (tab: TPTab = 'table', cellArg?: HTMLTableCellElement | null) => () => {
    const selC = selectedCells();
    if (!cellArg && !selC.length) restore();
    const c = cellArg ?? selC[0] ?? curCell();
    if (!c) return notify('Đặt con trỏ trong bảng.');
    setTprops({ t: c.closest('table')!, cells: selC.length > 1 ? selC : [c], tab });
  };
  /** hộp Viền và tô nền: bảng, ô, đoạn văn đang chọn (thẻ Viền, Tô nền) và viền trang */
  const openBorders = (tab: BorderTab = 'obj', cellArg?: HTMLTableCellElement | null) => () => {
    const selC = selectedCells();
    if (!cellArg && !selC.length) restore();
    const c = cellArg ?? selC[0] ?? curCell(), cells = selC.length > 1 ? selC : c ? [c] : [];
    const paras = cells.length > 1 ? cells.flatMap((x) => [...x.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li')].filter((b) => b.closest('td,th') === x)) : selBlocks();
    setBdlg({ tab, obj: c || paras.length ? { table: (c?.closest('table') as HTMLTableElement) ?? null, cells, paras } : null });
  };
  const tableAction = (kind: string, cellArg?: HTMLTableCellElement | null) => () => {
    const selC = selectedCells();
    if (!cellArg && !selC.length) restore();
    const c = cellArg ?? selC[0] ?? curCell();
    if (!c) return notify('Đặt con trỏ trong bảng.');
    const t = c.closest('table')!;
    const cells = selC.length ? selC : [c];
    const rows0 = rowsOf(t), rIdx = cells.map((x) => rows0.indexOf(x.parentElement as HTMLTableRowElement)).filter((i) => i >= 0); // không dùng rowIndex: số đó đếm cả hàng khoảng sang trang, lệnh rơi xuống hàng dưới (W165)
    const cStart = cells.map(colIndex);
    const cEnd = cells.map((x) => colIndex(x) + (x.colSpan || 1) - 1);
    const range = (a: number, b: number) => Array.from({ length: b - a + 1 }, (_, k) => a + k);
    switch (kind) {
      case 'rowAbove': insertRowAt(t, Math.min(...rIdx), Math.min(...rIdx)); break;
      case 'rowBelow': insertRowAt(t, Math.max(...rIdx) + 1, Math.max(...rIdx)); break;
      case 'colLeft': insertColAt(t, Math.min(...cStart), Math.min(...cStart)); break;
      case 'colRight': insertColAt(t, Math.max(...cEnd) + 1, Math.max(...cEnd)); break;
      case 'delRow': if (trackRef.current) trackRows(rows0.filter((_, i) => rIdx.includes(i)), editorOf(t) as HTMLElement, whoRef.current()); else deleteRows(t, rIdx); break;
      case 'delCol': deleteCols(t, range(Math.min(...cStart), Math.max(...cEnd))); break;
      case 'delTable': if (trackRef.current) trackRows(rowsOf(t), editorOf(t) as HTMLElement, whoRef.current()); else t.remove(); break;
      case 'clear': wipeCells(cells); break;
      case 'selCell': markCells([c]); return;
      case 'selRow': selectRow(t, Math.min(...rIdx), Math.max(...rIdx)); return;
      case 'selCol': selectCol(t, Math.min(...cStart), Math.max(...cEnd)); return;
      case 'selTable': selectTable(t); return;
      case 'merge': if (!mergeCells(selC)) return notify('Chọn từ 2 ô liền nhau trở lên (rê mép trên cột hoặc mép trái hàng, hoặc giữ Shift).'); break;
      case 'split': setSplitDlg(cells.filter((x) => x.closest('table') === t)); return;
      case 'dist': distributeCols(t); break;
      case 'fit': autofit(t); break;
      case 'repeat': { // Lặp lại hàng tiêu đề như Word: các hàng từ đầu bảng tới hàng đang chọn lặp ở đầu mỗi trang bảng chạy tiếp (w:tblHeader)
        const rows = rowsOf(t); const rs = cells.map((x) => rows.indexOf(x.parentElement as HTMLTableRowElement)).filter((i) => i >= 0);
        if (!rs.length) return;
        const on = !rs.every((i) => isHdrRow(rows[i]));
        // ô tiêu đề gộp dọc kéo xuống hàng dưới: phần tiêu đề phải gồm hết các hàng ô đó chiếm
        let last = Math.max(...rs); for (let i = 0; i <= last && i < rows.length; i++) for (const x of Array.from(rows[i].cells)) last = Math.min(rows.length - 1, Math.max(last, i + x.rowSpan - 1));
        if (on) { for (let i = 0; i <= last; i++) Array.from(rows[i].cells).forEach((x) => (x.dataset.hdr = '1')); notify(`Lặp lại hàng tiêu đề: ${last ? `hàng 1–${last + 1}` : 'hàng đầu'} hiện lại ở đầu mỗi trang khi bảng chạy sang trang sau.`); }
        else { for (let i = Math.min(...rs); i < rows.length; i++) Array.from(rows[i].cells).forEach((x) => delete x.dataset.hdr); notify('Đã bỏ lặp lại hàng tiêu đề.'); }
        t.classList.remove('rep-head');
        break;
      }
      case 'nosplit': { // Thuộc tính bảng › Hàng › Cho phép hàng ngắt qua trang (w:cantSplit)
        const rows = Array.from(new Set(cells.map((x) => x.parentElement as HTMLTableRowElement)));
        const allow = rows.every((r) => r.dataset.nosplit === '1');
        rows.forEach((r) => { if (allow) delete r.dataset.nosplit; else r.dataset.nosplit = '1'; });
        notify(allow ? 'Cho phép hàng ngắt qua trang: Bật – chữ trong hàng chạy tiếp sang trang sau.' : 'Cho phép hàng ngắt qua trang: Tắt – cả hàng sang trang sau khi không vừa.');
        break;
      }
    }
    clearCellSel();
    // như Word: xóa hàng (cột) xong con trỏ nằm ở hàng (cột) vừa thế chỗ, bấm Xóa tiếp thì xóa đúng hàng đó; không để vùng chọn rơi ra ngoài ô (W165)
    if ((kind === 'delRow' || kind === 'delCol') && !trackRef.current && t.isConnected) {
      const { grid } = gridOf(t), line = grid[Math.min(Math.min(...rIdx), grid.length - 1)] ?? [], to = line[Math.min(selC.length && kind === 'delRow' ? 0 : Math.min(...cStart), line.length - 1)];
      if (to) { const r = document.createRange(); r.selectNodeContents(to.querySelector('p, h1, h2, h3, h4, h5, h6, li') ?? to); r.collapse(true); editorOf(t)?.focus({ preventScroll: true }); const q = window.getSelection(); q?.removeAllRanges(); q?.addRange(r); }
    }
    afterChange();
  };
  const [splitDlg, setSplitDlg] = useState<HTMLTableCellElement[] | null>(null);
  const doSplit = (cells: HTMLTableCellElement[], cols: number, rows: number, merge: boolean) => {
    setSplitDlg(null); if (!cells[0]?.isConnected) return;
    const out = splitCells(cells, cols, rows, merge); clearCellSel(); afterChange();
    const at = out[0]; if (!at?.isConnected) return; // con trỏ ở ô đầu, gõ tiếp được ngay
    const r = document.createRange(); r.selectNodeContents(at.querySelector('p, h1, h2, h3, h4, h5, h6, li') ?? at); r.collapse(false);
    editorOf(at.closest('table')!)?.focus({ preventScroll: true }); const s = window.getSelection(); s?.removeAllRanges(); s?.addRange(r);
  };
  const tableStyle = (look: TableLook) => () => {
    restore();
    const t = (selectedCells()[0] ?? curCell())?.closest('table');
    if (t) oneChange(() => tableLook(t as HTMLTableElement, look));
  };

  /* ---------- Chuyển văn bản thành bảng / bảng thành văn bản (như Word) ---------- */
  const [t2t, setT2t] = useState<HTMLElement[] | null>(null);
  const [t2x, setT2x] = useState<HTMLTableElement | null>(null);
  const openTextToTable = () => {
    restore();
    const s = window.getSelection();
    const at = s?.anchorNode ? ((s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentElement) as HTMLElement | null) : null;
    if (!at || !editorOf(at)) return notify('Chọn các đoạn văn cần chuyển thành bảng (chữ cách nhau bằng tab, dấu phẩy hoặc mỗi đoạn một ô).');
    const sr = s!.rangeCount ? s!.getRangeAt(0) : null;
    // như Word: bôi đen tới đầu đoạn sau (bấm ba lần, Shift+↓) thì đoạn sau không tính
    const endsAtStart = (b: HTMLElement) => { if (!sr || sr.collapsed) return false; const r = document.createRange(); r.setStart(b, 0); try { r.setEnd(sr.endContainer, sr.endOffset); } catch { return false; } return b.contains(sr.endContainer) && r.toString() === '' && !b.contains(sr.startContainer); };
    const bs = selBlocks().filter((b) => !b.closest('td,th') && !b.closest('.toc,.hf-box') && !endsAtStart(b));
    if (!bs.length) return notify(at.closest('td,th') ? 'Vùng chọn đang ở trong bảng. Dùng Bố cục bảng › Chuyển bảng thành văn bản.' : 'Chọn các đoạn văn cần chuyển thành bảng.');
    setT2t(bs);
  };
  const doTextToTable = (blocks: HTMLElement[], o: TextToTableOpts) => {
    setT2t(null);
    if (!blocks.every((b) => b.isConnected)) return notify('Văn bản đã thay đổi, hãy chọn lại.');
    const t = buildTable(blocks, o.sep, o.cols, o.fit);
    if (o.colCm) {
      t.querySelector(':scope > colgroup')?.remove();
      const cg = document.createElement('colgroup');
      for (let i = 0; i < o.cols; i++) { const c = document.createElement('col'); c.style.width = `${o.colCm}cm`; cg.appendChild(c); }
      t.prepend(cg); t.style.tableLayout = 'fixed'; t.style.width = `${o.colCm * o.cols}cm`;
    }
    replaceBlocks(blocks, t); wordTable(t, { equal: o.fit === 'fixed' && !o.colCm });
    window.getSelection()?.removeAllRanges();
    const c0 = t.rows[0]?.cells[0];
    if (c0) { const r = document.createRange(); r.selectNodeContents(c0); r.collapse(true); window.getSelection()?.addRange(r); savedRange.current = r.cloneRange(); }
    selectTable(t); // Word chọn cả bảng vừa tạo
    afterChange();
  };
  /* ---------- Trộn thư (tab Thư tín) như Word: Bắt đầu trộn thư → Chọn người nhận → Chèn trường → Xem trước → Hoàn tất ---------- */
  const [altDlg, setAltDlg] = useState<HTMLElement | null>(null);
  const [mm, setMm] = useState<MMState>(MM_EMPTY);
  type MMDlg = null | { k: 'table'; file: string; tables: { name: string; grid: string[][] }[] } | { k: 'newlist'; edit?: boolean } | { k: 'recip' } | { k: 'field' } | { k: 'greet' } | { k: 'addr' } | { k: 'find' } | { k: 'merge'; print: boolean };
  const [mmDlg, setMmDlg] = useState<MMDlg>(null);
  const [mmProg, setMmProg] = useState<{ label: string; done: number; total: number } | null>(null);
  const mmStop = useRef(false);
  const [printReq, setPrintReq] = useState(0);
  const mmRows = useMemo(() => activeRows(mm), [mm]);
  const mmRec = Math.min(mm.rec, Math.max(0, mmRows.length - 1));
  const mmOn = !!mm.data;
  // Xem trước kết quả: trường hiện giá trị người nhận đang xem; chạy lại sau mỗi lần sửa / Hoàn tác (bản chụp Hoàn tác luôn là «Tên»)
  useEffect(() => {
    const row = mm.preview && mm.data && mmRows.length ? mmRows[mmRec] : null;
    const a = applyPreview(bodyRef.current, mm.data, row), b = applyPreview(coverRef.current, mm.data, row);
    applyPreview(flowRef.current?.closest('.doc-zoom')?.querySelectorAll('.hf .mf').length ? flowRef.current.closest('.doc-zoom') : null, mm.data, row); // trường trong đầu/chân trang
    if (a || b) requestAnimationFrame(() => relayoutRef.current());
  }, [mm, mmRows, mmRec, changeTick, loadStamp, hf, pagesN]);
  const mmStart = (t: MMType | null) => {
    if (!t) { setMm(MM_EMPTY); notify('Đã trở lại tài liệu thường: bỏ liên kết danh sách người nhận (các trường trộn vẫn giữ trong tài liệu).'); return; }
    setMm((x) => ({ ...x, type: t }));
    notify(t === 'letters' ? 'Bắt đầu trộn thư: Thư (mỗi người nhận một thư). Tiếp theo: Chọn người nhận.' : 'Bắt đầu trộn thư: Thư mục (mọi người nhận nối liền trong một tài liệu). Tiếp theo: Chọn người nhận.');
  };
  const mmSetData = (d: MMData) => {
    setMm((x) => ({ ...x, type: x.type ?? 'letters', data: d, off: [], filter: [], sort: [], rec: 0 }));
    notify(`Đã chọn ${d.rows.length} người nhận từ ${d.table ? `${d.src} (trang ${d.table})` : d.src}. Tiếp theo: Chèn trường trộn.`);
  };
  const mmOpenList = async () => {
    const f = await openFile([FT.xlsx, FT.csv]); if (!f) return;
    try {
      if (/\.(csv|txt)$/i.test(f.name)) {
        const d = dataFromGrid(f.name, parseCsv(decodeText(f.data)), true);
        if (!d.rows.length) { notify(`${f.name} không có người nhận nào.`); return; }
        mmSetData(d); return;
      }
      const tables = (await xlsxTables(f.data)).filter((t) => t.grid.length);
      if (!tables.length) { notify(`${f.name} không có trang tính nào có dữ liệu.`); return; }
      setMmDlg({ k: 'table', file: f.name, tables });
    } catch (e) { notify(`Không đọc được ${f.name}: ${(e as Error).message}`); }
  };
  const mmPickTable = (i: number, header: boolean) => {
    const dl = mmDlg; if (dl?.k !== 'table') return;
    const t = dl.tables[i]; const d = dataFromGrid(dl.file, t.grid, header, t.name);
    setMmDlg(null);
    if (!d.rows.length) { notify(`Trang ${t.name} không có người nhận nào.`); return; }
    mmSetData(d);
  };
  const mmSaveCsv = async (d: { fields: string[]; rows: string[][] }) => {
    const ref = await saveFile(new TextEncoder().encode(toCsv(d)), 'Danh_sach_nguoi_nhan.csv', [FT.csv]);
    if (ref) notify(`Đã lưu danh sách người nhận: ${ref.name}`);
  };
  const mmNeed = (f: () => void) => () => { if (!mm.data) { notify('Hãy Chọn người nhận trước (Thư tín › Chọn người nhận).'); return; } f(); };
  /** Chèn trường trộn/khối địa chỉ/dòng chào bằng DOM tại con trỏ (execCommand insertHTML có <br> làm vỡ đoạn văn), con trỏ đặt sau phần chèn */
  const mmInsertHtml = (html: string) => {
    restore();
    const s = window.getSelection();
    if (!s?.rangeCount || !editorOf(s.anchorNode)) { notify('Hãy đặt con trỏ trong tài liệu ở chỗ cần chèn.'); return; }
    const r = s.getRangeAt(0);
    if (!r.collapsed) r.deleteContents();
    const frag = r.createContextualFragment(html);
    const last = frag.lastChild;
    r.insertNode(frag);
    if (last) { r.setStartAfter(last); r.collapse(true); s.removeAllRanges(); s.addRange(r); savedRange.current = r.cloneRange(); }
    afterChange();
  };
  const mmInsertField = (name: string) => mmInsertHtml(mfHtml(name));

  /* ---------- Phương trình (L8, như Word): khung span.eq, ô sửa tuyến tính, tab ngữ cảnh Phương trình ---------- */
  const [eqSel, setEqSel] = useState<HTMLElement | null>(null);
  const [eqSaveDlg, setEqSaveDlg] = useState<HTMLElement | null>(null);
  const [myEqs, setMyEqs] = useState<MyEq[]>(loadMyEqs);
  const eqApi = useRef<EqApi | null>(null);
  const eqStart = useRef('');
  const eqRelayout = useRef(0);
  const caretAfter = (el: Element) => {
    const s = window.getSelection(); if (!s) return;
    const r = document.createRange(); r.setStartAfter(el); r.collapse(true);
    s.removeAllRanges(); s.addRange(r); savedRange.current = r.cloneRange();
  };
  const openEq = (el: HTMLElement) => {
    if (eqSel === el) { eqApi.current?.focus(); return; }
    if (eqSel) closeEq('blur');
    el.classList.add('eq-on');
    eqStart.current = eqSigOf(el);
    setEqSel(el);
    setRequestTab({ id: 'eqtab', n: Date.now() });
  };
  const closeEq = (how: 'enter' | 'esc' | 'delete' | 'blur') => {
    const el = eqSel;
    setEqSel(null); eqApi.current = null;
    if (!el) return;
    el.classList.remove('eq-on');
    if (!el.isConnected) return;
    if (how === 'delete' || !(el.dataset.lin ?? '').trim()) {
      // phương trình trống khi thoát (hoặc Backspace khi trống) → gỡ khung như khi xóa hết trong Word
      const par = el.parentElement, prev = el.previousSibling;
      el.remove();
      if (par && !(par.textContent ?? '').trim() && !par.querySelector('img,.eq,.kobj,.chart,br')) par.innerHTML = '<br>';
      if (how !== 'blur' && par) { bodyRef.current?.focus(); const s = window.getSelection(); const r = document.createRange(); if (prev && prev.isConnected) r.setStartAfter(prev); else r.setStart(par, 0); r.collapse(true); s?.removeAllRanges(); s?.addRange(r); savedRange.current = r.cloneRange(); }
      afterChange(); return;
    }
    if (how !== 'blur') { bodyRef.current?.focus(); caretAfter(el); }
    if (eqSigOf(el) !== eqStart.current) afterChange();
  };
  const eqInput = (lin: string) => {
    const el = eqSel; if (!el) return;
    el.dataset.lin = lin; renderEq(el);
    window.clearTimeout(eqRelayout.current);
    eqRelayout.current = window.setTimeout(() => relayoutRef.current(), 300);
  };
  /** Chèn › Phương trình (Alt+=): đoạn trống → phương trình Hiển thị (riêng một dòng, căn giữa); giữa chữ → Cùng dòng */
  const insertEquation = (lin = '', forceDisp?: boolean) => {
    if (protect === 'readonly' || protect === 'comments') { notify('Tài liệu đang được bảo vệ, không chèn được phương trình.'); return; }
    if (eqSel) closeEq('blur');
    restore();
    const s = window.getSelection();
    if (!s?.rangeCount || !editorOf(s.anchorNode)) { notify('Hãy đặt con trỏ trong tài liệu ở chỗ cần chèn phương trình.'); return; }
    const r = s.getRangeAt(0);
    if (!r.collapsed) r.deleteContents();
    const at = r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement;
    const blk = at?.closest('p,h1,h2,h3,h4,h5,h6,li,td,th');
    const emptyPara = !!blk && !(blk.textContent ?? '').replace(/[\u200b\s]/g, '') && !blk.querySelector('img,.eq,.kobj,.chart,table');
    const disp = forceDisp ?? emptyPara;
    const tmp = document.createElement('span'); tmp.innerHTML = eqHtml(lin, disp);
    const el = tmp.firstElementChild as HTMLElement;
    if (emptyPara && blk) { blk.querySelectorAll('br').forEach((b) => b.remove()); blk.appendChild(el); } else r.insertNode(el);
    caretAfter(el);
    afterChange();
    openEq(el);
  };
  const eqIns = (text: string) => { if (eqApi.current) eqApi.current.insert(text); else insertEquation(text); };
  const eqTargets = (all: boolean) => (all ? Array.from(bodyRef.current?.querySelectorAll<HTMLElement>('.eq') ?? []) : eqSel ? [eqSel] : []);
  /** Chuyển đổi: Chuyên nghiệp (dạng dựng sẵn 2 chiều) ↔ Tuyến tính (một dòng chữ) như Word */
  const eqSetView = (view: 'pro' | 'lin', all = false, el?: HTMLElement) => {
    const list = el ? [el] : eqTargets(all);
    if (!list.length) return;
    list.forEach((x) => { if (view === 'lin') x.dataset.view = 'lin'; else delete x.dataset.view; renderEq(x); });
    afterChange();
  };
  /** Đổi thành Hiển thị (đưa phương trình ra một đoạn riêng) / Cùng dòng */
  const eqSetDisp = (el: HTMLElement, disp: boolean) => {
    if (disp) {
      const blk = el.closest('p,h1,h2,h3,h4,h5,h6,li');
      if (blk && blk.firstChild && blk.lastChild) {
        const has = (f: DocumentFragment) => !!(f.textContent ?? '').replace(/[\u200b\s]/g, '') || !!(f as unknown as Element).querySelector?.('img,.eq,.kobj,.chart');
        const rb = document.createRange(); rb.setStartBefore(blk.firstChild); rb.setEndBefore(el);
        const ra = document.createRange(); ra.setStartAfter(el); ra.setEndAfter(blk.lastChild);
        const fb = rb.extractContents(), fa = ra.extractContents();
        const mk = (f: DocumentFragment) => { const c = blk.cloneNode(false) as HTMLElement; c.removeAttribute('id'); c.appendChild(f); return c; };
        if (has(fb)) blk.before(mk(fb));
        if (has(fa)) blk.after(mk(fa));
      }
      el.classList.add('disp');
    } else { el.classList.remove('disp'); delete el.dataset.jc; }
    renderEq(el);
    afterChange();
  };
  const eqSetJc = (el: HTMLElement, jc: EqJc) => { if (jc === 'centerGroup') delete el.dataset.jc; else el.dataset.jc = jc; afterChange(); };
  const eqDelete = (el: HTMLElement) => { if (eqSel === el) { setEqSel(null); eqApi.current = null; } const par = el.parentElement; el.remove(); if (par && !(par.textContent ?? '').trim() && !par.querySelector('img,.eq,.kobj,.chart,br')) par.innerHTML = '<br>'; afterChange(); };
  const eqJcMenu = (el: HTMLElement): MenuItem[] => ([['centerGroup', 'Giữa theo nhóm'], ['center', 'Giữa'], ['left', 'Trái'], ['right', 'Phải']] as const).map(([k, l]) => ({ label: l, icon: lucideMenuIcon(k === 'left' ? AlignLeft : k === 'right' ? AlignRight : AlignCenter), checked: (el.dataset.jc ?? 'centerGroup') === k, disabled: !el.classList.contains('disp'), onClick: () => eqSetJc(el, k) }));
  /** menu Phương trình ▾ (Chèn và tab Phương trình): có sẵn, của tôi, chèn mới, lưu vùng chọn */
  const eqGallery = (): MenuItem[] => [
    { header: true, label: 'Có sẵn' },
    ...BUILTIN_EQ.map((q) => ({ label: q.name, preview: <MathPrev lin={q.lin} />, onClick: () => insertEquation(q.lin) })),
    ...(myEqs.length ? [{ header: true, label: 'Phương trình của tôi' } as MenuItem, ...myEqs.map((q, i) => ({ label: q.name, preview: <MathPrev lin={q.lin} disp={q.disp} />, onClick: () => insertEquation(q.lin, q.disp), ctx: () => [{ label: 'Chèn phương trình', onClick: () => insertEquation(q.lin, q.disp) }, { label: 'Xóa khỏi bộ sưu tập', icon: lucideMenuIcon(Trash2), onClick: () => { const v = myEqs.filter((_, k) => k !== i); setMyEqs(v); saveMyEqs(v); } }] }))] : []),
    { sep: true },
    { label: 'Chèn phương trình mới', icon: lucideMenuIcon(Sigma), shortcut: 'Alt+=', onClick: () => insertEquation() },
    { label: 'Lưu vùng chọn vào bộ sưu tập phương trình…', icon: lucideMenuIcon(Save), disabled: !eqSel, onClick: () => eqSel && setEqSaveDlg(eqSel) },
  ];
  /* ---------- Trích dẫn và Tài liệu tham khảo (L8, như Word: Tham chiếu › Trích dẫn và Thư mục) ---------- */
  const [bib, setBib] = useState<{ style: BibStyle; sources: BibSource[] }>({ style: 'APA', sources: [] });
  const bibRef = useRef(bib); bibRef.current = bib;
  const [bibMaster, setBibMaster] = useState<BibSource[]>(loadMaster);
  const [bibDlg, setBibDlg] = useState<null | { k: 'new' } | { k: 'ph' } | { k: 'mgr' } | { k: 'cite'; el: HTMLElement } | { k: 'src'; tag: string }>(null);
  const citeEls = () => [coverRef.current, bodyRef.current].flatMap((r) => Array.from(r?.querySelectorAll<HTMLElement>('.fld.cite[data-instr]') ?? []));
  const citedTags = () => citeEls().flatMap((e) => parseCite(e.dataset.instr ?? '').tags);
  /** cập nhật chữ mọi trích dẫn và danh mục theo nguồn + kiểu (Word cập nhật ngay khi đổi kiểu hoặc sửa nguồn) */
  const refreshBib = (b = bibRef.current, commit = true) => {
    const map = new Map(b.sources.map((x) => [x.tag, x]));
    const els = citeEls();
    const order = citeOrder(els.flatMap((e) => parseCite(e.dataset.instr ?? '').tags), b.sources);
    let changed = false;
    els.forEach((el) => { const t = citeText(parseCite(el.dataset.instr ?? ''), map, b.style, order); if (el.textContent !== t) { el.textContent = t; changed = true; } });
    bodyRef.current?.querySelectorAll<HTMLElement>('.biblio:not([data-static])').forEach((bl) => { const h = biblioHtml(bl.dataset.biblio ?? '', bibEntries(b.sources, b.style, order), b.style); if (bl.innerHTML !== h) { bl.innerHTML = h; changed = true; } });
    if (changed && commit) afterChange();
    return changed;
  };
  const setBibAll = (b: { style: BibStyle; sources: BibSource[] }) => { bibRef.current = b; setBib(b); refreshBib(b); bumpChange(); };
  /** Chèn trích dẫn tới nguồn có thẻ tag (trường CITATION) tại con trỏ */
  const insertCitation = (tag: string, b = bibRef.current) => {
    const r: CiteRef = { tags: [tag] };
    const order = citeOrder([...citedTags(), tag], b.sources);
    const t = citeText(r, new Map(b.sources.map((x) => [x.tag, x])), b.style, order);
    const esc = (x: string) => x.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
    mmInsertHtml(`<span class="fld cite" contenteditable="false" data-cite="${esc(tag)}" data-instr="${esc(citeInstr(r))}">${esc(t)}</span>`);
    requestAnimationFrame(() => refreshBib(b));
  };
  const addSourceAndCite = (src: BibSource) => {
    const sources = [...bibRef.current.sources.filter((x) => x.tag !== src.tag), src];
    const b = { ...bibRef.current, sources };
    bibRef.current = b; setBib(b);
    if (!bibMaster.some((x) => x.tag === src.tag)) { const m = [...bibMaster, src]; setBibMaster(m); saveMaster(m); }
    insertCitation(src.tag, b);
  };
  const citeMenu = (): MenuItem[] => [
    ...(bib.sources.length ? [{ header: true, label: 'Nguồn trong tài liệu' } as MenuItem, ...bib.sources.map((x) => ({ label: sourceLabel(x), icon: lucideMenuIcon(isPlaceholder(x) ? SquareDashed : BookOpen), onClick: () => insertCitation(x.tag) }))] : []),
    { sep: true },
    { label: 'Thêm nguồn mới…', icon: lucideMenuIcon(BookPlus), onClick: () => setBibDlg({ k: 'new' }) },
    { label: 'Thêm chỗ giữ chỗ mới…', icon: lucideMenuIcon(SquareDashed), onClick: () => setBibDlg({ k: 'ph' }) },
  ];
  const insertBiblio = (title: string) => {
    insertHTML(`<div class="biblio" contenteditable="false" data-biblio="${title.replace(/"/g, '&quot;')}"></div><p><br></p>`);
    requestAnimationFrame(() => { refreshBib(bibRef.current, false); afterChange(); });
  };
  const biblioMenu = (): MenuItem[] => [
    { header: true, label: 'Có sẵn' },
    ...BIB_TITLES.map((t) => ({ label: t, desc: `Tiêu đề "${t}" + danh sách nguồn theo kiểu ${BIB_STYLES.find((x) => x.id === bib.style)?.label}`, icon: lucideMenuIcon(FileStack), onClick: () => insertBiblio(t) })),
    { sep: true },
    { label: 'Chèn danh mục tài liệu (không tiêu đề)', icon: lucideMenuIcon(Library), onClick: () => insertBiblio('') },
    { label: 'Cập nhật trích dẫn và danh mục', icon: lucideMenuIcon(RefreshCw), onClick: () => { if (!refreshBib()) notify('Trích dẫn và danh mục đã cập nhật.'); } },
  ];
  /** Chuyển thành văn bản tĩnh (như Word): trích dẫn/danh mục không tự cập nhật nữa */
  const citeToStatic = (el: HTMLElement) => { el.replaceWith(document.createTextNode(el.textContent ?? '')); afterChange(); };
  const biblioToStatic = (bl: HTMLElement) => { const frag = document.createDocumentFragment(); Array.from(bl.children).forEach((p) => { const n = document.createElement('p'); n.innerHTML = p.innerHTML; if (p.classList.contains('biblio-h')) { n.className = ''; const h = document.createElement('h1'); h.innerHTML = p.innerHTML; frag.appendChild(h); } else frag.appendChild(n); }); bl.replaceWith(frag); afterChange(); };
  /** menu chuột phải của trích dẫn (như nút ▾ của điều khiển trích dẫn trong Word) */
  const citeCtx = (el: HTMLElement): MenuItem[] => {
    const r = parseCite(el.dataset.instr ?? '');
    return [
      { label: 'Sửa trích dẫn…', icon: lucideMenuIcon(PencilLine), onClick: () => setBibDlg({ k: 'cite', el }) },
      { label: 'Sửa nguồn…', icon: lucideMenuIcon(BookOpen), disabled: !r.tags[0], onClick: () => setBibDlg({ k: 'src', tag: r.tags[0] }) },
      { label: 'Cập nhật trích dẫn và danh mục', icon: lucideMenuIcon(RefreshCw), onClick: () => refreshBib() },
      { label: 'Chuyển trích dẫn thành văn bản tĩnh', icon: lucideMenuIcon(Type), onClick: () => citeToStatic(el) },
      { label: 'Xóa trích dẫn', icon: lucideMenuIcon(Trash2), onClick: () => { el.remove(); afterChange(); requestAnimationFrame(() => refreshBib()); } },
    ];
  };
  const biblioCtx = (bl: HTMLElement): MenuItem[] => [
    { label: 'Cập nhật trích dẫn và danh mục', icon: lucideMenuIcon(RefreshCw), onClick: () => { if (!refreshBib()) notify('Danh mục tài liệu đã cập nhật.'); } },
    { label: 'Chuyển danh mục thành văn bản tĩnh', icon: lucideMenuIcon(Type), onClick: () => biblioToStatic(bl) },
    { label: 'Xóa danh mục tài liệu', icon: lucideMenuIcon(Trash2), onClick: () => { bl.remove(); afterChange(); } },
  ];
  /** menu chuột phải / nút ▾ của khung phương trình (như Word) */
  const eqMenu = (el: HTMLElement): MenuItem[] => [
    { label: 'Sửa phương trình', icon: lucideMenuIcon(PencilLine), onClick: () => openEq(el) },
    { label: 'Lưu làm phương trình mới…', icon: lucideMenuIcon(Save), onClick: () => setEqSaveDlg(el) },
    { sep: true },
    { label: 'Chuyên nghiệp', icon: lucideMenuIcon(EqIcons.professional), checked: el.dataset.view !== 'lin', onClick: () => eqSetView('pro', false, el) },
    { label: 'Tuyến tính', icon: lucideMenuIcon(EqIcons.linear), checked: el.dataset.view === 'lin', onClick: () => eqSetView('lin', false, el) },
    el.classList.contains('disp')
      ? { label: 'Đổi thành Cùng dòng', icon: lucideMenuIcon(EqIcons.inline), onClick: () => eqSetDisp(el, false) }
      : { label: 'Đổi thành Hiển thị', icon: lucideMenuIcon(EqIcons.display), onClick: () => eqSetDisp(el, true) },
    { label: 'Căn lề phương trình', icon: lucideMenuIcon(AlignCenter), disabled: !el.classList.contains('disp'), sub: () => eqJcMenu(el) },
    { sep: true },
    { label: 'Xóa phương trình', icon: lucideMenuIcon(Trash2), onClick: () => eqDelete(el) },
  ];
  const mmSetRec = (i: number) => setMm((x) => ({ ...x, preview: true, rec: Math.max(0, Math.min(mmRows.length - 1, i)) }));
  const mmFind = (q: string, field: string | null) => {
    const d = mm.data; if (!d || !mmRows.length) return false;
    const lq = q.trim().toLocaleLowerCase('vi');
    for (let k = 1; k <= mmRows.length; k++) {
      const i = (mmRec + k) % mmRows.length, row = mmRows[i];
      const vals = field ? [valueOf(d, row, field)] : d.rows[row];
      if (vals.some((v) => v.toLocaleLowerCase('vi').includes(lq))) { setMm((x) => ({ ...x, preview: true, rec: i })); return true; }
    }
    return false;
  };
  const mmCheck = () => {
    const d = mm.data; if (!d) return;
    const inHf = [JSON.stringify(hf), ...secBrkEls().map((b) => b.getAttribute('data-hf') ?? '')].flatMap(hfFields);
    const miss = Array.from(new Set([...docFields(bodyRef.current), ...docFields(coverRef.current), ...inHf])).filter((f) => !d.fields.includes(f));
    const msg = miss.length
      ? `Tài liệu có trường trộn không có trong danh sách người nhận: ${miss.map((x) => `«${x}»`).join(', ')}. Hãy xóa các trường này (chuột phải › Xóa trường trộn) hoặc chọn danh sách người nhận khác.`
      : !mmRows.length ? 'Không có người nhận nào được chọn để trộn (Sửa danh sách người nhận).'
      : `Không tìm thấy lỗi trộn thư nào. ${mmRows.length} người nhận sẽ được trộn.`;
    void askChoice(msg, [{ id: 'ok', label: 'OK', primary: true }], 'Kiểm tra lỗi trộn thư');
  };
  const mmMerge = async (from: number, to: number, print: boolean) => {
    setMmDlg(null);
    const d = mm.data; if (!d) return;
    const rows = mmRows.slice(from, to + 1);
    if (!rows.length) { notify('Không có người nhận nào để trộn.'); return; }
    const total = rows.length; mmStop.current = false;
    // việc dài: hộp tiến độ có nút Hủy (hiện sau nửa giây cho khỏi nháy khi trộn vài người)
    const showAt = performance.now() + 500;
    const step = (label: string, done: number) => { if (performance.now() > showAt) setMmProg({ label, done, total }); return !mmStop.current; };
    const paint = () => new Promise<void>((r) => setTimeout(r, 30));
    try {
      const type = mm.type ?? 'letters';
      const base = buildModel();
      // đầu/chân trang có trường trộn: mỗi thư một section có đầu/chân trang riêng, thư cuối dùng dữ liệu chung
      const own = type === 'letters' && hfFields(JSON.stringify(base.hf)).length > 0, lastRow = rows[total - 1], n0 = secBrkEls().length;
      const pn: SecPn = { restart: false, start: 1, fmt: base.setup.numFmt }, fixed = { hdr: [false, false, false], ftr: [false, false, false] } as SecData['link'];
      const link = n0 ? base.setup.hfLink ?? linkAll() : fixed;
      const html = await mergedHtml(base.html, d, rows, type, {
        secHf: own ? (row) => JSON.stringify({ hf: mergeHf(base.hf, d, row), link, pn: n0 ? base.setup.pnLast ?? pn : pn, first: base.setup.diffFirst }) : undefined,
        onStep: (k) => step('Đang trộn', k),
      });
      if (html === null) { notify('Đã hủy trộn thư.'); return; }
      step('Đang tạo tài liệu', total); await paint();
      const hf1 = hfFields(JSON.stringify(base.hf)).length ? mergeHf(base.hf, d, lastRow) : base.hf;
      const bytes = await dprops.apply(await writeDocx({ ...base, html, cover: undefined, hf: hf1, setup: own ? { ...base.setup, hfLink: link } : base.setup }), { title: docTitle });
      if (mmStop.current) { notify('Đã hủy trộn thư.'); return; }
      const name = `${type === 'letters' ? 'Thư' : 'Thư mục'} trộn ${++mmSeq}.docx`;
      const data = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
      if (openExternal) openExternal({ name, data, fresh: true, then: print ? 'print' : undefined });
      else { const ref = await saveFile(bytes, name, [FT.docx]); if (!ref) return; }
      notify(`Đã trộn ${rows.length} người nhận vào tài liệu mới “${name}”${print ? ' – mở trang In' : ''}.`);
    } catch (e) { notify(`Không trộn được: ${(e as Error).message}`); }
    finally { setMmProg(null); }
  };
  const mmMergeCmd = (print: boolean) => mmNeed(() => { if (!mmRows.length) { notify('Không có người nhận nào được chọn để trộn (Sửa danh sách người nhận).'); return; } setMmDlg({ k: 'merge', print }); })();
  /* ---------- So sánh / Kết hợp tài liệu (Xem lại › So sánh) như Word: kết quả mở ở tài liệu mới ---------- */
  const [cmpDlg, setCmpDlg] = useState<null | 'compare' | 'combine'>(null);
  /* Chèn › Ảnh › Ảnh mẫu có sẵn… (biểu tượng, hình minh họa, nhãn dán – ngoại tuyến) */
  const [stockDlg, setStockDlg] = useState(false);
  const insertStock = (items: StockItem[]) => {
    setStockDlg(false);
    if (protect === 'readonly' || protect === 'comments') { notify('Tài liệu đang được bảo vệ, không chèn được ảnh.'); return; }
    restore();
    insertHTML(items.map((it) => `<img src="${it.src}" alt="${it.alt.replace(/"/g, '&quot;')}" style="width:${it.w}px;height:${it.h}px" />`).join(' '));
    notify(items.length > 1 ? `Đã chèn ${items.length} ảnh mẫu.` : `Đã chèn “${items[0]?.alt}”.`);
  };
  const runCompare = async (mode: 'compare' | 'combine', ch: CmpChoice) => {
    setCmpDlg(null);
    try {
      const cur = buildModel();
      const O = ch.orig.kind === 'cur' ? cur : ch.orig.file, R = ch.rev.kind === 'cur' ? cur : ch.rev.file;
      const { model, stats } = compareModels(O, R, { mode, author: ch.author, time: nowIso(), level: ch.level, cls: auClass });
      const bytes = await writeDocx(model);
      const name = `${mode === 'compare' ? 'Kết quả so sánh' : 'Kết quả kết hợp'} ${++cmpSeq}.docx`;
      const data = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
      if (openExternal) openExternal({ name, data, fresh: true });
      else { const ref = await saveFile(bytes, name, [FT.docx]); if (!ref) return; }
      notify(stats.ins + stats.del + stats.fmt
        ? `${mode === 'compare' ? 'So sánh' : 'Kết hợp'} xong: ${stats.ins} chỗ chèn, ${stats.del} chỗ xóa${stats.fmt ? `, ${stats.fmt} chỗ đổi định dạng` : ''} – kết quả ở tài liệu mới “${name}” (Xem lại › Chấp nhận/Từ chối).`
        : `Hai tài liệu giống nhau – không có thay đổi nào. Kết quả ở “${name}”.`);
    } catch (e) { notify(`Không ${mode === 'compare' ? 'so sánh' : 'kết hợp'} được: ${(e as Error).message}`); }
  };
  const mmDialogs = (
    <>
      {mmProg && (
        <Dialog title="Trộn thư" width={420} onClose={() => { mmStop.current = true; }} footer={<button className="btn" onClick={() => { mmStop.current = true; }}>Hủy</button>}>
          <p style={{ margin: '0 0 8px' }}>{mmProg.label}: {mmProg.done.toLocaleString('vi-VN')} / {mmProg.total.toLocaleString('vi-VN')} người nhận</p>
          <progress value={mmProg.done} max={mmProg.total} style={{ width: '100%' }} />
        </Dialog>
      )}
      {mmDlg?.k === 'table' && <SelectTableDialog file={mmDlg.file} tables={mmDlg.tables} onClose={() => setMmDlg(null)} onOk={mmPickTable} />}
      {mmDlg?.k === 'newlist' && <NewListDialog init={mmDlg.edit ? mm.data : null} onClose={() => setMmDlg(mmDlg.edit ? { k: 'recip' } : null)} onSaveCsv={(d) => void mmSaveCsv(d)}
        onOk={(d) => { if (mmDlg.edit) { setMm((x) => ({ ...x, data: d, off: x.off.filter((i) => i < d.rows.length) })); setMmDlg({ k: 'recip' }); } else { setMmDlg(null); mmSetData(d); } }} />}
      {mmDlg?.k === 'recip' && mm.data && <RecipientsDialog st={mm} onClose={() => setMmDlg(null)} onEditSource={() => setMmDlg({ k: 'newlist', edit: true })}
        onOk={(x) => { setMm((s0) => ({ ...s0, ...x, rec: 0 })); setMmDlg(null); }} />}
      {mmDlg?.k === 'field' && mm.data && <InsertFieldDialog fields={mm.data.fields} onInsert={mmInsertField} onClose={() => setMmDlg(null)} />}
      {mmDlg?.k === 'greet' && mm.data && <GreetingDialog data={mm.data} rows={mmRows} rec={mmRec} onClose={() => setMmDlg(null)}
        onOk={(g) => { setMmDlg(null); mmInsertHtml([g.greet ? esc(g.greet) : '', ...g.fields.map(mfHtml)].filter(Boolean).join(' ') + esc(g.punct)); }} />}
      {mmDlg?.k === 'addr' && mm.data && <AddressBlockDialog data={mm.data} rows={mmRows} rec={mmRec} onClose={() => setMmDlg(null)}
        onOk={(fs) => { setMmDlg(null); mmInsertHtml(fs.map(mfHtml).join('<br>')); }} />}
      {mmDlg?.k === 'find' && mm.data && <FindRecipientDialog fields={mm.data.fields} onFind={mmFind} onClose={() => setMmDlg(null)} />}
      {mmDlg?.k === 'merge' && <MergeRangeDialog title={mmDlg.print ? 'Trộn vào máy in' : 'Trộn vào tài liệu mới'} total={mmRows.length} cur={mmRec} onClose={() => setMmDlg(null)}
        onOk={(a, b) => void mmMerge(a, b, mmDlg.print)} />}
    </>
  );
  const openTableToText = () => {
    const selC = selectedCells();
    if (!selC.length) restore();
    const c = selC[0] ?? curCell();
    const t = c?.closest('table') as HTMLTableElement | null;
    if (!t || !editorOf(t)) return notify('Đặt con trỏ trong bảng cần chuyển thành văn bản.');
    setT2x(t);
  };
  const doTableToText = (t: HTMLTableElement, sep: Sep, nested: boolean) => {
    setT2x(null);
    if (!t.isConnected) return;
    clearCellSel();
    rememberSep(sep);
    const ps = tableToText(t, sep, nested);
    const frag = document.createDocumentFragment(); ps.forEach((p) => frag.appendChild(p));
    // đoạn trống Word tự thêm sau bảng (nếu là đoạn cuối) giữ nguyên như Word
    t.replaceWith(frag);
    if (ps.length) {
      const r = document.createRange(); r.setStart(ps[0], 0); r.setEnd(ps[ps.length - 1], ps[ps.length - 1].childNodes.length);
      const s = window.getSelection(); s?.removeAllRanges(); s?.addRange(r); savedRange.current = r.cloneRange();
    }
    afterChange();
  };

  /* ---------- nhận xét, theo dõi thay đổi ---------- */
  const nowIso = () => new Date().toISOString().slice(0, 16);
  const addComment = () => {
    if (lockedNow()) return;
    restore();
    const s = window.getSelection();
    if (!s || s.isCollapsed || !editorOf(s.anchorNode)) return notify('Hãy chọn đoạn chữ cần nhận xét.');
    const r = s.getRangeAt(0);
    const id = 'c' + Date.now();
    const quote = markRange(r, () => { const m = document.createElement('mark'); m.className = 'cmt'; m.dataset.cid = id; return m; });
    if (!quote) return notify('Hãy chọn đoạn chữ cần nhận xét.');
    setComments((cs) => [...cs, { id, quote, text: '', resolved: false, author: meName, time: nowIso() }]);
    setShowComments(true); setCmtPick(null);
    setShowCmtMarks(true);
    if (markup === 'none' || markup === 'orig') setMarkup('simple'); // như Word: thêm nhận xét thì hiện lại đánh dấu
    analyse();
  };
  const curCmtId = () => revs.find((x) => x.id === curRev && x.kind === 'cmt')?.el.dataset.cid;
  const resolveCmt = () => {
    const id = curCmtId();
    if (!id) return notify('Chọn một nhận xét bằng nút Trước/Tiếp.');
    setComments((cs) => cs.map((x) => (x.id === id ? { ...x, resolved: !x.resolved } : x)));
  };
  const removeComment = (id: string) => {
    if (lockedNow()) return;
    scrollEl?.querySelectorAll(`mark[data-cid="${id}"]`).forEach((m) => m.replaceWith(...Array.from(m.childNodes)));
    setComments((cs) => cs.filter((c) => c.id !== id));
    analyse();
  };
  /** chữ ẩn trong thân tài liệu (Kiểm tra tài liệu); đoạn trống có dấu đoạn ẩn là của bố cục bảng lồng nên bỏ qua */
  const hiddenText = () => Array.from(bodyRef.current?.querySelectorAll<HTMLElement>('.hid') ?? []).filter((e) => e.textContent!.replace(/[\u200b\s]/g, '') && !e.parentElement!.closest('.hid'));
  const dropHidden = () => {
    hiddenText().forEach((e) => {
      const block = /^(P|H\d|LI)$/.test(e.tagName);
      if (block && !e.previousElementSibling && !e.nextElementSibling) { e.classList.remove('hid'); e.innerHTML = '<br>'; } else e.remove();
    });
    afterChange();
  };
  /** người sửa hiện tại + thời điểm: dấu theo dõi thay đổi (writer/track.ts) */
  const who = (): Who => ({ author: meName, time: nowIso(), cls: auClass(meName) });
  const whoRef = useRef(who); whoRef.current = who;
  const trackRef = useRef(track); trackRef.current = track;
  // Theo dõi thay đổi: chữ thêm bọc <ins>, chữ xóa bọc <del>, dấu đoạn thêm/xóa ghi ở khối – ghi người sửa và thời gian
  useEffect(() => {
    if (!track) return;
    const w = () => whoRef.current();
    let split: { block: HTMLElement | null; prev: Element | null; pm: string } | null = null;
    const prevOf = (b: HTMLElement | null) => { let p = b?.previousElementSibling ?? null; while (p?.matches('.pg-gap, a.bm')) p = p.previousElementSibling; return p; };
    // thao tác do mã làm thay trình duyệt: báo như một lần gõ để chia trang, Hoàn tác, danh sách thay đổi cập nhật
    const told = (ed: HTMLElement, t: string, data: string | null = null) => ed.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: t, data }));
    const handler = (e: Event) => {
      const ev = e as InputEvent;
      const s = window.getSelection();
      const ed = s?.rangeCount ? editorOf(s.anchorNode) as HTMLElement | null : null;
      if (!s || !ed || ev.defaultPrevented || ev.isComposing) return;
      const t = ev.inputType;
      if (t === 'insertText' || t === 'insertReplacementText') {
        const data = ev.data ?? ev.dataTransfer?.getData('text/plain'); if (!data) return;
        const tr = t === 'insertReplacementText' ? ev.getTargetRanges?.()[0] : undefined;
        if (tr) { const q = document.createRange(); q.setStart(tr.startContainer, tr.startOffset); q.setEnd(tr.endContainer, tr.endOffset); s.removeAllRanges(); s.addRange(q); }
        e.preventDefault();
        trackText(data, ed, w()); told(ed, t, data);
      } else if (t.startsWith('delete')) {
        e.preventDefault();
        const back = !t.includes('Forward');
        const r = extendForDelete(t, ed); if (r) trackDelete(r, ed, w(), back); told(ed, t);
      } else if (t === 'insertParagraph' || t === 'insertLineBreak') {
        if (!s.isCollapsed) trackDelete(s.getRangeAt(0), ed, w(), false);
        leaveDel(ed);
        const b = trackBlock(s.anchorNode); split = { block: b, prev: prevOf(b), pm: '' };
        if (t === 'insertLineBreak') split = null;
      } else if (t === 'insertFromDrop' || t === 'insertFromYank') {
        const d = ev.dataTransfer; if (!d) return;
        e.preventDefault();
        const h = d.getData('text/html') || textToHtml(d.getData('text/plain')); if (h && trackHtml(isOfficeHtml(h) ? cleanPastedHtml(h) : d.getData('text/html') ? pastedBody(h) : h, ed, w())) told(ed, t);
      }
    };
    const after = (e: Event) => { if ((e as InputEvent).inputType === 'insertParagraph' && split) { trackSplit(split, w()); split = null; } };
    // bộ gõ (IME): trình duyệt tự chèn cụm đang gõ, chốt xong mới bọc dấu; vùng bôi đen bị thay thì đánh dấu xóa trước
    const cs = () => { const s = window.getSelection(); const ed = s?.rangeCount ? editorOf(s.anchorNode) as HTMLElement | null : null; if (!s || !ed) return; if (!s.isCollapsed) trackDelete(s.getRangeAt(0), ed, w(), false); leaveDel(ed); };
    const ce = (e: CompositionEvent) => { const s = window.getSelection(); const ed = s?.rangeCount ? editorOf(s.anchorNode) as HTMLElement | null : null; if (ed && e.data) trackComposed(e.data.length, ed, w()); };
    document.addEventListener('beforeinput', handler);
    document.addEventListener('input', after, true);
    document.addEventListener('compositionstart', cs, true); document.addEventListener('compositionend', ce, true);
    return () => {
      document.removeEventListener('beforeinput', handler); document.removeEventListener('input', after, true);
      document.removeEventListener('compositionstart', cs, true); document.removeEventListener('compositionend', ce, true);
    };
  }, [track]); // eslint-disable-line react-hooks/exhaustive-deps

  const revs: Rev[] = useMemo(() => {
    void revTick;
    const out: Rev[] = [];
    const stampId = Date.now().toString(36);
    let n = 0;
    const rid = (el: HTMLElement) => (el.dataset.rid ??= 'r' + stampId + n++);
    scrollEl?.querySelectorAll<HTMLElement>('.doc .ed').forEach((root) => {
      if (root.parentElement?.closest('.ed')) return;
      const list: Rev[] = groupRevs(listRevs(root), root).map((items) => {
        const a = items[0], d = a.el.dataset;
        if (a.k === 'fc' || a.k === 'pf') return { el: a.el, items, root, id: a.k + rid(a.el), kind: 'fmt' as const, author: (a.k === 'pf' ? d.pfa : d.author) || meName, time: (a.k === 'pf' ? d.pft : d.time) ?? '', text: a.k === 'fc' ? describeRun(a.el) : describePara(a.el, (e) => allSt.find((x) => x.id === styleOfEl(e))?.name ?? 'Normal') };
        if (a.k === 'row') { const rows = items.filter((x) => x.k === 'row'); return { el: a.el, items, root, id: 'rw' + rid(a.el), kind: d.rv as 'ins' | 'del', author: d.rva || meName, time: d.rvt ?? '', text: `${rows.length} hàng bảng${rows.some((x) => (x.el.textContent ?? '').trim()) ? ': ' + rows.map((x) => Array.from((x.el as HTMLTableRowElement).cells).map((c) => (c.textContent ?? '').trim()).filter(Boolean).join(' | ')).join('; ') : ''}` }; }
        return { el: a.el, items, root, id: (a.pm ? 'pm' : '') + rid(a.el), kind: (a.pm ? d.pm : a.el.tagName === 'INS' ? 'ins' : 'del') as 'ins' | 'del', author: (a.pm ? d.pma : d.author) || meName, time: (a.pm ? d.pmt : d.time) ?? '', text: items.map((x) => (x.pm ? '¶' : x.el.textContent ?? '')).join('') };
      });
      const cm: Rev[] = Array.from(root.querySelectorAll<HTMLElement>('mark.cmt')).filter((el, i, l) => l.findIndex((x) => x.dataset.cid === el.dataset.cid) === i).map((el) => { const c = comments.find((x) => x.id === el.dataset.cid); return { el, items: [], root, id: rid(el), kind: 'cmt', author: c?.author ?? el.dataset.author ?? meName, time: c?.time ?? el.dataset.time ?? '', text: c?.quote || (el.textContent ?? '') }; });
      out.push(...(cm.length ? [...list, ...cm].sort((x, y) => (x.el === y.el ? 0 : x.el.compareDocumentPosition(y.el) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1)) : list));
    });
    return out;
  }, [revTick, comments]);
  const authors = useMemo(() => [...new Set(revs.map((r) => r.author))], [revs]);
  const visible = (r: Rev) => !hiddenAuthors.includes(r.author) && (r.kind === 'cmt' ? showCmtMarks : r.kind === 'fmt' ? showFmtMarks : showInsDel);
  const changes = revs.filter((r) => r.kind !== 'cmt');
  // Đánh dấu đơn giản: biểu tượng nhận xét ở lề phải cạnh dòng có nhận xét
  useLayoutEffect(() => {
    const flow0 = flowRef.current;
    if (!cmtIconsOn || !flow0 || !paged || !revs.some((r) => r.kind === 'cmt')) { setCmtIcons((p) => (p.length ? [] : p)); return; }
    withFlat(() => { // xem nhiều trang: đo theo bố cục một cột (tọa độ dọc liền mạch)
    const flow = flow0;
    const fr = flow.getBoundingClientRect();
    const z = fr.height / (flow.offsetHeight || 1) || 1;
    const seen = new Set<string>();
    const out: { cid: string; y: number }[] = [];
    revs.forEach((r) => {
      const cid = r.el.dataset.cid;
      if (r.kind !== 'cmt' || !cid || seen.has(cid) || !visible(r) || !bodyRef.current?.contains(r.el)) return;
      const rc = r.el.getClientRects()[0];
      if (!rc) return;
      seen.add(cid);
      out.push({ cid, y: (rc.top - fr.top) / z });
    });
    setCmtIcons(out);
    });
  }, [cmtIconsOn, revs, pagesN, zoom, paged, mpCols]); // eslint-disable-line react-hooks/exhaustive-deps
  const focusRev = (r: Rev | undefined) => {
    scrollEl?.querySelectorAll('.doc .focus').forEach((x) => x.classList.remove('focus'));
    if (!r) { setCurRev(null); return; }
    r.el.classList.add('focus');
    reveal(r.el, { block: 'center', behavior: 'smooth' });
    revMoved.current = false; setCurRev(r.id);
  };
  /** người dùng đã bấm hoặc gõ trong văn bản sau khi chuyển tới thay đổi: lệnh tác động vào thay đổi tại con trỏ */
  const revMoved = useRef(false);
  useEffect(() => {
    const on = (e: Event) => { if (activeRef.current && editorOf(e.target as Node)) revMoved.current = true; };
    document.addEventListener('mousedown', on, true); document.addEventListener('keydown', on, true);
    return () => { document.removeEventListener('mousedown', on, true); document.removeEventListener('keydown', on, true); };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const caretKey = (): [Node | null, number] => { const s = window.getSelection(); if (s?.rangeCount && editorOf(s.anchorNode)) return [s.anchorNode, s.anchorOffset]; const r = savedRange.current; return [r?.startContainer ?? null, r?.startOffset ?? 0]; };
  /** thay đổi tại con trỏ; con trỏ sát mép thay đổi cũng tính */
  const revAtCaret = (list: Rev[]) => {
    const [a, o] = caretKey(); if (!a) return -1;
    const at = (n: Node | null | undefined) => { const el = (n?.nodeType === 1 ? n : n?.parentElement) as HTMLElement | null | undefined; for (const s of ['ins.tc, del.tc', '.fc', 'tr[data-rv]', '[data-pf]']) { const hit = el?.closest(s); const i = hit ? list.findIndex((r) => r.items.some((x) => x.el === hit)) : -1; if (i >= 0) return i; } return -1; };
    const i = at(a); if (i >= 0) return i;
    if (a.nodeType === 1) return Math.max(at(a.childNodes[o]), at(a.childNodes[o - 1]));
    return o === 0 ? at(a.previousSibling) : o === (a as Text).length ? at(a.nextSibling) : -1;
  };
  const navRev = (dir: 1 | -1, kinds: Rev['kind'][] = ['ins', 'del', 'fmt']) => () => {
    const list = revs.filter((r) => kinds.includes(r.kind) && visible(r));
    if (!list.length) return notify(kinds.includes('cmt') ? 'Không có nhận xét.' : 'Không còn thay đổi nào cần xem lại.');
    let i = list.findIndex((r) => r.id === curRev);
    if (i < 0 || revMoved.current) {
      // tính từ con trỏ như Word
      const [a] = caretKey(), k = revAtCaret(list);
      if (k >= 0 && k !== i) i = i < 0 && dir === 1 ? k - 1 : k;
      else if (k < 0 && a) { const n = list.findIndex((r) => !!(a.compareDocumentPosition(r.el) & Node.DOCUMENT_POSITION_FOLLOWING)); i = dir === 1 ? (n < 0 ? list.length : n) - 1 : n < 0 ? list.length : n; }
    }
    focusRev(list[i < 0 ? (dir === 1 ? 0 : list.length - 1) : (i + dir + list.length) % list.length]);
  };
  /** xóa chữ trong các ô đang chọn; đang theo dõi thay đổi thì đánh dấu xóa từng ô */
  function wipeCells(cells: HTMLElement[]) {
    if (!trackRef.current) { cells.forEach((c) => clearCell(c as HTMLTableCellElement)); return; }
    for (const c of cells) { const ed = editorOf(c) as HTMLElement | null; if (!ed) continue; const q = document.createRange(); q.selectNodeContents(c); trackDelete(q, ed, whoRef.current()); }
  }
  // mỗi bước Hoàn tác: so bản trước và sau, đánh dấu chỗ đổi định dạng và hàng bảng mới (fmt-track.ts). Chấp nhận/Từ chối thì không
  const noFmtTrack = useRef(false);
  histRef.current!.onGuard = (a, z) => { if (lockedIntact(a, z, meRef.current)) return true; notify('Vùng chọn có đoạn bị tác giả khác chặn nên không thực hiện được.'); return false; };
  histRef.current!.onStep = (a, z, nodes) => {
    const els = nodes.filter((n): n is Element => n.nodeType === 1);
    if (noFmtTrack.current) { noFmtTrack.current = false; return fixStrut(els); }
    if (!trackRef.current) return fixStrut(els);
    const rs = [savedRange.current, ...extraRanges.current].filter((r): r is Range => !!r);
    const did = trackFormats(a, z, els, whoRef.current(), rs);
    return fixStrut(els) || did;
  };
  const resolveItems = (items: RevItem[], accept: boolean, root: HTMLElement) => { noFmtTrack.current = true; resolveRevs(items, accept, root); };
  const resolveRev = (r: Rev, accept: boolean) => resolveItems(r.items, accept, r.root);
  const resolveCurrent = (accept: boolean, moveNext: boolean) => () => {
    const list = changes.filter(visible);
    let i = list.findIndex((r) => r.id === curRev);
    if (i < 0 || revMoved.current) i = revAtCaret(list); // thay đổi tại con trỏ
    if (i < 0) return navRev(1)();
    resolveRev(list[i], accept);
    const rest = list.filter((_, k) => k !== i);
    setRevTick((t) => t + 1);
    if (moveNext && rest.length) focusRev(rest[i % rest.length]);
    else setCurRev(null);
    afterChange();
  };
  const resolveAll = (accept: boolean, onlyShown: boolean, stop = false) => () => {
    const list = changes.filter((r) => !onlyShown || visible(r));
    // từ dưới lên: dấu đoạn liền nhau gộp đúng thứ tự
    for (const r of [...list].reverse()) resolveRev(r, accept);
    if (stop) { if (trackLocked) notify('Theo dõi thay đổi đang bị khóa.'); else setTrack(false); }
    setCurRev(null);
    notify(`${accept ? 'Đã chấp nhận' : 'Đã từ chối'} ${list.length} thay đổi${onlyShown ? ' đang hiển thị' : ''}${stop && !trackLocked ? ' và dừng theo dõi' : ''}.`);
    afterChange();
  };
  const toggleTrack = () => {
    if (track && trackLocked) return notify('Theo dõi thay đổi đang bị khóa. Mở khóa trong menu Theo dõi thay đổi.');
    setTrack((v) => !v);
  };
  useEffect(() => {
    if (protect === 'tracked') { setTrack(true); setTrackLocked(true); }
  }, [protect]);

  /* ---------- đầu trang, chân trang ---------- */
  /* section: danh sách đầy đủ (dấu ngắt + section cuối), số trang thực của từng trang */
  const secs = useMemo(() => buildSecs(brkData, hf, setup), [brkData, hf, setup]);
  secsRef.current = secs;
  // đầu/chân trang đổi chiều cao (sửa nội dung, đổi khoảng cách, thêm trang có đầu trang khác…) → chia trang lại theo lề thật mới
  const hfFix = useRef(0);
  useLayoutEffect(() => {
    if (!paged) return;
    const es = hfEdges(); if (!es.length) return;
    // lề của chính trang k (trang ngang xen trang dọc: mỗi section một lề)
    const bad = es.some((e, k) => { const g = pgPx(k); return Math.abs(Math.max(g.mt, e.t) - (effM.t[k] ?? g.mt)) > 0.5 || Math.abs(Math.max(g.mb, e.b) - (effM.b[k] ?? g.mb)) > 0.5; });
    if (!bad || hfFix.current > 3) return;
    hfFix.current++; window.setTimeout(() => { hfFix.current = 0; }, 500);
    relayoutRef.current();
  }, [pagesN, secs, setup.hdrDist, setup.ftrDist, setup.diffFirst, setup.diffOddEven, hfEdit, effM, paged, mt, mb, zoom, PG]); // eslint-disable-line react-hooks/exhaustive-deps
  const lastSec = secs.length - 1;
  const pnums = useMemo(() => pageNumbers(pageSecs.length ? pageSecs : Array.from({ length: pagesN }, (_, k) => ({ sec: 0, first: k === 0 })), secs), [pageSecs, secs, pagesN]);
  const secOfPage = (k: number) => Math.min(pageSecs[k]?.sec ?? 0, lastSec);
  const pageNo = (k: number) => pnums[k]?.n ?? k + setup.start;
  /** số chương của từng trang (đề mục cấp l gần nhất từ trang đó trở về trước) khi số trang kèm số chương */
  const chapMarks = useMemo(() => {
    const ed = bodyRef.current, ls = new Set(secs.flatMap((x) => (x.pn.chap ? [x.pn.chap.l] : []))); if (!ls.size || !ed || !paged) return null;
    const R = ed.getBoundingClientRect(), z = R.width / (ed.offsetWidth || 1) || 1;
    return Array.from(ed.querySelectorAll<HTMLElement>(HEAD_QUERY)).filter((h) => !h.closest('.toc') && ls.has(headLevelOf(h))).map((h) => ({ l: headLevelOf(h), k: pageAtY((h.getBoundingClientRect().top - R.top) / z + edTop + 1), n: headNumeral(h) })).filter((x) => x.n);
  }, [secs, pageSecs, pagesN, heads, paged, revTick]); // eslint-disable-line react-hooks/exhaustive-deps
  const chapPre = (k: number, c?: SecPn['chap'], marks = chapMarks) => { if (!c || !marks) return ''; let n = ''; for (const m of marks) { if (m.k > k) break; if (m.l === c.l) n = m.n; } return n ? n + c.s : ''; };
  const pageLabel = (k: number) => chapPre(k, pnums[k]?.chap) + fmtNum(pageNo(k), pnums[k]?.fmt ?? setup.numFmt);
  xrefPage.current = (el) => { const ed = bodyRef.current; if (!ed || !paged) return fmtNum(setup.start, setup.numFmt); const z = ed.getBoundingClientRect().width / (ed.offsetWidth || 1) || 1; return pageLabel(Math.max(0, pageAtY((el.getBoundingClientRect().top - ed.getBoundingClientRect().top) / z + edTop + 1))); };
  // độ dời trang chẵn theo lề của CHÍNH section chứa trang (Tập 8: section cuối nằm ngang lề trái = phải, các section dọc 2,5/2 cm)
  mirrorRef.current = { on: mirror, dx: (k) => pgPx(k).mr - pgPx(k).ml, at: (y) => pageAtY(y + edTop) };
  evenPageRef.current = (k: number) => pageNo(k) % 2 === 0;
  useEffect(() => { if (mirror) withFlat(() => { applyMirror(); if (flowRef.current && bodyRef.current) cutShade(flowRef.current, bodyRef.current); }); else applyMirror(); }, [pnums, mirror, ml, mr, PITCH, PG]); // eslint-disable-line react-hooks/exhaustive-deps
  const secName = (i: number) => `Section ${i + (hasCover ? 2 : 1)}`;
  const secPages = (i: number) => { const ks = pageSecs.map((p, k) => (p.sec === i ? k : -1)).filter((k) => k >= 0); return ks.length ? [ks[0], ks[ks.length - 1]] : i === 0 ? [0, pagesN - 1] : null; };
  const variantOf = (k: number): Variant => {
    const sd = secs[secOfPage(k)];
    const first = pageSecs[k] ? pageSecs[k].first : k === 0;
    return first && sd?.first ? 'first' : setup.diffOddEven && pageNo(k) % 2 === 0 ? 'even' : 'def';
  };
  /** Sửa dữ liệu của section i: section cuối → hf/setup; section khác → thuộc tính data-hf trên dấu ngắt kết thúc nó */
  const updateSec = (i: number, fn: (d: SecData) => SecData) => {
    if (i >= lastSec) {
      const cur: SecData = { hf: cloneHF(hf), link: secs[lastSec].link, pn: secs[lastSec].pn, first: setup.diffFirst };
      const n = fn(cur);
      setHf(n.hf);
      setSetup((s) => (lastSec === 0
        ? { ...s, diffFirst: n.first, start: n.pn.start, numFmt: n.pn.fmt, pnChap: n.pn.chap }
        : { ...s, diffFirst: n.first, hfLink: n.link, pnLast: n.pn }));
      return;
    }
    const el = bodyRef.current?.querySelectorAll<HTMLElement>(':scope > .brk[data-brk^="sec"]')[i];
    if (!el) return;
    const cur = secs[i];
    const n = fn({ hf: cloneHF(cur.hf), link: JSON.parse(JSON.stringify(cur.link)), pn: { ...cur.pn }, first: cur.first });
    // section đầu: số trang nằm ở thiết lập chung (ô "Bắt đầu từ")
    if (i === 0) { setSetup((s) => (s.start === n.pn.start && s.numFmt === n.pn.fmt && JSON.stringify(s.pnChap) === JSON.stringify(n.pn.chap) ? s : { ...s, start: n.pn.start, numFmt: n.pn.fmt, pnChap: n.pn.chap })); n.link = { hdr: [false, false, false], ftr: [false, false, false] }; }
    writeSecData(el, n);
    syncBrkData();
    bumpChange();
  };
  /** Ô đầu/chân trang đang có con trỏ mà chưa gõ gì mới: Hoàn tác là của tài liệu (nét kẻ, hình vẽ, bảng vừa đổi); đang gõ dở thì hoàn tác chữ trong ô */
  hfIdle.current = (ae) => {
    const ls = lastSlot.current; if (!hfEdit || !ls || ls.el !== ae) return false;
    const cur = ls.i >= HF_CELL ? (ls.part === 'hdr' ? secs[styleSrcOf(secs, ls.sec, 'hdr')].hf[ls.v].hx : secs[styleSrcOf(secs, ls.sec, 'ftr')].hf[ls.v].fx)?.tb?.t[Math.floor((ls.i - HF_CELL) / 20)]?.[(ls.i - HF_CELL) % 20]?.t ?? '' : secs[srcOf(secs, ls.sec, ls.part, ls.i)].hf[ls.v][ls.part][ls.i];
    const d = document.createElement('div'); d.innerHTML = slotHtml(cur, '#', '#', docTitle);
    return slotText(ae).replace(/#/g, '') === slotText(d).replace(/#/g, '');
  };
  /** Ghi nội dung một ô vào section nguồn (ô đang "Liên kết với trước" thì sửa ở section trước, như Word) */
  const saveSlot = (sec: number, v: Variant, part: HfPart, i: number, el: HTMLElement) => {
    const text = slotText(el);
    if (i >= HF_CELL) {
      const r = Math.floor((i - HF_CELL) / 20), c = (i - HF_CELL) % 20, j = styleSrcOf(secs, sec, part), old = (part === 'hdr' ? secs[j].hf[v].hx : secs[j].hf[v].fx)?.tb?.t[r]?.[c];
      if (!old || old.t === text) return;
      { const d = document.createElement('div'); d.innerHTML = slotHtml(old.t, '#', '#', docTitle); if (slotText(d).replace(/#/g, '') === text.replace(/#/g, '')) return; }
      updateSec(j, (d) => { const q = (part === 'hdr' ? d.hf[v].hx : d.hf[v].fx)?.tb?.t[r]?.[c]; if (q) q.t = text; return d; });
      return;
    }
    const src = srcOf(secs, sec, part, i);
    const cur = secs[src].hf[v][part][i];
    if (cur === text) return;
    // nội dung đọc từ tệp ghi thuộc tính theo thứ tự/kiểu khác với trình duyệt (màu #RRGGBB ↔ rgb(), tên phông có nháy): so sau khi
    // chuẩn hóa cùng một cách – chỉ đặt con trỏ vào ô rồi bấm ra ngoài không được tính là đã sửa đầu/chân trang (mất phần gốc khi lưu)
    { const d = document.createElement('div'); d.innerHTML = slotHtml(cur, '#', '#', docTitle); if (slotText(d).replace(/#/g, '') === text.replace(/#/g, '')) return; }
    updateSec(src, (d) => { d.hf[v][part][i] = text; return d; });
  };
  /** Section đang làm việc: đang sửa đầu/chân trang thì section của trang đó, không thì section ở con trỏ */
  const curSec = () => (hfEdit ? secOfPage(hfEdit.k) : secOfPage(Math.max(0, curPage - 1)));
  /** dải màu của mẫu lấy màu bộ màu đang dùng, ghi thẳng vào tệp để máy khác mở ra cũng thấy đúng màu đó */
  const bandDeco = (st: HF['hs']): HfDeco | undefined => (st === 'band' ? { fill: pal.c[0], ink: '#FFFFFF' } : undefined);
  const applyHfPreset = (part: HfPart, sl: Slots, st: HF['hs'], x = bandDeco(st)) => () => {
    const sec = curSec();
    const targets: Variant[] = hfEdit ? [variantOf(hfEdit.k)] : ['def', 'even'];
    const bySrc = new Map<number, number[]>();
    [0, 1, 2].forEach((x) => { const j = srcOf(secs, sec, part, x); bySrc.set(j, [...(bySrc.get(j) ?? []), x]); });
    const stSrc = styleSrcOf(secs, sec, part);
    if (!bySrc.has(stSrc)) bySrc.set(stSrc, []);
    bySrc.forEach((slots, j) => updateSec(j, (d) => {
      targets.forEach((t) => {
        slots.forEach((x) => (d.hf[t][part][x] = sl[x]));
        if (j === stSrc) setHfStyle(d.hf[t], part, st, x);
      });
      return d;
    }));
  };
  /** Đổi mọi ô (mọi loại trang) của section hiện tại qua hàm f – ô liên kết sửa ở section nguồn (own = ô thuộc chính section này: chèn số
      trang ở chân trang phần này không được xóa số trang ở đầu trang của phần trước) */
  const mapSecSlots = (f: (part: HfPart, x: number, t: string, own: boolean) => string) => {
    const sec = curSec();
    const bySrc = new Map<number, [HfPart, number][]>();
    (['hdr', 'ftr'] as const).forEach((pp) => [0, 1, 2].forEach((x) => { const j = srcOf(secs, sec, pp, x); bySrc.set(j, [...(bySrc.get(j) ?? []), [pp, x]]); }));
    bySrc.forEach((cells, j) => updateSec(j, (d) => {
      (['def', 'first', 'even'] as Variant[]).forEach((v) => cells.forEach(([pp, x]) => (d.hf[v][pp][x] = f(pp, x, d.hf[v][pp][x], j === sec))));
      return d;
    }));
  };
  const placePageNo = (part: HfPart, i: number, tpl = '{PAGE}') => () =>
    mapSecSlots((pp, x, t, own) => { const c = stripPageNo(t); return pp === part && x === i ? (c ? `${c}  ${tpl}` : tpl) : own ? c : t; });
  const removePageNo = () => { mapSecSlots((_pp, _x, t) => stripPageNo(t)); if (setup.pnPos) setSetup((x) => ({ ...x, pnPos: null })); };
  /** Thay tất cả ở đầu/chân trang của mọi phần: edit sửa chữ trong một ô, trả về số chỗ đã thay. Ô "Giống phần trước" sửa ở phần nguồn. */
  const replaceHf = (edit: (box: HTMLElement) => number): number => {
    let n = 0;
    secs.forEach((sd, j) => {
      const put: [Variant, HfPart, number, string][] = [];
      (['def', 'first', 'even'] as Variant[]).forEach((v) => (['hdr', 'ftr'] as const).forEach((part) => [0, 1, 2].forEach((x) => {
        const t = sd.hf[v][part][x];
        if (!t || srcOf(secs, j, part, x) !== j) return;
        const box = document.createElement('div'); box.innerHTML = slotHtml(t, '#', '#', docTitle);
        const k = edit(box);
        if (!k) return;
        put.push([v, part, x, slotText(box)]);
        if (v === 'def' || (v === 'first' ? sd.first : setup.diffOddEven)) n += k;
      })));
      // ô của bảng trong đầu/chân trang
      const cells: [Variant, HfPart, number, number, string][] = [];
      (['def', 'first', 'even'] as Variant[]).forEach((v) => (['hdr', 'ftr'] as const).forEach((part) => { if (styleSrcOf(secs, j, part) === j) (part === 'hdr' ? sd.hf[v].hx : sd.hf[v].fx)?.tb?.t.forEach((q, r) => q.forEach((e, c) => {
        if (!e.t) return; const box = document.createElement('div'); box.innerHTML = slotHtml(e.t, '#', '#', docTitle); const k = edit(box); if (!k) return;
        cells.push([v, part, r, c, slotText(box)]); if (v === 'def' || (v === 'first' ? sd.first : setup.diffOddEven)) n += k;
      })); }));
      if (cells.length) updateSec(j, (d) => { cells.forEach(([v, part, r, c, t]) => { (part === 'hdr' ? d.hf[v].hx : d.hf[v].fx)!.tb!.t[r][c].t = t; }); put.forEach(([v, part, x, t]) => { d.hf[v][part][x] = t; }); return d; });
      else if (put.length) updateSec(j, (d) => { put.forEach(([v, part, x, t]) => { d.hf[v][part][x] = t; }); return d; });
    });
    return n;
  };
  /** Đặt số trang ở vị trí tùy chỉnh (cả tài liệu): bỏ số trang trong các ô để không trùng; trong/ngoài cần đầu trang chẵn lẻ riêng */
  const applyPnPos = (p: PnPos | null) => {
    if (p) {
      const needOE = (p.align === 'inside' || p.align === 'outside' || (p.zone === 'side' && p.align === 'center')) && !setup.diffOddEven;
      for (let i = 0; i <= lastSec; i++) updateSec(i, (d) => {
        (['def', 'first', 'even'] as Variant[]).forEach((v) => (['hdr', 'ftr'] as const).forEach((pp) => (d.hf[v][pp] = d.hf[v][pp].map(stripPageNo) as Slots)));
        if (needOE) d.hf.even = JSON.parse(JSON.stringify(d.hf.def));
        return d;
      });
      setSetup((x) => ({ ...x, pnPos: p, diffOddEven: needOE ? true : x.diffOddEven }));
      notify(needOE ? 'Đã đặt số trang ở vị trí tùy chỉnh. Đã bật "Trang chẵn và lẻ khác" để số trang đổi bên theo gáy sách.' : 'Đã đặt số trang ở vị trí tùy chỉnh.');
    } else setSetup((x) => ({ ...x, pnPos: null }));
  };
  /** Liên kết với trước: bật/tắt cho các ô chọn của section i (tắt = chép nội dung đang hiện thành nội dung riêng, như Word) */
  const setLink = (i: number, cells: [HfPart, number][], on: boolean) => {
    if (i <= 0) return notify('Section đầu tiên không có section trước để liên kết.');
    const eff = effHF(secs, i);
    updateSec(i, (d) => {
      cells.forEach(([pp, x]) => {
        if (!on && d.link[pp][x]) (['def', 'first', 'even'] as Variant[]).forEach((v) => (d.hf[v][pp][x] = eff[v][pp][x]));
        d.link[pp][x] = on;
      });
      // bỏ liên kết cả phần → giữ luôn kiểu trình bày đang hiện
      (['hdr', 'ftr'] as const).forEach((pp) => { if (!on && cells.some(([q]) => q === pp)) (['def', 'first', 'even'] as Variant[]).forEach((v) => setHfStyle(d.hf[v], pp, pp === 'hdr' ? eff[v].hs : eff[v].fs, pp === 'hdr' ? eff[v].hx : eff[v].fx)); });
      return d;
    });
  };
  /** Đánh số trang: một section hoặc cả tài liệu (section đầu bắt đầu từ N, các section sau đánh tiếp) */
  const applyPn = (target: number | 'all', pn: SecPn) => {
    if (target === 'all') { for (let i = 0; i <= lastSec; i++) updateSec(i, (d) => ({ ...d, pn: i === 0 ? { ...pn, restart: true } : { restart: false, start: 1, fmt: pn.fmt, ...(pn.chap ? { chap: pn.chap } : {}) } })); return; }
    updateSec(target, (d) => ({ ...d, pn: target === 0 ? { ...pn, restart: true } : pn }));
  };
  /** Sửa thiết kế (đường kẻ, dải màu, bảng, cột) của một phần: section nguồn của kiểu, loại trang đang sửa */
  const editDesign = (part: HfPart, f: (x: HfDeco, h: HF) => HfDeco | void) => {
    const v: Variant = hfEdit ? variantOf(hfEdit.k) : 'def';
    updateSec(styleSrcOf(secs, curSec(), part), (d) => { const h = d.hf[v], x0 = designOf(h, part), x = tidy(f(x0, h) ?? x0); setHfStyle(h, part, x ? stOf(x) : 'plain', x); return d; });
  };
  /** Sửa danh sách hình vẽ; đường kẻ, dải màu đang có (kể cả của tệp Word) giữ nguyên */
  const editHfShapes = (part: HfPart, f: (l: HfShape[]) => void) => {
    const v: Variant = hfEdit ? variantOf(hfEdit.k) : 'def';
    updateSec(styleSrcOf(secs, curSec(), part), (d) => { const h = d.hf[v], x: HfDeco = { ...((part === 'hdr' ? h.hx : h.fx) ?? {}) }, l = (x.sh ?? []).map((s) => ({ ...s })); f(l); x.sh = l; setHfStyle(h, part, part === 'hdr' ? h.hs : h.fs, tidy(x)); return d; });
  };
  /** Chia cột: cột bị bỏ thì chữ chuyển sang cột còn lại, không mất */
  const setHfCols = (part: HfPart, n: 0 | 1 | 2 | 3) => {
    const own = [0, 1, 2].every((i) => srcOf(secs, curSec(), part, i) === styleSrcOf(secs, curSec(), part));
    editDesign(part, (x, h) => {
      if (n === 3) delete x.cols; else x.cols = n;
      const s = h[part], join = (...a: string[]) => a.filter(Boolean).join('&nbsp; ');
      if (own && n === 1) h[part] = ['', join(s[0], s[1], s[2]), ''];
      else if (own && n === 2 && s[1]) h[part] = !s[0] ? [s[1], '', s[2]] : !s[2] ? [s[0], '', s[1]] : [join(s[0], s[1]), '', s[2]];
    });
  };
  const askNum = async (title: string, unit: string, val: number, max: number, ok: (v: number) => void) => {
    let t = String(val).replace('.', ',');
    const r = await askChoice(<label className="field">{title} ({raw(unit)})<input defaultValue={t} autoFocus inputMode="decimal" onChange={(e) => (t = e.target.value)} style={{ width: 120 }} /></label>, [{ id: 'ok', label: 'Đồng ý', primary: true }, { id: 'cancel', label: 'Hủy' }], title);
    if (r !== 'ok') return;
    const n = parseFloat(t.replace(',', '.'));
    if (!Number.isFinite(n) || n < 0 || n > max || (unit === 'pt' && title === 'Độ dày nét' && n < 0.25)) return notify(`Nhập một số từ 0 đến ${max}.`);
    ok(Math.round(n * 100) / 100);
  };
  /** Lưu đầu/chân trang đang hiện (đã thiết kế) thành mẫu của tôi – dùng lại cho tài liệu khác */
  const saveHfTpl = async (part: HfPart) => {
    const ls = lastSlot.current;
    if (ls && ls.part === part) saveSlot(ls.sec, ls.v, ls.part, ls.i, ls.el);
    const sec = curSec();
    const h = effHF(secs, sec)[hfEdit ? variantOf(hfEdit.k) : 'def'];
    const slots = [0, 1, 2].map((x) => (ls && ls.part === part && ls.i === x ? slotText(ls.el) : h[part][x])) as Slots;
    const st0 = part === 'hdr' ? h.hs : h.fs, x0 = part === 'hdr' ? h.hx : h.fx;
    if (slots.every((x) => !x) && st0 === 'plain' && !x0) return notify(`${part === 'hdr' ? 'Đầu trang' : 'Chân trang'} đang trống – chưa có gì để lưu.`);
    let name = `${part === 'hdr' ? 'Đầu trang' : 'Chân trang'} của tôi ${hfTpls.filter((t) => t.part === part).length + 1}`;
    const ok = await askChoice(<label className="field">Tên mẫu<input defaultValue={name} autoFocus onChange={(e) => (name = e.target.value)} style={{ width: 300 }} /></label>, [{ id: 'ok', label: 'Lưu mẫu', primary: true }, { id: 'cancel', label: 'Hủy' }], `Lưu ${part === 'hdr' ? 'đầu trang' : 'chân trang'} thành mẫu`);
    if (ok !== 'ok' || !name.trim()) return;
    const next = [...hfTpls.filter((t) => !(t.part === part && t.name === name.trim())), { name: name.trim(), part, s: slots, st: st0, x: x0 }];
    setHfTpls(next); saveHfTpls(next);
    notify(`Đã lưu mẫu "${name.trim()}". Mẫu nằm ở mục "Mẫu của tôi" trong menu ${part === 'hdr' ? 'Đầu trang' : 'Chân trang'}.`);
  };
  const delHfTpl = (t: HfTpl) => { const next = hfTpls.filter((x) => x !== t); setHfTpls(next); saveHfTpls(next); notify(`Đã xóa mẫu "${t.name}".`); };
  /** Bộ sưu tập Đầu trang / Chân trang: mẫu dựng sẵn + mẫu của tôi */
  const hfGallery = (part: HfPart, extra: MenuItem[] = []): MenuItem[] => {
    const mine = hfTpls.filter((t) => t.part === part);
    return [
      ...(part === 'hdr' ? HDR_PRESETS : FTR_PRESETS).map((p) => ({ label: p.name, icon: hfIcon(part, p.ic), onClick: applyHfPreset(part, p.s, p.st) })),
      ...(mine.length ? [{ header: true, label: 'Mẫu của tôi' } as MenuItem, ...mine.map((t) => ({ label: t.name, icon: hfIcon(part, t.st === 'band' ? 'band' : t.st === 'line' ? 'right-rule' : 'three'), onClick: applyHfPreset(part, t.s, t.st, t.x ?? bandDeco(t.st)) }))] : []),
      { sep: true },
      { label: `Lưu ${part === 'hdr' ? 'đầu trang' : 'chân trang'} đang có thành mẫu…`, icon: lucideMenuIcon(Star), onClick: () => void saveHfTpl(part) },
      ...(mine.length ? [{ label: 'Xóa mẫu của tôi…', icon: lucideMenuIcon(Trash2), onClick: async () => {
        const id = await askChoice('Chọn mẫu muốn xóa:', [...mine.map((t, i) => ({ id: String(i), label: t.name })), { id: 'cancel', label: 'Hủy' }], 'Xóa mẫu đầu/chân trang');
        if (id !== 'cancel' && mine[+id]) delHfTpl(mine[+id]);
      } }] : []),
      ...extra,
    ];
  };
  /** Chèn ảnh/logo vào ô đầu/chân trang đang chọn (cao 12 mm, đổi được bằng Cỡ ảnh) */
  const insertLogo = (src: string, hMm = 12) => {
    const ls = lastSlot.current;
    if (!hfEdit || !ls) return notify('Nhấp đúp vào đầu trang hoặc chân trang, đặt con trỏ vào ô cần chèn logo.');
    ls.el.focus();
    const sel = window.getSelection()!;
    if (!sel.rangeCount || !ls.el.contains(sel.anchorNode)) placeCaret(ls.el, true);
    slotCaretFix();
    insertHtmlCmd(`<img src="${src}" style="height:${Math.round(hMm * MM)}px">`);
    saveSlot(ls.sec, ls.v, ls.part, ls.i, ls.el);
  };
  /** Lệnh trên thẻ Đầu trang & Chân trang đổi dữ liệu section: ghi ô đang gõ trước (bấm nút trên thanh lệnh không làm ô mất tiêu điểm),
   *  vẽ lại rồi mới chạy lệnh trên dữ liệu mới nhất – không thì chữ vừa gõ bị mất */
  const hfActs = useRef<Record<string, (...a: never[]) => void>>({});
  const hfRun = (id: string, ...a: unknown[]) => {
    const el = document.activeElement as HTMLElement | null, slot = el?.closest('.hf .slot') ? el : null;
    if (slot) flushSync(() => slot.blur());
    (hfActs.current[id] as (...x: unknown[]) => void)?.(...a);
  };
  const ALL_CELLS: [HfPart, number][] = [['hdr', 0], ['hdr', 1], ['hdr', 2], ['ftr', 0], ['ftr', 1], ['ftr', 2]];
  hfActs.current.first = ((i: number) => updateSec(i, (d) => ({ ...d, first: !d.first }))) as never;
  hfActs.current.oe = () => setSetup((s) => ({ ...s, diffOddEven: !s.diffOddEven }));
  hfActs.current.link = ((i: number, cells: [HfPart, number][], on: boolean) => setLink(i, cells, on)) as never;
  hfActs.current.design = editDesign as never; hfActs.current.shapes = editHfShapes as never; hfActs.current.cols = setHfCols as never;
  hfActs.current.goto = ((d: -1 | 1) => gotoSec(d)) as never;
  /** Chuyển tới đầu/chân trang của section trước/sau */
  const gotoSec = (d: -1 | 1): void => {
    if (!hfEdit) return;
    const i = secOfPage(hfEdit.k) + d;
    const r = i >= 0 && i <= lastSec ? secPages(i) : null;
    if (!r) return notify(d < 0 ? 'Đây là section đầu tiên.' : 'Đây là section cuối cùng.');
    setHfEdit({ k: r[0], part: hfEdit.part });
    requestAnimationFrame(() => reveal(scrollEl?.querySelectorAll('.body-sec .sheet-ov')[r[0]], { block: 'center', behavior: 'smooth' }));
  };
  const insertField = (f: string) => () => {
    const ls = lastSlot.current;
    if (!hfEdit || !ls) return notify('Nhấp đúp vào đầu trang hoặc chân trang trước.');
    ls.el.focus();
    const sel = window.getSelection()!;
    if (!sel.rangeCount || !ls.el.contains(sel.anchorNode)) placeCaret(ls.el, true);
    insertHtmlCmd(slotHtml(`{${f}}`, '#', '#', docTitle) + '&nbsp;');
    saveSlot(ls.sec, ls.v, ls.part, ls.i, ls.el);
  };
  /* ---------- đậm nhạt, ảnh trong đầu/chân trang ---------- */
  const hfV = () => (hfEdit ? variantOf(hfEdit.k) : 'def'), hfOf = (part: HfPart) => { const h = effHF(secs, curSec())[hfV()]; return part === 'hdr' ? h.hx : h.fx; };
  const hfTbCols = (part: HfPart) => hfOf(part)?.tb?.ws.length ?? 1;
  const hfSelShape = () => (hfSel ? hfOf(hfSel.part)?.sh?.[hfSel.i] : undefined);
  const hfPageEl = () => (hfEdit ? docRef.current?.querySelector<HTMLElement>(`.sheet-ov[data-hk="${hfEdit.k}"]`) ?? null : null);
  const hfPickPct = (ok: (v: number) => void, now: number) => void askNum('Độ đậm', '%', now, 100, ok);
  const hfDelShape = (s: { part: HfPart; i: number }) => { setHfSel(null); hfRun('shapes', s.part, (l: HfShape[]) => { l.splice(s.i, 1); }); };
  const hfEditAt = (s: { part: HfPart; i: number }, f: (q: HfShape) => void) => hfRun('shapes', s.part, (l: HfShape[]) => { if (l[s.i]) f(l[s.i]); });
  const setOp = (q: HfShape, a: number) => { if (a >= 0.999) delete q.o; else q.o = Math.round(a * 100) / 100; };
  /** sửa ảnh đang chọn trong ô rồi ghi ô */
  const hfPicEdit = (f: (im: HTMLImageElement) => void) => {
    const s = hfPic; if (!s) return; const im = hfPicEl(hfPageEl(), s, hfTbCols(s.part), HF_CELL), sl = im?.closest<HTMLElement>('.slot'); if (!im || !sl) return;
    f(im); saveSlot(curSec(), hfV(), s.part, s.i, sl);
  };
  const hfPicDel = () => { hfPicEdit((im) => im.remove()); setHfPic(null); };
  /** ảnh trong dòng → ảnh đặt tự do ở r (px của trang); không có r: giữ đúng chỗ đang đứng */
  const hfPicFree = (r0?: HfRect) => {
    const s = hfPic, ov = hfPageEl(), im = s && hfPicEl(ov, s, hfTbCols(s.part), HF_CELL); if (!s || !im || !ov) return;
    const a = ov.getBoundingClientRect(), b = im.getBoundingClientRect(), z = a.width / pgPx(s.k).w || 1, r = r0 ?? { x: (b.left - a.left) / z, y: (b.top - a.top) / z, w: b.width / z, h: b.height / z }, src = im.src, o = im.style.opacity ? +im.style.opacity : 1, q = (v: number) => Math.round(v * 100) / 100, n = hfOf(s.part)?.sh?.length ?? 0;
    flushSync(() => { hfPicEdit((x) => x.remove()); setHfPic(null); });
    hfRun('shapes', s.part, (l: HfShape[]) => { l.push({ k: 'pic', x: q(r.x), y: q(r.y), w: q(r.w), h: q(r.h), s: 'single', lw: 0, c: '#000000', src, ...(o < 1 ? { o } : {}) }); });
    setHfSel({ part: s.part, i: n });
  };
  /** ảnh đặt tự do → trở lại ô chữ gần nhất theo chiều ngang */
  hfActs.current.inline = ((part: HfPart, i: number) => {
    const v = hfV(), pg = pgPx(hfEdit!.k), cols = hfOf(part)?.cols ?? 3;
    updateSec(styleSrcOf(secs, curSec(), part), (d) => {
      const h = d.hf[v], x: HfDeco = { ...((part === 'hdr' ? h.hx : h.fx) ?? {}) }, l = [...(x.sh ?? [])], [q] = l.splice(i, 1); if (!q) return d;
      const f = (q.x + q.w / 2 - pg.ml) / (pg.w - pg.ml - pg.mr), at = cols === 1 ? 1 : cols === 2 ? (f < 0.5 ? 0 : 2) : f < 0.34 ? 0 : f < 0.67 ? 1 : 2;
      h[part][at] += `<img src="${q.src}" style="height:${Math.round(q.h)}px${q.o ? `;opacity:${q.o}` : ''}">`; x.sh = l; setHfStyle(h, part, part === 'hdr' ? h.hs : h.fs, tidy(x)); return d;
    });
  }) as never;
  const hfSizes = (cur: number, set: (px: number) => void): MenuItem[] => [...[8, 10, 12, 15, 18, 20, 25, 30, 40].map((mm) => ({ label: `Cao ${mm} mm`, icon: null, checked: Math.round(cur / MM) === mm, onClick: () => set(mm * MM) })), { sep: true }, { label: 'Nhập số khác…', icon: null, onClick: () => void askNum('Chiều cao ảnh', 'mm', Math.round((cur / MM) * 10) / 10, 200, (v) => set(Math.max(1, v) * MM)) }];
  const hfPicMenu = (): MenuItem[] => {
    const im = hfPic && hfPicEl(hfPageEl(), hfPic, hfTbCols(hfPic.part), HF_CELL); if (!im) return [];
    return [
      { label: 'Độ đậm nhạt', icon: lucideMenuIcon(Contrast), sub: () => fadeMenu(im.style.opacity ? +im.style.opacity : 1, (a) => hfPicEdit((x) => { x.style.opacity = a < 0.999 ? String(a) : ''; }), hfPickPct) },
      { label: 'Cỡ ảnh', icon: lucideMenuIcon(Scaling), sub: hfSizes(parseFloat(im.style.height) || im.offsetHeight, (px) => hfPicEdit((x) => { x.style.height = Math.round(px) + 'px'; })) },
      { label: 'Đặt tự do trên trang', icon: lucideMenuIcon(Move), onClick: () => hfPicFree() },
      { sep: true }, { label: 'Xóa ảnh', icon: lucideMenuIcon(Trash2), onClick: hfPicDel },
    ];
  };
  /** menu chuột phải của một hình vẽ hoặc ảnh đặt tự do trong đầu/chân trang */
  const hfShapeMenu = (s: { part: HfPart; i: number }): MenuItem[] => {
    const q = hfOf(s.part)?.sh?.[s.i]; if (!q) return [];
    const pic = q.k === 'pic', flat = q.k === 'line' || q.k === 'arrow', E = (f: (x: HfShape) => void) => hfEditAt(s, f);
    return [
      { label: 'Độ đậm nhạt', icon: lucideMenuIcon(Contrast), sub: () => fadeMenu(q.o ?? 1, (a) => E((x) => setOp(x, a)), hfPickPct) },
      ...(pic ? [
        { label: 'Cỡ ảnh', icon: lucideMenuIcon(Scaling), sub: hfSizes(q.h, (px) => E((x) => { x.w = Math.round((x.w * px * 100) / x.h) / 100; x.h = Math.round(px * 100) / 100; })) },
        { label: 'Đưa vào dòng chữ', icon: lucideMenuIcon(Move), onClick: () => { setHfSel(null); hfRun('inline', s.part, s.i); } },
      ] : [
        ...(flat ? [] : [{ label: 'Tô nền', icon: lucideMenuIcon(PaintBucket), subCols: 10, sub: () => colorMenu((c) => E((x) => { if (c) { if (!x.f) x.b = 1; x.f = c; } else { delete x.f; delete x.b; } }), 'Không tô nền', q.f ?? '') }]),
        { label: 'Màu nét', icon: lucideMenuIcon(PenLine), subCols: 10, sub: () => colorMenu((c) => E((x) => { x.c = c || '#000000'; }), undefined, q.c) },
        { label: 'Độ dày nét', icon: lucideMenuIcon(Minus), sub: [0.5, 1, 1.5, 2.25, 3, 4.5, 6].map((w) => ({ label: String(w).replace('.', ',') + ' pt', icon: null, checked: q.lw === w, onClick: () => E((x) => { x.lw = w; }) })) },
      ] as MenuItem[]),
      { label: q.b ? 'Đưa ra trước chữ' : 'Đưa ra sau chữ', icon: lucideMenuIcon(Layers), onClick: () => E((x) => { if (x.b) delete x.b; else x.b = 1; }) },
      { sep: true }, { label: pic ? 'Xóa ảnh' : 'Xóa hình', icon: lucideMenuIcon(Trash2), onClick: () => hfDelShape(s) },
    ];
  };
  /** đổi đậm nhạt của chữ: phần đang chọn trong ô, không chọn gì thì cả đầu trang (chân trang) */
  const hfFadeText = (part: HfPart, a: number) => {
    const ls = lastSlot.current, sl = getSelection(), rg = sl?.rangeCount ? sl.getRangeAt(0) : null, one = ls && rg && !rg.collapsed && ls.el.isConnected && ls.el.contains(rg.commonAncestorContainer) ? rg.cloneRange() : null;
    if (one) { fadeText(ls!.el, a, one, withAlpha); saveSlot(ls!.sec, ls!.v, ls!.part, ls!.i, ls!.el); return; }
    const hf = hfPageEl()?.querySelector(`.hf.${part}`), cols = hfTbCols(part); let c = 0;
    hf?.querySelectorAll<HTMLElement>('.slot').forEach((el) => { const m = /\bs([012])\b/.exec(el.className), i = m ? +m[1] : HF_CELL + Math.floor(c / cols) * 20 + (c++ % cols); fadeText(el, a, null, withAlpha); saveSlot(curSec(), hfV(), part, i, el); });
  };
  const hfFadeRows = (): FadeRow[] => {
    const part = hfEdit!.part, x = designOf(effHF(secs, curSec())[hfV()], part), rows: FadeRow[] = [], hf = hfPageEl()?.querySelector(`.hf.${part}`);
    const sl = getSelection(), ls = lastSlot.current, some = !!sl && !sl.isCollapsed && !!ls?.el.contains(sl.anchorNode), im = hfPic && hfPicEl(hfPageEl(), hfPic, hfTbCols(hfPic.part), HF_CELL), sh = hfSelShape();
    const at = some ? sl!.getRangeAt(0).startContainer : Array.from(hf?.querySelectorAll('.slot') ?? []).map((e) => { const w = document.createTreeWalker(e, NodeFilter.SHOW_TEXT); let n: Node | null; while ((n = w.nextNode())) if ((n.textContent ?? '').replace(/\u200b/g, '')) return n; return null; }).find(Boolean) ?? null;
    const tc = at ? getComputedStyle((at.nodeType === 1 ? at : at.parentElement) as Element).color : '';
    if (im) rows.push({ label: 'Ảnh đang chọn', cur: im.style.opacity ? +im.style.opacity : 1, set: (a) => hfPicEdit((q) => { q.style.opacity = a < 0.999 ? String(a) : ''; }) });
    if (sh) rows.push({ label: sh.k === 'pic' ? 'Ảnh đang chọn' : 'Hình đang chọn', cur: sh.o ?? 1, set: (a) => hfEditAt(hfSel!, (q) => setOp(q, a)) });
    rows.push({ label: some ? 'Chữ đang chọn' : part === 'hdr' ? 'Chữ của đầu trang' : 'Chữ của chân trang', cur: tc ? parseColor(tc).a : 1, off: !at, set: (a) => hfFadeText(part, a) });
    if (!im && hf?.querySelector('.slot img')) rows.push({ label: 'Mọi ảnh trong ô chữ', set: (a) => { const cols = hfTbCols(part); let c = 0; hf.querySelectorAll<HTMLElement>('.slot').forEach((el) => { const m = /\bs([012])\b/.exec(el.className), i = m ? +m[1] : HF_CELL + Math.floor(c / cols) * 20 + (c++ % cols), l = el.querySelectorAll('img'); if (!l.length) return; l.forEach((q) => { q.style.opacity = a < 0.999 ? String(a) : ''; }); saveSlot(curSec(), hfV(), part, i, el); }); } });
    if (!sh && x.sh?.length) rows.push({ label: 'Mọi hình vẽ', cur: x.sh.every((q) => (q.o ?? 1) === (x.sh![0].o ?? 1)) ? x.sh[0].o ?? 1 : undefined, set: (a) => hfRun('shapes', part, (l: HfShape[]) => l.forEach((q) => setOp(q, a))) });
    const op = (k: 'f' | 'l' | 'b') => (a: number) => hfRun('design', part, (d: HfDeco) => { const was = d.fill && inkFor(mixOn(d.fill, d.op?.f)); d.op = { ...d.op, [k]: a }; if (k === 'f' && d.fill && (!d.ink || d.ink === was)) d.ink = inkFor(mixOn(d.fill, a)); }); // chữ tự đổi đen, trắng theo dải màu mới
    if (x.fill) rows.push({ label: 'Dải màu', cur: x.op?.f ?? 1, set: op('f') });
    if (x.ln) rows.push({ label: 'Đường kẻ, khung', cur: x.op?.l ?? 1, set: op('l') });
    if (x.tb) rows.push({ label: 'Bảng', cur: x.op?.b ?? 1, set: op('b') });
    return rows;
  };
  /** chuột phải trong đầu/chân trang đang sửa: ảnh có lệnh của ảnh, chữ có lệnh của chữ */
  const hfContext = (e: React.MouseEvent, k: number, part: HfPart) => {
    if (locked || ppMode || view === 'read') return; const t = e.target as HTMLElement, sl = t.closest<HTMLElement>('.slot'), pos = { x: e.clientX, y: e.clientY };
    if (!hfEdit) { e.preventDefault(); e.stopPropagation(); hfAt.current = pos; hfMenuAt.current = pos; flushSync(() => setHfEdit({ k, part })); setHfMenuN((n) => n + 1); return; } // chưa mở đầu/chân trang: mở luôn rồi hiện lệnh
    e.preventDefault(); e.stopPropagation(); if (!sl) { hfMenuAt.current = pos; if (hfEdit.k !== k || hfEdit.part !== part) flushSync(() => setHfEdit({ k, part })); setHfMenuN((n) => n + 1); return; }
    if (t.tagName === 'IMG' && lastSlot.current) {
      const m = /\bs([012])\b/.exec(sl.className), cs = Array.from(sl.closest('.hf')!.querySelectorAll('.slot.cell')).indexOf(sl), cols = hfTbCols(part), s = { k, part, i: m ? +m[1] : HF_CELL + Math.floor(cs / cols) * 20 + (cs % cols), n: Array.from(sl.querySelectorAll('img')).indexOf(t as HTMLImageElement) };
      (document.activeElement as HTMLElement | null)?.blur?.(); flushSync(() => { setHfSel(null); setHfPic(s); }); hfMenuAt.current = pos; setHfMenuN((n) => n + 1); return;
    }
    setCtx({ ...pos, items: hfTextItems() });
  };
  /** các dòng của ô đang sửa (Enter ngắt dòng): nút chữ đầu dòng ở chỗ con trỏ, hoặc mọi dòng có vùng chọn */
  const hfLines = (el: HTMLElement): { first: Node; on: boolean }[] => {
    const out: { first: Node; on: boolean }[] = [], sl = getSelection(), rg = sl?.rangeCount && el.contains(sl.anchorNode) ? sl.getRangeAt(0) : null; let cur: { first: Node; on: boolean } | null = null, blk: Element | null = null;
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      if (/^(BR|DIV|P)$/.test(n.nodeName)) { cur = null; continue; } const bk = (n.nodeType === 1 ? (n as Element) : n.parentElement)?.closest('p, div') ?? el; if (bk !== blk) { blk = bk; cur = null; } if (n.nodeType === 1 && n.nodeName !== 'IMG') continue; if (n.nodeType === 3 && !(n as Text).data) continue;
      if (!cur) out.push((cur = { first: n, on: false })); if (rg?.intersectsNode(n)) cur.on = true;
    }
    if (!out.some((l) => l.on)) out.forEach((l) => { l.on = true; }); return out;
  };
  const HF_PRE = /^([\u00a0 ]*)(?:([•◦▪–+➢✓❖★]|\d+[.)])[\u00a0 ])?/;
  const hfLineEdit = (f: (ind: number, mark: string, i: number) => [number, string]) => {
    const ls = lastSlot.current; if (!ls?.el.isConnected) return; let i = 0;
    hfLines(ls.el).filter((l) => l.on).forEach((l) => { let t = l.first as Text; if (t.nodeType !== 3) { t = document.createTextNode(''); l.first.parentNode!.insertBefore(t, l.first); } const m = HF_PRE.exec(t.data.replace(/^\u200b/, ''))!, [ind, mk] = f(Math.floor(m[1].length / 4), m[2] ?? '', i++); t.data = '\u00a0'.repeat(Math.max(0, ind) * 4) + (mk ? mk + '\u00a0' : '') + t.data.replace(/^\u200b/, '').slice(m[0].length); });
    saveSlot(ls.sec, ls.v, ls.part, ls.i, ls.el);
  };
  hfActs.current.move = ((part: HfPart, i: number, to: number) => updateSec(srcOf(secs, curSec(), part, i), (d) => { const q = d.hf[hfV()][part]; [q[i], q[to]] = [q[to], q[i]]; return d; })) as never;
  const hfTextItems = (): MenuItem[] => {
    if (!hfEdit) return [];
    const part = hfEdit.part, hdr = part === 'hdr', ls = lastSlot.current?.part === part ? lastSlot.current : null, sec = curSec(), x = hfOf(part) ?? {}, pn = secs[sec].pn, sel = getSelection(), none = !sel || sel.isCollapsed;
    const run = (c: string, v?: string) => () => { runCmd(c, v); const l = lastSlot.current; if (l && c !== 'copy') saveSlot(l.sec, l.v, l.part, l.i, l.el); }, fr = hfFadeRows().find((r) => r.label.startsWith('Chữ'))!, cells: [HfPart, number][] = [[part, 0], [part, 1], [part, 2]], linked = sec > 0 && cells.every(([pp, i]) => secs[sec].link[pp][i]);
    const at = ls && ls.i < 3 ? (ls.i as 0 | 1 | 2) : undefined, [r0, c0] = ls && ls.i >= HF_CELL ? [Math.floor((ls.i - HF_CELL) / 20), (ls.i - HF_CELL) % 20] : [-1, -1];
    return hfPartMenu({
      hdr, sec: secName(sec), x, at: r0 >= 0 ? ({ '': 0, c: 1, r: 2 } as const)[x.tb?.t[r0]?.[c0]?.a ?? ''] : at,
      clip: [{ label: 'Cắt', shortcut: 'Ctrl+X', disabled: none, onClick: run('cut') }, { label: 'Sao chép', shortcut: 'Ctrl+C', disabled: none, onClick: run('copy') }, { label: 'Dán', shortcut: 'Ctrl+V', onClick: () => void pasteFromClipboard(null) }],
      look: [{ label: 'Màu chữ', icon: lucideMenuIcon(Baseline), disabled: none, subCols: 10, sub: () => colorMenu((c) => run('foreColor', c || '#000000')()) }, { label: 'Độ đậm nhạt', icon: lucideMenuIcon(Contrast), disabled: fr.off, sub: () => fadeMenu(fr.cur, fr.set, hfPickPct) }],
      font: () => { ls?.el.focus(); const s = getSelection(); if (ls && s && s.isCollapsed) { const r = document.createRange(); r.selectNodeContents(ls.el); s.removeAllRanges(); s.addRange(r); } if (s?.rangeCount) savedRange.current = s.getRangeAt(0).cloneRange(); setDialog('font'); },
      align: (i) => { if (r0 >= 0) hfRun('design', part, (d: HfDeco) => { const q = d.tb?.t[r0]?.[c0]; if (q) { if (i) q.a = i === 1 ? 'c' : 'r'; else delete q.a; } }); else if (at !== undefined && at !== i) hfRun('move', part, at, i); },
      indent: (d) => hfLineEdit((n, m) => [n + d, m]), bullet: (s) => hfLineEdit((n) => [n, s]), num: () => hfLineEdit((n, _m, i) => [n, `${i + 1}.`]), unlist: () => hfLineEdit(() => [0, '']),
      fmts: PN_FMTS.map(([v, l]) => ({ v, label: l + ', …', on: pn.fmt === v, set: () => applyPn(sec, { ...pn, fmt: v }) })), start: () => void askNum('Số trang bắt đầu từ', '', pn.start, 9999, (v) => applyPn(sec, { ...pn, restart: true, start: Math.round(v) })),
      place: (i) => placePageNo(part, i)(), place2: () => setDialog('pnpos'), noPage: removePageNo, field: (f) => insertField(f)(), pic: () => logoInput.current?.click(),
      table: (r, c) => hfRun('design', part, (d: HfDeco) => { d.tb = { t: Array.from({ length: r }, () => Array.from({ length: c }, () => ({ t: '' }))), ws: Array(c).fill(1), ln: { s: 'single', w: 0.5, c: '#000000' } }; }), hasTable: !!x.tb,
      line: (d) => hfRun('design', part, (q: HfDeco) => { if (d) q.ln = { ...(q.ln ?? { s: 'single', w: 1, c: '#000000', p: 'near' }), ...d }; else delete q.ln; }), askWidth: (cur, ok) => void askNum('Độ dày nét', 'pt', cur, 12, ok),
      dist: hdr ? setup.hdrDist : setup.ftrDist, setDist: (v) => setHfDist(hdr ? 'hdrDist' : 'ftrDist', v), askDist: () => void askNum(hdr ? 'Đầu trang cách mép trên' : 'Chân trang cách mép dưới', 'mm', hdr ? setup.hdrDist : setup.ftrDist, 100, (v) => setHfDist(hdr ? 'hdrDist' : 'ftrDist', v)),
      first: secs[sec].first, setFirst: () => hfRun('first', sec), oe: !!setup.diffOddEven, setOe: () => hfRun('oe'), link: sec ? linked : null, setLink: () => hfRun('link', sec, cells, !linked),
      clear: applyHfPreset(part, ['', '', ''], 'plain'), close: closeHf,
    });
  };
  const hfMenuAt = useRef({ x: 0, y: 0 }), [hfMenuN, setHfMenuN] = useState(0);
  useEffect(() => { if (hfMenuN) setCtx({ ...hfMenuAt.current, items: hfPic ? hfPicMenu() : hfTextItems() }); }, [hfMenuN]); // eslint-disable-line react-hooks/exhaustive-deps
  /** Đóng đầu/chân trang: ghi ô đang gõ trước (rời ô → onBlur). Đóng thẳng thì ô thôi sửa được mà không phát blur – chữ vừa gõ mất */
  const closeHf = () => {
    const a = document.activeElement as HTMLElement | null;
    if (a?.closest('.hf .slot')) a.blur();
    setHfTool('sel'); setHfSel(null); setHfPic(null);
    setHfEdit(null);
  };
  // mở đầu/chân trang (nhấp đúp, menu): con trỏ vào ngay ô ở chỗ vừa nhấp để gõ được luôn
  const hfAt = useRef<{ x: number; y: number } | null>(null);
  useEffect(() => {
    if (!hfEdit) { hfAt.current = null; return; }
    const at = hfAt.current; hfAt.current = null;
    const box = flowRef.current?.closest('.doc')?.querySelector<HTMLElement>('.sheet-ov .hf.editing');
    if (!box || box.contains(document.activeElement)) return;
    const slots = Array.from(box.querySelectorAll<HTMLElement>('.slot')).filter((x) => x.offsetWidth), r = box.getBoundingClientRect();
    if (!slots.length) return;
    const hit = at && slots.find((x) => { const q = x.getBoundingClientRect(); return (x.textContent ?? '').replace(/\u200b/g, '') && at.x >= q.left - 4 && at.x <= q.right + 4; });
    const el = hit || (at ? slots[Math.min(slots.length - 1, Math.max(0, Math.floor(((at.x - r.left) / Math.max(1, r.width)) * slots.length)))] : slots.find((x) => (x.textContent ?? '').replace(/\u200b/g, '') || x.querySelector('img')) ?? slots[0]);
    el.focus({ preventScroll: true });
    const c = at && hit ? document.caretRangeFromPoint?.(at.x, at.y) : null;
    if (c && el.contains(c.startContainer)) { const sl = getSelection(); sl?.removeAllRanges(); sl?.addRange(c); } else placeCaret(el, true);
  }, [hfEdit]);
  useEffect(() => {
    if (!hfEdit) return;
    const down = (e: MouseEvent) => {
      const t = e.target as HTMLElement;
      if (t.closest('.hf, .hf-draw, .hf-pic') || t.closest('.ribbon-wrap, .ribbon, .tabs, .pop-menu, .dlg')) return;
      if (t.closest('.body-flow, .writer-scroll')) closeHf();
    };
    const esc = (e: KeyboardEvent) => { if (e.key === 'Escape') closeHf(); };
    window.addEventListener('mousedown', down);
    window.addEventListener('keydown', esc);
    return () => { window.removeEventListener('mousedown', down); window.removeEventListener('keydown', esc); };
  }, [hfEdit]);
  useEffect(() => { if (hfEdit) setRequestTab({ id: 'hftab', n: Date.now() }); }, [hfEdit]);

  /* ---------- chế độ Xem trước khi in (giống Word: xem đúng trang in, vẫn nhận xét và duyệt thay đổi) ---------- */
  const openPp = () => { if (pane) { pane.act().preview(); return; } setSplit(null); setView('print'); setFocusMode(false); closeHf(); setPpMode(true); setTimeout(() => setRequestTab({ id: 'ppv', n: Date.now() }), 0); };
  useEffect(() => {
    const k = (e: KeyboardEvent) => {
      if (!activeRef.current) return;
      if ((e.ctrlKey || e.metaKey) && e.key === 'F2') { e.preventDefault(); setPpMode((v) => !v); }
      else if (e.key === 'F7' && !e.ctrlKey && !e.altKey) { e.preventDefault(); if (e.shiftKey) void openThes(); else openSpell(); }
      else if ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && (e.key === 'd' || e.key === 'D') && editorOf(window.getSelection()?.anchorNode ?? null)) { e.preventDefault(); savedRange.current = window.getSelection()!.getRangeAt(0).cloneRange(); setDialog('font'); }
      else if (e.key === 'Escape' && !document.querySelector('.dlg, .pop-menu')) {
        if (ppMode) setPpMode(false);
        else if (view === 'read') { e.preventDefault(); setView('print'); } // thanh Chế độ đọc ghi "Thoát (Esc)"
        else if ((focusMode || pane) && !e.defaultPrevented) { if (pane) pane.act().unfocus(); else setFocusMode(false); }
      }
    };
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  }, [ppMode, view, focusMode]);
  useEffect(() => {
    const ro = ppMode || view === 'read' || protect === 'readonly' || protect === 'comments';
    [bodyRef.current, coverRef.current].forEach((e) => e && (e.contentEditable = ro ? 'false' : 'true'));
  }, [ppMode, protect, view]);
  /** Đổi chế độ hạn chế; tệp có mật khẩu dừng bảo vệ (đặt trong Word) thì hỏi mật khẩu trước */
  const changeProtect = async (v: Protect, label: string) => {
    if (v === protect) return;
    const h = protect !== 'none' && protect === readProtect(protectOrig).mode ? protectHash(protectOrig) : null;
    if (h) {
      let err: string | undefined;
      for (;;) {
        const a = await askPassword('open', displayName, err, undefined, 'Nhập mật khẩu để bỏ hạn chế chỉnh sửa của tệp');
        if (typeof a !== 'string') return;
        if (checkModify('writer', { ...h, word2010: true }, a)) break;
        err = 'Mật khẩu bạn cung cấp không đúng. Hãy kiểm tra phím Caps Lock và chữ hoa, chữ thường.';
      }
      setProtectOrig(undefined);
    }
    if (v === 'readonly' || v === 'comments') { closeHf(); setSelObjs([]); }
    setProtect(v); if (v === 'none') setTrackLocked(false);
    bumpChange();
    notify(v === 'none' ? 'Đã bỏ hạn chế chỉnh sửa.' : `Đã bật bảo vệ: ${label}.`);
  };
  // đang chỉ đọc / chỉ nhận xét: phím tắt và cách nhập nào cũng không sửa được tài liệu, kể cả hoàn tác và đầu/chân trang
  useEffect(() => {
    if (!locked) return;
    const inDoc = (t: EventTarget | null) => { const e = t instanceof Element ? t : null; return !e || e === document.body || !!e.closest('.writer-scroll'); };
    const stop = (e: Event) => { e.preventDefault(); e.stopImmediatePropagation(); };
    const key = (e: KeyboardEvent) => { if (activeRef.current && inDoc(e.target) && isEditKey(e)) { stop(e); notify('Tài liệu đang hạn chế chỉnh sửa.'); } };
    const inp = (e: Event) => { if (activeRef.current && inDoc(e.target)) stop(e); };
    window.addEventListener('keydown', key, true); window.addEventListener('beforeinput', inp, true); window.addEventListener('paste', inp, true); window.addEventListener('cut', inp, true); window.addEventListener('drop', inp, true);
    return () => { window.removeEventListener('keydown', key, true); window.removeEventListener('beforeinput', inp, true); window.removeEventListener('paste', inp, true); window.removeEventListener('cut', inp, true); window.removeEventListener('drop', inp, true); };
  }, [locked]);
  const goPage = (d: number) => {
    if (!scrollEl) return;
    const step = (ph + GAP) * (zoom / 100);
    scrollEl.scrollTo({ top: Math.max(0, Math.round(scrollEl.scrollTop / step + d) * step), behavior: 'smooth' });
  };
  /** thanh trượt của chế độ tập trung: số trang, trang đang xem, mép trên của trang k (tọa độ màn hình) */
  const zenPages = () => {
    const none = { n: 0, at: 0, top: () => 0 }, flow = flowRef.current; if (!paged || !flow || !scrollEl) return none;
    const cov = hasCover ? 1 : 0, vb = scrollEl.getBoundingClientRect(), y = vb.top + vb.height * 0.3, fr = flow.getBoundingClientRect(), z = fr.height / (flow.offsetHeight || 1) || 1;
    const cr = cov ? coverRef.current?.getBoundingClientRect() : undefined, many = mpRef.current?.classList.contains('on') ? Array.from(flow.parentElement!.querySelectorAll<HTMLElement>(':scope > .sheet')) : null;
    const top = (k: number) => (cr && k === 0 ? cr.top : many ? many[k - cov]?.getBoundingClientRect().top ?? fr.top : fr.top + pageTopOf(k - cov) * z);
    let at = 0;
    if (cr && y < cr.bottom && (!many || cr.top > vb.top - cr.height)) at = 0;
    else if (many) { const i = many.findIndex((s) => s.getBoundingClientRect().bottom >= y); at = (i < 0 ? many.length - 1 : i) + cov; }
    else at = Math.max(0, pageAtY((y - fr.top) / z)) + cov;
    return { n: pagesN + cov, at: Math.min(at, pagesN + cov - 1), top };
  };
  const fitOne = () => { const h = (scrollEl?.clientHeight ?? 700) - 40; setZoom(Math.max(30, Math.min(200, Math.floor((h / ph) * 100)))); };
  /** Xem › Một trang (như Word): vừa một trang theo chiều cao, mỗi hàng một trang */
  const viewOnePage = () => { const h = (scrollEl?.clientHeight ?? 700) - 40; const z = Math.max(25, Math.min(200, Math.floor((h / ph) * 100))); setZoom(z); setMpOne(z); };
  /** Xem › Nhiều trang (như Word): hai trang cạnh nhau vừa khung nhìn (màn hình rộng có thể thêm trang) */
  const viewMultiPage = () => {
    const h = (scrollEl?.clientHeight ?? 700) - 40, w = (scrollEl?.clientWidth ?? 900) - 48;
    setZoom(Math.max(25, Math.min(99, Math.floor(Math.min(h / ph, (w - 2) / (2 * pw + MPG)) * 100)))); setMpOne(null); // nhiều trang chỉ khi dưới 100%
  };
  // số trang mỗi hàng: bao nhiêu trang vừa bề ngang khung nhìn ở mức thu phóng hiện tại (như Word tự xếp khi thu nhỏ)
  useLayoutEffect(() => {
    const sc = scrollEl;
    if (!sc) return;
    const calc = () => {
      // từ 100% trở lên: luôn một cột nối tiếp (góp ý 11:33 18/12); thu nhỏ mới xếp nhiều trang, chỉ khi đủ chỗ cho hai trang trở lên
      const ok = view === 'print' && paged && !ppMode && mpOne !== zoom && zoom < 100;
      const avail = (sc.clientWidth - 48) / (zoom / 100);
      const n = ok ? Math.max(1, Math.min(pagesN + (hasCover ? 1 : 0), Math.floor((avail + MPG) / (pw + MPG)))) : 1;
      // trang ngang xen trang dọc: cột CSS phải rộng bằng trang rộng nhất → trang dọc cách nhau rất xa. Như Word: mỗi hàng xếp
      // trang theo đúng bề ngang của nó, sát nhau, ở giữa → dùng lưới bản sao (ô rộng theo trang, xuống hàng tự động)
      if (MP_GRID && !mixed) { setMpCols((o) => (o === n ? o : n)); setMirN(1); }
      else { if (n > 1 && !mirRef.current) liftMarks(); setMirN((o) => (o === n ? o : n)); setMpCols(1); }
      setMirW(avail);
    };
    calc();
    const ro = new ResizeObserver(calc); ro.observe(sc);
    return () => ro.disconnect();
  }, [scrollEl, zoom, pw, pagesN, view, paged, ppMode, mpOne, hasCover, mixed]);
  /* Thu phóng/đổi số trang mỗi hàng giữ đúng trang đang xem như Word (trước đây giữ số px cuộn → nhảy sang trang khác).
     Mốc = trang giấy ở mép trên khung nhìn + phần đã cuộn qua trong trang đó; sau khi xếp lại, cuộn để trang đó về đúng chỗ. */
  const viewAnchor = useRef<{ k: number; f: number } | null>(null);
  const pageEls = () => {
    if (mirRef.current) return Array.from(mirRef.current.children) as HTMLElement[]; // lưới bản sao (WebKit): ô trang
    const host = flowRef.current?.parentElement; if (!host) return [] as HTMLElement[];
    const cov = host.parentElement?.querySelector<HTMLElement>(':scope > .page.cover');
    return [...(cov ? [cov] : []), ...Array.from(host.querySelectorAll<HTMLElement>(':scope > .sheet'))];
  };
  const takeAnchor = () => {
    const sc = scrollEl; if (!sc) return;
    const top = sc.getBoundingClientRect().top + 8;
    const els = pageEls(); let best: { k: number; f: number } | null = null, bd = Infinity;
    els.forEach((el, k) => {
      const r = el.getBoundingClientRect(); if (!r.height) return;
      const d = top < r.top ? r.top - top : top > r.bottom ? top - r.bottom : 0;
      if (d < bd) { bd = d; best = { k, f: Math.max(0, Math.min(1, (top - r.top) / r.height)) }; }
    });
    viewAnchor.current = best;
  };
  const anchorBusy = useRef(false);
  useEffect(() => {
    const sc = scrollEl; if (!sc) return;
    const on = () => { if (!anchorBusy.current) takeAnchor(); };
    sc.addEventListener('scroll', on, { passive: true }); takeAnchor();
    return () => sc.removeEventListener('scroll', on);
  }, [scrollEl]); // eslint-disable-line react-hooks/exhaustive-deps
  const zoomSeen = useRef({ zoom, mpCols, mirN });
  useLayoutEffect(() => {
    const prev = zoomSeen.current; zoomSeen.current = { zoom, mpCols, mirN };
    if (prev.zoom === zoom && prev.mpCols === mpCols && prev.mirN === mirN) return;
    if (mirClick.current) return; // vừa bấm vào một trang của lưới bản sao: cuộn tới đúng chỗ bấm (mirrorClickDone)
    const a = viewAnchor.current, sc = scrollEl; if (!a || !sc) return;
    const go = () => {
      const el = pageEls()[a.k]; if (!el) return;
      const r = el.getBoundingClientRect(), sr = sc.getBoundingClientRect();
      anchorBusy.current = true;
      sc.scrollTop += r.top + a.f * r.height - (sr.top + 8);
      // lưới nhiều trang rộng hơn khung: đưa cột của trang vào giữa
      if (sc.scrollWidth > sc.clientWidth) sc.scrollLeft += r.left + r.width / 2 - (sr.left + sr.width / 2);
      requestAnimationFrame(() => { anchorBusy.current = false; });
    };
    go(); requestAnimationFrame(go);
  }, [zoom, mpCols, mirN]); // eslint-disable-line react-hooks/exhaustive-deps

  /* ---------- lưới nhiều trang bằng bản sao (WebKit) ---------- */
  const buildMirror = () => {
    const mir = mirRef.current, wrap = mpRef.current, sc = scrollEl;
    if (!mir || !wrap || !sc) return;
    const sec = wrap.querySelector<HTMLElement>(':scope > .body-sec'), cov = wrap.querySelector<HTMLElement>(':scope > .page.cover');
    if (!sec) return;
    (mir as HTMLElement & { __io?: IntersectionObserver }).__io?.disconnect();
    mir.replaceChildren();
    const sanitize = (el: HTMLElement) => {
      el.removeAttribute('id'); el.querySelectorAll('[id]').forEach((x) => x.removeAttribute('id'));
      el.querySelectorAll('[contenteditable]').forEach((x) => x.setAttribute('contenteditable', 'false'));
      el.setAttribute('inert', ''); el.setAttribute('aria-hidden', 'true');
      return el;
    };
    type Cell = MirCell;
    let paintAt = 0; const paintLater = () => { if (!paintAt && hasMarks()) paintAt = requestAnimationFrame(() => { paintAt = 0; repaintMarks(); }); };
    // tỉ lệ đang hiển thị: đo lúc dùng, vì đổi mức thu phóng không dựng lại lưới (biến zoom của lượt này có thể đã cũ)
    const zNow = () => scaleOf(sec);
    // đo tài liệu một lần khi trang đầu tiên cần dựng, dùng chung cho mọi ô của lượt này
    let cutter: ReturnType<typeof pageCutter> | undefined;
    const cut = (k: number) => {
      if (cutter === undefined) cutter = pageCutter(sec, Array.from({ length: pagesN }, (_, i) => ({ x: 0, y: pageTopOf(i), w: pgPx(i).w, h: pgPx(i).h })), zNow());
      return cutter?.(k) ?? null;
    };
    const cells: Cell[] = [];
    if (cov) {
      const c = document.createElement('div') as Cell; c.className = 'mp-cell cover'; c.__k = -1;
      c.style.width = cov.offsetWidth + 'px'; c.style.height = cov.offsetHeight + 'px';
      c.__fill = () => { const x = sanitize(cov.cloneNode(true) as HTMLElement); x.style.margin = '0 auto'; c.append(x); c.__map = new Map([[cov, x]]); };
      cells.push(c);
    }
    for (let k = 0; k < pagesN; k++) {
      const top = pageTopOf(k), h = pgPx(k).h;
      const c = document.createElement('div') as Cell; c.className = 'mp-cell'; c.__k = k; c.__top = top;
      const pxw = pgPx(k).w, px0 = W_ALL > pxw ? pageX(k) : 0; c.__left = px0; // ô rộng đúng bằng trang (trang dọc/ngang), cắt đúng chỗ trang trong khung
      c.style.width = pxw + 'px'; c.style.height = h + 'px';
      c.__fill = () => {
        const put = (x: HTMLElement) => {
          sanitize(x);
          // đổi tên lớp khung để các truy vấn '.body-sec …' (đo trang, số trang, kiểm thử) chỉ gặp tài liệu thật
          x.classList.remove('body-sec'); x.classList.add('mpm-sec');
          x.style.position = 'absolute'; x.style.left = -px0 + 'px'; x.style.top = -top + 'px'; x.style.margin = '0';
          c.replaceChildren(x);
        };
        // chỉ chép phần tài liệu nằm trên trang này; lệch so với tài liệu thật thì chép đủ
        const p = cut(k);
        if (p) { put(p.el); if (p.settle(zNow())) { c.__map = p.map; return; } }
        const all = sec.cloneNode(true) as HTMLElement; put(all); c.__map = new Map([[sec, all]]);
      };
      cells.push(c);
    }
    mir.append(...cells);
    // chỉ dựng bản sao cho các trang đang/sắp hiện; giữ lại các trang vừa xem (cuộn qua lại không phải dựng lại), quá 40 trang thì bỏ trang xem lâu nhất
    const live: Cell[] = [], seen = new Set<Cell>();
    const io = new IntersectionObserver((ents) => {
      ents.forEach((e) => { const c = e.target as Cell; if (e.isIntersecting) seen.add(c); else seen.delete(c); });
      ents.forEach((e) => {
        const c = e.target as Cell; if (!e.isIntersecting) return;
        const i = live.indexOf(c); if (i >= 0) live.splice(i, 1);
        live.push(c); if (!c.firstChild) { c.__fill?.(); paintLater(); gridLay.current?.ask(); }
      });
      for (let i = 0; live.length > 40 && i < live.length; ) { if (seen.has(live[i])) i++; else live.splice(i, 1)[0].replaceChildren(); }
    }, { root: sc, rootMargin: '150% 0px' });
    cells.forEach((c) => io.observe(c));
    (mir as HTMLElement & { __io?: IntersectionObserver }).__io = io;
  };
  buildMirRef.current = buildMirror;
  useLayoutEffect(() => { if (mirN > 1) buildMirror(); else (mirRef.current as (HTMLElement & { __io?: IntersectionObserver }) | null)?.__io?.disconnect(); if (mirN <= 1 && hasMarks()) repaintMarks(); }, [mirN > 1, pagesN, hasCover, W_ALL, JSON.stringify(secPx), pgStarts]); // eslint-disable-line react-hooks/exhaustive-deps
  const onMirrorClick = (e: React.MouseEvent) => {
    const c = (e.target as HTMLElement).closest<HTMLElement>('.mp-cell') as MirCell | null;
    if (!c) return;
    const r = c.getBoundingClientRect(), z = zoom / 100;
    mirClick.current = { k: c.__k ?? 0, x: (e.clientX - r.left) / z + (c.__left ?? 0), y: (e.clientY - r.top) / z };
    setMpOne(zoom); // xem một cột ở đúng mức này (như bấm "Một trang" nhưng giữ mức thu phóng)
  };
  useLayoutEffect(() => {
    const m = mirClick.current; if (!m || mirN > 1) return;
    mirClick.current = null;
    const sc = scrollEl, wrap = mpRef.current; if (!sc || !wrap) return;
    const z = zoom / 100;
    const box = m.k < 0 ? wrap.querySelector<HTMLElement>(':scope > .page.cover') : wrap.querySelector<HTMLElement>(':scope > .body-sec');
    if (!box) return;
    const y0 = m.k < 0 ? 0 : pageTopOf(m.k);
    const place = () => {
      const b = box.getBoundingClientRect(), sr = sc.getBoundingClientRect();
      return { x: b.left + m.x * z, y: b.top + (y0 + m.y) * z, sr };
    };
    let p = place();
    sc.scrollTop += p.y - (p.sr.top + p.sr.height / 2);
    p = place();
    const d = document as Document & { caretRangeFromPoint?: (x: number, y: number) => Range | null };
    const rg = d.caretRangeFromPoint?.(p.x, p.y);
    const ed = m.k < 0 ? coverRef.current : bodyRef.current;
    if (rg && ed?.contains(rg.startContainer)) {
      ed.focus({ preventScroll: true });
      const s = window.getSelection(); s?.removeAllRanges(); s?.addRange(rg);
    } else ed?.focus({ preventScroll: true });
  }, [mirN]); // eslint-disable-line react-hooks/exhaustive-deps
  /** Bấm vào phần giấy trắng quanh chữ (dưới đoạn cuối, hai bên lề): con trỏ về chỗ gần nhất trong dòng ngang đó, dưới đoạn cuối thì về
      dòng cuối. Vùng soạn thảo chỉ cao tới đoạn cuối nên trình duyệt coi đó là bấm ra ngoài: mất con trỏ, gõ không ra chữ. */
  const paperDown = useRef<MouseEvent | null>(null);
  const onPaperClick = (e: React.MouseEvent) => {
    const d = paperDown.current, ed = bodyRef.current; paperDown.current = null;
    // kéo để chọn, nút chuột khác, lệnh đang dùng cú bấm (đặt hình, vẽ bảng…): không động vào con trỏ
    if (!d || !ed || e.target !== e.currentTarget || e.shiftKey || d.defaultPrevented || e.defaultPrevented || Math.hypot(e.clientX - d.clientX, e.clientY - d.clientY) > 4) return;
    if (ed.getAttribute('contenteditable') === 'false' || (document.activeElement && document.activeElement !== document.body && document.activeElement !== ed)) return;
    const r = ed.getBoundingClientRect(), last = lastShownChild(ed)?.getBoundingClientRect() ?? r;
    if (e.clientY < r.top) return; // vùng đầu trang: bấm đúp để sửa đầu trang
    const x = Math.min(r.right - 2, Math.max(r.left + 1, e.clientX)), y = Math.min(last.bottom - 2, e.clientY);
    const rg = document.caretRangeFromPoint?.(x, y);
    ed.focus({ preventScroll: true });
    if (rg && ed.contains(rg.startContainer)) { const sl = getSelection(); sl?.removeAllRanges(); sl?.addRange(rg); } else if (e.clientY >= last.bottom) placeCaret(ed, true);
  };
  const fitWidth = () => { const w = (scrollEl?.clientWidth ?? 900) - 60; setZoom(Math.max(30, Math.min(200, Math.floor((w / pw) * 100)))); };

  /* ---------- đánh số, danh sách nhiều cấp, đánh số đề mục, mục lục ---------- */
  const curOl = (): HTMLOListElement | null => {
    const s = window.getSelection();
    const n = s?.anchorNode;
    return ((n?.nodeType === 1 ? n : n?.parentElement) as HTMLElement | null)?.closest('ol') ?? null;
  };
  /** Mục của danh sách đánh số MỘT cấp có con trỏ (null nếu không ở đó) */
  const curLi = (): HTMLElement | null => {
    const n = window.getSelection()?.anchorNode;
    const li = ((n?.nodeType === 1 ? n : n?.parentElement) as HTMLElement | null)?.closest<HTMLElement>('li') ?? null;
    // danh sách đánh số lồng trong mục danh sách khác (vd. số dưới gạch đầu dòng) cũng đánh số lại được: tách danh sách con
    return li && li.parentElement?.tagName === 'OL' && !li.parentElement.closest('ol.ml-dec') && editorOf(li) ? li : null;
  };
  /** đoạn đánh số theo kiểu (kiểu tự tạo / kiểu Word có đánh số – data-sn) đang chứa con trỏ */
  const curSn = (): HTMLElement | null => {
    const n = window.getSelection()?.anchorNode;
    const el = ((n?.nodeType === 1 ? n : n?.parentElement) as HTMLElement | null)?.closest<HTMLElement>('[data-sn]:not(li)') ?? null;
    return el && editorOf(el) && styleNumStart(el, allStRef.current) !== null ? el : null;
  };
  const snRenum = (el: HTMLElement, v: number | null) => {
    if (v === null) delete el.dataset.nstart; else el.dataset.nstart = String(v);
    relayoutRef.current(); afterChange();
    notify(v === null ? 'Số chạy tiếp từ đoạn đánh số phía trên.' : `Đã đánh số lại từ ${v} tại đoạn này.`);
  };
  const restartNum = () => { restore(); const sn = curSn(); if (sn) return snRenum(sn, styleNumStart(sn, allStRef.current)); const li = curLi(); if (!li) return notify('Đặt con trỏ vào mục danh sách đánh số.'); restartNumbering(li); afterChange(); notify('Đã đánh số lại từ đầu tại mục này.'); };
  const continueNum = () => { restore(); const sn = curSn(); if (sn) return snRenum(sn, null); const li = curLi(); if (!li) return notify('Đặt con trỏ vào mục danh sách đánh số.'); continueNumberingAt(li); afterChange(); notify('Số chạy tiếp từ danh sách phía trên.'); };
  /** vùng chọn nhiều khối: đưa cả vùng vào danh sách như Word (relist); null khi chỉ có một khối hoặc không có gì để đưa vào */
  const relistSel = (tag: 'ul' | 'ol', look: (x: { made: HTMLElement[]; had: HTMLElement[] }) => void = () => undefined) => { const s = window.getSelection(); if (!s?.rangeCount || s.isCollapsed) return null; const bs = selBlocks(); return bs.length > 1 ? offline(editorOf(bs[0]) as HTMLElement | null, bs.length, () => { const x = relist(bs, tag); if (x) look(x); return x; }) : null; };
  const applyNum0 = (f: NumFmt | null) => {
    restore();
    const cells = selectedCells();
    if (cells.length) { // đánh số cột STT trong bảng
      const on = !cells.every((c) => c.classList.contains('td-num'));
      cells.forEach((c) => { c.classList.toggle('td-num', on); if (on) c.textContent = ''; });
      afterChange();
      return;
    }
    if (f && relistSel('ol', (x) => {
      const top = (x.made.length ? x.made : x.had).filter((l) => !l.parentElement?.closest('ul, ol'));
      top.forEach((l, i) => { l.dataset.nf = f.id; markListEdit(l); l.classList.remove('ml-dec'); if (x.made.length && !l.style.getPropertyValue('--start')) l.dataset.cont = i ? 'all' : ''; });
      if (bodyRef.current) renumberLists(bodyRef.current); // số đặt luôn lúc này: để tới lúc chia trang thì phải dàn lại lần nữa
    })) {
      setRecentNum((r) => [f.id, ...r.filter((x) => x !== f.id)].slice(0, 3)); afterChange(); return;
    }
    let ol = curOl();
    if (!f) { if (ol) dropList(selBlocks()); afterChange(); return; }
    const fresh = !ol;
    if (!ol) { if (!enlist(selBlocks(), 'ol')) { document.execCommand('insertOrderedList'); if (bodyRef.current) unwrapListsInP(bodyRef.current); } ol = curOl(); }
    if (ol) { ol.dataset.nf = f.id; markListEdit(ol); ol.classList.remove('ml-dec'); if (fresh && !ol.style.getPropertyValue('--start')) ol.dataset.cont = ''; }
    setRecentNum((r) => [f.id, ...r.filter((x) => x !== f.id)].slice(0, 3));
    afterChange();
  };
  /** Lệnh danh sách (execCommand, dựng lại danh sách) đưa con trỏ về đầu đoạn; Word giữ con trỏ/vùng chọn tại chỗ → đặt lại
   *  đúng nút chữ + vị trí cũ nếu nút còn trong tài liệu */
  const keepCaret = (fn: () => void) => {
    restore();
    const s = window.getSelection();
    const blkOf = (n: Node | null) => (n ? (n.nodeType === 3 ? n.parentElement : (n as Element))?.closest('li, p, h1, h2, h3, h4, h5, h6, td, th') ?? null : null);
    // vị trí theo số ký tự tính từ đầu khối (nút chữ có thể bị thay khi đổi p ↔ li)
    const offIn = (b: Element, n: Node, o: number) => { const r = document.createRange(); r.selectNodeContents(b); try { r.setEnd(n, o); } catch { return 0; } return r.toString().length; };
    const r0 = s?.rangeCount ? s.getRangeAt(0) : null;
    const b0 = r0 && r0.collapsed ? blkOf(r0.startContainer) : null;
    const k = b0 && r0 ? offIn(b0, r0.startContainer, r0.startOffset) : -1;
    fn();
    if (k <= 0 || !s?.rangeCount) return;
    const b1 = blkOf(s.getRangeAt(0).startContainer); if (!b1 || !editorOf(b1)) return;
    const w = document.createTreeWalker(b1, NodeFilter.SHOW_TEXT); let left = k, t: Node | null;
    while ((t = w.nextNode())) { if (t.parentElement?.closest('ul, ol') !== b1.closest('ul, ol') && b1.tagName === 'LI' && t.parentElement?.closest('li') !== b1) continue; const L = (t as Text).length; if (left <= L) { const r = document.createRange(); r.setStart(t, left); r.collapse(true); s.removeAllRanges(); s.addRange(r); savedRange.current = r.cloneRange(); return; } left -= L; }
  };
  /** Chèn bảng r hàng × c cột tại con trỏ; như Word con trỏ vào ô đầu tiên để gõ ngay (Tab sang ô kế) */
  const insertTableAt = (r: number, c: number) => {
    insertNewTable(makeTable(r, c));
  };
  /** Chèn bảng mới (có đoạn trống phía sau) rồi đưa về cấu trúc bảng của Word: ô chứa đoạn văn, lưới cột đều nhau */
  const insertNewTable = (html: string, look?: TableLook) => oneChange(() => {
    insertHTML(html);
    const s = window.getSelection(); if (!s?.rangeCount) return;
    const n = s.anchorNode; const el = (n?.nodeType === 3 ? n.parentElement : (n as Element | null));
    const blk = el?.closest('.body-ed > *, td > *');
    const t = blk?.tagName === 'TABLE' ? blk as HTMLTableElement : blk?.previousElementSibling?.tagName === 'TABLE' ? blk.previousElementSibling as HTMLTableElement : null;
    const c0 = t?.rows[0]?.cells[0]; if (!t || !c0) return;
    wordTable(t, { equal: true }); if (look) tableLook(t, look);
    const rg = document.createRange(); rg.selectNodeContents(c0.querySelector('p') ?? c0); rg.collapse(true); s.removeAllRanges(); s.addRange(rg); savedRange.current = rg.cloneRange();
  });
  const applyNum = (f: NumFmt | null) => keepCaret(() => applyNum0(f));
  const applyBullet = (sym: string | null, color?: string) => { const cells = selCells(); if (cells.length) oneChange(() => eachCell(cells, () => applyBullet0(sym, color), true)); else keepCaret(() => applyBullet0(sym, color)); };
  const setNumValue = (mode: 'new' | 'continue', v: number) => {
    restore();
    const sn = curSn(); if (sn) return snRenum(sn, mode === 'new' ? v : null);
    const ol = curOl();
    if (!ol) return notify('Đặt con trỏ vào danh sách đánh số.');
    delete ol.dataset.cont; // người dùng đặt số tay → không tự chạy tiếp nữa
    if (mode === 'new') { ol.style.setProperty('--start', String(v - 1)); ol.start = v; }
    else {
      const all = Array.from(bodyRef.current?.querySelectorAll('ol') ?? []).filter((o) => !o.parentElement?.closest('ol'));
      const prev = all[all.indexOf(ol) - 1];
      if (!prev) return notify('Không có danh sách nào phía trên để nối tiếp.');
      const st = +(prev.style.getPropertyValue('--start') || 0) + prev.querySelectorAll(':scope > li').length;
      ol.style.setProperty('--start', String(st)); ol.start = st + 1;
      if (prev.dataset.nf) ol.dataset.nf = prev.dataset.nf;
    }
    afterChange();
  };
  /* ---------- dấu đầu dòng tùy chỉnh (thư viện, theo cấp, tự định nghĩa) ---------- */
  const curUls = (): HTMLUListElement[] => {
    const bs = selBlocks();
    const set = new Set<HTMLUListElement>();
    bs.forEach((b) => { const u = b.closest('ul') as HTMLUListElement | null; if (u && editorOf(u)) set.add(u); });
    if (!set.size) { const n = window.getSelection()?.anchorNode; const u = ((n?.nodeType === 1 ? n : n?.parentElement) as HTMLElement | null)?.closest('ul') as HTMLUListElement | null; if (u) set.add(u); }
    return [...set];
  };
  const applyBullet0 = (sym: string | null, color?: string) => {
    restore();
    let uls = curUls();
    if (!sym) { if (uls.length) dropList(selBlocks()); afterChange(); return; }
    if (relistSel('ul', (x) => [...x.had, ...x.made].forEach((u) => setUlBullet(u, sym, color)))) { setLastBu(sym); setRecentBu((r) => [sym, ...r.filter((x) => x !== sym)].slice(0, 6)); afterChange(); refresh(); return; }
    if (!uls.length) { if (!enlist(selBlocks(), 'ul')) { document.execCommand('insertUnorderedList'); if (bodyRef.current) unwrapListsInP(bodyRef.current); } uls = curUls(); }
    uls.forEach((u) => setUlBullet(u, sym, color));
    setLastBu(sym);
    setRecentBu((r) => [sym, ...r.filter((x) => x !== sym)].slice(0, 6));
    afterChange(); refresh();
  };
  /* ---------- lệnh trên chính số, ký tự đầu dòng (chuột phải tại chỗ) ---------- */
  const mkAct = useRef<Mark | null>(null); // số đang chờ hộp thoại (kiểu số, ký tự, số bắt đầu) trả lời
  const markSame = (m: Mark, scope = mkScope.current) => (scope === 'one' ? [m.el] : sameLevel(editorOf(m.el) as HTMLElement, m, markFrom));
  const mkCaret = (el: HTMLElement) => { const r = document.createRange(); r.selectNodeContents(el); const t = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode(); if (t) r.setStart(t, 0); r.collapse(true); (editorOf(el) as HTMLElement | null)?.focus({ preventScroll: true }); const s = window.getSelection(); s?.removeAllRanges(); s?.addRange(r); savedRange.current = r.cloneRange(); };
  /** sau lệnh: khối có thể đã đổi thẻ (đoạn ↔ mục) → tìm lại số tại con trỏ để giữ vùng tô */
  const markAgain = (el: HTMLElement) => { const n = window.getSelection()?.anchorNode, x = el.isConnected ? el : ((n?.nodeType === 1 ? n : n?.parentElement) as HTMLElement | null)?.closest<HTMLElement>('li, p, h1, h2, h3, [data-ps]') ?? null; mkSel.current = markFrom(x); drawMarksRef.current(); };
  const markDone = (el: HTMLElement, lay = true) => { if (lay) relayoutRef.current(); refresh(); afterChange(); markAgain(el); };
  const editNumStyle = (el: HTMLElement, f: (n: StyleNum, k: number) => StyleNum) => {
    const i = styleNumOf(el, allStRef.current), d = allStRef.current.find((x) => x.id === el.dataset.ps); if (!i || !d) return;
    saveStyle({ ...d, para: { ...d.para, num: f({ ...i.n, lv: i.n.lv ? i.n.lv.map((x) => (x ? { ...x } : x)) : undefined }, i.lvl) } }, false);
  };
  const editHead = (level: number, f: (l: HeadLevel) => HeadLevel) => { if (!headNum) return; const s = extendSpec(headNum); setHeadNum({ id: 'custom', name: 'Tùy chỉnh', lv: s.lv.map((l, i) => (i === level - 1 ? f({ ...l }) : l)) }); };
  const markLevel = (m: Mark, to: number) => {
    const d = to - m.level; if (!d) return; let el = m.el;
    if (m.kind === 'li') {
      const sel = selBlocks().filter((b) => b.tagName === 'LI'), lis = sel.length > 1 && sel.includes(el) ? sel : [el];
      for (let k = 0; k < Math.abs(d); k++) { if (d > 0) indentLis(lis); else if (!outdentLis(lis)) break; }
    } else if (m.kind === 'sn') setStyleNumLevel(el, allStRef.current, to - 1);
    else { const n = Array.from(bodyRef.current?.querySelectorAll(HEAD_QUERY) ?? []).indexOf(el); mkCaret(el); applyStyleId('Heading' + to); el = bodyRef.current?.querySelectorAll<HTMLElement>(HEAD_QUERY)[n] ?? el; }
    markDone(el);
  };
  const markKind = (m: Mark, k: MarkKindChange) => {
    const up = (t: string, l: number) => ('multi' in k ? Array.from({ length: l }, (_, i) => `%${i + 1}`).join('.') + '.' : t);
    if (m.kind === 'li') {
      const lis = markSame(m); if (mkScope.current === 'one' && !('multi' in k)) isolate(m.el);
      if ('f' in k && !allNumFmts.some((x) => x.id === k.f.id)) setNumFmts((x) => [...x, k.f]);
      setLiKind(lis, k); markDone(m.el); return;
    }
    const sym = 'sym' in k ? k.sym : '', nf = 'f' in k ? k.f : null, text = (l: number) => (sym ? '' : up(nf ? `${nf.before.replace(/%/g, '')}%${l}${nf.after.replace(/%/g, '')}` : '', l));
    if (m.kind === 'hn') { editHead(m.level, (l) => ({ ...l, fmt: nf?.style ?? 'decimal', text: sym || text(m.level) })); markDone(m.el); return; }
    editNumStyle(m.el, (n, lv) => {
      const base = n.lvl ?? 0;
      if (lv === base) return sym ? { ...n, kind: 'bullet', sym, text: undefined } : { ...n, kind: 'number', sym: undefined, fmt: nf?.style ?? 'decimal', before: undefined, after: undefined, text: text(lv + 1) };
      const all = Array.from({ length: 9 }, (_, i) => n.lv?.[i] ?? null) as NonNullable<StyleNum['lv']>;
      all[lv] = { ...(all[lv] ?? { start: 1 }), ...(sym ? { fmt: 'bullet', sym } : { fmt: nf?.style ?? 'decimal', sym: undefined, text: text(lv + 1) }) }; return { ...n, lv: all };
    });
    markDone(m.el);
  };
  const openMark = (m: Mark, x: number, y: number) => {
    const n = (ctx?.n ?? 0) + 1; setCtx({ x, y, n, items: markItems(m, x, y, n) });
  };
  const markItems = (m: Mark, x: number, y: number, n: number): MenuItem[] => {
    const own = editorOf(m.el) as HTMLElement, one = mkScope.current === 'one', same = sameLevel(own, m, markFrom), top = m.kind === 'li' && !m.el.parentElement?.parentElement?.closest('ul, ol'), first = m.kind === 'li' && !m.el.previousElementSibling;
    const again = () => { const q = mkSel.current; if (q) setCtx({ x, y, n, items: markItems(q, x, y, n) }); };
    const st = m.kind === 'sn' ? styleNumOf(m.el, allStRef.current) : null, sdef = st ? allSt.find((s) => s.id === m.el.dataset.ps) : undefined;
    const styleDlgNum = () => { if (sdef && st) setStyleDlg({ init: sdef, isNew: false, tab: 'num', lvl: st.lvl }); };
    return markMenu(m, {
      scope: mkScope.current, count: same.length, maxLevel: m.kind === 'sn' && !st ? m.level : 9,
      setScope: (s) => { mkScope.current = s; drawMarksRef.current(); again(); },
      level: (to) => markLevel(m, to), kind: (k) => markKind(m, k), canKind: m.kind === 'li' || (!one && (m.kind === 'hn' ? !!headNum : !!st)),
      fmt: (f) => { markSame(m).forEach((e) => setMarkFmt(e, f)); markDone(m.el); again(); },
      canSuff: m.kind === 'li' || (!one && (m.kind === 'hn' ? !!headNum : !!st && (st.n.lvl ?? 0) === st.lvl)),
      suffNow: m.kind === 'hn' ? (() => { const l = headNum && extendSpec(headNum).lv[m.level - 1]; return l ? (l.tab || l.gap !== undefined ? 'tab' : l.suff ?? 'space') : undefined; })() : st ? st.n.suff ?? 'tab' : undefined,
      suff: (s) => {
        if (m.kind === 'li') { const l = markSame(m); l.forEach((e) => setLiSuff(e, s)); new Set(l.map((e) => e.parentElement!)).forEach(markListEdit); }
        else if (m.kind === 'hn') editHead(m.level, (l) => { const o = { ...l }; delete o.tab; delete o.gap; delete o.suff; return s === 'tab' ? { ...o, gap: l.gap ?? Math.max(0.75, Math.ceil(((markBox(m.el)?.w ?? 20) / (zoomRef.current / 100) / 37.795) * 4 + 0.5) / 4) } : s === 'nothing' ? { ...o, suff: 'nothing' as const } : o; });
        else editNumStyle(m.el, (k) => ({ ...k, suff: s === 'tab' ? undefined : s }));
        markDone(m.el);
      },
      restart: m.bullet || m.kind === 'hn' || (m.kind === 'sn' && !st) ? undefined : () => { if (m.kind === 'sn') snRenum(m.el, styleNumStart(m.el, allStRef.current)); else restartNumbering(m.el); markDone(m.el); },
      go: m.bullet || m.kind === 'hn' || (m.kind === 'li' ? !(top && first) : m.el.dataset.nstart === undefined) ? undefined : () => { if (m.kind === 'sn') snRenum(m.el, null); else continueNumberingAt(m.el); markDone(m.el); },
      setValue: m.bullet || (m.kind === 'sn' && !st) ? undefined : () => { mkAct.current = m; setNumDlg('value'); },
      custom: (w) => { if (m.kind === 'hn') { setHeadDlg(true); return; } if (m.kind === 'sn') { styleDlgNum(); return; } mkAct.current = m; if (w === 'num') setNumDlg('new'); else if (w === 'bullet') setBuDlg(true); else markImage(m); },
      pos: m.kind === 'hn' ? () => setHeadDlg(true) : numPosTarget() ? openNumPos : undefined,
      drop: (sc) => {
        const l = markSame(m, sc);
        if (m.kind === 'li') { dropList(l); mkSel.current = null; drawMarksRef.current(); refresh(); afterChange(); return; }
        if (m.kind === 'hn' && sc === 'all') editHead(m.level, (h) => ({ ...h, text: '' })); else l.forEach((e) => { e.dataset.nonum = '1'; });
        markDone(m.el);
      },
    });
  };
  const markPic = useRef<HTMLInputElement | null>(null);
  const markImage = (m: Mark) => { mkAct.current = m; markPic.current?.click(); };
  /** thu ảnh về cỡ dấu đầu dòng (cao 96 điểm ảnh là đủ nét khi phóng to và in) */
  const markPicFile = async (f: File) => {
    const m = mkAct.current, ed = bodyRef.current; if (!m?.el.isConnected || !ed) return; const u = URL.createObjectURL(f), im = new window.Image(); im.src = u;
    try { await im.decode(); const k = Math.min(1, 96 / Math.max(1, im.naturalHeight), 384 / Math.max(1, im.naturalWidth)), cv = document.createElement('canvas'); cv.width = Math.max(1, Math.round((im.naturalWidth || 96) * k)); cv.height = Math.max(1, Math.round((im.naturalHeight || 96) * k)); cv.getContext('2d')!.drawImage(im, 0, 0, cv.width, cv.height); markKind(m, { pic: cv.toDataURL('image/png') }); }
    catch { notify('Không đọc được tệp ảnh này.'); } finally { URL.revokeObjectURL(u); }
  };
  /** hộp thoại Kiểu số mới, Đặt số bắt đầu, Ký tự khác mở từ menu của một số: áp cho đúng số đó (và các số cùng cấp) */
  const markValue = (m: Mark, mode: 'new' | 'continue', v: number) => {
    if (m.kind === 'sn') snRenum(m.el, mode === 'new' ? v : null);
    else if (m.kind === 'hn') editHead(m.level, (l) => ({ ...l, start: mode === 'new' ? v : 1 }));
    else if (mode === 'continue') continueNumberingAt(m.el);
    else { const ol = splitOlAt(m.el); delete ol.dataset.cont; ol.style.setProperty('--start', String(v - 1)); ol.setAttribute('start', String(v)); if (ol.dataset.num) markListEdit(ol); }
    markDone(m.el);
  };
  const bulletMenu = (): MenuItem[] => [
    ...(recentBu.length ? [{ header: true, label: 'Dấu dùng gần đây' }, ...recentBu.map((b) => ({ label: b, preview: <span className="bu-prev">{b}</span>, onClick: () => applyBullet(b) }))] : []),
    { header: true, label: 'Thư viện dấu đầu dòng' },
    { label: 'Không', preview: <span className="num-prev none">Không</span>, onClick: () => applyBullet(null) },
    ...BULLETS.map((b) => ({ label: b, preview: <span className="bu-prev">{b}</span>, onClick: () => applyBullet(b) })),
    { sep: true },
    { label: 'Định nghĩa dấu đầu dòng mới / đặt dấu theo cấp…', onClick: () => { restore(); setBuDlg(true); } },
    { label: 'Tăng cấp danh sách (Tab)', onClick: exec('indent') },
    { label: 'Giảm cấp danh sách (Shift+Tab)', onClick: exec('outdent') },
  ];
  const allNumFmts = [...NUM_LIB, ...numFmts];
  const numMenu = (): MenuItem[] => [
    { header: true, label: 'Định dạng số dùng gần đây' },
    ...recentNum.map((id) => allNumFmts.find((x) => x.id === id)).filter(Boolean).map((f) => ({ label: `${numLabel(f!, 1)} ${numLabel(f!, 2)} …`, preview: <NumberPreview f={f!} />, onClick: () => applyNum(f!) })),
    { header: true, label: 'Thư viện đánh số' },
    { label: 'Không', preview: <span className="num-prev none">Không</span>, onClick: () => applyNum(null) },
    ...allNumFmts.map((f) => ({ label: `${numLabel(f, 1)} ${numLabel(f, 2)} …`, preview: <NumberPreview f={f} />, onClick: () => applyNum(f) })),
    { header: true, label: 'Số chạy tiếp hay đánh lại (tại mục có con trỏ)' },
    { label: 'Đánh số lại từ đầu', onClick: restartNum },
    { label: 'Tiếp tục đánh số từ danh sách phía trên', onClick: continueNum },
    { label: 'Đặt giá trị đánh số…', onClick: () => setNumDlg('value') },
    { header: true, label: 'Cấp và vị trí' },
    { label: 'Tăng cấp danh sách (Tab)', onClick: exec('indent') },
    { label: 'Giảm cấp danh sách (Shift+Tab)', onClick: exec('outdent') },
    { label: 'Vị trí số và chữ…', onClick: () => (numPosTarget() ? openNumPos() : notify('Đặt con trỏ vào mục danh sách đánh số.')) },
    { header: true, label: 'Tùy chỉnh' },
    { label: 'Định dạng số mới…', onClick: () => setNumDlg('new') },
    { label: 'Đánh số cột STT trong bảng (chọn các ô rồi bấm)', onClick: () => applyNum(NUM_LIB[0]) },
  ];
  const toggleHeadNum = (spec: HeadNumSpec | null) => {
    if (spec && !headNum && bodyRef.current) stripManualNumbers(bodyRef.current);
    setHeadNum(spec);
    afterChange();
  };
  const sameSpec = (a: HeadNumSpec | null, b: HeadNumSpec) => !!a && JSON.stringify(a.lv) === JSON.stringify(b.lv);
  const multiMenu = (): MenuItem[] => [
    { header: true, label: 'Đánh số đề mục tự động (Đề mục 1, 2, 3) – số tự sinh, chạy liên tục' },
    ...HEAD_NUMS.map((h) => ({ label: h.name, checked: sameSpec(headNum, h), preview: <span className="hn-prev">{headNumbers([1, 2, 3], h).map((x, i) => <span key={i} style={{ paddingLeft: i * 8 }}>{x} ——</span>)}</span>, onClick: () => toggleHeadNum(h) })),
    ...(headNum && !HEAD_NUMS.some((h) => sameSpec(headNum, h)) ? [{ label: 'Tùy chỉnh: ' + headNumbers([1, 2, 3], headNum).join(' – '), checked: true, onClick: () => setHeadDlg(true) }] : []),
    { label: 'Tự định nghĩa kiểu đánh số đề mục…', onClick: () => setHeadDlg(true) },
    { label: 'Tắt đánh số đề mục', checked: !headNum, onClick: () => toggleHeadNum(null) },
    { header: true, label: 'Danh sách nhiều cấp' },
    { label: '1. – 1.1. – 1.1.1. (Tab để xuống cấp)', onClick: () => { restore(); let ol = curOl(); if (!ol) { if (!relistSel('ol')) document.execCommand('insertOrderedList'); ol = curOl(); } if (ol) { let top = ol; while (top.parentElement?.closest('ol')) top = top.parentElement.closest('ol')!; top.classList.add('ml-dec'); delete top.dataset.nf; } afterChange(); } },
    { sep: true },
    { label: 'Mẹo: Ctrl+Alt+1/2/3 đặt cấp đề mục; Tab / Shift+Tab ở đầu đề mục để hạ/nâng cấp', disabled: true },
  ];
  /** mục lục đọc từ tệp Word: đề mục/số trang lúc mở, mục thứ mấy ứng với dòng nào */
  const tocFile = tocFileRef.current;
  /** khóa của từng dòng mục lục đang hiện ('' = dòng của tệp không ứng với đề mục nào) và hàm tính các dòng tự động */
  const tocRowKey = useRef(new WeakMap<HTMLElement, string>());
  const tocSource = useRef<((t: HTMLElement, cfg: TocCfg) => TocRow[]) | null>(null);
  /** số trang (đúng kiểu số) của một khối trong bài */
  const tocLabel = useRef<((e: HTMLElement) => string) | null>(null);
  /** Mục lục tự động: tự cập nhật đề mục và số trang mỗi khi tài liệu thay đổi. */
  const fillToc = (force = false, pagesNow = true) => {
    const ed = bodyRef.current;
    if (!ed) return false;
    const tocs = ed.querySelectorAll<HTMLElement>('.toc[data-toc]');
    if (!tocs.length) return false;
    const hs = Array.from(ed.querySelectorAll<HTMLElement>(HEAD_QUERY));
    const lv = headLevelOf;
    // số của kiểu danh sách Word (data-sn) – đúng số đang hiện trên trang; đoạn chỉ đặt riêng cấp dàn ý (data-olp) không mang số đề mục
    const numbered = hs.filter((h) => h.dataset.olp === undefined && h.dataset.nonum === undefined);
    const numOf = new Map(headNumbers(numbered.map(lv), headNum).map((n, i) => [numbered[i], n] as const));
    const nums = hs.map((h) => h.dataset.sn || numOf.get(h) || '');
    // số trang theo section, tính từ vị trí dấu ngắt hiện tại (không chờ lần vẽ sau)
    const LG = liveGeo(ed), pageAtY = LG.at;
    let prevSec = -1;
    const pgs = Array.from({ length: Math.max(1, pageAtY(ed.offsetHeight + edTop) + 2) }, (_, k) => { const sec = LG.sec(k); const first = sec !== prevSec; prevSec = sec; return { sec, first }; });
    const pn = pageNumbers(pgs, secs);
    const labelAt = (k: number) => chapPre(k, pn[k]?.chap) + fmtNum(pn[k]?.n ?? k + setup.start, pn[k]?.fmt ?? setup.numFmt);
    let changed = false;
    const source = (t: HTMLElement, cfg: TocCfg): TocRow[] => {
      const tof = t.dataset.tof;
      const rows: (TocRow & { i: number })[] = tof
        ? captionsOf(ed, tof).map((c, i) => ({ l: 1, num: '', text: blockText(c), page: paged ? labelAt(pageAtY(c.offsetTop + edTop)) : fmtNum(setup.start, setup.numFmt), i }))
        : cfg.tsty?.length ? (() => { // mục lục theo kiểu (\t): đoạn mang các kiểu đó (+ đề mục nếu có \o), theo thứ tự trong tài liệu
          const want = new Map(cfg.tsty!.map((x) => [x.id, x.l]));
          const psEls = Array.from(ed.querySelectorAll<HTMLElement>('[data-ps]')).filter((e) => !e.closest('.toc'));
          const els = Array.from(ed.querySelectorAll<HTMLElement>(cfg.outline ? '[data-ps], ' + HEAD_QUERY : '[data-ps]')).filter((e) => !e.closest('.toc') && (want.has(e.dataset.ps ?? '') || (cfg.outline && e.matches(HEAD_QUERY))));
          return els.map((e) => { const hi = hs.indexOf(e); return { l: want.get(e.dataset.ps ?? '') ?? lv(e), num: hi >= 0 ? nums[hi] : e.dataset.sn ?? '', text: headText(e), page: paged ? labelAt(pageAtY(e.offsetTop + edTop)) : fmtNum(setup.start, setup.numFmt), i: hi >= 0 ? hi : -1 - psEls.indexOf(e) }; });
        })()
        : hs.map((h, i) => ({ l: lv(h), num: nums[i], text: headText(h), page: paged ? labelAt(pageAtY(h.offsetTop + edTop)) : fmtNum(setup.start, setup.numFmt), i }));
      // đề mục không có chữ (dòng trống mang kiểu đề mục) không vào mục lục như Word; bỏ khoảng trắng thừa hai đầu
      for (let k = rows.length - 1; k >= 0; k--) { rows[k].text = rows[k].text.replace(/[\u200b]/g, '').replace(/^[\s\u00a0]+|[\s\u00a0]+$/g, ''); if (!rows[k].text) rows.splice(k, 1); }
      return rows;
    };
    tocSource.current = source; tocLabel.current = (e) => (paged ? labelAt(pageAtY(e.offsetTop + edTop)) : fmtNum(setup.start, setup.numFmt));
    tocs.forEach((t) => {
      const cfg = readTocCfg(t), rows = source(t, cfg);
      // mục lục đọc từ tệp Word: giữ đúng dòng và số trang ghi trong tệp (Word mở tệp cũng không tự tính lại); đề mục không đổi thì chỉ
      // sửa số trang của mục đã sang trang khác sau khi soạn thảo; đề mục đổi hoặc bấm Cập nhật → dựng lại theo mẫu từng dòng gốc
      if (t.dataset.tc && !t.dataset.tedit && !force) {
        const list = tocRows(cfg, rows), sg = JSON.stringify(list.map((r) => [r.l, r.num, r.text]));
        const els = Array.from(t.querySelectorAll<HTMLElement>('.toc-row'));
        const key = (x: string) => x.replace(/[\s\u00a0]+/g, ''), byText = new Map(list.map((r, k) => [key(`${r.num}${r.text}`), k]));
        const bmHi = (r: HTMLElement) => { const b = r.dataset.bm ? document.getElementById(r.dataset.bm) : null; const h = b && ed.contains(b) ? hs.findIndex((x) => x.contains(b) || (b.nextElementSibling === x)) : -1; return h >= 0 ? list.findIndex((x) => x.i === h) : -1; };
        const id = t.dataset.oid ?? els[0]?.dataset.ox ?? ''; if (id && !t.dataset.oid) t.dataset.oid = id;
        let st = tocFile.get(id);
        // mốc lúc mở tệp (chưa soạn thảo gì): trang P.Office tính cho từng dòng + số trang ghi trong tệp. Mốc theo số hiệu dòng gốc (data-ox)
        // nên còn nguyên khi Hoàn tác dựng lại khối mục lục
        if (!st || changeTickRef.current === loadTick.current) {
          const map = els.map((r) => { const k = byText.get(key(r.querySelector('.toc-t')?.textContent ?? '')); return k ?? bmHi(r); });
          if (!paged) { els.forEach((r, k) => { const w = map[k]; const v = w >= 0 ? String(list[w].i ?? '') : ''; if ((r.dataset.hi ?? '') !== v) { if (v) r.dataset.hi = v; else delete r.dataset.hi; } }); return; } // không chia trang: chưa có số trang để làm mốc
          st = { sgs: new Map([[sg, map]]), rows: new Map(els.map((r, k) => [r.dataset.ox ?? `#${k}`, { pg0: map[k] >= 0 ? list[map[k]].page : '', pf: r.querySelector('.toc-p')?.textContent ?? '' }])) };
          els.forEach((r, k) => { const w = map[k]; const v = w >= 0 ? String(list[w].i ?? '') : ''; tocRowKey.current.set(r, w >= 0 ? list[w].k : ''); if ((r.dataset.hi ?? '') !== v) { if (v) r.dataset.hi = v; else delete r.dataset.hi; } });
          tocFile.set(id, st);
          return;
        }
        const map = st.sgs.get(sg);
        if (map && map.length === els.length) {
          els.forEach((r, k) => tocRowKey.current.set(r, map[k] >= 0 ? list[map[k]].k : ''));
          if (!paged || !pagesNow) return;
          // đề mục còn ở trang lúc mở → số trang của tệp; đã sang trang khác → số trang hiện tại
          const touched: HTMLElement[] = []; const h0 = t.offsetHeight;
          els.forEach((r, k) => {
            const w = map[k], b = st!.rows.get(r.dataset.ox ?? r.dataset.tk ?? `#${k}`); if (w < 0 || (!b && !list[w].mp)) return;
            const v = String(list[w].i ?? ''); if (v && (r.dataset.hi ?? '') !== v) r.dataset.hi = v;
            const want = list[w].mp ? list[w].page : list[w].page === b!.pg0 ? b!.pf : list[w].page, p = r.querySelector<HTMLElement>('.toc-p');
            if (p && (p.textContent ?? '') !== want) { setTocPage(p, want); touched.push(r); }
          });
          if (touched.length) { layoutTabs(ed, (blk) => touched.includes(blk), [t]); if (t.offsetHeight !== h0) changed = true; }
          return;
        }
      }
      if (t.dataset.tc) delete t.dataset.tc;
      // chỉ số trang đổi (đề mục, cấp, định dạng như cũ) → sửa tại chỗ số trang: giữ nguyên các dòng mục lục và khoảng chia trang
      // trong đó, không phải chia trang lại cả tài liệu lần nữa (mục lục vài trăm dòng)
      const edit = !!t.dataset.tedit;
      const fin = tocRows(cfg, rows, edit), keyed = () => Array.from(t.querySelectorAll<HTMLElement>('.toc-row')).forEach((r, k) => { if (fin[k]) tocRowKey.current.set(r, fin[k].k); });
      const sig = (edit ? 'E' : '') + JSON.stringify(cfg) + '\u0001' + fin.map((r) => `${r.l}|${r.num}|${r.text}`).join('\u0002');
      const cur = Array.from(t.querySelectorAll<HTMLElement>('.toc-row .toc-p'));
      const want = fin;
      if (t.dataset.tsig === sig && cfg.pages && cur.length === want.length) {
        keyed();
        if (!pagesNow) return;
        const touched: HTMLElement[] = []; const h0 = t.offsetHeight;
        cur.forEach((p, k) => { if (p.textContent !== want[k].page) { setTocPage(p, want[k].page); const r = p.closest<HTMLElement>('.toc-row'); if (r) touched.push(r); } });
        if (touched.length) { layoutTabs(ed, (blk) => touched.includes(blk), [t]); if (t.offsetHeight !== h0) changed = true; }
        return;
      }
      const html = tocHtml(cfg, rows, edit, Array.from(t.querySelectorAll<HTMLElement>('.toc-row[data-ox], .toc-row[data-oxt]')));
      t.dataset.tsig = sig;
      if (t.innerHTML !== html) { t.innerHTML = html; changed = true; }
      keyed();
    });
    return changed;
  };

  fillTocRef.current = (force, pages) => withFlat(() => fillToc(force, pages));
  /** Sửa mục lục (chỉ vào được từ menu chuột phải, tránh sửa nhầm): dòng hiện kèm dấu để bỏ/khôi phục; bấm ra ngoài, Esc hoặc Xong thì thoát */
  /* ---------- sửa thẳng từng dòng mục lục (góp ý 10:49 31/12/2026): chỉ đổi trong mục lục, nội dung bên dưới giữ nguyên ---------- */
  type TocOp = { t?: string; p?: string; l?: number; del?: true; reset?: true; ins?: 'above' | 'below'; row?: { l: number; t: string } };
  /** 'toc': chỉ mục lục; 'body': đổi cả đề mục trong bài */
  const tocBoth = useRef(false);
  const tocNum = (r: TocRow) => (r.num ? r.num + ' ' : '');
  const tocText = (row: HTMLElement) => { const e = row.querySelector('.toc-t')?.cloneNode(true) as HTMLElement | undefined; e?.querySelectorAll('.tabst').forEach((x) => x.replaceWith(' ')); return (e?.textContent ?? '').replace(/[\s\u00a0]+/g, ' ').trim(); };
  const tocHeadOf = (row: HTMLElement): HTMLElement | null => { const v = row.dataset.hi; if (!v) return null; const ed = bodyRef.current; if (!ed) return null; const tof = row.closest<HTMLElement>('.toc')?.dataset.tof; return (tof ? captionsOf(ed, tof)[+v] as HTMLElement : +v < 0 ? Array.from(ed.querySelectorAll<HTMLElement>('[data-ps]')).filter((x) => !x.closest('.toc'))[-1 - +v] : ed.querySelectorAll<HTMLElement>(HEAD_QUERY)[+v]) ?? null; };
  /** một thao tác trên dòng row của mục lục tc; trả về dòng sau khi đổi (dòng mới khi chèn) */
  const tocOp = (tc: HTMLElement, row: HTMLElement | null, op: TocOp): HTMLElement | null => {
    const cfg = readTocCfg(tc), src = tocSource.current?.(tc, cfg); if (!src) return null;
    const els = Array.from(tc.querySelectorAll<HTMLElement>('.toc-row')), at = row ? els.indexOf(row) : -1, keyOf = (e?: HTMLElement) => (e ? tocRowKey.current.get(e) ?? '' : '');
    const next: TocCfg = { ...cfg, skip: [...(cfg.skip ?? [])], ov: { ...(cfg.ov ?? {}) }, add: (cfg.add ?? []).map((a) => ({ ...a })) };
    const add = next.add!, ov = next.ov!, newId = () => `+${Date.now().toString(36)}${Math.floor(Math.random() * 1296).toString(36)}`;
    const above = (i: number) => { const o: string[] = []; for (let k = i; k >= 0 && o.length < 4; k--) { const x = keyOf(els[k]); if (x) o.push(x); } if (o.length < 4) o.push(''); return o; };
    let k = keyOf(row ?? undefined);
    // dòng của tệp không ứng với đề mục nào: từ nay coi là dòng tự thêm để Cập nhật không làm mất
    if (row && !k && !op.del && !op.ins) { k = newId(); add.push({ id: k, after: above(at - 1), l: +(row.dataset.l ?? 1), t: tocText(row), p: row.querySelector('.toc-p')?.textContent ?? '' }); }
    const mine = add.find((a) => a.id === k), auto = tocRows({ ...cfg, ov: undefined, skip: undefined, add: undefined }, src).find((r) => r.k === k);
    let show = k;
    if (op.ins) {
      show = newId(); const ref = op.ins === 'above' ? at - 1 : at, chain = above(ref), l = op.row?.l ?? +(row?.dataset.l ?? 1);
      const a: TocAdd = { id: show, after: chain, l, t: op.row?.t ?? '', p: row?.querySelector('.toc-p')?.textContent ?? '' };
      // đứng ngay sau dòng neo: trước các dòng đã thêm sau cùng dòng ấy
      const j = add.findIndex((x) => x.after[0] === chain[0]); if (j < 0) add.push(a); else add.splice(j, 0, a);
    } else if (op.del) {
      if (mine) { add.splice(add.indexOf(mine), 1); add.forEach((a) => { a.after = a.after.filter((x) => x !== k); if (!a.after.length) a.after = ['']; }); } else if (k) next.skip!.push(k);
    } else if (op.reset) { delete ov[k]; next.skip = next.skip!.filter((x) => x !== k); }
    else if (mine) { if (op.t !== undefined) mine.t = op.t; if (op.p !== undefined) mine.p = op.p; if (op.l) mine.l = op.l; }
    else if (auto) {
      const o: TocOv = { ...(ov[k] ?? {}) };
      if (op.t !== undefined) { const n = tocNum(auto), keep = !!auto.num && op.t.startsWith(auto.num); const t = keep ? op.t.slice(auto.num.length).trim() : op.t; if (op.t === (n + auto.text).trim()) { delete o.t; delete o.n; } else { o.t = t; if (keep) o.n = 1; else delete o.n; } }
      if (op.p !== undefined) { if (op.p === auto.page && !tc.dataset.tc) delete o.p; else o.p = op.p; }
      if (op.l) { if (op.l === auto.l) delete o.l; else o.l = op.l; }
      if (Object.keys(o).length) ov[k] = o; else delete ov[k];
    }
    if (!next.skip!.length) delete next.skip; if (!Object.keys(ov).length) delete next.ov; if (!add.length) delete next.add;
    tc.dataset.cfg = JSON.stringify(next);
    const st = tc.dataset.tc ? tocFile.get(tc.dataset.oid ?? '') : undefined;
    if (!st) { fillTocRef.current(true); afterChange(); return Array.from(tc.querySelectorAll<HTMLElement>('.toc-row')).find((e) => keyOf(e) === show) ?? null; }
    // mục lục đang giữ nguyên các dòng của tệp Word: chỉ đổi đúng dòng này, dòng khác và số trang của tệp giữ nguyên
    const after = tocRows(next, src), want = after.find((r) => r.k === show); let done: HTMLElement | null = row;
    if (op.del) row?.remove();
    else if (want) {
      const file = row && !op.ins ? st.rows.get(row.dataset.ox ?? row.dataset.tk ?? '') : undefined;
      const page = want.mp || !file ? want.page : want.page === file.pg0 ? file.pf : want.page, made = tocRowFrom(els, new Set(), { ...want, page }, cfg.nums);
      if (made) {
        if (row && !op.ins) { const ox = row.dataset.ox ?? row.dataset.tk; if (made.dataset.ox && made.dataset.ox !== ox) { made.dataset.oxt = made.dataset.ox; delete made.dataset.ox; } if (ox && !made.dataset.ox) made.dataset.tk = ox; }
        else { delete made.dataset.tk; if (made.dataset.ox) { made.dataset.oxt = made.dataset.ox; delete made.dataset.ox; } }
        if (!op.ins) row!.replaceWith(made); else if (op.ins === 'above') row!.before(made); else row!.after(made);
        tocRowKey.current.set(made, show); done = made;
      }
    }
    const ix = new Map(after.map((r, i) => [r.k, i]));
    st.sgs.set(JSON.stringify(after.map((r) => [r.l, r.num, r.text])), Array.from(tc.querySelectorAll<HTMLElement>('.toc-row')).map((e) => ix.get(keyOf(e)) ?? -1));
    if (done?.isConnected && bodyRef.current) layoutTabs(bodyRef.current, (b) => b === done, [tc]);
    relayoutRef.current(); afterChange(); return done;
  };
  /** Bỏ mọi chỗ sửa tay (chữ, cấp, số trang, dòng thêm, dòng đã xóa) */
  const tocResetAll = (tc: HTMLElement) => { const c = readTocCfg(tc); delete c.ov; delete c.add; delete c.skip; tc.dataset.cfg = JSON.stringify(c); fillTocRef.current(true); afterChange(); };
  const tocSet = (tc: HTMLElement, f: (c: TocCfg) => TocCfg) => { const c = f(readTocCfg(tc)); tc.dataset.cfg = JSON.stringify(c); if (!tc.dataset.tof) tc.dataset.toc = String(c.levels); fillTocRef.current(true); relayoutRef.current(); afterChange(); };
  const tocLevelOp = (tc: HTMLElement, row: HTMLElement, l: number): HTMLElement | null => {
    const h = tocBoth.current ? tocHeadOf(row) : null; if (h && h.matches(HEAD_QUERY)) { const n = row.dataset.hi; mkCaret(h); applyStyleId('Heading' + l); fillTocRef.current(true); return tc.querySelector<HTMLElement>(`.toc-row[data-hi="${n}"]`); }
    return tocOp(tc, row, { l });
  };
  const tocTextOp = (tc: HTMLElement, row: HTMLElement, t: string): HTMLElement | null => {
    const h = tocBoth.current ? tocHeadOf(row) : null;
    if (h) { // sửa cả đề mục trong bài: chữ mới mang định dạng của chữ đầu đề mục
      const num = h.dataset.hn ?? h.dataset.sn ?? '', txt = num && t.startsWith(num) ? t.slice(num.length).trim() : t, n = row.dataset.hi, w = document.createTreeWalker(h, NodeFilter.SHOW_TEXT); let first: Text | null = null;
      for (let x = w.nextNode() as Text | null; x; x = w.nextNode() as Text | null) { if (x.parentElement?.closest('.fnref, .fld, .hid, .pg-gap')) continue; if (!first && x.data.trim()) first = x; else if (first) x.data = ''; }
      if (first) first.data = txt; else h.textContent = txt;
      fillTocRef.current(true); afterChange(); return tc.querySelector<HTMLElement>(`.toc-row[data-hi="${n}"]`);
    }
    return tocOp(tc, row, { t });
  };
  /** Ô gõ đặt đúng chỗ chữ (hoặc số trang) của dòng: Enter chèn dòng dưới, Tab/Shift+Tab đổi cấp, mũi tên lên/xuống sang dòng khác, Esc bỏ */
  const tocInput = useRef<{ close: (keep: boolean) => HTMLElement | null } | null>(null);
  const tocType = (tc: HTMLElement, row0: HTMLElement, part: 't' | 'p' = 't', x?: number) => {
    tocInput.current?.close(true);
    const host = flowRef.current, row = row0.isConnected ? row0 : null, box = row?.querySelector<HTMLElement>(part === 't' ? '.toc-t' : '.toc-p'); if (!host || !row || !box) return;
    const hr = host.getBoundingClientRect(), z = hr.width / (host.offsetWidth || 1) || 1, rr = row.getBoundingClientRect(), br = box.getBoundingClientRect(), pr = row.querySelector('.toc-p')?.getBoundingClientRect();
    const deep = (() => { const w = document.createTreeWalker(box, NodeFilter.SHOW_TEXT); let n = w.nextNode() as Text | null; while (n && !n.data.trim()) n = w.nextNode() as Text | null; return n?.parentElement ?? box; })(), cs = getComputedStyle(deep), rs = getComputedStyle(row);
    const a = document.createElement('textarea'), old = part === 't' ? tocText(row) : (box.textContent ?? '').trim(), lh = parseFloat(rs.lineHeight) || parseFloat(cs.fontSize) * 1.25;
    const left = part === 't' ? (br.width ? br.left : rr.left + (parseFloat(rs.paddingLeft) || 0) * z) : Math.min(br.left, rr.right - 44 * z), right = part === 't' ? Math.max(left + 120 * z, (pr?.width ? pr.left : rr.right) - 6 * z) : rr.right + 4 * z;
    a.className = 'toc-inp'; a.rows = 1; a.value = old; a.spellcheck = false; a.setAttribute('aria-label', part === 't' ? t18('Chữ của dòng mục lục') : t18('Số trang của dòng mục lục'));
    a.style.cssText = `left:${((left - hr.left) / z - 3).toFixed(1)}px;top:${((rr.top - hr.top) / z - 1).toFixed(1)}px;width:${((right - left) / z + 3).toFixed(1)}px;font:${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily};line-height:${lh}px;color:${cs.color};text-align:${part === 'p' ? 'right' : 'left'};text-transform:${cs.textTransform}`;
    host.appendChild(a);
    const grow = () => { a.style.height = 'auto'; a.style.height = Math.max(lh + 2, a.scrollHeight) + 'px'; }; grow();
    let over = false; const key0 = tocRowKey.current.get(row) ?? '';
    const close = (keep: boolean): HTMLElement | null => {
      if (over) return row.isConnected ? row : null; over = true; tocInput.current = null; const v = a.value.replace(/\s+/g, ' ').trim(); a.remove();
      if (!row.isConnected) return null;
      if (keep && v !== old && (v || part === 'p')) return part === 't' ? tocTextOp(tc, row, v) : tocOp(tc, row, { p: v });
      if (!v && part === 't' && key0.startsWith('+') || !keep && !old && key0.startsWith('+')) { tocOp(tc, row, { del: true }); return null; } // dòng vừa chèn mà để trống: bỏ
      if (keep && !v && part === 't') return tocOp(tc, row, { reset: true });
      return row;
    };
    tocInput.current = { close };
    const stop = (e: Event) => e.stopPropagation();
    for (const n of ['keyup', 'keypress', 'beforeinput', 'copy', 'cut', 'paste', 'mousedown', 'mouseup', 'click', 'dblclick', 'contextmenu', 'pointerdown', 'compositionstart', 'compositionupdate', 'compositionend']) a.addEventListener(n, stop);
    a.addEventListener('input', (e) => { e.stopPropagation(); if (/\n/.test(a.value)) a.value = a.value.replace(/\s*\n\s*/g, ' '); grow(); });
    a.addEventListener('blur', () => setTimeout(() => { if (!over) close(true); }));
    a.addEventListener('keydown', (e) => {
      e.stopPropagation(); if (e.isComposing) return;
      const go = (r: HTMLElement | null, p: 't' | 'p' = 't') => { if (r) tocType(tc, r, p); else bodyRef.current?.focus({ preventScroll: true }); };
      const rows = () => Array.from(tc.querySelectorAll<HTMLElement>('.toc-row'));
      if (e.key === 'Escape') { e.preventDefault(); close(false); bodyRef.current?.focus({ preventScroll: true }); }
      else if (e.key === 'Enter') { e.preventDefault(); const r = close(true); if (part === 't' && r) go(tocOp(tc, r, { ins: 'below' })); }
      else if (e.key === 'Tab' && part === 't' && !tc.dataset.tof) { e.preventDefault(); const r = close(true); if (r) go(tocLevelOp(tc, r, Math.max(1, Math.min(9, +(r.dataset.l ?? 1) + (e.shiftKey ? -1 : 1)))) ?? r); }
      else if (e.key === 'ArrowUp' || e.key === 'ArrowDown') { const line = a.offsetHeight > lh * 1.6; if (line) return; e.preventDefault(); const i = rows().indexOf(row), r = close(true), l = rows(), j = (r ? l.indexOf(r) : i) + (e.key === 'ArrowUp' ? -1 : 1); if (l[j]) go(l[j], part); else if (r) go(r, part); }
      else if ((e.key === 'Backspace' || e.key === 'Delete') && !a.value && part === 't') { e.preventDefault(); const l = rows(), i = l.indexOf(row), nb = l[i - 1] ?? l[i + 1] ?? null, nk = nb ? tocRowKey.current.get(nb) : ''; over = true; tocInput.current = null; a.remove(); tocOp(tc, row, { del: true }); go(rows().find((r) => tocRowKey.current.get(r) === nk) ?? null); }
    });
    a.focus({ preventScroll: true });
    if (x !== undefined && part === 't') { // con trỏ đúng chỗ vừa bấm
      const c = document.createElement('canvas').getContext('2d'); let i = old.length; if (c) { c.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`; for (i = 0; i < old.length && c.measureText(old.slice(0, i + 1)).width * z < x - left + 3; i++); }
      a.setSelectionRange(i, i);
    } else if (part === 'p' || !old) a.select(); else a.setSelectionRange(old.length, old.length);
  };
  /** Chọn một đoạn trong bài để thêm vào mục lục: đoạn đó nhận cấp dàn ý (chữ và kiểu của đoạn giữ nguyên) nên có số trang tự chạy */
  const tocPick = useRef<{ tc: HTMLElement; l: number } | null>(null);
  const setTocPick = (l: { tc: HTMLElement; l: number } | null) => { tocPick.current = l; flowRef.current?.classList.toggle('toc-pick', l !== null); if (l !== null) notify('Bấm vào đoạn cần thêm vào mục lục. Nhấn Esc để thôi.'); };
  const tocPicked = (t: Element) => {
    const p = tocPick.current, b = t.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li'); setTocPick(null); if (!p || !b || !bodyRef.current?.contains(b) || b.closest('.toc') || !blockText(b)) return;
    const cfg = readTocCfg(p.tc), src = tocSource.current?.(p.tc, cfg) ?? [], all = Array.from(bodyRef.current.querySelectorAll<HTMLElement>(HEAD_QUERY)), i = all.indexOf(b);
    if (i >= 0) { const r = tocRows({ ...cfg, levels: 9 }, src, true).find((x) => x.i === i); if (r?.off) tocSkip(p.tc, [r.k], false); else notify('Đoạn này đã có trong mục lục.'); return; }
    if (cfg.tsty?.length && !cfg.outline || b.tagName === 'LI') { // mục lục lấy theo kiểu riêng: thêm thành dòng gõ tay, đúng thứ tự trong bài
      const rows = Array.from(p.tc.querySelectorAll<HTMLElement>('.toc-row')), at = rows.filter((r) => { const h = tocHeadOf(r); return h && !!(h.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING); }).pop() ?? null;
      const n = tocOp(p.tc, at ?? rows[0] ?? null, { ins: at ? 'below' : 'above', row: { l: p.l, t: headText(b) } }); if (n) tocOp(p.tc, n, { p: tocLabel.current?.(b) ?? '' }); return;
    }
    b.dataset.outline = String(p.l); b.dataset.olp = '1'; fillTocRef.current(true); relayoutRef.current(); afterChange();
  };
  const tocItems = (tc: HTMLElement, row: HTMLElement | null, x: number, y: number, n: number): MenuItem[] => {
    const cfg = readTocCfg(tc), k = row ? tocRowKey.current.get(row) ?? '' : '', l = +(row?.dataset.l ?? 1), ps = row?.dataset.ps, def = ps ? allStRef.current.find((s) => s.id === ps) : undefined;
    const again = () => { if (tc.isConnected) setCtx({ x, y, n, items: tocItems(tc, row?.isConnected ? row : null, x, y, n) }); };
    const upd = (f: (i: string) => string) => { if (tc.dataset.instr) tc.dataset.instr = f(tc.dataset.instr); };
    return tocMenu({
      tof: tc.dataset.tof, cfg, anyEdit: !!(cfg.ov || cfg.add || cfg.skip?.length), skipped: cfg.skip?.length ?? 0, both: tocBoth.current, setBoth: (b) => { tocBoth.current = b; again(); },
      ...(row ? { row: { level: l, edited: !!cfg.ov?.[k] || k.startsWith('+'), added: k.startsWith('+'), hasHead: !!tocHeadOf(row) } } : {}),
      type: () => tocType(tc, row!), page: () => tocType(tc, row!, 'p'), level: (to) => tocLevelOp(tc, row!, to), insert: (w) => { const r = tocOp(tc, row!, { ins: w }); if (r) tocType(tc, r); },
      pick: () => setTocPick({ tc, l }), del: () => tocOp(tc, row!, { del: true }), reset: () => tocOp(tc, row!, { reset: true }), resetAll: () => tocResetAll(tc),
      update: () => { fillTocRef.current(true); if (bodyRef.current) refreshXrefs(bodyRef.current, xrefPage.current, true); afterChange(); },
      go: () => { const h = row ? tocHeadOf(row) : null; if (h) { if (view !== 'read') { bodyRef.current?.focus({ preventScroll: true }); placeCaret(h); } reveal(h, { block: 'start' }); } },
      font: def ? () => setStyleDlg({ init: def, isNew: false }) : ps || tc.dataset.tof ? undefined : () => setTocDlg(tc),
      color: def ? (c) => saveStyle({ ...def, font: { ...def.font, color: c } }, false) : ps ? undefined : (c) => tocSet(tc, (g) => { const lv = Array.from({ length: Math.max(g.lv.length, l) }, (_, i) => ({ ...tocLevel(g, i + 1) })); lv[l - 1].color = c; return { ...g, lv }; }),
      colorNow: def ? def.font.color : cfg.lv[l - 1]?.color,
      levels: (v) => { upd((i) => (/\\o\s+"\d-\d"/.test(i) ? i.replace(/(\\o\s+"\d-)\d"/, `$1${v}"`) : i)); tocSet(tc, (g) => ({ ...g, levels: v, ...(g.ps ? { ps: Array.from({ length: v }, (_, i) => g.ps![i] ?? allStRef.current.find((s) => s.name.toLowerCase().replace(/\s+/g, '') === 'toc' + (i + 1))?.id ?? '') } : {}) })); },
      leader: (v) => { tc.querySelectorAll<HTMLElement>('.toc-row').forEach((r) => setRowLeader(r, v)); tocSet(tc, (g) => ({ ...g, leader: v })); },
      pages: (on) => { upd((i) => (on ? i.replace(/\s*\\n(\s+"[^"]*"|\s+\d-\d)?(?=\s|$)/, '') : i.trim() + ' \\n')); tocSet(tc, (g) => ({ ...g, pages: on, ...(on ? { rightPages: true } : {}) })); },
      many: () => tocEdit(tc, true), restore: () => tocSkip(tc, null), custom: () => setTocDlg(tc), drop: () => { tc.remove(); afterChange(); },
    });
  };
  const tocLast = useRef(-1);
  const tocEdit = (tc: HTMLElement | null, on: boolean) => {
    bodyRef.current?.querySelectorAll<HTMLElement>('.toc[data-tedit]').forEach((x) => { if (x !== tc || !on) delete x.dataset.tedit; });
    if (tc && on) tc.dataset.tedit = '1';
    tocLast.current = -1;
    fillTocRef.current(); relayoutRef.current(); drawTocRef.current();
  };
  /** Bỏ (off) / khôi phục các dòng theo khóa; keys null = khôi phục tất cả */
  const tocSkip = (tc: HTMLElement, keys: string[] | null, off = true) => {
    const cfg = readTocCfg(tc);
    const sk = new Set(keys ? cfg.skip ?? [] : []);
    keys?.forEach((k) => (off ? sk.add(k) : sk.delete(k)));
    const next: TocCfg = { ...cfg, skip: sk.size ? [...sk] : undefined };
    if (!next.skip) delete next.skip;
    tc.dataset.cfg = JSON.stringify(next);
    fillTocRef.current(true); afterChange(); // người dùng sửa mục lục: dựng lại cả khi mục lục đang giữ nguyên các dòng của tệp Word
  };
  useEffect(() => {
    const k = (e: KeyboardEvent) => { if (e.key === 'Escape' && tocPick.current) { e.preventDefault(); setTocPick(null); return; } if (e.key === 'Escape' && bodyRef.current?.querySelector('.toc[data-tedit]')) { e.preventDefault(); tocEdit(null, false); } };
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (bodyRef.current) stampHeadNums(bodyRef.current, headNum); relayoutRef.current(); analyse(); }, [headNum]); // eslint-disable-line react-hooks/exhaustive-deps

  /* ---------- đối tượng: Sắp xếp ---------- */
  /** hình vừa kéo/đổi cỡ/xoay/đổi ngắt chữ → cập nhật neo ngay (trước khi chụp trạng thái Hoàn tác) */
  const syncShapes = () => withFlat(() => { const flow = flowRef.current, ed = bodyRef.current; if (flow && ed) placeShapes(ed, sgeoOf(flow, edTop, paged)); });
  const objChanged = () => {
    const bad = selObjs.filter((o) => o.dataset.m3 && o.isConnected && staleModel(o)); // mô hình 3D vừa đổi cỡ: vẽ lại cho vừa khung
    if (bad.length) { void Promise.all(bad.map((o) => viewModel(o, parseView(o.dataset.m3v)))).then(objDone, objDone); return; }
    objDone();
  };
  const objDone = () => { new Set(selObjs.filter((o) => o.isConnected && isPart(o)).map((o) => o.parentElement!)).forEach(growGroup); syncShapes(); setObjTick((t) => t + 1); afterChange(); };
  /** xóa đối tượng; nhóm hết hình con thì bỏ luôn nhóm */
  const dropObjs = (els: HTMLElement[]) => els.forEach((o) => { let g = o.parentElement?.closest<HTMLElement>('.obj-group') ?? null; o.remove(); while (g && !g.children.length) { const u = g.parentElement?.closest<HTMLElement>('.obj-group') ?? null; g.remove(); g = u; } });
  /** chạm tiếp vào một ô của nhóm, sơ đồ đang chọn → hình con ở đó (chạm sát viền nhóm: vẫn là cả nhóm) */
  const [partMulti, setPartMulti] = useState(false); // đang ở chế độ Chọn nhiều ô: chạm ô nào thì thêm, chạm lại thì bỏ ô đó
  useEffect(() => { if (partMulti && !selObjs.some((o) => isPart(o) || isGroupObj(o))) setPartMulti(false); }, [selObjs, partMulti]);
  const togglePartMulti = () => { if (!partMulti) notify('Chạm vào từng ô để chọn thêm, chạm lại để bỏ chọn. Chạm ra ngoài để thôi.'); setPartMulti(!partMulti); };
  const ungroupSel = () => { setPartMulti(false); setSelObjs([...new Set(selObjs.map(rootObj))].flatMap((o) => ungroup(o))); objChanged(); };
  /** chọn hình con o của nhóm top; add: cộng thêm hay bỏ bớt (Ctrl, chế độ Chọn nhiều ô), bỏ hết thì về cả nhóm */
  const pickPart = (o: HTMLElement, add: boolean) => setSelObjs((cur) => { if (!add) return [o]; const g = rootObj(o), l = cur.filter((x) => isPart(x) && rootObj(x) === g); const n = l.includes(o) ? l.filter((x) => x !== o) : [...l, o]; return n.length ? n : [g]; });
  const partUnder = (g: HTMLElement, x: number, y: number, ctrl = false): HTMLElement | null => {
    if (!isGroupObj(g) || !(selObjs.some((q) => rootObj(q) === g) || (ctrl && !selObjs.length))) return null; const b = g.getBoundingClientRect(); if (Math.min(x - b.left, b.right - x, y - b.top, b.bottom - y) <= 4) return null;
    const g1 = g.classList.contains('obj-group') ? g : openGroup(g); if (!g1) return null;
    if (g1 !== g) { syncShapes(); histRef.current?.adopt(); } return partAt(g1, x, y) ?? (g1 !== g ? g1 : null); // nhóm mở từ tệp: tách thành từng hình con, vẫn là một nhóm
  };
  const placeAtCaret = (els: HTMLElement[]): boolean => {
    // chèn thẳng vào đoạn tại con trỏ (insertHTML của trình duyệt coi phần tử định vị tuyệt đối là khối → tách đoạn)
    restore();
    const sel = window.getSelection(); const ed = bodyRef.current;
    if (!sel?.rangeCount || !ed) return false;
    const rg = sel.getRangeAt(0); rg.collapse(false);
    let host = rg.startContainer.nodeType === 1 ? rg.startContainer as HTMLElement : rg.startContainer.parentElement;
    { const a = host?.closest('a[href]'); if (a && ed.contains(a)) { rg.setStartAfter(a); rg.collapse(true); host = a.parentElement; } } // không để hình nằm trong liên kết
    if (host?.closest('.wsh')) { const w = host.closest('.wsh')!; rg.setStartAfter(w); rg.collapse(true); host = w.parentElement; } // không lồng hình trong hình
    if (!host || !ed.contains(host) && host !== ed) return false;
    if (host === ed || !host.closest('p, h1, h2, h3, h4, h5, h6, li, td, th')) {
      // con trỏ ở giữa hai khối → neo vào đoạn đầu tiên phía sau (hoặc đoạn mới)
      const blk = (rg.startContainer.childNodes[rg.startOffset] as HTMLElement | undefined) ?? null;
      const p = blk?.matches?.('p, h1, h2, h3, h4, h5, h6') ? blk : (() => { const n = document.createElement('p'); n.innerHTML = '<br>'; ed.appendChild(n); return n; })();
      p.prepend(...els);
    } else for (const x of [...els].reverse()) rg.insertNode(x);
    rg.collapse(false); // vùng chọn không được bao cả chữ trong hình vừa chèn
    return true;
  };
  const dropShapes = useRef((_els: HTMLElement[]) => false as boolean);
  dropShapes.current = (els) => {
    histRef.current?.flush(); if (!placeAtCaret(els)) return false;
    afterChange(); requestAnimationFrame(() => { const l = els.filter((x) => x.isConnected); if (l.length) { syncShapes(); setSelObjs(l); } }); return true;
  };
  /** đặt hình mới (nổi trước chữ): neo vào đoạn dưới chỗ vừa kéo, vừa bấm; không có chỗ thì neo vào đoạn đang có con trỏ. Chọn sẵn để sửa */
  const putShapes = (el: HTMLElement, d: Drawn | null, after?: () => void) => {
    const ed = bodyRef.current, z = zoom / 100, blk = ed && d && !d.home ? blockUnder(ed, d.x, d.y) : null;
    if (blk && d) {
      histRef.current?.flush(); const b = blk.getBoundingClientRect(), anc = JSON.parse(el.dataset.anc ?? '{}'); delete anc.nw;
      el.dataset.anc = JSON.stringify({ ...anc, hr: 'column', vr: 'paragraph', x: (d.x - b.left) / z, y: (d.y - b.top) / z }); moveObj(el, blk, blk.firstChild);
      // đo lại chỗ thật rồi bù phần lệch (thụt lề của đoạn, lề ô bảng)
      syncShapes(); const q = el.getBoundingClientRect(), a = JSON.parse(el.dataset.anc!), dx = (d.x - q.left) / z, dy = (d.y - q.top) / z;
      if (Math.abs(dx) > 0.3 || Math.abs(dy) > 0.3) { el.dataset.anc = JSON.stringify({ ...a, x: Math.round((a.x + dx) * 100) / 100, y: Math.round((a.y + dy) * 100) / 100 }); delete el.dataset.pl; el.style.left = el.style.top = ''; syncShapes(); }
    } else if (!placeAtCaret([el])) return;
    afterChange();
    requestAnimationFrame(() => { if (!el.isConnected) return; syncShapes(); setSelObjs([el]); setRequestTab({ id: 'objfmt', n: Date.now() }); after?.(); });
  };
  const putShapesRef = useRef(putShapes); putShapesRef.current = putShapes;
  /** hình dùng chung với Sheet, Slide → phần tử hình của Writer */
  const elOfShape = (sh: DShape): HTMLElement | undefined => { const e = shapesInto(packShapes([sh], PT96))[0]; if (e) { const a = JSON.parse(e.dataset.anc ?? '{}'); e.dataset.anc = JSON.stringify({ ...a, z: 0, nw: 1 }); } return e; };
  const wrLook = (): Look => ({ accent: '#4472C4', edge: '#2F528F', font: fp.body, sz: 13, ptPx: 4 / 3, accents: pal.c.slice(0, 6) });
  /** Hình khối, Hộp văn bản: chọn xong kéo trên trang để vẽ (cảm ứng: đặt ngay, trừ nét tự vẽ) */
  const insertShape = async (name: 'Hộp văn bản' | LibShape) => {
    const it = typeof name === 'string' ? TEXT_BOX : name; restore(); const keep = savedRange.current?.cloneRange() ?? null;
    let d: Drawn | null = null; if (drawByMouse() || it.free) { d = await drawShape(() => scrollElRef.current, it); if (!d) return; savedRange.current = keep; } else usedShape(it);
    const z = zoomRef.current / 100, size = d && !d.click ? { w: d.w / z, h: d.h / z } : it.text === 1 ? { w: 192, h: 72 } : { w: it.w, h: it.h }; let el: HTMLElement | undefined;
    if (it.text) {
      const tx: Tx = { l: 9.6, t: 4.8, r: 9.6, b: 4.8, ...(it.text === 'v' ? { vert: 'vert' } : {}) }, ws: WS = { k: 'sp', prst: 'rect', w: Math.max(12, size.w), h: Math.max(12, size.h), ln: { c: '#000000', w: 1 }, fill: { kind: 'solid', c: '#FFFFFF' }, tx };
      const tmp = document.createElement('div'); tmp.innerHTML = shapeHtml({ ws, anc: { hr: 'column', x: 0, vr: 'paragraph', y: 0, wrap: 'none', z: 0, cell: 1, nw: 1, dist: [0, 0, 12, 12] }, tx: [{ html: `<p>${t18('Hộp văn bản')}</p>`, box: null, tx }] }); el = tmp.firstElementChild as HTMLElement;
    } else { const sh = { ...shapeOfLib(it, wrLook(), d), ...size, ...(d?.flipH ? { flipH: true } : {}), ...(d?.flipV ? { flipV: true } : {}) }; if (sh.lineX && (sh.kind === 'line' || sh.fillX?.kind === 'none')) sh.lineX = { ...sh.lineX, w: 1 }; el = elOfShape({ ...sh, rich: undefined }); }
    if (!el) return; const e = el;
    putShapesRef.current(e, d, it.text ? () => wrSelAll(e) : undefined);
  };
  const wrSelAll = (e: HTMLElement) => { const t = e.querySelector('.wsh-tx [data-b]'); if (t) { const r = document.createRange(); r.selectNodeContents(t); const s2 = window.getSelection(); s2?.removeAllRanges(); s2?.addRange(r); savedRange.current = r.cloneRange(); } };
  const insertWordArt = (i: number) => { const e = elOfShape(wordArt(i, wrLook(), t18('Nhập chữ ở đây'), 40)); if (e) { restore(); putShapes(e, null, () => wrSelAll(e)); } };
  /** SmartArt: sơ đồ là nhóm hình; tên nhóm giữ tên bố cục, văn bản thay thế giữ dàn ý */
  const [smart, setSmart] = useState<null | { el?: HTMLElement; sh?: DShape }>(null), [shot, setShot] = useState<{ x: number; y: number } | null>(null);
  const smartOfEl = (o?: HTMLElement): DShape | null => {
    if (!o || !smartOf(o.dataset.name)) return null; const s0 = shapeOfEl(o), ws = wsOf(o), kids = s0?.kids ?? (ws?.kids ?? []).map((k, i) => ({ id: 'k' + i, kind: 'rect', x: 0, y: 0, w: 1, h: 1, stroke: '', fill: k.fill?.kind === 'solid' ? k.fill.c : 'transparent' } as DShape)); if (!kids.length) return null;
    return { id: 's', kind: 'rect', x: 0, y: 0, w: parseFloat(o.style.width) || ws?.w || 600, h: parseFloat(o.style.height) || ws?.h || 340, fill: '', stroke: '', kids, name: o.dataset.name, alt: o.dataset.alt };
  };
  const putSmart = (sh: DShape) => {
    const o = smart?.el; const was = smart?.sh; setSmart(null); const W0 = pw - ml - mr, k = was ? 1 : Math.min(1, W0 / sh.w), e = elOfShape(scaleKids(sh, was ? was.w : sh.w * k, was ? was.h : sh.h * k)); if (!e) return;
    if (!o?.isConnected) { // chèn mới: cùng dòng với chữ tại con trỏ, không đè lên chữ
      restore(); const g = window.getSelection(), r = g?.rangeCount ? g.getRangeAt(0).cloneRange() : null, elAt = r && (r.startContainer instanceof Element ? r.startContainer : r.startContainer.parentElement);
      let out: Element | null = null; for (let q = elAt?.closest('[contenteditable="false"]'); q && bodyRef.current?.contains(q); q = q.parentElement?.closest('[contenteditable="false"]')) out = q; // con trỏ đang ở trong chữ của hình khác: đặt sau hình đó
      if (!r || !elAt || !bodyRef.current?.contains(elAt) || !(out ?? elAt).closest('p,h1,h2,h3,h4,h5,h6,li,td,th')) { putShapes(e, null); return; }
      if (out) r.setStartAfter(out);
      histRef.current?.flush(); r.collapse(false); for (const a of ['anc', 'wrap', 'pl', 'z', 'z0'] as const) delete e.dataset[a]; for (const a of ['left', 'top', 'position', 'zIndex'] as const) e.style[a] = '';
      r.insertNode(e); syncShapes(); afterChange(); requestAnimationFrame(() => { if (e.isConnected) { syncShapes(); caretAtObj(e); /* nhân WebKit để con trỏ rơi vào chữ của ô đầu sơ đồ: lệnh căn chỉ ăn vào ô đó */ setSelObjs([e]); setRequestTab({ id: 'objfmt', n: Date.now() }); } }); return;
    }
    histRef.current?.flush(); for (const a of ['anc', 'z', 'z0', 'pl', 'wrap', 'rot', 'side', 'wc'] as const) if (o.dataset[a] !== undefined) e.dataset[a] = o.dataset[a]; else delete e.dataset[a]; Object.assign(e.style, { position: /^(front|behind)$/.test(wrapOf(o)) ? 'absolute' : '', float: o.style.float, display: o.style.display, clear: o.style.clear, margin: o.style.margin, shapeOutside: o.style.shapeOutside, left: o.style.left, top: o.style.top, zIndex: o.style.zIndex, transform: o.style.transform });
    o.replaceWith(e); syncShapes(); afterChange(); requestAnimationFrame(() => { if (e.isConnected) { caretAtObj(e); setSelObjs([e]); } });
  };
  /** sửa kiểu (tô, viền, mũi tên) của các hình vẽ đang chọn */
  const selShapes = () => selObjs.filter((o) => o.classList.contains('wsh') && (() => { try { return JSON.parse(o.dataset.ws ?? '').k === 'sp'; } catch { return false; } })());
  /* Nhóm, sơ đồ mở từ tệp là một hình vẽ liền: đọc kiểu các hình con qua bản sao đã tách (viewLeaves); chỉ khi người dùng thật sự sửa mới tách bản trong tài liệu (liveLeaves) */
  const grpViews = useRef(new WeakMap<HTMLElement, { ws: string; leaves: HTMLElement[] }>()), viewOf = useRef(new WeakMap<HTMLElement, { root: HTMLElement; i: number }>());
  const spIn = (g: HTMLElement) => Array.from(g.querySelectorAll<HTMLElement>('.wsh')).filter((o) => wsOf(o)?.k === 'sp');
  const viewLeaves = (o: HTMLElement): HTMLElement[] => {
    const c = grpViews.current.get(o); if (c && c.ws === o.dataset.ws) return c.leaves;
    const box = document.createElement('div'), k = o.cloneNode(true) as HTMLElement; box.appendChild(k); const g = openGroup(k), leaves = g ? spIn(g) : [];
    leaves.forEach((e, i) => viewOf.current.set(e, { root: o, i })); grpViews.current.set(o, { ws: o.dataset.ws ?? '', leaves }); return leaves;
  };
  const liveLeaves = (l: HTMLElement[]): HTMLElement[] => {
    const done = new Map<HTMLElement, { g: HTMLElement; kids: HTMLElement[] } | null>();
    const out = l.flatMap((e) => { const v = viewOf.current.get(e); if (!v) return [e]; if (!done.has(v.root)) { const g = v.root.isConnected ? openGroup(v.root) : null; done.set(v.root, g && { g, kids: spIn(g) }); } const k = done.get(v.root)?.kids[v.i]; return k ? [k] : []; });
    if (done.size) setSelObjs((cur) => cur.map((o) => done.get(o)?.g ?? o)); return out;
  };
  const editShapes = (f: (ws: WS, el: HTMLElement) => void, list?: HTMLElement[]) => {
    const els = list ? liveLeaves(list) : selShapes();
    if (!els.length) { notify('Chọn một hình vẽ (đường thẳng, hình khối, hộp văn bản).'); return; }
    els.forEach((el) => { const ws: WS = JSON.parse(el.dataset.ws!); f(ws, el); putWs(el, ws); });
    objChanged();
  };
  const wsOf = (el?: HTMLElement): WS | null => { try { return el ? JSON.parse(el.dataset.ws ?? '') : null; } catch { return null; } };
  const isLineWs = isLineShape;
  /** đặt con trỏ vào chữ của hình (chưa có chữ thì thêm vùng chữ) */
  const typeInShape = (el: HTMLElement) => {
    const had = !!shpTx(el), t = addShapeText(el); if (!t) return;
    const last = t.lastElementChild ?? t, r = document.createRange(); r.selectNodeContents(last); r.collapse(false);
    if (last.lastChild?.nodeName === 'BR') r.setStartBefore(last.lastChild), r.collapse(true);
    const sl = window.getSelection(); bodyRef.current?.focus({ preventScroll: true }); sl?.removeAllRanges(); sl?.addRange(r); savedRange.current = r.cloneRange();
    if (!had) objChanged();
  };
  /** hình vẽ đang chọn → thẻ Định dạng hình và bảng chuột phải dùng chung với Sheet, Slide. Nhóm hình: tô, viền, bóng áp cho mọi hình trong nhóm */
  const shpImg = useRef<HTMLInputElement>(null), shpImgTo = useRef<HTMLElement[]>([]);
  const leafShapes = (els: HTMLElement[]) => els.flatMap((o) => (o.classList.contains('obj-group') ? Array.from(o.querySelectorAll<HTMLElement>('.wsh')) : isGroupObj(o) ? viewLeaves(o) : [o])).filter((o) => o.classList.contains('wsh') && wsOf(o)?.k === 'sp');
  const shapeHost = (els: HTMLElement[]): ShapeHost | null => {
    const list = leafShapes(els), one = els.length === 1 ? els[0] : null; if (!list.length || els.some((o) => !leafShapes([o]).length)) return null;
    const grp = els.some(isGroupObj), solid = list.filter((o) => !isLineWs(wsOf(o)!)), top = els.filter((o) => solid.includes(o)), a = solid[0] ?? list[0], ws = wsOf(a)!, tx = top.find((o) => shpTx(o)), z = zoom / 100, hasTx = (o: HTMLElement) => !!shpTx(o)?.textContent?.trim();
    const CM = 96 / 2.54, cm = (v: number) => (v / CM).toFixed(2).replace('.', ','), bx = { w: parseFloat(els[0].style.width) || wsOf(els[0])?.w || 0, h: parseFloat(els[0].style.height) || wsOf(els[0])?.h || 0 };
    const fill = (f: (cur: WS['fill']) => WS['fill']) => editShapes((w) => { w.fill = f(w.fill); }, solid), txt = (f: (o: HTMLElement) => void) => { top.filter((o) => shpTx(o)).forEach(f); objChanged(); }, all = (f: (o: HTMLElement) => void) => { els.forEach(f); objChanged(); };
    const p0 = tx?.querySelector<HTMLElement>('.wsh-tx [data-b="p"], .wsh-tx [data-b^="h"]'), ha = p0 ? getComputedStyle(p0).textAlign : '';
    return {
      parts: els.every((o) => isPart(o) || isGroupObj(o)) && new Set(els.map(rootObj)).size === 1 ? { on: partMulti, toggle: togglePartMulti } : undefined,
      name: els.length > 1 ? 'Các hình đang chọn' : grp ? 'Nhóm hình' : isLineWs(ws) ? 'Đường thẳng' : shapeTitle(a, ws) === 'Hộp văn bản' ? 'Hộp văn bản' : shapeName({ kind: 'rect', prst: ws.prst, path: ws.d } as Parameters<typeof shapeName>[0]),
      line: !solid.length, group: false, grp, many: els.length > 1 || grp, noClip: els.length > 1, theme: pal.c, fill: ws.fill ?? { kind: 'none' }, ln: ws.ln ? { ...ws.ln, pd: DN_OF(ws.ln) } : null, shadow: ws.sh, prst: ws.d ? undefined : ws.prst,
      text: { has: !!tx, va: tx ? wsOf(tx)?.tx?.va ?? 't' : undefined, ha: ha === 'start' ? 'left' : ha || undefined, color: p0?.style.color || undefined },
      setFill: (f) => fill((c) => f(c ?? { kind: 'none' })), setLine: (p) => editShapes((w) => {
        if (p === null) { w.ln = null; return; }
        if (('head' in p || 'tail' in p) && !isLineWs(w)) return;
        const { dn: _d, ...l } = w.ln ?? { c: '#000000', w: 4 / 3 }, { pd, ...n } = lineWith({ ...l, pd: w.ln ? DN_OF(w.ln) : undefined }, p); w.ln = { ...n, ...(pd ? { dn: pd } : {}) };
      }, list),
      setShadow: (v) => editShapes((w) => { if (v) w.sh = v; else delete w.sh; }, list),
      setPrst: (it) => editShapes((w) => { w.prst = it.prst; delete w.d; delete w.nf; if (it.adj) w.adj = [...it.adj]; else delete w.adj; }, els.length === 1 && smartOf(els[0].dataset.name) && solid.some(hasTx) ? solid.filter(hasTx) : solid), // chọn cả sơ đồ: đổi các ô có chữ, mũi tên nối giữ nguyên
      editText: () => typeInShape(a), dropText: () => txt(removeShapeText), textColor: (c) => txt((o) => setShapeTextColor(o, c)), textV: (v) => txt((o) => setShapeVAlign(o, v)), textH: (v) => txt((o) => setShapeHAlign(o, v)),
      smart: els.length === 1 && smartOfEl(els[0]) ? () => setSmart({ el: els[0], sh: smartOfEl(els[0])! }) : undefined,
      insert: (it) => void insertShape(it), textBox: () => insertShape('Hộp văn bản'),
      order: (how) => all((o) => order(o, how, z)), list: () => setSelPane(true), align: objAlignMenu, groups: objGroupMenu,
      rot: () => [{ label: 'Xoay phải 90°', onClick: () => all((o) => rotate(o, 90)) }, { label: 'Xoay trái 90°', onClick: () => all((o) => rotate(o, -90)) }, { label: 'Lật dọc', onClick: () => all((o) => flip(o, 'v')) }, { label: 'Lật ngang', onClick: () => all((o) => flip(o, 'h')) }],
      w: cm(bx.w), h: cm(bx.h),
      setCm: (d, v) => { const n = parseFloat(v.replace(/[^\d,.]/g, '').replace(',', '.')); if (!(n > 0 && n <= 200)) return notify('Nhập số đo từ 0,01 đến 200 cm.'); all((o) => setObjSize(o, d === 'w' ? n * CM : parseFloat(o.style.width) || o.offsetWidth, d === 'h' ? n * CM : parseFloat(o.style.height) || o.offsetHeight)); },
      sizeDlg: () => (one ? setObjDlg(one) : setObjDlg(els[0])), del: () => { dropObjs(els); setSelObjs([]); afterChange(); }, cut: () => clipObj(els, true), copy: () => clipObj(els, false),
      askPct: (cur, ok) => void askNumber('Độ trong suốt', '%', cur, 100, ok), gradDlg: () => setShpGrad(solid), pickImage: () => { shpImgTo.current = solid; shpImg.current?.click(); },
    };
  };
  /** Đổi khoảng cách đầu/chân trang (tab Đầu trang & Chân trang): như Word, vượt lề thì chữ bị đẩy vào – báo cho người dùng biết */
  const setHfDist = (k: 'hdrDist' | 'ftrDist', v: number) => {
    const n = { ...setup, [k]: v };
    const c = hfMarginCheck(n);
    if (c.error) { notify(c.error); return; }
    setSetup(n);
    if (k === 'hdrDist' ? c.hdr : c.ftr) notify(k === 'hdrDist' ? `Đầu trang cách mép ${String(v).replace('.', ',')} mm vượt lề trên ${String(setup.m.t).replace('.', ',')} mm: chữ trong trang tự đẩy xuống dưới đầu trang.` : `Chân trang cách mép ${String(v).replace('.', ',')} mm vượt lề dưới ${String(setup.m.b).replace('.', ',')} mm: chữ cuối trang tự đẩy lên trên chân trang.`);
  };
  const objGeo = (): ObjGeo => {
    const g: ObjGeo = { pitch: PITCH, H: ph - edTop - effBot(0), ml, mr, mt: edTop, mb: effBot(0), zoom: zoom / 100 };
    if (paged && mixed) { g.at = (y) => pageAtY(y + edTop); g.pg = (k) => { const p = pgPx(k), t = effTop(k), b = effBot(k); return { x: pageX(k) - X_BASE - ml + p.ml, y: pageTopOf(k) + t - edTop, W: p.w - p.ml - p.mr, H: p.h - t - b, ml: p.ml, mr: p.mr, mt: t, mb: b }; }; }
    return g;
  };
  { const os = selObjs.filter((o) => o.isConnected);
    if (os.length && !shapeTextBlocks(os)) { const tx = shapeTexts(os); fmt = { ...fmtRaw, b: false, i: false, u: false, s: false, sub: false, sup: false, ...(tx.length ? shapeTextFmt(tx) : {}), align: alignNow() }; } }
  const onObjs = (f: (els: HTMLElement[]) => void) => () => { if (!selObjs.length) return notify('Chọn một ảnh, hình, biểu đồ hoặc sơ đồ.'); f(selObjs); objChanged(); };
  useEffect(() => { if (hfEdit) setSelObjs((l) => (l.length ? [] : l)); }, [!!hfEdit]); // vào đầu trang, chân trang: bỏ chọn ảnh, hình của thân bài
  const objDlgOpen = () => (selObjs[0] ? setObjDlg(selObjs[0]) : notify('Chọn một ảnh, hình, biểu đồ hoặc sơ đồ.'));
  useEffect(() => {
    if (!selObjs.length) return;
    const k = (e: KeyboardEvent) => {
      if (!activeRef.current) return;
      const s = window.getSelection();
      if ((e.target as HTMLElement).closest?.('input, textarea, select')) return;
      // con trỏ đang ở trong chữ của hộp văn bản/hình → phím dành cho chữ (Esc: thoát ra, chọn cả hình như Word)
      const fn = s?.focusNode; const fe = fn ? (fn.nodeType === 1 ? fn as Element : fn.parentElement) : null;
      if (fe?.closest('.wsh-tx')) { if (e.key === 'Escape') { const sh = fe.closest<HTMLElement>('.wsh'); if (sh) { e.preventDefault(); const top = selObjs.includes(sh) ? sh : objOf(sh) ?? sh; caretAtObj(top); setSelObjs([top]); } } return; }
      if ((e.key === 'Delete' || e.key === 'Backspace') && (!s || s.isCollapsed)) { e.preventDefault(); dropObjs(selObjs); setSelObjs([]); afterChange(); }
      else if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && /^[cx]$/i.test(e.key) && selObjs.length === 1 && (!s || s.isCollapsed)) { e.preventDefault(); clipObj(selObjs, /x/i.test(e.key)); } // chép, cắt đối tượng đang chọn, dù con trỏ chữ ở chỗ khác
      else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey && !e.isComposing && selObjs.length === 1 && !locked && (!s || s.isCollapsed) && selShapes().length === 1 && !isLineShape(wsOf(selObjs[0])!)) typeInShape(selObjs[0]); // gõ chữ khi đang chọn hình: chữ vào trong hình
      else if (e.key.startsWith('Arrow') && selObjs.every(isFloating)) {
        e.preventDefault();
        const d = e.ctrlKey ? 1 : 8;
        selObjs.forEach((o) => {
          if (e.key === 'ArrowLeft') o.style.left = (parseFloat(o.style.left) || 0) - d + 'px';
          if (e.key === 'ArrowRight') o.style.left = (parseFloat(o.style.left) || 0) + d + 'px';
          if (e.key === 'ArrowUp') o.style.top = (parseFloat(o.style.top) || 0) - d + 'px';
          if (e.key === 'ArrowDown') o.style.top = (parseFloat(o.style.top) || 0) + d + 'px';
        });
        objChanged();
      } else if (e.key === 'Escape') { const u = selObjs.filter(isPart); setSelObjs(u.length ? [...new Set(u.map(rootObj))] : []); } // hình con: về cả nhóm trước
    };
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  }, [selObjs]);

  /* ---------- Tìm và Thay thế, Đi tới, ngăn Dẫn hướng (writer/find.ts, find-dialog.tsx) ---------- */
  const docRoots = () => [coverRef.current, bodyRef.current].filter((x): x is HTMLDivElement => !!x);
  const trackStamp = (el: HTMLElement) => { el.className = 'tc ' + auClass(meName); el.dataset.author = meName; el.dataset.time = nowIso(); };
  // W54: hộp Tìm và Thay thế dùng chung giữa các tab tệp – tab này thành hiện hành thì mở lại hộp (cùng chữ tìm), rời tab thì đóng phần của tab
  useDocActivation((act) => {
    if (!act) { if (dialog === 'find') { setDialog(null); clearMarks(); } return; }
    if (findShare.open && dialog === null) { findSharedOpen.current = true; setFindTab(findShare.tab); setDialog('find'); }
  });
  const openFind = (tab: FindTab) => { const s = window.getSelection(); if (s?.rangeCount && editorOf(s.anchorNode)) savedRange.current = s.getRangeAt(0).cloneRange(); findSharedOpen.current = false; shareFind({ open: true, tab }); setFindTab(tab); setDialog('find'); };
  /** Đặt con trỏ ở đầu trang k (0-based, tính cả trang bìa) */
  const placeAtPage = (k: number) => {
    const cover = hasCover ? scrollEl?.querySelector<HTMLElement>('.doc .page.cover') ?? null : null;
    const sheets = Array.from(scrollEl?.querySelectorAll<HTMLElement>('.body-sec .sheet') ?? []);
    const pageEl = cover && k === 0 ? cover : sheets[k - (cover ? 1 : 0)] ?? (paged ? null : bodyRef.current);
    if (!pageEl) return;
    reveal(pageEl, { block: 'start' });
    const z = zoom / 100, rc = pageEl.getBoundingClientRect();
    const doc = document as Document & { caretRangeFromPoint?: (x: number, y: number) => Range | null };
    const root = cover && k === 0 ? coverRef.current : bodyRef.current;
    // dòng chữ đầu tiên của trang: dò xuống từ lề trên (đầu trang có thể là khoảng trước đoạn "ngắt trang trước", ảnh, khoảng trống bảng)
    const y0 = rc.top + ((cover && k === 0 ? mt : effTop(k - (cover ? 1 : 0))) + 6) * z;
    let r: Range | null = null, near: Range | null = null;
    // hàng bảng vắt từ trang trước: ô đầu hàng có thể đã hết chữ ở trang trước → dò sang các ô bên phải của cùng dòng
    const xs = [ml + 4, ...[0.15, 0.3, 0.45, 0.6, 0.75, 0.9].map((f) => ml + f * (rc.width / z - ml - mr))];
    const onPage = (t: Range) => {
      const g = t.cloneRange(), n = t.startContainer;
      if (n.nodeType === 3 && (n as Text).length) { const i = Math.min(t.startOffset, (n as Text).length - 1); g.setStart(n, i); g.setEnd(n, i + 1); }
      const q = Array.from(g.getClientRects()).pop() ?? (n.nodeType === 1 ? (n as Element) : n.parentElement!).getBoundingClientRect();
      return q.bottom > rc.top;
    };
    for (let dy = 0; !r && dy < 400 * z && y0 + dy < rc.bottom; dy += 8 * z) for (const x of xs) {
      const t = doc.caretRangeFromPoint?.(rc.left + x * z, y0 + dy) ?? null;
      if (!t || !root?.contains(t.startContainer) || (t.startContainer.nodeType === 1 && (t.startContainer as Element).closest('.pg-gap, .pg-sp'))) continue;
      if (onPage(t)) { r = t; break; }
      near ??= t;
    }
    r ??= near;
    const s = window.getSelection()!;
    if (r && root?.contains(r.startContainer)) { s.removeAllRanges(); s.addRange(r); }
    else if (root) { const r2 = document.createRange(); r2.selectNodeContents(root); r2.collapse(true); s.removeAllRanges(); s.addRange(r2); }
    root?.focus({ preventScroll: true });
  };
  const gotoItem = (kind: GotoKind, input: string, dir: 0 | 1 | -1): string | null => {
    const label = GOTO_KINDS.find((x) => x[0] === kind)![1].toLowerCase();
    if (kind === 'page') {
      const total = (paged ? pagesN : 1) + (hasCover ? 1 : 0);
      const cur = curPage > 0 ? curPage - 1 + (hasCover ? 1 : 0) : 0;
      const i = gotoTarget(input, total, cur, dir);
      if (i < 0) return input.trim() && !/^[+-]?\d+$/.test(input.trim()) ? 'Số trang không hợp lệ.' : dir < 0 ? 'Đã ở trang đầu.' : 'Đã ở trang cuối.';
      placeAtPage(i);
      return null;
    }
    const els = docRoots().flatMap((r) => Array.from(r.querySelectorAll<HTMLElement>(GOTO_SEL[kind])));
    if (!els.length) return `Tài liệu không có ${label}.`;
    let i: number;
    if (kind === 'bm' && input.trim() && !/^[+-]?\d+$/.test(input.trim())) {
      i = els.findIndex((e) => e.id === input.trim());
      if (i < 0) return `Không có dấu trang “${input.trim()}”.`;
    } else {
      const s = window.getSelection();
      const at = s?.rangeCount && editorOf(s.anchorNode) ? s.getRangeAt(0) : savedRange.current;
      let cur = -1;
      if (at) els.forEach((e, k) => { const r = document.createRange(); r.selectNode(e); if (r.compareBoundaryPoints(Range.START_TO_START, at) <= 0) cur = k; });
      i = gotoTarget(input, els.length, cur, dir);
      if (i < 0) return input.trim() ? `Số ${label} không hợp lệ.` : dir < 0 ? `Không còn ${label} phía trước.` : `Không còn ${label} phía sau.`;
    }
    const el = els[i];
    reveal(el, { block: 'center' });
    const r = document.createRange();
    const cell = el.tagName === 'TABLE' ? el.querySelector('td,th') : null;
    if (cell) { r.selectNodeContents(cell); r.collapse(true); }
    else if (kind === 'gfx') r.selectNode(el);
    else if (kind === 'head' || kind === 'cmt') { const t = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode(); if (t) r.setStart(t, 0); else r.selectNodeContents(el); r.collapse(true); }
    else { r.setStartAfter(el); r.collapse(true); }
    const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r);
    savedRange.current = r.cloneRange();
    return null;
  };
  /** Ctrl+F: ngăn Dẫn hướng, ô tìm kiếm (lấy chữ đang bôi đen làm từ khóa như Word) */
  const navFind = () => {
    const t = window.getSelection()?.toString() ?? '';
    setNavWant(true); setNavForce(true);
    if (t && t.length < 256 && !/[\r\n]/.test(t)) { setNavQ(t); runNav(t); }
    setTimeout(() => { navInput.current?.focus(); navInput.current?.select(); }, 30);
  };
  /** gõ nhanh trong ô tìm: chờ ngừng tay một nhịp mới tìm, tài liệu dài không bị khựng theo từng phím */
  const navWait = useRef(0);
  const runNav = (q: string) => {
    clearTimeout(navWait.current);
    if (!q) { clearMarks(); setNavRes({ n: 0, cur: -1, list: [] }); setNavTab('head'); return; }
    const opts = { ...lastFind.opts, text: q, wildcards: false };
    const idx = buildIndex(docRoots());
    const hits = findAll(idx, opts, 5000);
    markRanges('find-all', hits.slice(0, 2000).map((h) => hitRange(idx, h)).filter((r): r is Range => !!r));
    markRanges('find-cur', []);
    setNavTab('res');
    setNavRes({ n: hits.length, cur: -1, list: hits.slice(0, 300).map((h) => {
      const t = idx.text; const a = Math.max(0, h.s - 30), b = Math.min(t.length, h.e + 40);
      const clean = (x: string) => x.replace(/[\u2029\u000b]/g, ' ');
      return { pre: (a > 0 ? '…' : '') + clean(t.slice(a, h.s)), hit: clean(t.slice(h.s, h.e)), post: clean(t.slice(h.e, b)) + (b < t.length ? '…' : '') };
    }) });
  };
  /** chọn kết quả thứ k (hoặc kế tiếp/trước đó) trong ngăn Dẫn hướng */
  const navGo = (k: number | 'next' | 'prev', select = true) => {
    if (!navQ) return;
    const idx = buildIndex(docRoots());
    const hits = findAll(idx, { ...lastFind.opts, text: navQ, wildcards: false }, 5000);
    if (!hits.length) { setNavRes({ n: 0, cur: -1, list: [] }); return; }
    let i: number;
    if (typeof k === 'number') i = Math.min(k, hits.length - 1);
    else { const h = nextHit(hits, selSpan(idx, docRoots(), savedRange.current), k === 'prev' ? 'up' : 'all').h ?? (k === 'prev' ? hits[hits.length - 1] : hits[0]); i = hits.indexOf(h); }
    const r = showHit(idx, hits[i], select);
    if (r) savedRange.current = r.cloneRange();
    setNavRes((x) => ({ ...x, n: hits.length, cur: i }));
  };
  /** Shift+F4: lặp lại lần Tìm gần nhất (không mở hộp thoại) */
  const repeatFind = () => {
    if (!lastFind.opts.text) { openFind('find'); return; }
    const idx = buildIndex(docRoots());
    const hits = findAll(idx, lastFind.opts);
    const { h } = nextHit(hits, selSpan(idx, docRoots(), savedRange.current), lastFind.dir);
    if (!h) { notify(hits.length ? 'Đã tìm đến cuối tài liệu.' : `Không tìm thấy “${lastFind.opts.text}”.`); return; }
    const r = showHit(idx, h); if (r) savedRange.current = r.cloneRange();
  };

  /* ---------- Hoàn tác / Làm lại (Ctrl+Z, Ctrl+Y, nút trên thanh truy cập nhanh) ---------- */
  const undoRedo = (redo: boolean) => {
    if (lockedNow()) return;
    const h = histRef.current;
    // đang sửa đầu/chân trang (vùng soạn thảo riêng) → hoàn tác có sẵn của trình duyệt; nút trên thanh truy cập nhanh luôn hoàn tác tài liệu
    const ae = document.activeElement as HTMLElement | null;
    if (ae && ae.isContentEditable && !bodyRef.current?.contains(ae) && !coverRef.current?.contains(ae) && !hfIdle.current(ae)) { document.execCommand(redo ? 'redo' : 'undo'); return; }
    const sc = scrollEl, top = sc?.scrollTop ?? 0, left = sc?.scrollLeft ?? 0;
    // đang chọn hình: Hoàn tác xong vẫn chọn đúng hình đó (theo thứ tự trong tài liệu), trang không trôi về chỗ con trỏ neo hình (KB-008 sổ kịch bản)
    const objList = () => Array.from(bodyRef.current?.querySelectorAll<HTMLElement>('.wsh, img, .obj-group') ?? []).filter((x) => !x.parentElement?.closest('.wsh, .obj-group')), partsOf = (g: HTMLElement) => Array.from(g.querySelectorAll<HTMLElement>('.wsh, img, .obj-group')),
      keepObj = selObjs.map((o) => { const g = rootObj(o), k = partsOf(g); return { i: objList().indexOf(g), k: g === o ? -1 : k.indexOf(o), n: k.length }; }).filter((q) => q.i >= 0); // ô trong sơ đồ: nhớ cả thứ tự trong nhóm; số ô đổi (Hoàn tác xóa ô) thì về cả nhóm
    const inTx = () => { const n = window.getSelection()?.anchorNode; return !!(n && (n.nodeType === 1 ? (n as Element) : n.parentElement)?.closest('.wsh-tx')); }, typing = inTx();
    if (!h || !(redo ? h.redo() : h.undo())) return; // như Word: hết bước thì nút mờ, phím không làm gì
    const again = () => { const l = objList(); return [...new Set(keepObj.map(({ i, k, n }) => { const g = l[i], ps = g && k >= 0 ? partsOf(g) : []; return ps.length === n && ps[k] ? ps[k] : g; }).filter(Boolean))]; };
    // chỗ vừa hoàn tác đang thấy thì trang đứng yên; ở ngoài khung nhìn thì đưa vào giữa khung
    const nt = viewNote.current, stay = () => { if (!sc) return; if (nt.on && bodyRef.current) nt.restore(sc, bodyRef.current); else sc.scrollTop = top; sc.scrollLeft = left;
      const os = keepObj.length ? again() : []; if (!os.length) { showSelection(sc); return; } const v = sc.getBoundingClientRect(), b = os[0].getBoundingClientRect(); if (b.bottom < v.top || b.top > v.bottom) sc.scrollTop += (b.top + b.bottom) / 2 - (v.top + v.bottom) / 2; };
    stay();
    const back = () => { const l = again(); setSelObjs(l); if (l.length && !typing && inTx()) caretAtObj(l[0]); }; // đang chọn hình, không gõ chữ: con trỏ đừng rơi vào chữ trong hình
    if (keepObj.length) back(); else setSelObjs([]);
    bumpChange();
    nextLayout(() => { syncFnRef.current(); relayoutRef.current(); analyse(); refresh(); histRef.current?.adopt(); stay(); if (keepObj.length) back(); });
  };
  const undoRedoRef = useRef(undoRedo); undoRedoRef.current = undoRedo;
  const docScroll = useRef(scrollEl); docScroll.current = scrollEl;
  useEffect(() => {
    let t = 0;
    const now = (e?: Event) => {
      if (!activeRef.current) return;
      if (t) { clearTimeout(t); t = 0; histRef.current?.mark(); }
      if (!e) return;
      const nt = viewNote.current, k = e as KeyboardEvent, inEd = !!bodyRef.current?.contains(e.target as Node);
      if (e.type === 'keydown' && /^(Control|Shift|Alt|Meta|CapsLock)$/.test(k.key)) return;
      // bấm chuột ngoài trang, phím tắt: có thể là lệnh → nhớ chỗ đang xem; gõ chữ, bấm vào trang: thôi nhớ
      if (e.type === 'pointerdown' ? !inEd : k.ctrlKey || k.metaKey || k.altKey || /^F\d/.test(k.key) || !inEd) nt.take(docScroll.current, bodyRef.current); else nt.clear();
    };
    const on = () => { clearTimeout(t); t = window.setTimeout(() => now(), 40); };
    document.addEventListener('selectionchange', on); document.addEventListener('keydown', now, true); document.addEventListener('pointerdown', now, true);
    return () => { clearTimeout(t); document.removeEventListener('selectionchange', on); document.removeEventListener('keydown', now, true); document.removeEventListener('pointerdown', now, true); };
  }, []);
  const findKeysRef = useRef({ goto: () => openFind('goto'), again: repeatFind }); findKeysRef.current = { goto: () => openFind('goto'), again: repeatFind };
  useEffect(() => {
    const down = (e: KeyboardEvent) => {
      if (!activeRef.current) return;
      const h = histRef.current; if (!h) return;
      const t = e.target as HTMLElement | null;
      if (t?.closest?.('input, textarea, select, .dlg, [role="dialog"]')) return;
      const mod = (e.ctrlKey || e.metaKey) && !e.altKey;
      const k = e.code === 'KeyZ' ? 'z' : e.code === 'KeyY' ? 'y' : e.key.toLowerCase();
      if (mod && (k === 'z' || k === 'y')) {
        const ae = document.activeElement as HTMLElement | null;
        if (ae && ae.isContentEditable && !bodyRef.current?.contains(ae) && !coverRef.current?.contains(ae) && !hfIdle.current(ae)) return; // đầu/chân trang, hộp chữ riêng
        e.preventDefault(); e.stopImmediatePropagation();
        undoRedoRef.current(k === 'y' || (k === 'z' && e.shiftKey));
        return;
      }
      if (e.key === 'F5' && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey) { e.preventDefault(); e.stopImmediatePropagation(); findKeysRef.current.goto(); return; } // F5: Đi tới (như Word)
      if (e.key === 'F4' && e.shiftKey && !e.ctrlKey && !e.metaKey && !e.altKey) { e.preventDefault(); e.stopImmediatePropagation(); findKeysRef.current.again(); return; } // Shift+F4: tìm tiếp
      // di chuyển con trỏ, phím tắt lệnh → kết thúc cụm gõ chữ
      if (e.ctrlKey || e.metaKey || e.altKey || /^(Arrow|Page|Home|End|Tab|Escape|F\d)/.test(e.key)) h.flush();
    };
    const mouse = () => { if (activeRef.current) histRef.current?.flush(); };
    window.addEventListener('keydown', down, true);
    window.addEventListener('mousedown', mouse, true);
    return () => { window.removeEventListener('keydown', down, true); window.removeEventListener('mousedown', mouse, true); };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  /** Phím tắt Word (bảng "Keyboard shortcuts in Word" của Microsoft) chưa gắn với nút nào trên Ribbon */
  const lineSp = (v: number) => paraCmd((b) => { b.style.lineHeight = lhCss(v); });
  const openFontDlg = () => { const s = window.getSelection(); if (s?.rangeCount) savedRange.current = s.getRangeAt(0).cloneRange(); setDialog('font'); };
  const nowText = (time: boolean) => time ? new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }) : new Date().toLocaleDateString('vi-VN', { day: '2-digit', month: '2-digit', year: 'numeric' });
  const wordShortcut = (e: KeyboardEvent): boolean => {
    const c = e.ctrlKey || e.metaKey, sh = e.shiftKey, al = e.altKey, code = e.code;
    if (c && sh && !al) {
      switch (code) {
        case 'Period': growFont(1); return true; // Ctrl+Shift+>
        case 'Comma': growFont(-1); return true; // Ctrl+Shift+<
        case 'KeyA': toggleAllCaps(); return true;
        case 'KeyK': toggleSmallCaps(); return true;
        case 'KeyD': toggleDblUnderline(); return true;
        case 'KeyW': toggleWordUnderline(); return true;
        case 'KeyH': toggleHidden(); return true;
        case 'KeyM': indentPara(-1); return true;
        case 'KeyT': parasCmd((bs) => shiftHanging(bs, -1)); return true;
        case 'KeyL': applyBullet(lastBu); return true;
        case 'Space': insertText('\u00a0'); return true;
        case 'KeyF': case 'KeyP': openFontDlg(); return true;
      }
      return false;
    }
    if (c && !sh && !al) {
      switch (code) {
        case 'BracketRight': bumpFont(1); return true;
        case 'BracketLeft': bumpFont(-1); return true;
        case 'Space': clearCharFmt(); return true;
        case 'KeyQ': paraCmd(clearParaFmt); return true;
        case 'KeyM': indentPara(1); return true;
        case 'KeyT': parasCmd((bs) => shiftHanging(bs, 1)); return true;
        case 'Digit1': case 'Numpad1': lineSp(1); return true;
        case 'Digit2': case 'Numpad2': lineSp(2); return true;
        case 'Digit5': case 'Numpad5': lineSp(1.5); return true;
        case 'Digit0': case 'Numpad0': setZoom(100); return true;
        case 'NumpadSubtract': insertText('\u2013'); return true; // gạch nối ngắn –
      }
      return false;
    }
    if (c && al && !sh) {
      const sym: Record<string, string> = { KeyC: '\u00a9', KeyT: '\u2122', KeyR: '\u00ae', Period: '\u2026', NumpadSubtract: '\u2014' };
      if (sym[code]) { insertText(sym[code]); return true; }
      return false;
    }
    if (al && sh && !c) {
      switch (code) {
        case 'ArrowUp': moveParas(-1); return true;
        case 'ArrowDown': moveParas(1); return true;
        case 'ArrowLeft': outlineLevel(-1); return true;
        case 'ArrowRight': outlineLevel(1); return true;
        case 'KeyD': insertText(nowText(false)); return true;
        case 'KeyT': insertText(nowText(true)); return true;
        case 'Minus': insertText('\u2011'); return true; // gạch nối không ngắt dòng
        // Trộn thư (Word): Alt+Shift+F chèn trường trộn, K xem trước, N trộn vào tài liệu mới, M trộn ra máy in
        case 'KeyF': mmNeed(() => setMmDlg({ k: 'field' }))(); return true;
        case 'KeyK': mmNeed(() => setMm((x) => ({ ...x, preview: !x.preview })))(); return true;
        case 'KeyN': mmMergeCmd(false); return true;
        case 'KeyM': mmMergeCmd(true); return true;
      }
      return false;
    }
    if (!c && !al && !sh && e.key === 'F4') { repeatRef.current?.(); return true; }
    if (al && !c && !sh && code === 'Equal') { insertEquation(); return true; } // Alt+= chèn phương trình
    return false;
  };

  /* ---------- bàn phím ---------- */
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if (!activeRef.current) return;
      const s = window.getSelection();
      const inEd = !!(s && editorOf(s.anchorNode));
      if (!inEd || (e.target as HTMLElement | null)?.closest?.('.dlg')) return;
      if (e.key === 'F9' && !e.ctrlKey && !e.altKey && !e.metaKey && !e.shiftKey) { e.preventDefault(); updateFields(); return; }
      // phím tắt gán cho kiểu (Sửa kiểu › Khác › Phím tắt)
      const combo = keyCombo(e);
      const byKey = combo ? allStRef.current.find((x) => x.key === combo) : undefined;
      if (byKey) { e.preventDefault(); applyStyleId(byKey.id); return; }
      if (wordShortcut(e)) { e.preventDefault(); e.stopPropagation(); return; }
      if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && (e.code === 'KeyA' || e.key.toLowerCase() === 'a')) { e.preventDefault(); selectAllDoc(); return; }
      // các ô đang chọn: Delete xóa nội dung; Backspace xóa hàng/cột nếu chọn trọn, chọn một phần thì xóa nội dung.
      // Bàn phím Mac chỉ có một phím xóa (Backspace): luôn xóa nội dung, bảng giữ nguyên; xóa hàng/cột bằng lệnh Xóa của bảng
      if ((e.key === 'Backspace' || e.key === 'Delete') && !e.ctrlKey && !e.metaKey && !e.altKey) {
        const cells = selCells();
        if (cells.length) {
          e.preventDefault(); e.stopPropagation();
          const w = e.key === 'Backspace' && !IS_MAC ? wholeLines(cells) : null;
          if (w) { tableAction(w === 'row' ? 'delRow' : 'delCol')(); return; }
          wipeCells(cells); markCells(cells); refresh(); afterChange();
          return;
        }
      }
      // số tham chiếu chú thích là một ký tự: Backspace/Delete sát số → chọn số, bấm lần nữa → xóa cả chú thích; gõ sát số → chữ nằm ngoài số
      const bodyEd = bodyRef.current;
      if (bodyEd && !e.ctrlKey && !e.metaKey && !e.altKey && s && bodyEd.contains(s.anchorNode) && bodyEd.querySelector('sup.fnref')) {
        if (e.key === 'Backspace' || e.key === 'Delete') {
          const sel = selectedFnref(bodyEd), by = sel ? null : fnrefBeside(bodyEd, e.key === 'Backspace');
          if (sel) { e.preventDefault(); e.stopPropagation(); const g = document.createRange(); g.setStartBefore(sel); g.collapse(true); s.removeAllRanges(); s.addRange(g); removeFootnote(sel); return; }
          if (by) { e.preventDefault(); e.stopPropagation(); selectFnref(by); return; }
        } else if (e.key.length === 1 || e.key === 'Enter' || e.key === 'Tab' || e.key === 'Process') leaveFnref(bodyEd);
      }
      // Backspace/Delete sát khoảng trống chia trang: gỡ khoảng trống trước để trình duyệt xóa đúng ký tự / gộp đoạn như Word
      if ((e.key === 'Backspace' || e.key === 'Delete') && !e.altKey && s?.isCollapsed && bodyRef.current?.contains(s.anchorNode)) dropGapsAtCaret(bodyRef.current, e.key === 'Backspace');
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
        e.preventDefault();
        savedRange.current = s!.getRangeAt(0).cloneRange();
        doBreak(e.shiftKey ? 'col' : 'page')();
      } else if (e.key === 'Backspace' && !e.ctrlKey && !e.metaKey && !e.altKey && s!.isCollapsed && bodyRef.current && breakBeforeCaret(bodyRef.current)) {
        // Word: con trỏ ở đầu đoạn ngay sau ngắt trang/ngắt cột → Backspace xóa dấu ngắt (đoạn về lại trang trước)
        e.preventDefault();
        breakBeforeCaret(bodyRef.current)!.remove();
        afterChange();
      } else if (e.key === 'Enter' && e.shiftKey && !e.ctrlKey && !e.metaKey && !e.altKey && !e.isComposing) {
        // Word: Shift+Enter = ngắt dòng mềm trong cùng đoạn. Tự chèn <br> – WebKit (bản macOS) mặc định tách thành đoạn mới
        e.preventDefault();
        if (!document.execCommand('insertLineBreak')) insertHtmlCmd('<br>');
        afterChange();
      } else if (e.key === 'F3' && e.shiftKey) {
        e.preventDefault();
        changeCaseInSelection('cycle');
      } else if ((e.ctrlKey || e.metaKey) && e.altKey && ['1', '2', '3'].includes(e.key)) {
        e.preventDefault();
        applyStyleId('Heading' + e.key);
      } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && !e.altKey && (e.code === 'KeyC' || e.key === 'C' || e.key === 'c')) {
        // Word: Ctrl+Shift+C chép định dạng, Ctrl+Shift+V dán định dạng
        e.preventDefault();
        fmtClip.current = readPaintFmt();
        if (fmtClip.current) notify('Đã chép định dạng. Bôi đen chỗ cần áp dụng rồi nhấn Ctrl+Shift+V.');
      } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && !e.altKey && (e.code === 'KeyV' || e.key === 'V' || e.key === 'v') && fmtClip.current) {
        e.preventDefault();
        if (applyPaint(fmtClip.current)) { afterChange(); refresh(); }
      } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && (e.key === 'N' || e.key === 'n')) {
        e.preventDefault();
        applyStyleId('Normal');
      } else if (e.key === 'Enter' && !e.shiftKey && !e.altKey && !e.ctrlKey && !e.metaKey && s!.isCollapsed && curLi()
        && (curLi()!.textContent ?? '').length && !curLi()!.querySelector('ol,ul')) {
        // Enter trong mục đánh số (danh sách một cấp): dòng mới là đoạn thường – chỉ dòng được chọn Đánh số mới có số;
        // bấm Đánh số ở dòng sau thì số chạy tiếp (renumberLists)
        e.preventDefault();
        const p = enterOutOfOl(curLi()!, s!.getRangeAt(0));
        const r = document.createRange(); r.setStart(p, 0); r.collapse(true); s!.removeAllRanges(); s!.addRange(r);
        afterChange();
      } else if (e.key === 'Enter' && !e.shiftKey && !e.altKey && !e.ctrlKey && !e.metaKey && s!.isCollapsed) {
        // Enter ở cuối đề mục: trình duyệt mặc định tạo <div> (không phải đoạn văn) → đoạn mới không đặt được kiểu, chữ đè vạch ranh giới.
        // Như Word: Enter luôn sang một ĐOẠN mới (Normal sau đề mục).
        document.execCommand('defaultParagraphSeparator', false, 'p');
        // Word: Enter ở cuối đoạn → đoạn mới dùng "Kiểu cho đoạn tiếp theo" của kiểu hiện tại (tách giữa đoạn thì giữ kiểu)
        const a = s!.anchorNode;
        const pb = (a?.nodeType === 1 ? (a as Element) : a?.parentElement)?.closest<HTMLElement>('p,h1,h2,h3,h4,h5,h6,blockquote');
        const def = pb ? allStRef.current.find((x) => x.id === styleOfEl(pb)) : undefined;
        const tail = pb ? document.createRange() : null;
        if (tail && pb) { tail.setStart(s!.anchorNode!, s!.anchorOffset); tail.setEnd(pb, pb.childNodes.length); }
        if (pb && def?.next && def.next !== def.id && tail && !tail.toString().length && !(def.builtin && def.next === 'Normal')) {
          e.preventDefault();
          document.execCommand('insertParagraph');
          const s2 = window.getSelection()!;
          const n2 = s2.anchorNode;
          const nb = (n2?.nodeType === 1 ? (n2 as Element) : n2?.parentElement)?.closest<HTMLElement>('p,h1,h2,h3,h4,h5,h6,blockquote');
          if (nb && nb !== pb) {
            nb.removeAttribute('id');
            const [out] = applyStyle([nb], def.next, allStRef.current);
            const r = document.createRange(); r.selectNodeContents(out); r.collapse(true); s2.removeAllRanges(); s2.addRange(r);
          }
          afterChange();
        }
      } else if (e.key === 'Tab' && !curCell()) {
        const n = s!.anchorNode;
        const blk = ((n?.nodeType === 1 ? n : n?.parentElement) as HTMLElement | null)?.closest('h1,h2,h3,h4,h5,h6,li,p') as HTMLElement | null;
        if (!blk) return;
        e.preventDefault();
        const hl = blk.classList.contains('title') ? undefined : headLevelOf(blk);
        if (hl && /^(H[1-6]|Heading[1-9])$/.test(/^H\d$/.test(blk.tagName) ? blk.tagName : blk.dataset.ps ?? '')) { // đổi cấp đề mục: Tab ở đầu đề mục hạ cấp, Shift+Tab nâng cấp (cấp 1–9)
          const r0 = s!.getRangeAt(0), pre = document.createRange(); pre.setStart(blk, 0); pre.setEnd(r0.startContainer, r0.startOffset);
          if (e.shiftKey || !pre.toString().replace(/\u200b/g, '') || selBlocks().length > 1) {
            const lvl = Math.min(9, Math.max(1, hl + (e.shiftKey ? -1 : 1)));
            if (lvl !== hl) { savedRange.current = r0.cloneRange(); applyStyleId('Heading' + lvl); }
            return;
          }
        }
        if (blk.tagName === 'LI') { if (e.shiftKey && !blk.parentElement?.parentElement?.closest('ul, ol')) dropList(selBlocks()); else if (selBlocks().length > 1) { exec(e.shiftKey ? 'outdent' : 'indent')(); return; } else if (!e.shiftKey || !outdentLis(selBlocks())) document.execCommand(e.shiftKey ? 'outdent' : 'indent'); afterChange(); return; }
        // đoạn đánh số theo kiểu: Tab ở đầu đoạn (hoặc chọn nhiều đoạn) hạ cấp, Shift+Tab nâng cấp – như Word
        if (styleNumOf(blk, allStRef.current)) {
          const r0 = s!.getRangeAt(0), pre = document.createRange();
          pre.setStart(blk, 0); pre.setEnd(r0.startContainer, r0.startOffset);
          if ((!pre.toString().replace(/\u200b/g, '') || !r0.collapsed && selBlocks().length > 1) && snLevel(e.shiftKey ? -1 : 1)) return;
        }
        // điểm dừng tab có dấu dẫn
        let stops: TabStop[] = [];
        try { stops = JSON.parse(blk.dataset.tabs ?? '[]'); } catch { /* không có */ }
        const r = s!.getRangeAt(0);
        const zf = zoom / 100;
        const caretX = ((r.getClientRects()[0] ?? r.getBoundingClientRect()).left - blk.getBoundingClientRect().left) / zf;
        const cmPx = MM * 10;
        const st = stops.find((t) => t.pos * cmPx > caretX + 2) ?? { pos: (Math.floor(caretX / (1.27 * cmPx)) + 1) * 1.27, align: 'left', leader: 'none' as const };
        const w = Math.max(4, st.pos * cmPx - caretX);
        insertHtmlCmd(`<span class="tabst ${st.leader}" contenteditable="false" style="width:${w.toFixed(1)}px">\u00a0</span>`);
        afterChange();
      } else if (e.key === 'Tab') {
        const c = curCell();
        if (!c) return;
        e.preventDefault();
        const t = c.closest('table')!;
        const own = () => (Array.from(t.querySelectorAll('td,th')) as HTMLElement[]).filter((x) => x.closest('table') === t); // không kể ô của bảng lồng
        const all = own();
        let i = all.indexOf(c) + (e.shiftKey ? -1 : 1);
        if (i >= all.length) { insertRowAt(t, t.rows.length); i = all.length; afterChange(); }
        const next = own()[Math.max(0, i)];
        const r = document.createRange();
        r.selectNodeContents(next);
        s!.removeAllRanges();
        s!.addRange(r);
      }
    };
    document.addEventListener('keydown', key, true);
    return () => document.removeEventListener('keydown', key, true);
  });

  /* ---------- lệnh chuột phải của từng loại đối tượng ---------- */
  const clipObj = (els: HTMLElement[], cut: boolean) => {
    // một đối tượng: bộ nhớ tạm nhận đúng đối tượng đó (chép qua vùng chọn bao quanh nó)
    const o = els[0], r = document.createRange(); r.selectNode(o); bodyRef.current?.focus({ preventScroll: true });
    const sl = window.getSelection(); sl?.removeAllRanges(); sl?.addRange(r); savedRange.current = r.cloneRange();
    exec(cut ? 'cut' : 'copy')();
    if (cut) setSelObjs([]); else { const a = document.createRange(); a.setStartAfter(o); a.collapse(true); sl?.removeAllRanges(); sl?.addRange(a); savedRange.current = a.cloneRange(); setSelObjs(els); }
  };
  const [cropEl, setCropEl] = useState<HTMLImageElement | null>(null);
  const swapEl = useRef<HTMLImageElement | null>(null), swapInput = useRef<HTMLInputElement | null>(null);
  const objMenu = (ob: HTMLElement, els: HTMLElement[]): MenuItem[] => {
    const ws = ob.classList.contains('wsh') ? wsOf(ob) : null, img = ob.tagName === 'IMG', chEl = ob.closest<HTMLElement>('.chart'), dg = img && ob.dataset.svg ? diagramOf(ob) : null;
    const noun = ws ? 'hình' : chEl ? 'biểu đồ' : dg ? 'sơ đồ' : ob.dataset.m3 ? 'mô hình 3D' : img ? (ob.dataset.svg ? 'biểu tượng' : 'ảnh') : 'đối tượng';
    const all = (f: (o: HTMLElement) => void) => () => { els.forEach(f); objChanged(); }, z = zoom / 100;
    const wrapM = { label: `Chữ quanh ${noun}`, icon: lucideMenuIcon(TextWrap), sub: () => WRAPS.map((w, i) => ({ label: ws ? OBJ_WRAPS.h[i] : img ? w.label : OBJ_WRAPS.o[i], icon: wrapIcon(w.id), checked: wrapOf(rootObj(ob)) === w.id, onClick: all((o) => setWrap(o, w.id, z)) })) };
    const h = shapeHost(els); if (h) return shapeCtx(h, [...(els.some(isPart) ? [] : [wrapM]), ...(els.length === 1 ? [{ label: 'Văn bản thay thế…', onClick: () => setAltDlg(ob) }] : [])]);
    const title = els.length > 1 ? 'Các hình đã chọn' : smartOfEl(ob) ? 'Sơ đồ SmartArt' : ws ? shapeTitle(ob, ws) : chEl ? 'Biểu đồ' : dg ? 'Sơ đồ' : ob.dataset.m3 ? 'Mô hình 3D' : img ? (ob.dataset.svg ? 'Biểu tượng' : 'Ảnh') : 'Đối tượng';
    const pic = img ? picMenu({
      crop: els.length === 1 && !ob.dataset.svg && !ob.dataset.m3 ? () => setCropEl(ob as HTMLImageElement) : undefined, cropped: cropOf(ob).some((v) => v > 0), uncrop: all((o) => { if (o.tagName === 'IMG') setCrop(o, [0, 0, 0, 0]); }),
      swap: els.length === 1 && !ob.dataset.svg && !ob.dataset.m3 ? () => { swapEl.current = ob as HTMLImageElement; swapInput.current?.click(); } : undefined, caption: () => insertCaption('Hình'),
      align: (h) => { els.forEach((o) => { if (wrapOf(o) === 'inline') { const b = o.closest<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li,td,th'); if (b) b.style.textAlign = h === 'l' ? 'left' : h === 'c' ? 'center' : 'right'; } else align([o], h, 'margin', objGeo()); }); objChanged(); },
      alignNow: wrapOf(ob) === 'inline' ? (() => { const a = getComputedStyle(ob.closest('p,h1,h2,h3,h4,h5,h6,li,td,th') ?? ob).textAlign; return /center/.test(a) ? 'c' : /right|end/.test(a) ? 'r' : 'l'; })() : undefined,
      line: picLine(ob), setLine: (d) => all((o) => { if (o.tagName === 'IMG') setPicLine(o, d); })(), fade: fadeMenu(ob.style.opacity ? +ob.style.opacity : 1, (a) => all((o) => { if (o.tagName === 'IMG') setPicFade(o, a); })(), hfPickPct),
    }) : null;
    if (pic && ob.dataset.m3) pic.look.splice(1); // mô hình 3D: viền, đậm nhạt không thuộc về nó
    return [
      { header: true, label: title }, ...(pic?.top ?? []),
      ...(chEl ? [{ label: 'Sửa dữ liệu và kiểu biểu đồ…', onClick: () => { const sp = decodeSpec(chEl.dataset.chart ?? ''); if (sp) setChartEdit({ el: chEl, spec: sp }); } }] : []),
      ...(dg ? [{ label: 'Sửa sơ đồ…', icon: lucideMenuIcon(Workflow), onClick: () => setDiagram({ el: ob }) }] : []),
      ...(els.length === 1 && smartOfEl(ob) ? [{ label: 'Sửa sơ đồ…', icon: lucideMenuIcon(Workflow), onClick: () => setSmart({ el: ob, sh: smartOfEl(ob)! }) }, { sep: true as const }] : []), // sơ đồ mở lại từ tệp
      ...(img && ob.dataset.svg ? [{ label: 'Đổi màu', icon: lucideMenuIcon(Palette), subCols: 10, sub: () => colorItems(gfxColor, { none: 'Đen' }) }] : []),
      ...(ob.dataset.m3 ? [{ label: 'Góc nhìn', icon: lucideMenuIcon(Box), sub: () => modelViews(els.filter((o) => o.dataset.m3)) }] : []),
      ...(chEl || (img && ob.dataset.svg) || ob.dataset.m3 ? [{ sep: true as const }] : []),
      ...(els.length === 1 ? [{ label: 'Cắt', shortcut: 'Ctrl+X', onClick: () => clipObj(els, true) }, { label: 'Sao chép', shortcut: 'Ctrl+C', onClick: () => clipObj(els, false) }, { sep: true as const }] : []),
      { label: 'Thứ tự lớp', icon: lucideMenuIcon(Layers), sub: () => [
        { label: 'Đưa lên trên cùng', onClick: all((o) => order(o, 'front', z)) }, { label: 'Đưa lên một lớp', onClick: all((o) => order(o, 'fwd', z)) },
        { label: 'Đưa xuống một lớp', onClick: all((o) => order(o, 'bwd', z)) }, { label: 'Đưa xuống dưới cùng', onClick: all((o) => order(o, 'back', z)) },
      ] },
      wrapM,
      { label: 'Xoay, lật', icon: lucideMenuIcon(RotateCw), sub: () => [
        { label: 'Xoay phải 90°', onClick: all((o) => rotate(o, 90)) }, { label: 'Xoay trái 90°', onClick: all((o) => rotate(o, -90)) },
        { label: 'Lật dọc', onClick: all((o) => flip(o, 'v')) }, { label: 'Lật ngang', onClick: all((o) => flip(o, 'h')) },
      ] },
      ...(pic?.look ?? []),
      ...(els.length > 1 ? [{ label: 'Nhóm lại', icon: lucideMenuIcon(Group), shortcut: 'Ctrl+G', onClick: () => { const g = group(els, z); if (g) { setSelObjs([g]); objChanged(); } } }] : []),
      ...(els.some(canUngroup) ? [{ label: 'Bỏ nhóm', icon: lucideMenuIcon(Ungroup), onClick: ungroupSel }] : []),
      { sep: true },
      ...(els.length === 1 ? [{ label: 'Bố trí và kích thước…', onClick: () => setObjDlg(ob) }, { label: 'Văn bản thay thế…', onClick: () => setAltDlg(ob) }] : []),
      { label: els.length > 1 ? 'Xóa các hình đã chọn' : `Xóa ${noun}`, icon: lucideMenuIcon(Trash2), shortcut: 'Delete', onClick: () => { dropObjs(els); setSelObjs([]); afterChange(); } },
    ];
  };
  const cellLookItems = (cell: HTMLTableCellElement): MenuItem[] => {
    const sel = selectedCells(cell.closest('table')), cells = sel.length > 1 ? sel : [cell], cs = getComputedStyle(cell), blocks = (c: HTMLElement) => Array.from(c.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li')).filter((b) => b.closest('td,th') === c);
    const h0 = getComputedStyle(blocks(cell)[0] ?? cell).textAlign, h = /center/.test(h0) ? 'center' : /right|end/.test(h0) ? 'right' : 'left', v = cs.verticalAlign === 'middle' || cs.verticalAlign === 'bottom' ? cs.verticalAlign : 'top';
    return cellLook({
      shade: (c) => { const o = { table: cell.closest('table') as HTMLTableElement, cells, paras: [] }; applyObj(o, { ...initObj(o, 'cell'), touched: {}, fill: c }); if (c) setLastClr((x) => ({ ...x, bg: c })); afterChange(); },
      shadeNow: cs.backgroundColor === 'rgba(0, 0, 0, 0)' ? '' : cs.backgroundColor, alignNow: `${v}-${h}`,
      align: (va, ha) => { cells.forEach((c) => { c.style.verticalAlign = va; const l = blocks(c); if (l.length) l.forEach((b) => { b.style.textAlign = ha; }); else c.style.textAlign = ha; }); afterChange(); },
      border: (k) => { cells.forEach((c) => c.closest('table')?.removeAttribute('data-nb')); setCellBorders(cells, 'none', ''); if (k !== 'none') setCellBorders(cells, k, '0.5pt solid #000000'); afterChange(); },
      repeat: tableAction('repeat', cell), repeatOn: isHdrRow(cell.parentElement as HTMLTableRowElement),
    });
  };
  /** đường kẻ bảng ở điểm (x, y) màn hình */
  const tlineAt = (x: number, y: number, slop: number): TLine | null => { const st = document.elementsFromPoint(x, y), k = st.findIndex((e) => e.matches('td, th')), c = st[k] as HTMLTableCellElement | undefined; if (st.slice(0, Math.max(0, k)).some((e) => e.matches('img, .wsh, .wsh *, .chart, .chart *, .kobj, .kobj *, .obj-group, .obj-group *'))) return null; /* ảnh, hình nằm đè lên đường kẻ: bấm là chọn hình */ return c && bodyRef.current?.contains(c) && !c.closest('.toc, .wsh-tx') ? lineAt(c, x, y, slop) : null; };
  const pickTline = (l: TLine | null) => { pickMark(null); tlSel.current = l && { l, scope: 'line' }; drawMarksRef.current(); };
  const openTline = (l: TLine, x: number, y: number) => {
    const n0 = (ctx?.n ?? 0) + 1; if (tlSel.current?.l !== l) pickTline(l);
    const show = (n: number) => { const q = tlSel.current; if (!q) return; const put = (d: Parameters<typeof setLine>[2]) => { setLine(q.l, q.scope, d); drawMarksRef.current(); afterChange(); };
      setCtx({ x, y, n, items: tableLineMenu({ axis: q.l.axis, now: lineNow(q.l), scope: q.scope, setScope: (s) => { q.scope = s; drawMarksRef.current(); show(n + 0.001); }, set: put, drop: () => put(null), dialog: () => { const c = q.l.t.rows[0]?.cells[0]; if (c) openBorders('obj', c)(); } }) }); };
    show(n0);
  };
  const tableMenu = (cell: HTMLTableCellElement): MenuItem[] => {
    const many = selectedCells().length > 1;
    return [
      { label: 'Chèn hàng, cột', icon: lucideMenuIcon(BetweenHorizontalStart), sub: [
        { label: 'Chèn cột bên trái', onClick: tableAction('colLeft', cell) }, { label: 'Chèn cột bên phải', onClick: tableAction('colRight', cell) },
        { label: 'Chèn hàng phía trên', onClick: tableAction('rowAbove', cell) }, { label: 'Chèn hàng phía dưới', onClick: tableAction('rowBelow', cell) },
      ] },
      { label: 'Xóa trong bảng', icon: lucideMenuIcon(Trash2), sub: [
        { label: many ? 'Xóa các hàng đã chọn' : 'Xóa hàng', onClick: tableAction('delRow', cell) }, { label: many ? 'Xóa các cột đã chọn' : 'Xóa cột', onClick: tableAction('delCol', cell) },
        { label: 'Xóa nội dung ô', onClick: tableAction('clear', cell) }, { label: 'Xóa bảng', onClick: tableAction('delTable', cell) },
      ] },
      { label: 'Chọn trong bảng', icon: lucideMenuIcon(SquareCheck), sub: [
        { label: 'Chọn ô', onClick: tableAction('selCell', cell) }, { label: 'Chọn hàng', onClick: tableAction('selRow', cell) }, { label: 'Chọn cột', onClick: tableAction('selCol', cell) }, { label: 'Chọn bảng', onClick: tableAction('selTable', cell) },
      ] },
      many ? { label: 'Gộp ô', onClick: tableAction('merge', cell) } : { label: 'Tách ô…', onClick: tableAction('split', cell) },
      { label: 'Độ rộng cột', icon: lucideMenuIcon(Scaling), sub: [{ label: 'Phân phối đều các cột', onClick: tableAction('dist', cell) }, { label: 'Tự vừa nội dung', onClick: tableAction('fit', cell) }] },
      ...cellLookItems(cell),
      { label: 'Viền và tô nền…', onClick: openBorders('obj', cell) },
      { label: 'Thuộc tính bảng…', onClick: openTableProps('table', cell) },
    ];
  };

  const headItems = (h: HTMLElement, clip: MenuItem[], font: MenuItem, para: MenuItem, extra: MenuItem[]): MenuItem[] => {
    const l = headLevelOf(h), id = h.dataset.ps ?? 'Heading' + l, def = allStRef.current.find((s) => s.id === id), m = markFrom(h), n = (ctx?.n ?? 0) + 1;
    return headingMenu({
      level: l, to: (v) => { restore(); applyStyleId('Heading' + v); }, plain: () => { restore(); applyStyleId('Normal'); }, same: () => selectStyled(id), clip, font, para, extra,
      editStyle: def ? () => setStyleDlg({ init: def, isNew: false }) : undefined,
      num: m ? () => { pickMark(m); return markItems(m, ctx?.x ?? 0, ctx?.y ?? 0, n).slice(1); } : () => { const l0 = multiMenu(), i = l0.findIndex((x) => x.label === 'Danh sách nhiều cấp'); return [...(h.dataset.nonum !== undefined ? [{ label: 'Hiện lại số của đề mục này', icon: lucideMenuIcon(ListOrdered), onClick: () => { delete h.dataset.nonum; if (bodyRef.current) stampHeadNums(bodyRef.current, headNum); relayoutRef.current(); afterChange(); } }, { sep: true as const }] : []), ...l0.slice(0, i)]; },
    });
  };
  const capItems = (p: HTMLElement, lab: string, clip: MenuItem[], font: MenuItem, para: MenuItem): MenuItem[] => {
    const fig = (e: Element | null) => (!e ? null : e.matches('table') || (lab !== 'Bảng' && e.querySelector('img, .wsh, .chart, .kobj, .obj-group')) ? e : null), nx = fig(p.nextElementSibling), pv = fig(p.previousElementSibling), above = lab === 'Bảng' ? (nx ? true : pv ? false : null) : pv ? false : nx ? true : null, f = capNumOf(p) ?? { f: 'ARABIC' };
    return captionMenu({
      label: lab, labels: CAP_LABELS, fmt: f.f, above, clip, font, para, fmtDlg: () => setDialog('capnum'), update: () => updateFields(),
      setLabel: (l) => { setCapLabel(p, l); if (bodyRef.current) refreshSeq(bodyRef.current, fmtNumber, headLevelOf, HEAD_QUERY); updateFields(true); afterChange(); }, setFmt: (v) => { applyCapNum({ ...f, f: v }); afterChange(); },
      place: (up) => { if (up === above) return; if (up) pv?.before(p); else nx?.after(p); updateFields(true); afterChange(); }, del: () => { p.remove(); updateFields(true); afterChange(); },
    });
  };

  /* ---------- menu chuột phải ---------- */
  const onContext = (e: React.MouseEvent) => {
    // bấm chuột phải, chạm giữ trên phần bảng đang bôi đen: nhắm vào chính vùng ô đó, không vào đường kẻ, số đầu dòng nằm dưới. Ngón tay che cả vùng nên
    // bỏ qua luôn chữ, trường, hình bên dưới; chuột trỏ đúng hình, liên kết trong ô thì vẫn là hình, liên kết đó
    const at = e.target as HTMLElement, onSel = selCellAt(e.clientX, e.clientY);
    const t0: HTMLElement = onSel && (currentFormFactor() !== 'desktop' || at.closest('.tt-colresize, .tt-rowresize')) ? onSel : at;
    const t = t0.closest('.obj-layer') && selObjs[0] ? selObjs[0] : t0; // khung chọn phủ trên đối tượng đang chọn
    const onTableEdge = !!t.closest('.tt-layer'); // chuột phải lên mũi tên chọn cột/hàng ở mép bảng
    if (!t.closest('.ed') && !onTableEdge) return;
    e.preventDefault();
    if (!onTableEdge && !t.closest('td.tsel, th.tsel') && selectedCells().length) clearCellSel(); // chạm giữ ở ô khác không phát mousedown: bỏ vùng ô chọn cũ, không thì lệnh của menu ăn vào ô cũ
    if (locked) { // hạn chế chỉnh sửa: chỉ còn chép, tìm, mở liên kết, nhận xét (Chỉ nhận xét)
      const a = t.closest('a[href]') as HTMLAnchorElement | null, sl = window.getSelection();
      if (sl?.rangeCount) savedRange.current = sl.getRangeAt(0).cloneRange();
      setCtx({ x: e.clientX, y: e.clientY, items: [
        ...(a ? [{ label: a.classList.contains('xref') ? 'Đi tới nơi được tham chiếu' : 'Mở liên kết', onClick: () => followLink(a) }] : []),
        { label: 'Sao chép', shortcut: 'Ctrl+C', disabled: !sl || sl.isCollapsed, onClick: exec('copy') },
        ...(protect === 'comments' ? [{ label: 'Nhận xét mới', onClick: addComment }] : []),
      ] });
      return;
    }
    // trúng số, ký tự đầu dòng: menu của chính số đó, tô đậm nó và các số cùng cấp
    if (!ppMode && !onSel && (!onTableEdge || t0.closest('.tt-colresize, .tt-rowresize'))) {
      const m = onTableEdge ? null : markAt(t0, e.clientX, e.clientY, markFrom, currentFormFactor() === 'desktop' ? 2 : 8);
      const tl = m ? null : onTableEdge ? (t0.closest('.tt-colresize, .tt-rowresize') ? tlineAt(e.clientX, e.clientY, 6) : null) : t0.closest('td, th') ? tlineAt(e.clientX, e.clientY, currentFormFactor() === 'desktop' ? 2.5 : 5) : null;
      if (tl) { openTline(tl, e.clientX, e.clientY); return; }
      if (m && editorOf(m.el)) {
        const s = window.getSelection(); if (!s?.rangeCount || s.isCollapsed || !s.getRangeAt(0).intersectsNode(m.el)) mkCaret(m.el); else savedRange.current = s.getRangeAt(0).cloneRange();
        pickMark(m); openMark(m, e.clientX, e.clientY); return;
      }
      pickMark(null);
    }
    const items: MenuItem[] = [];
    const snEl = t.closest<HTMLElement>('[data-ps]:not(li)');
    const snInfo = snEl && editorOf(snEl) ? styleNumOf(snEl, allStRef.current) : null;
    const tc = t.closest('.toc[data-toc]') as HTMLElement | null;
    if (tc && !tc.dataset.tedit) { setCtx({ x: e.clientX, y: e.clientY, n: (ctx?.n ?? 0) + 1, items: tocItems(tc, t.closest<HTMLElement>('.toc-row'), e.clientX, e.clientY, (ctx?.n ?? 0) + 1) }); return; } // mục lục: chỉ các lệnh của mục lục
    if (tc) { // đang bỏ bớt dòng
      items.push({ header: true, label: 'Mục lục' });
      const row = t.closest('.toc-row[data-k]') as HTMLElement | null;
      if (row) items.push(row.classList.contains('off')
        ? { label: 'Khôi phục dòng này vào mục lục', icon: lucideMenuIcon(RotateCcw), onClick: () => tocSkip(tc, [row.dataset.k!], false) }
        : { label: 'Bỏ dòng này khỏi mục lục', icon: lucideMenuIcon(X), onClick: () => tocSkip(tc, [row.dataset.k!]) });
      if (readTocCfg(tc).skip?.length) items.push({ label: 'Khôi phục mọi dòng đã bỏ', icon: lucideMenuIcon(RotateCcw), onClick: () => tocSkip(tc, null) });
      items.push({ label: 'Xong sửa mục lục', icon: lucideMenuIcon(Check), onClick: () => tocEdit(tc, false) });
      setCtx({ x: e.clientX, y: e.clientY, items }); return;
    }
    const ctEl = t.closest('.fld.cite[data-instr]') as HTMLElement | null;
    if (ctEl && (bodyRef.current?.contains(ctEl) || coverRef.current?.contains(ctEl))) items.push({ header: true, label: 'Trích dẫn' }, ...citeCtx(ctEl), { sep: true });
    const blEl = t.closest('.biblio') as HTMLElement | null;
    if (blEl && bodyRef.current?.contains(blEl)) items.push({ header: true, label: 'Tài liệu tham khảo' }, ...biblioCtx(blEl), { sep: true });
    const eqEl = t.closest('.eq') as HTMLElement | null;
    if (eqEl && (bodyRef.current?.contains(eqEl) || coverRef.current?.contains(eqEl))) {
      items.push({ header: true, label: 'Phương trình' }, ...eqMenu(eqEl), { sep: true });
    }
    const mfEl = t.closest('.mf[data-mf]') as HTMLElement | null;
    if (mfEl && (bodyRef.current?.contains(mfEl) || coverRef.current?.contains(mfEl))) {
      items.push({ header: true, label: `Trường trộn «${mfEl.dataset.mf}»` });
      if (mm.data) items.push({ label: 'Đổi thành trường khác', icon: lucideMenuIcon(Braces), sub: mm.data.fields.map((f) => ({ label: f, checked: f === mfEl.dataset.mf, onClick: () => { mfEl.dataset.mf = f; mfEl.removeAttribute('data-instr'); mfEl.textContent = `«${f}»`; afterChange(); } })) });
      items.push({ label: mm.preview ? 'Tắt xem trước kết quả' : 'Xem trước kết quả', icon: lucideMenuIcon(ScanEye), disabled: !mm.data, onClick: () => setMm((x) => ({ ...x, preview: !x.preview })) });
      items.push({ label: 'Xóa trường trộn', icon: lucideMenuIcon(Trash2), onClick: () => { mfEl.remove(); afterChange(); } });
      items.push({ sep: true });
    }
    const link = t.closest('a[href]') as HTMLAnchorElement | null;
    if (link && bodyRef.current?.contains(link)) {
      items.push({ header: true, label: 'Liên kết' });
      items.push({ label: link.classList.contains('xref') ? 'Đi tới nơi được tham chiếu' : 'Mở liên kết', shortcut: 'Ctrl+bấm', onClick: () => followLink(link) });
      if (link.classList.contains('xref')) items.push({ label: 'Cập nhật các tham chiếu', onClick: updateXrefs });
      items.push({ label: 'Bỏ liên kết', onClick: () => { unwrapLink(link); afterChange(); } });
      items.push({ sep: true });
    }
    const fn = t.closest('sup.fnref') as HTMLElement | null;
    if (fn && bodyRef.current?.contains(fn)) {
      items.push({ header: true, label: 'Chú thích cuối trang' });
      items.push({ label: 'Xóa chú thích cuối trang', onClick: () => removeFootnote(fn) });
      items.push({ sep: true });
    }
    const brk = t.closest('.brk') as HTMLElement | null;
    if (brk && bodyRef.current?.contains(brk)) {
      const kind = brk.dataset.brk === 'col' ? 'ngắt cột' : brk.dataset.brk === 'page' ? 'ngắt trang' : 'ngắt section';
      items.push({ header: true, label: 'Ngắt' });
      items.push({ label: `Xóa ${kind}`, onClick: () => { brk.remove(); afterChange(); } });
      items.push({ sep: true });
    }
    const hr = t.closest('hr') as HTMLElement | null;
    if (hr && bodyRef.current?.contains(hr)) {
      items.push({ label: 'Xóa đường kẻ ngang', onClick: () => { hr.remove(); afterChange(); } });
      items.push({ sep: true });
    }
    const ob = selObjs.find((q) => isPart(q) && q.contains(t)) ?? objOf(t), obTx = ob?.classList.contains('wsh') ? t0.closest<HTMLElement>('.wsh-tx') : null;
    // chuột phải lên một đối tượng: chỉ lệnh của đối tượng đó. Trúng chữ gõ trong hình: lệnh của chữ, lệnh của hình gom vào một mục
    const inTx = !!obTx && !(ob && currentFormFactor() !== 'desktop' && selObjs.includes(ob) && !shapeTextBlocks([ob])) && hitsText(obTx, e.clientX, e.clientY); // ngón tay giữ trên hình đang chọn cả: lệnh của hình
    if (ob && !inTx) {
      const els = selObjs.includes(ob) ? selObjs : [ob]; if (!selObjs.includes(ob)) setSelObjs(els);
      setCtx({ x: e.clientX, y: e.clientY, items: [...items, ...objMenu(ob, els)] });
      return;
    }
    // hình có hiện nhưng không phải đối tượng nổi (biểu đồ trong chữ…) đã nằm trong objOf ở trên
    if (ob && inTx) { items.push({ label: wsOf(ob) ? shapeTitle(ob, wsOf(ob)!) : 'Hình vẽ', icon: lucideMenuIcon(Shapes), sub: () => objMenu(ob, [ob]).slice(1) }, { sep: true }); }
    /* mục lục, trích dẫn, phương trình, trường trộn, chú thích, dấu ngắt, đường kẻ: chỉ lệnh của chính mục đó, trừ khi đang bôi đen cả vùng chữ quanh nó */
    const atom = tc ?? ctEl ?? blEl ?? eqEl ?? mfEl ?? fn ?? brk ?? hr;
    const sl0 = window.getSelection(), rg0 = sl0?.rangeCount && !sl0.isCollapsed ? sl0.getRangeAt(0) : null;
    if (atom && editorOf(atom) && items.length && !(rg0 && !atom.contains(rg0.commonAncestorContainer) && rg0.intersectsNode(atom))) {
      while (items.length && items[items.length - 1].sep) items.pop();
      setCtx({ x: e.clientX, y: e.clientY, items });
      return;
    }
    const blkEl = t.closest('[data-blk]') as HTMLElement | null;
    if (blkEl && bodyRef.current?.contains(blkEl)) {
      const mine = blkEl.dataset.blk === meName;
      items.push({ header: true, label: mine ? 'Bạn đã chặn đoạn này' : `Đoạn bị ${blkEl.dataset.blk} chặn` });
      if (mine) items.push({ label: 'Bỏ chặn vùng này', icon: lucideMenuIcon(LockOpen), onClick: () => { delete blkEl.dataset.blk; blkEl.removeAttribute('contenteditable'); afterChange(); notify('Đã bỏ chặn đoạn.'); } });
      items.push({ sep: true });
    }
    const chgR = ['ins.tc, del.tc', '.fc', 'tr[data-rv]', '[data-pf]'].map((s) => t.closest(s)).map((e) => (e ? revs.find((x) => x.items.some((y) => y.el === e)) : undefined)).find((x) => !!x);
    if (chgR) {
      items.push({ header: true, label: `${chgR.kind === 'ins' ? 'Chèn' : chgR.kind === 'fmt' ? `Định dạng: ${chgR.text}` : 'Xóa'} · ${chgR.author}` });
      items.push({ label: 'Chấp nhận thay đổi', onClick: () => { resolveRev(chgR, true); afterChange(); } });
      items.push({ label: 'Từ chối thay đổi', onClick: () => { resolveRev(chgR, false); afterChange(); } });
      items.push({ sep: true });
    }
    const cm = t.closest('mark.cmt') as HTMLElement | null;
    if (cm) {
      items.push({ label: 'Xóa nhận xét', onClick: () => removeComment(cm.dataset.cid!) });
      items.push({ label: 'Giải quyết nhận xét', onClick: () => setComments((cs) => cs.map((x) => (x.id === cm.dataset.cid ? { ...x, resolved: true } : x))) });
      items.push({ sep: true });
    }
    const cells0 = selectedCells(), cellOn = onTableEdge || cells0.length > 1 || !!t.closest('td.tsel, th.tsel');
    const cell = (inTx ? null : t.closest('td,th') ?? (onTableEdge ? cells0[0] : null)) as HTMLTableCellElement | null;
    const has = !!rg0 || cells0.length > 0;
    const clip: MenuItem[] = [
      { label: 'Cắt', shortcut: 'Ctrl+X', disabled: !has, onClick: exec('cut') },
      { label: 'Sao chép', shortcut: 'Ctrl+C', disabled: !has, onClick: exec('copy') },
      { label: 'Dán', shortcut: 'Ctrl+V', onClick: () => void pasteFromClipboard(null) },
      { label: 'Tùy chọn dán', icon: lucideMenuIcon(ClipboardPaste), sub: PASTE_MODES.map((m) => ({ label: `Dán: ${m.label.toLowerCase()}`, onClick: () => void pasteFromClipboard(m.id) })) },
    ];
    // lệnh của danh sách, đoạn đánh số tại chỗ chuột phải
    const lists: MenuItem[] = [
      ...(numPosTarget() ? [{ label: 'Vị trí dấu và chữ…', onClick: openNumPos }] : []),
      ...(curLi() || curSn() ? [{ label: 'Đánh số lại từ đầu', onClick: restartNum }, { label: 'Tiếp tục đánh số', onClick: continueNum }, { label: 'Đặt giá trị đánh số…', onClick: () => setNumDlg('value') }] : []),
      // đoạn đánh số/dấu đầu dòng theo kiểu: đổi cấp như Word (Giảm/Tăng thụt lề), sửa dạng số từng cấp
      ...(snInfo ? [
        { label: 'Giảm thụt lề', disabled: snInfo.lvl === 0, onClick: () => snLevel(-1) },
        { label: 'Tăng thụt lề', disabled: snInfo.lvl === 8, onClick: () => snLevel(1) },
        { label: 'Đánh số và dấu đầu dòng…', onClick: () => { const st = allSt.find((x) => x.id === snEl!.dataset.ps); if (st) setStyleDlg({ init: st, isNew: false, tab: 'num', lvl: snInfo.lvl }); } },
      ] : []),
    ];
    const font: MenuItem = { label: 'Phông chữ…', shortcut: 'Ctrl+D', onClick: () => setDialog('font') }, para: MenuItem = { label: 'Đoạn văn…', onClick: () => setDialog('para') };
    const extra: MenuItem[] = [{ label: 'Nhận xét mới', onClick: addComment }, ...(link ? [] : [{ label: 'Liên kết…', shortcut: 'Ctrl+K', onClick: () => setDialog('link') }])];
    // chú thích, đề mục: các lệnh của chính nó (đang bôi đen qua nhiều đoạn thì lệnh của vùng chữ)
    const blk0 = !cellOn && !inTx ? t.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6, [data-outline]') : null, inBlk = !!blk0 && !!editorOf(blk0) && (!rg0 || blk0.contains(rg0.commonAncestorContainer));
    if (blk0 && inBlk && !link) {
      const own = () => { const s = window.getSelection(); if (!s?.rangeCount || !s.getRangeAt(0).intersectsNode(blk0)) mkCaret(blk0); savedRange.current = window.getSelection()!.getRangeAt(0).cloneRange(); };
      const lab = capLabelOf(blk0), hd = !lab && blk0.matches(HEAD_QUERY) && !blk0.closest('.toc') && blk0.dataset.olp === undefined;
      if (lab || hd) { own(); setCtx({ x: e.clientX, y: e.clientY, items: [...items, ...(lab ? capItems(blk0, lab, clip, font, para) : headItems(blk0, clip, font, para, extra))] }); return; }
    }
    if (cell && cellOn) items.push(...clip, { sep: true }, ...tableMenu(cell)); // đang chọn ô, hàng, cột, bảng: chỉ lệnh của bảng
    else if (cell && !rg0 && !link) items.push(...clip, { sep: true }, ...tableMenu(cell), { sep: true }, ...(lists.length ? [...lists, { sep: true as const }] : []), para, ...extra); // con trỏ trong ô
    else items.push(...clip, { sep: true }, font, para, ...lists, ...(lists.length || !blk0 ? [] : paraKinds({ bullet: (s) => { restore(); applyBullet(s); }, num: (f) => { restore(); if (!allNumFmts.some((x) => x.id === f.id)) setNumFmts((x) => [...x, f]); applyNum(f); }, head: (l) => { restore(); applyStyleId('Heading' + l); } })), { sep: true }, ...extra, ...(cell && currentFormFactor() !== 'desktop' ? [{ sep: true as const }, ...tableMenu(cell)] : cell ? [{ sep: true as const }, { label: 'Bảng', icon: lucideMenuIcon(Table), sub: () => tableMenu(cell) }] : []));
    const s = window.getSelection();
    if (s?.rangeCount) savedRange.current = s.getRangeAt(0).cloneRange();
    setCtx({ x: e.clientX, y: e.clientY, items });
  };

  /* ---------- Ribbon ---------- */
  const H = (label: string, style: React.CSSProperties, tag: string) => ({ label, style, active: fmt.block === tag, onClick: setBlock(tag) });
  void H;
  /** Hình xem trước của kiểu trong bộ sưu tập / ngăn Kiểu */
  const galleryLook = (x: StyleDef): React.CSSProperties => {
    const base: React.CSSProperties = x.id === 'Heading1' ? { fontSize: 14, fontWeight: 700, color: pal.c[0] } : x.id === 'Heading2' ? { fontSize: 13, fontWeight: 700 } : x.id === 'Heading3' ? { fontSize: 12, fontWeight: 700, fontStyle: 'italic' } : x.id === 'Title' ? { fontSize: 16 } : x.id === 'Caption' ? { fontSize: 11, fontStyle: 'italic' } : x.id === 'Quote' ? { fontStyle: 'italic' } : { fontSize: 12 };
    const f = x.font;
    return { ...base, ...(f.family ? { fontFamily: f.family } : {}), ...(f.size ? { fontSize: Math.min(16, Math.max(9, f.size)) } : {}), ...(f.bold !== undefined ? { fontWeight: f.bold ? 700 : 400 } : {}), ...(f.italic !== undefined ? { fontStyle: f.italic ? 'italic' : 'normal' } : {}), ...(f.color ? { color: f.color } : {}), ...(f.underline ? { textDecoration: 'underline' } : {}), ...(f.caps ? { textTransform: 'uppercase' } : {}) };
  };
  /** Dấu đầu dòng/số của kiểu (hoặc số đề mục khi bật Đánh số đề mục) vẽ trước tên kiểu để thấy ngay kiểu có gạch/số */
  const galleryMarker = (x: StyleDef): string => {
    const m = styleMarker(x.id, allSt);
    if (m) return m;
    const L = /^Heading([1-9])$/.exec(x.id)?.[1];
    return L && headNum ? headNumbers(Array.from({ length: +L }, (_, i) => i + 1), headNum)[+L - 1] ?? '' : '';
  };
  const caseMenu: MenuItem[] = [
    { label: 'Viết hoa đầu câu.', onClick: changeCase('sentence') },
    { label: 'chữ thường', onClick: changeCase('lower') },
    { label: 'CHỮ HOA', onClick: changeCase('upper') },
    { label: 'Viết Hoa Mỗi Từ', onClick: changeCase('title') },
    { label: 'đẢO hOA/tHƯỜNG', onClick: changeCase('toggle') },
    { sep: true },
    { label: 'Xoay vòng kiểu chữ', shortcut: 'Shift+F3', onClick: changeCase('cycle') },
  ];
  // lề của section chứa con trỏ (đọc khi mở menu)
  const marginMenu = (): MenuItem[] => { const cm = JSON.stringify(curGeo().m); return [
    ...MARGIN_PRESETS.map((p) => ({ label: p.name, desc: p.desc, icon: marginsIcon(p.m.t / 10, p.m.b / 10, p.m.l / 10, p.m.r / 10, p.m.gutter / 10), checked: JSON.stringify(p.m) === cm, onClick: geoCmd((g) => ({ ...g, m: { ...p.m } })) })),
    { sep: true },
    { label: 'Lề tùy chỉnh…', onClick: () => setDialog('setup') },
  ]; };
  const breakMenu: MenuItem[] = [
    { header: true, label: 'Ngắt trang' },
    { label: 'Trang', desc: 'Kết thúc trang hiện tại, nội dung sau chuyển sang trang mới.', icon: breakIcon('page'), shortcut: 'Ctrl+Enter', onClick: doBreak('page') },
    { label: 'Cột', desc: 'Nội dung sau con trỏ chuyển sang cột kế tiếp.', icon: breakIcon('column'), shortcut: 'Ctrl+Shift+Enter', onClick: doBreak('col') },
    { label: 'Ngắt dòng bao quanh', desc: 'Chữ xuống dưới ảnh/hình đang bao quanh (như chú thích dưới ảnh).', icon: breakIcon('wrap'), onClick: doBreak('wrap') },
    { header: true, label: 'Ngắt section' },
    { label: 'Trang kế tiếp', desc: 'Section mới bắt đầu ở trang sau.', icon: breakIcon('next'), onClick: doBreak('sec-next') },
    { label: 'Liên tục', desc: 'Section mới bắt đầu ngay trên trang này.', icon: breakIcon('continuous'), onClick: doBreak('sec-cont') },
    { label: 'Trang chẵn', desc: 'Section mới bắt đầu ở trang chẵn kế tiếp.', icon: breakIcon('even'), onClick: doBreak('sec-even') },
    { label: 'Trang lẻ', desc: 'Section mới bắt đầu ở trang lẻ kế tiếp.', icon: breakIcon('odd'), onClick: doBreak('sec-odd') },
  ];
  const pnumMenu: MenuItem[] = [
    { header: true, label: 'Đầu trang' },
    { label: 'Số đơn – trái', icon: pageNumIcon('tl'), onClick: placePageNo('hdr', 0) },
    { label: 'Số đơn – giữa', icon: pageNumIcon('tc'), onClick: placePageNo('hdr', 1) },
    { label: 'Số đơn – phải', icon: pageNumIcon('tr'), onClick: placePageNo('hdr', 2) },
    { header: true, label: 'Cuối trang' },
    { label: 'Số đơn – trái', icon: pageNumIcon('bl'), onClick: placePageNo('ftr', 0) },
    { label: 'Số đơn – giữa', icon: pageNumIcon('bc'), onClick: placePageNo('ftr', 1) },
    { label: 'Số đơn – phải', icon: pageNumIcon('br'), onClick: placePageNo('ftr', 2) },
    { label: '“Trang X” – giữa', icon: pageNumIcon('bc'), onClick: placePageNo('ftr', 1, 'Trang {PAGE}') },
    { label: '“Trang X/Y” – phải', icon: pageNumIcon('br'), onClick: placePageNo('ftr', 2, 'Trang {PAGE}/{PAGES}') },
    { label: '“– X –” – giữa', icon: pageNumIcon('bc'), onClick: placePageNo('ftr', 1, '– {PAGE} –') },
    { sep: true },
    { header: true, label: 'Vị trí tùy chỉnh (in hai mặt, đóng quyển)' },
    { label: 'Vị trí số trang…', icon: pnPosIcon, checked: !!setup.pnPos, onClick: () => setDialog('pnpos') },
    { sep: true },
    { label: 'Định dạng số trang…', onClick: () => setDialog('pnum') },
    { label: 'Xóa số trang', onClick: removePageNo },
  ];
  /** Giãn dòng và đoạn như Word: đánh dấu giá trị đang dùng, Thêm/Bỏ khoảng trước–sau đổi theo đoạn hiện tại */
  const lineSpacingMenu = (): MenuItem[] => {
    const b = selBlocks()[0];
    const ps = b ? readPara(b, MM) : null;
    const cur = !ps ? 0 : ps.ls === 'single' ? 1 : ps.ls === '1.5' ? 1.5 : ps.ls === 'double' ? 2 : ps.ls === 'multiple' ? ps.at : 0;
    const keys: Record<string, string> = { '1.0': 'Ctrl+1', '1.5': 'Ctrl+5', '2.0': 'Ctrl+2' };
    return [
      ...['1.0', '1.15', '1.5', '2.0', '2.5', '3.0'].map((v) => ({ label: v.replace('.', ','), checked: Math.abs(cur - +v) < 0.01, shortcut: keys[v], onClick: () => lineSp(+v) })),
      { sep: true },
      { label: 'Tùy chọn giãn dòng…', icon: lucideMenuIcon(SlidersHorizontal), onClick: () => setDialog('para') },
      { sep: true },
      ps && ps.before > 0
        ? { label: 'Bỏ khoảng cách trước đoạn', icon: lucideMenuIcon(ArrowUpDown), onClick: () => paraCmd((x) => { x.style.marginTop = '0'; }) }
        : { label: 'Thêm khoảng cách trước đoạn', icon: lucideMenuIcon(ArrowUpDown), onClick: () => paraCmd((x) => { x.style.marginTop = '12pt'; }) },
      ps && ps.after > 0
        ? { label: 'Bỏ khoảng cách sau đoạn', icon: lucideMenuIcon(ArrowUpDown), onClick: () => paraCmd((x) => { x.style.marginBottom = '0'; }) }
        : { label: 'Thêm khoảng cách sau đoạn', icon: lucideMenuIcon(ArrowUpDown), onClick: () => paraCmd((x) => { x.style.marginBottom = '12pt'; }) },
    ];
  };
  /** Gạch chân như Word: nút tách với các kiểu nét */
  const ulKinds: [string, string, string | undefined][] = [['single', 'Gạch đơn', 'Ctrl+U'], ['words', 'Chỉ gạch dưới từ', 'Ctrl+Shift+W'], ['double', 'Gạch đôi', 'Ctrl+Shift+D'], ['thick', 'Gạch đậm', undefined], ['dotted', 'Chấm', undefined], ['dashed', 'Nét đứt', undefined], ['wavy', 'Gợn sóng', undefined]];
  const underlineMenu = (): MenuItem[] => [
    ...ulKinds.map(([k, label, sc]) => ({ label, shortcut: sc, icon: ulIcon(k), onClick: () => remember(() => charCmd((els) => { setUnderline(els, true, k === 'double' ? 'double' : 'solid', k === 'words'); els.forEach((e) => {
      if (k === 'dotted' || k === 'dashed' || k === 'wavy') e.style.textDecorationStyle = k;
      if (k === 'thick') e.style.textDecorationThickness = '2px'; else e.style.removeProperty('text-decoration-thickness');
    }); })) })),
    { sep: true },
    { label: 'Bỏ gạch chân', icon: ulIcon('none'), onClick: () => remember(() => charCmd((els) => { setUnderline(els, false, 'solid', false); els.forEach((e) => e.style.removeProperty('text-decoration-thickness')); })) },
    { label: 'Gạch chân khác…', icon: lucideMenuIcon(Underline), onClick: openFontDlg },
  ];
  /** Viền như Word: trong bảng áp dụng cho các ô đang chọn, ngoài bảng áp dụng cho đoạn văn. Bấm lại để bỏ (bật/tắt). */
  const lineBorder = (kind: CellBorderKind | 'dbl') => () => {
    restore();
    const sel = selectedCells(); const cc = curCell();
    const cells = sel.length ? sel : cc ? [cc] : [];
    if (cells.length && kind !== 'dbl') { setCellBorders(cells, kind); if (kind === 'none') setTblGrid(true); afterChange(); return; }
    if (kind === 'v' || kind === 'd' || kind === 'u') return notify('Viền trong dọc và viền chéo dùng cho ô bảng – đặt con trỏ trong bảng.');
    const bs = selBlocks();
    if (!bs.length) return notify('Đặt con trỏ vào đoạn văn.');
    const ALL = ['top', 'bottom', 'left', 'right'] as const;
    type Sd = typeof ALL[number];
    const has = (b: HTMLElement, sd: Sd, dbl = false) => { const v = b.style.getPropertyValue(`border-${sd}-style`); return dbl ? v === 'double' : !!v && v !== 'none'; };
    const set = (b: HTMLElement, sd: Sd, on: boolean, line = '1px solid #000000') => setSideBorder(b, sd, on ? line : null);
    const toggle = (blocks: HTMLElement[], sides: readonly Sd[], line?: string) => {
      const dbl = !!line?.includes('double');
      const on = !blocks.every((b) => sides.every((sd) => has(b, sd, dbl)));
      blocks.forEach((b) => sides.forEach((sd) => set(b, sd, on, line)));
    };
    switch (kind) {
      case 'none': bs.forEach((b) => { ALL.forEach((sd) => set(b, sd, false)); delete b.dataset.bxb; }); break;
      case 't': toggle(bs, ['top']); break;
      case 'b': toggle(bs, ['bottom']); break;
      case 'l': toggle(bs, ['left']); break;
      case 'r': toggle(bs, ['right']); break;
      // như Word: Viền ngoài đóng chung một khung quanh các đoạn, Tất cả viền có thêm đường kẻ giữa các đoạn
      case 'outside': toggle(bs, ALL); break;
      case 'all': { const on = bs.every((b) => ALL.every((sd) => has(b, sd)) && (bs.length < 2 || b.dataset.bxb)); bs.forEach((b) => { ALL.forEach((sd) => set(b, sd, !on)); if (on || bs.length < 2) delete b.dataset.bxb; else b.dataset.bxb = '0.75pt solid #000000,1'; }); break; }
      case 'dbl': toggle(bs, ALL, '3px double #000000'); break;
      case 'inside': case 'h':
        if (bs.length < 2) return notify('Chọn từ hai đoạn trở lên để kẻ viền giữa các đoạn.');
        { const on = bs.every((b) => b.dataset.bxb); bs.forEach((b) => { if (on) delete b.dataset.bxb; else b.dataset.bxb = '0.75pt solid #000000,1'; }); } break;
    }
    afterChange();
  };
  const paraBorderMenu = (): MenuItem[] => {
    const inTbl = !!(selectedCells().length || curCell());
    return [
      { label: 'Viền dưới', onClick: lineBorder('b') },
      { label: 'Viền trên', onClick: lineBorder('t') },
      { label: 'Viền trái', onClick: lineBorder('l') },
      { label: 'Viền phải', onClick: lineBorder('r') },
      { sep: true },
      { label: 'Không viền', onClick: lineBorder('none') },
      { label: 'Tất cả viền', onClick: lineBorder('all') },
      { label: 'Viền ngoài', onClick: lineBorder('outside') },
      { label: 'Viền trong', onClick: lineBorder('inside') },
      { sep: true },
      { label: 'Viền trong ngang', onClick: lineBorder('h') },
      { label: 'Viền trong dọc', disabled: !inTbl, onClick: lineBorder('v') },
      { label: 'Viền chéo xuống', disabled: !inTbl, onClick: lineBorder('d') },
      { label: 'Viền chéo lên', disabled: !inTbl, onClick: lineBorder('u') },
      ...(inTbl ? [] : [{ label: 'Viền ngoài – nét đôi', onClick: lineBorder('dbl') }]),
      { sep: true },
      { label: 'Đường kẻ ngang', onClick: () => insertHTML('<hr class="hr-line"><p><br></p>') },
      { sep: true },
      { label: 'Vẽ bảng', icon: lucideMenuIcon(Pencil), checked: drawTbl === 'draw', onClick: () => setDrawTbl((m) => (m === 'draw' ? null : 'draw')) },
      { label: 'Xem đường lưới bảng', checked: tblGrid, onClick: () => setTblGrid((v) => !v) },
      { label: 'Viền trang…', onClick: () => { setBorderScope('all'); openBorders('border')(); } },
      { label: 'Viền và tô nền…', onClick: openBorders('obj') },
    ];
  };
  const colorMenu = (apply: (c: string) => void, none?: string, current?: string): MenuItem[] => colorItems(apply, { none, current, theme: pal.c });
  /** viền trang của section i (dấu ngắt kết thúc nó giữ viền; section cuối là viền phần nội dung chung) */
  const borderAt = (i: number): PageBorder => { const e = secBrkEls()[i]; return (e ? brkBorder(e) : borders.body) ?? NO_BORDER; };
  const curBorder = borderScope === 'cover' && hasCover ? borders.cover : (borderScope === 'all' || borderScope === 'body' ? borders.body : borderAt(borderScope === 'cover' ? 0 : caretSec()));
  /** nhóm Viền trang ở tab Thiết kế: đổi từng thuộc tính của viền đang có trong phạm vi đã chọn (chưa có viền thì thành khung hộp) */
  const editBorder = (o: Partial<PageBorder>) => applyBorder({ ...curBorder, ...o, setting: o.setting ?? (curBorder.setting === 'none' ? 'box' : curBorder.setting) }, borderScope);
  const scopeOpts: [BorderScope, string][] = [['all', 'Toàn bộ tài liệu'], ['sec', 'Section này'], ['first', 'Section này – Chỉ trang đầu'], ['notFirst', 'Section này – Trừ trang đầu'], ...(hasCover ? [['cover', 'Trang bìa'], ['body', 'Mọi trang trừ trang bìa']] as [BorderScope, string][] : [])];
  const pbOff = `${(+curBorder.offset.toFixed(1)).toLocaleString('vi-VN')} pt`, PB_OFFS = [0, 1, 4, 8, 12, 16, 20, 24, 28, 31].map((x) => x + ' pt');
  const applyBorder = (b: PageBorder, scope: BorderScope) => {
    setBorderScope(scope);
    const brks = secBrkEls(), n = brks.length, pages = (x: PageBorder, p: PageBorder['pages']): PageBorder => (x.setting === 'none' ? x : { ...x, pages: p });
    const put = (i: number, x: PageBorder) => { if (i < n) brks[i].dataset.pgb = JSON.stringify(x); else setBorders((o) => ({ ...o, body: x })); };
    // chỉ trang đầu / trừ trang đầu: chọn "Không" thì bỏ phần đó, phần còn lại giữ viền đang có
    const only = (i: number, x: PageBorder, p: 'first' | 'notFirst') => { const old = borderAt(i), at = old.pages ?? 'all'; put(i, x.setting !== 'none' ? pages(x, p) : at === p ? x : at === 'all' ? pages(old, p === 'first' ? 'notFirst' : 'first') : old); };
    if (scope === 'cover' && hasCover) setBorders((o) => ({ ...o, cover: b }));
    else if (scope === 'cover') only(0, b, 'first'); // không có trang bìa riêng: trang đầu của tài liệu
    else if (scope === 'all') { setBorders((o) => ({ ...o, cover: b })); for (let i = 0; i <= n; i++) put(i, pages(b, 'all')); }
    else if (scope === 'body') { if (!hasCover && !n) only(0, b, 'notFirst'); else for (let i = hasCover ? 0 : 1; i <= n; i++) put(i, pages(b, 'all')); }
    else if (scope === 'sec') put(caretSec(), pages(b, 'all'));
    else only(caretSec(), b, scope);
    if (n) afterChange();
  };

  /** ô Thụt trái, Giãn trước, Giãn sau: hiện giá trị của đoạn chứa con trỏ, chọn trong danh sách hoặc gõ số */
  const spin = (id: string, name: string, u: string, opts: string[], cur: string, put: (n: number) => void): Omit<Cmd, 'size'> => {
    const txt = (x: string) => `${name}: ${x} ${u}`, o = opts.map(txt), v = cur ? txt(cur) : `${name}:`; // nhiều đoạn khác nhau: để trống số
    return { id, label: name === 'Trước' ? 'Giãn trước' : name === 'Sau' ? 'Giãn sau' : name, edit: true, options: o.includes(v) ? o : [v, ...o], value: v, width: 120, tip: `${name === 'Thụt trái' ? 'Khoảng thụt lề trái' : `Khoảng cách ${name.toLowerCase()} đoạn`} – chọn hoặc gõ số rồi Enter`,
      onChange: (t) => { const m = /(-?\d+(?:[.,]\d+)?)\s*(?:cm|pt)?\s*$/.exec(t.trim()), n = m ? +m[1].replace(',', '.') : NaN; if (!(n >= (id === 'indL' ? -10 : 0) && n <= (id === 'indL' ? 40 : 1584))) { notify(`Hãy nhập số ${u}, ví dụ ${opts[1]}.`); return; } restore(); put(n); refresh(); } };
  };
  const tabs: Tab[] = [
    {
      id: 'home', label: 'Trang đầu', keytip: 'H',
      groups: [
        { id: 'clip', label: 'Bộ nhớ tạm', items: [
          big({ id: 'paste', label: 'Dán', icon: ClipboardPaste, shortcut: 'Ctrl+V', onClick: () => void pasteFromClipboard(null), menu: () => PASTE_MODES.map((m) => ({ label: m.label, onClick: () => void pasteFromClipboard(m.id) })) }),
          stack([sm({ id: 'cut', label: 'Cắt', icon: Scissors, shortcut: 'Ctrl+X', onClick: () => { const sl = window.getSelection(); if (selObjs.length === 1 && (!sl || sl.isCollapsed)) clipObj(selObjs, true); else exec('cut')(); } })], [sm({ id: 'copy', label: 'Sao chép', icon: Copy, shortcut: 'Ctrl+C', onClick: () => { const sl = window.getSelection(); if (selObjs.length === 1 && (!sl || sl.isCollapsed)) clipObj(selObjs, false); else exec('copy')(); } })], [sm({ id: 'painter', label: 'Chép định dạng', icon: Paintbrush, active: !!painter, shortcut: 'Ctrl+Shift+C', tip: 'Chép định dạng chữ, đoạn, đề mục, đánh số, ô bảng, hình – bấm một lần: áp dụng một lần; bấm đúp: chép hàng loạt. Bấm lại nút, Esc hoặc phím bất kỳ để dừng. Ctrl+Shift+C / Ctrl+Shift+V: chép / dán định dạng', onClick: startPainter, onDoubleClick: stickyPainter })]),
        ] },
        { id: 'font', label: 'Phông chữ', launcher: () => setDialog('font'), items: [
          stack(
            [sel({ id: 'fontname', label: 'Phông chữ', options: FONTS.includes(fmt.font) ? FONTS : [fmt.font, ...FONTS], value: fmt.font, width: 150, onChange: (v) => exec('fontName', v)() }),
             sel({ id: 'fontsize', label: 'Cỡ chữ', edit: true, tip: 'Cỡ chữ – chọn trong danh sách hoặc gõ số rồi Enter', options: SIZES.includes(fmt.size) ? SIZES : [fmt.size, ...SIZES], value: fmt.size, width: 60, onChange: fontSize }),
             ic({ id: 'grow', label: 'Tăng cỡ chữ', icon: AArrowUp, shortcut: 'Ctrl+Shift+>', onClick: () => growFont(1) }),
             ic({ id: 'shrink', label: 'Giảm cỡ chữ', icon: AArrowDown, shortcut: 'Ctrl+Shift+<', onClick: () => growFont(-1) }),
             ic({ id: 'case', label: 'Đổi kiểu chữ', tip: 'Đổi kiểu chữ hoa/thường', icon: CaseSensitive, menu: caseMenu }),
             ic({ id: 'clear', label: 'Xóa định dạng', icon: RemoveFormatting, onClick: exec('removeFormat') })],
            [ic({ id: 'b', label: 'Đậm', icon: Bold, active: fmt.b, shortcut: 'Ctrl+B', onClick: exec('bold') }),
             ic({ id: 'i', label: 'Nghiêng', icon: Italic, active: fmt.i, shortcut: 'Ctrl+I', onClick: exec('italic') }),
             ic({ id: 'u', label: 'Gạch chân', icon: Underline, active: fmt.u, shortcut: 'Ctrl+U', onClick: exec('underline'), menu: underlineMenu }),
             ic({ id: 's', label: 'Gạch ngang', icon: Strikethrough, active: fmt.s, onClick: exec('strikeThrough') }),
             ic({ id: 'sub', label: 'Chỉ số dưới', icon: Subscript, active: fmt.sub, shortcut: 'Ctrl+=', onClick: exec('subscript') }),
             ic({ id: 'sup', label: 'Chỉ số trên', icon: Superscript, active: fmt.sup, shortcut: 'Ctrl+Shift+=', onClick: exec('superscript') }),
             ic({ id: 'hl', label: 'Tô sáng', icon: Highlighter, swatch: lastClr.hl, onClick: exec('hiliteColor', lastClr.hl), menu: () => colorMenu((c) => { if (c) setLastClr((x) => ({ ...x, hl: c })); exec('hiliteColor', c || 'transparent')(); }, 'Không màu', lastClr.hl), menuCols: 10 }),
             ic({ id: 'color', label: 'Màu chữ', icon: FontColorIcon, swatch: lastClr.fg, onClick: exec('foreColor', lastClr.fg), menu: () => colorMenu((c) => { if (c) setLastClr((x) => ({ ...x, fg: c })); exec('foreColor', c || '#000000')(); }, 'Tự động (đen)', lastClr.fg), menuCols: 10 })],
          ),
        ] },
        { id: 'para', label: 'Đoạn văn', launcher: () => setDialog('para'), items: [
          stack(
            [ic({ id: 'ul', label: 'Danh sách dấu đầu dòng', icon: List, active: fmt.ul, shortcut: 'Ctrl+Shift+L', onClick: () => applyBullet(lastBu), menu: bulletMenu, menuCols: 6 }),
             ic({ id: 'ol', label: 'Danh sách đánh số', icon: ListOrdered, active: fmt.ol, onClick: () => applyNum(allNumFmts.find((x) => x.id === recentNum[0]) ?? NUM_LIB[0]), menu: numMenu, menuCols: 3 }),
             ic({ id: 'ml', label: 'Danh sách nhiều cấp, đánh số đề mục', icon: ListTree, active: !!headNum, menu: multiMenu }),
             ic({ id: 'outdent', label: 'Giảm thụt lề', icon: IndentDecrease, shortcut: 'Ctrl+Shift+M', onClick: () => indentPara(-1) }),
             ic({ id: 'indent', label: 'Tăng thụt lề', icon: IndentIncrease, shortcut: 'Ctrl+M', onClick: () => indentPara(1) }),
             ic({ id: 'marks', label: 'Hiện/ẩn ký tự định dạng ¶', icon: Pilcrow, active: showMarks, shortcut: 'Ctrl+*', onClick: () => setShowMarks((v) => !v) })],
            [ic({ id: 'al', label: 'Căn trái', icon: AlignLeft, active: alignNow() === 'left', shortcut: 'Ctrl+L', onClick: exec('justifyLeft') }),
             ic({ id: 'ac', label: 'Căn giữa', icon: AlignCenter, active: alignNow() === 'center', shortcut: 'Ctrl+E', onClick: exec('justifyCenter') }),
             ic({ id: 'ar', label: 'Căn phải', icon: AlignRight, active: alignNow() === 'right', shortcut: 'Ctrl+R', onClick: exec('justifyRight') }),
             ic({ id: 'aj', label: 'Căn đều hai bên', icon: AlignJustify, active: alignNow() === 'justify', shortcut: 'Ctrl+J', onClick: exec('justifyFull') }),
             ic({ id: 'lsp', label: 'Giãn dòng và đoạn', icon: ArrowUpDown, menu: lineSpacingMenu }),
             ic({ id: 'shade', label: 'Tô nền', tip: 'Tô màu nền cho các ô bảng đang chọn, hoặc cho đoạn văn', icon: PaintBucket, swatch: lastClr.bg, onClick: shade(lastClr.bg), menu: () => colorMenu((c) => { if (c) setLastClr((x) => ({ ...x, bg: c })); shade(c)(); }, 'Không màu', lastClr.bg), menuCols: 10 }),
             ic({ id: 'pborder', label: 'Viền đoạn', icon: Frame, menu: paraBorderMenu })],
          ),
        ] },
        { id: 'styles', label: 'Kiểu', launcher: () => setStylesPane((v) => !v), items: [
          { type: 'gallery', width: 330, ...(([entries, extra]) => ({ entries, extra }))([(x: StyleDef) => !!x.quick || (!!x.inDoc && x.type !== 'char'), (x: StyleDef) => !!x.builtin && !x.quick && !x.mod].map((f) => allSt.filter(f).map((x) => ({
            label: x.name, style: galleryLook(x), preview: galleryMarker(x) ? <span style={galleryLook(x)}><span className="gal-num">{galleryMarker(x)}</span>{raw(x.name)}</span> : undefined, active: !fmt.psMix && (fmt.cs || fmt.ps) === x.id, onClick: () => applyStyleId(x.id), title: `${x.name} – chuột phải để sửa, xóa`,
            onContext: (e: { clientX: number; clientY: number }) => setCtx({ x: e.clientX, y: e.clientY, items: styleMenu(x.id) }),
          })))) },
          stack([sm({ id: 'stHead', label: 'Đề mục khác', icon: Heading, menu: headMenu })]),
          stack([sm({ id: 'stNew', label: 'Kiểu mới…', icon: FilePlus2, onClick: newStyle })], [sm({ id: 'stEdit', label: 'Sửa kiểu…', icon: SlidersHorizontal, onClick: () => editStyle(curStyleId()) })], [sm({ id: 'stPane', label: 'Ngăn Kiểu', icon: PanelRight, active: stylesPane, onClick: () => setStylesPane((v) => !v) })]),
        ] },
        { id: 'edit', label: 'Chỉnh sửa', items: [
          stack([sm({ id: 'find', label: 'Tìm', icon: Search, shortcut: 'Ctrl+F', onClick: navFind, menu: [
            { label: 'Tìm', icon: lucideMenuIcon(Search), shortcut: 'Ctrl+F', onClick: navFind },
            { label: 'Tìm nâng cao…', icon: lucideMenuIcon(FileSearch), onClick: () => openFind('find') },
            { label: 'Đi tới…', icon: lucideMenuIcon(ArrowRight), shortcut: 'Ctrl+G', onClick: () => { if (selObjs.length > 1) { const g = group(selObjs, zoom / 100); if (g) { setSelObjs([g]); objChanged(); } } else openFind('goto'); } },
          ] })], [sm({ id: 'replace', label: 'Thay thế', icon: Replace, shortcut: 'Ctrl+H', onClick: () => openFind('replace') })], [sm({ id: 'selall', label: 'Chọn', icon: MousePointer2, onClick: () => { bodyRef.current?.focus(); selectAllDoc(); }, menu: [
            { label: 'Chọn tất cả', icon: lucideMenuIcon(MousePointer2), shortcut: 'Ctrl+A', onClick: () => { bodyRef.current?.focus(); selectAllDoc(); } },
            { label: 'Chọn văn bản có định dạng tương tự', icon: lucideMenuIcon(TextSelect), onClick: () => selectStyled(curStyleId()) },
          ] })]),
        ] },
      ],
    },
    {
      id: 'insert', label: 'Chèn', keytip: 'N',
      groups: [
        { id: 'pages', label: 'Trang', items: [
          big({ id: 'cover', label: 'Trang bìa', icon: LayoutTemplate, menuCols: 2, menu: () => [
            ...COVERS.map((c) => ({ label: c.name, preview: c.frame >= 0 ? <FrameThumb b={FRAME_PRESETS[c.frame].b} w={60} h={80} /> : <span className="frame-thumb" style={{ width: 60, height: 80, display: 'inline-block', background: '#fff', border: '1px solid #cbd5e1' }} />, onClick: () => {
              // trang bìa phải có trên trang trước khi đặt nội dung mẫu; khung và nội dung là một bước Hoàn tác
              histRef.current?.hold(() => flushSync(() => { setHasCover(true); applyBorder(c.frame >= 0 ? FRAME_PRESETS[c.frame].b : NO_BORDER, 'cover'); }));
              putCover(c.html);
              reveal(scrollEl?.querySelector('.page.cover'), { block: 'start', behavior: 'smooth' });
              afterChange();
            } })),
            { sep: true },
            { label: 'Đi tới trang bìa', disabled: !hasCover, onClick: () => reveal(scrollEl?.querySelector('.page.cover'), { block: 'start', behavior: 'smooth' }) },
            { label: 'Xóa nội dung trang bìa', disabled: !hasCover, onClick: () => { clearCover(); afterChange(); } },
            { label: hasCover ? 'Bỏ trang bìa' : 'Thêm trang bìa trống', onClick: () => { if (!hasCover) clearCover(); flushSync(() => setHasCover(!hasCover)); afterChange(); } },
          ] }),
          big({ id: 'blank', label: 'Trang trắng', icon: FilePlus2, onClick: () => { doBreak('page')(); doBreak('page')(); } }),
          big({ id: 'pbreak', label: 'Ngắt trang', icon: ScanLine, shortcut: 'Ctrl+Enter', onClick: doBreak('page'), menu: breakMenu }),
        ] },
        { id: 'tables', label: 'Bảng', items: [big({ id: 'table', label: 'Bảng', icon: Table, onClick: () => setDialog('table'), menu: () => [
          ...([[2, 2], [3, 3], [4, 3], [5, 4], [6, 5]] as const).map(([r, c]) => ({ label: `Bảng ${c} cột × ${r} hàng`, onClick: () => insertTableAt(r, c) })),
          { sep: true },
          { label: 'Chèn bảng…', onClick: () => setDialog('table') },
          { label: 'Bảng nhanh: Dự toán (STT, Nội dung, ĐVT, SL, Đơn giá, Thành tiền)', onClick: () => insertNewTable('<table class="tb"><tr><th>STT</th><th>Nội dung</th><th>ĐVT</th><th>SL</th><th>Đơn giá</th><th>Thành tiền</th></tr>' + '<tr><td>1</td><td><br></td><td><br></td><td><br></td><td><br></td><td><br></td></tr>'.repeat(3) + '</table><p><br></p>', 'blue') },
          { label: 'Bảng nhanh: Lịch tháng', onClick: () => insertNewTable('<table class="tb"><tr>' + ['T2', 'T3', 'T4', 'T5', 'T6', 'T7', 'CN'].map((d) => `<th>${d}</th>`).join('') + '</tr>' + Array.from({ length: 5 }, (_, w) => '<tr>' + Array.from({ length: 7 }, (_, d) => `<td>${w * 7 + d + 1 <= 31 ? w * 7 + d + 1 : ''}</td>`).join('') + '</tr>').join('') + '</table><p><br></p>') },
          { label: 'Vẽ bảng', icon: lucideMenuIcon(Pencil), checked: drawTbl === 'draw', onClick: () => setDrawTbl((m) => (m === 'draw' ? null : 'draw')) },
          { label: 'Chuyển văn bản thành bảng…', onClick: openTextToTable },
        ] })] },
        { id: 'illus', label: 'Minh họa', items: [
          big({ id: 'img', label: 'Ảnh', icon: Image, onClick: () => fileInput.current?.click(), menu: [{ label: 'Từ thiết bị…', onClick: () => fileInput.current?.click() }, { label: 'Ảnh mẫu có sẵn…', onClick: () => setStockDlg(true) }] }),
          big({ id: 'shapes', label: 'Hình khối', icon: Shapes, tip: 'Chèn hình có sẵn: hình cơ bản, mũi tên, lưu đồ, chú thích, đường kẻ', menuCols: 8, menu: () => shapeGallery(insertShape) }),
          big({ id: 'icons', label: 'Biểu tượng', icon: Smile, menuCols: 6, menu: () => Object.entries(ICONS).map(([k, Ic]) => ({ label: k, preview: <Ic size={20} />, onClick: () => void insertGfx(renderToStaticMarkup(<Ic size={32} color={pal.c[0]} strokeWidth={1.75} />), k) })) }),
          big({ id: 'model3d', label: 'Mô hình 3D', icon: Box, tip: 'Chèn mô hình 3D từ tệp .glb, .stl, .obj, xoay được ngay trên trang', onClick: () => m3Input.current?.click() }),
          big({ id: 'smart', label: 'SmartArt', icon: Workflow, tip: 'Chèn sơ đồ dựng sẵn: danh sách, quy trình, chu trình, sơ đồ tổ chức, ma trận, dòng thời gian', onClick: () => setSmart({}) }),
          big({ id: 'chart', label: 'Biểu đồ', icon: ChartColumn, onClick: () => { setChartEdit({ el: null }); } }),
          big({ id: 'shot', label: 'Chụp màn hình', icon: Camera, tip: 'Chèn ảnh của một cửa sổ đang mở hoặc một vùng màn hình', onClick: () => setShot(underButton()) }),
        ] },
        { id: 'links', label: 'Liên kết', items: [stack([sm({ id: 'link', label: 'Liên kết', icon: Link, shortcut: 'Ctrl+K', onClick: () => setDialog('link'), menu: () => [{ label: 'Liên kết…', shortcut: 'Ctrl+K', onClick: () => setDialog('link') }, { label: 'Bỏ liên kết khỏi chữ đang chọn', onClick: unlinkSelection }] })], [sm({ id: 'bm', label: 'Dấu trang', icon: Bookmark, onClick: () => { savedRange.current = window.getSelection()?.rangeCount ? window.getSelection()!.getRangeAt(0).cloneRange() : savedRange.current; setDialog('bm'); } })], [sm({ id: 'xref', label: 'Tham chiếu chéo', icon: FileStack, onClick: () => { savedRange.current = window.getSelection()?.rangeCount ? window.getSelection()!.getRangeAt(0).cloneRange() : savedRange.current; setDialog('xref'); } })])] },
        { id: 'hf', label: 'Đầu & chân trang', items: [stack(
          [sm({ id: 'hdr', label: 'Đầu trang', icon: PanelTop, menu: () => hfGallery('hdr', [{ sep: true }, { label: 'Sửa đầu trang (thiết kế tự do)', icon: lucideMenuIcon(Pencil), onClick: () => setHfEdit({ k: Math.max(0, curPage - 1), part: 'hdr' }) }, { label: 'Xóa đầu trang', icon: lucideMenuIcon(Eraser), onClick: applyHfPreset('hdr', ['', '', ''], 'plain') }]) })],
          [sm({ id: 'ftr', label: 'Chân trang', icon: PanelBottom, menu: () => hfGallery('ftr', [{ sep: true }, { label: 'Sửa chân trang (thiết kế tự do)', icon: lucideMenuIcon(Pencil), onClick: () => setHfEdit({ k: Math.max(0, curPage - 1), part: 'ftr' }) }, { label: 'Xóa chân trang', icon: lucideMenuIcon(Eraser), onClick: applyHfPreset('ftr', ['', '', ''], 'plain') }]) })],
          [sm({ id: 'pnum', label: 'Số trang', icon: Hash, menu: pnumMenu })],
        )] },
        { id: 'text', label: 'Văn bản', items: [big({ id: 'wordart', label: 'Chữ nghệ thuật', icon: WandSparkles, tip: 'Chèn chữ trang trí: viền chữ, tô chuyển sắc, bóng', menuCols: 5, menu: () => wordArtMenu(insertWordArt, pal.c.slice(0, 6))() }), stack([sm({ id: 'tbox', label: 'Hộp văn bản', icon: Type, onClick: () => void insertShape('Hộp văn bản'), menu: () => textBoxMenu(insertShape) })], [sm({ id: 'date', label: 'Ngày và giờ', icon: CalendarDays, tip: 'Chèn ngày, giờ hiện tại vào chỗ con trỏ; mũi tên để chọn mẫu ngày giờ', onClick: () => insertHTML(dateForms()[0]), menu: () => dateForms().map((x) => ({ label: x, icon: /:/.test(x) ? <Clock size={16} strokeWidth={1.36} /> : <CalendarDays size={16} strokeWidth={1.36} />, onClick: () => insertHTML(x) })) })], [sm({ id: 'dropcap', label: 'Chữ hoa lớn đầu đoạn', icon: CaseSensitive, onClick: () => { const b = selBlocks()[0]; if (b) { b.classList.toggle('dropcap'); afterChange(); } } })])] },
        { id: 'sym', label: 'Ký hiệu', items: [big({ id: 'eq', label: 'Phương trình', icon: Sigma, shortcut: 'Alt+=', tip: 'Chèn phương trình toán học (Alt+=). Mũi tên: phương trình có sẵn, Phương trình của tôi.', onClick: () => insertEquation(), menu: eqGallery }), big({ id: 'symbol', label: 'Ký hiệu', icon: Omega, onClick: () => setDialog('symbol') })] },
      ],
    },
    {
      id: 'design', label: 'Thiết kế', keytip: 'G',
      groups: [
        { id: 'themes', label: 'Định dạng tài liệu', items: [
          big({ id: 'theme', label: 'Chủ đề', icon: Palette, menuCols: 3, menu: () => [
            ...THEMES.map((t) => {
              const p = PALETTES.find((x) => x.id === t.palette)!;
              const f = FONT_PAIRS.find((x) => x.id === t.fonts)!;
              return { label: t.name, preview: <span className="theme-prev"><b style={{ fontFamily: f.head, color: p.c[0] }}>Aa</b><span>{p.c.slice(0, 4).map((c) => <i key={c} style={{ background: c }} />)}</span></span>, onClick: () => applyTheme(t) };
            }),
            { sep: true },
            { label: 'Đặt lại chủ đề mẫu', onClick: () => applyTheme(THEMES[0], true) },
          ] }),
          { type: 'gallery', width: 300, entries: STYLE_SETS.map((s) => ({
            label: s.name, active: s.id === styleSet, onClick: () => oneChange(() => applyStyleSet(s.id)),
            preview: <span className={'ss-prev ' + s.cls} style={{ ['--a1' as string]: pal.c[0], fontFamily: fp.body }}><b style={{ fontFamily: fp.head }}>Tiêu đề</b><i>Heading 1</i><s /><s /><em>{s.name}</em></span>,
          })) },
          stack(
            [sm({ id: 'colors', label: 'Màu', icon: Palette, menuCols: 2, menu: () => PALETTES.map((p) => ({ label: p.name, preview: <span className="pal-prev">{p.c.map((c) => <i key={c} style={{ background: c }} />)}</span>, checked: p.id === palette, onClick: () => oneChange(() => applyPalette(p.id, p.c)) })) }),
             sm({ id: 'fonts', label: 'Phông', icon: Type, menu: () => FONT_PAIRS.map((f) => ({ label: `${f.head} / ${f.body}`, icon: fontPairIcon(f.head, f.body), checked: f.head === fp.head && f.body === fp.body, onClick: () => oneChange(() => applyFonts(f.head, f.body)) })) })],
            [sm({ id: 'pspace', label: 'Giãn đoạn', icon: ArrowUpDown, tip: 'Đặt khoảng cách đoạn và giãn dòng cho toàn bộ tài liệu', menu: () => [
              ...SPACINGS.map((s) => ({ label: `${s.name} — trước ${s.before} pt, sau ${s.after} pt, dòng ${String(s.lh).replace('.', ',')}`, icon: paraSetIcon(s.before, s.after, s.lh), checked: s.id === spacing, onClick: () => oneChange(() => applySpacing({ before: s.before, after: s.after, ls: s.lh }, s.id)) })),
              { sep: true },
              { label: 'Tùy chỉnh giãn đoạn…', checked: spacing === 'custom', onClick: () => setDialog('pspace') },
            ] })],
            [sm({ id: 'setdef', label: 'Đặt làm mặc định', icon: Check, tip: 'Dùng phông, cỡ chữ, giãn đoạn, bộ kiểu và màu hiện tại cho mọi tài liệu mới', onClick: saveDesignDefault })],
          ),
        ] },
        { id: 'pbg', label: 'Nền trang', items: [
          big({ id: 'wm', label: 'Hình mờ', icon: Stamp, menuCols: 3, menu: () => [
            ...WATERMARKS.map((w) => ({ label: w.name, checked: watermark?.text === w.w.text && watermark.rot === w.w.rot, preview: <span className="wm-prev"><span style={{ color: w.w.color, transform: `rotate(${w.w.rot}deg)`, fontFamily: w.w.font }}>{raw(w.w.text)}</span></span>, onClick: () => applyWatermark(w.w) })),
            { sep: true },
            { label: 'Hình mờ tùy chỉnh…', onClick: () => setDialog('wm') },
            { label: 'Xóa hình mờ', disabled: !watermark, onClick: () => applyWatermark(null) },
          ] }),
          big({ id: 'pcolor', label: 'Màu trang', icon: PaintBucket, swatch: pageColor ?? '#ffffff', menuCols: 10, menu: () => colorItems((c) => { setDesign({ pageColor: !c || /^#fff(fff)?$/i.test(c) ? null : c.toUpperCase() }); }, { theme: pal.c, none: 'Không màu', current: pageColor ?? '#FFFFFF' }) }),
        ] },
        { id: 'pbd', label: 'Viền trang', items: [
          big({ id: 'pborder', label: 'Viền trang', icon: Frame, onClick: () => { setBorderScope((s) => (!hasCover && (s === 'cover' || s === 'body') ? 'all' : s)); openBorders('border')(); } }),
          big({ id: 'frames', label: 'Khung mẫu', icon: SquareDashed, menuCols: 4, menu: () => [
            { header: true, label: 'Áp dụng cho trang bìa' },
            ...FRAME_PRESETS.slice(0, 8).map((f) => ({ label: f.name, preview: <FrameThumb b={f.b} w={60} h={80} />, onClick: () => applyBorder(f.b, 'cover') })),
            { header: true, label: 'Áp dụng cho toàn bộ tài liệu' },
            ...FRAME_PRESETS.slice(8).map((f) => ({ label: f.name, preview: <FrameThumb b={f.b} w={60} h={80} />, onClick: () => applyBorder(f.b, 'all') })),
            { sep: true },
            { label: 'Bỏ viền phần nội dung', onClick: () => applyBorder({ ...NO_BORDER }, 'body') },
            { label: 'Bỏ toàn bộ viền trang', onClick: () => applyBorder({ ...NO_BORDER }, 'all') },
          ] }),
          stack(
            [sel({ id: 'pbscope', label: 'Áp dụng cho', options: scopeOpts.map(([, l]) => 'Cho: ' + l), value: 'Cho: ' + (scopeOpts.find(([k]) => k === borderScope) ?? scopeOpts[0])[1], width: 236, tip: 'Viền trang áp dụng cho toàn bộ tài liệu, section chứa con trỏ, trang đầu hay các trang còn lại', onChange: (t) => setBorderScope((scopeOpts.find(([, l]) => 'Cho: ' + l === t) ?? scopeOpts[0])[0]) })],
            [sel({ id: 'pbline', label: 'Kiểu nét', options: ['Nét: Không viền', ...LINE_STYLES.map((x) => 'Nét: ' + x.label)], value: 'Nét: ' + (curBorder.setting === 'none' ? 'Không viền' : LINE_STYLES.find((x) => x.id === curBorder.line)?.label ?? 'Nét đơn'), width: 150, tip: 'Kiểu nét của viền trang', onChange: (t) => { const l = LINE_STYLES.find((x) => 'Nét: ' + x.label === t); editBorder(l ? { line: l.id, art: null } : { setting: 'none' }); } }),
             sel({ id: 'pbw', label: 'Độ dày', options: WIDTHS.map((w) => `${w.toLocaleString('vi-VN')} pt`), value: `${WIDTHS.reduce((x, w) => (Math.abs(w - curBorder.width) < Math.abs(x - curBorder.width) ? w : x)).toLocaleString('vi-VN')} pt`, width: 74, tip: 'Độ dày nét viền trang', onChange: (t) => editBorder({ width: parseFloat(t.replace(',', '.')) }) })],
            [sel({ id: 'pbfrom', label: 'Đo từ', options: ['Đo từ: Mép giấy', 'Đo từ: Chữ (lề)'], value: curBorder.measure === 'text' ? 'Đo từ: Chữ (lề)' : 'Đo từ: Mép giấy', width: 150, tip: 'Khoảng cách viền trang tính từ mép giấy hay từ vùng chữ', onChange: (t) => editBorder(t.includes('Chữ') ? { measure: 'text', offset: 4, offsets: undefined } : { measure: 'edge', offset: 24, offsets: undefined }) }),
             sel({ id: 'pboff', label: 'Khoảng cách', edit: true, options: PB_OFFS.includes(pbOff) ? PB_OFFS : [pbOff, ...PB_OFFS], value: pbOff, width: 74, tip: 'Khoảng cách từ viền trang tới mép giấy hoặc tới chữ (0–31 pt)', onChange: (t) => { const v = parseFloat(t.replace(',', '.')); if (!(v >= 0 && v <= 31)) { notify('Hãy nhập khoảng cách từ 0 đến 31 pt.'); return; } editBorder({ offset: v, offsets: undefined }); } })],
          ),
          big({ id: 'pbcolor', label: 'Màu viền', icon: PenLine, swatch: curBorder.color, menuCols: 10, tip: 'Màu nét viền trang', menu: () => colorItems((c) => editBorder({ color: c || '#000000' }), { theme: pal.c, none: 'Tự động (đen)', current: curBorder.color }) }),
        ] },
      ],
    },
    {
      id: 'layout', label: 'Bố cục', keytip: 'P',
      groups: [
        { id: 'setup', label: 'Thiết lập trang', launcher: () => setDialog('setup'), items: [
          big({ id: 'margins', label: 'Lề', icon: SquareDashed, menu: marginMenu }),
          big({ id: 'orient', label: 'Hướng', icon: RectangleHorizontal, menu: () => [
            { label: 'Dọc', desc: 'Trang đứng – văn bản thông thường.', icon: orientIcon(false), checked: !isLand(curGeo()), onClick: geoCmd((g) => orientGeo(g, false)) },
            { label: 'Ngang', desc: 'Trang nằm – bảng rộng, sơ đồ, biểu đồ.', icon: orientIcon(true), checked: isLand(curGeo()), onClick: geoCmd((g) => orientGeo(g, true)) },
            { sep: true },
            { label: 'Trang ngang từ đây trở đi', desc: 'Chèn ngắt section tại con trỏ; phần sau nằm ngang, phần trước giữ nguyên (từ điểm này trở đi).', icon: orientIcon(true), onClick: () => applyGeo((g) => orientGeo(g, true), 'fwd') },
            { label: 'Trang dọc từ đây trở đi', desc: 'Chèn ngắt section tại con trỏ; phần sau đứng dọc.', icon: orientIcon(false), onClick: () => applyGeo((g) => orientGeo(g, false), 'fwd') },
          ] }),
          big({ id: 'size', label: 'Khổ giấy', icon: FileText, menu: () => [...Object.keys(PAPERS).map((k) => ({ label: k, desc: `${PAPERS[k][0].toLocaleString('vi-VN')} × ${PAPERS[k][1].toLocaleString('vi-VN')} mm`, icon: paperIcon(PAPERS[k][0], PAPERS[k][1]), checked: curGeo().paper === k, onClick: geoCmd((g) => ({ ...g, paper: k })) })), { sep: true }, { label: 'Khổ giấy tùy chỉnh…', onClick: () => setDialog('setup') }] }),
          big({ id: 'cols', label: 'Cột', icon: Columns3, menu: [
            { label: 'Một', desc: 'Văn bản trải hết bề rộng trang.', icon: colsIcon(1), onClick: applyCols(1) }, { label: 'Hai', desc: 'Hai cột bằng nhau.', icon: colsIcon(2), onClick: applyCols(2) }, { label: 'Ba', desc: 'Ba cột bằng nhau.', icon: colsIcon(3), onClick: applyCols(3) }, { label: 'Bốn', desc: 'Bốn cột bằng nhau.', icon: colsIcon(4), onClick: applyCols(4) },
            { sep: true }, { label: 'Hai cột, có đường phân cách', desc: 'Kẻ đường dọc giữa hai cột.', icon: colsIcon(2, true), onClick: applyCols(2, true) }, { label: 'Ba cột, có đường phân cách', desc: 'Kẻ đường dọc giữa các cột.', icon: colsIcon(3, true), onClick: applyCols(3, true) },
          ] }),
          stack(
            [sm({ id: 'breaks', label: 'Ngắt', icon: ScanLine, menu: breakMenu })],
            [sm({ id: 'lnum', label: 'Số dòng', icon: ListOrdered, menu: () => ([['none', 'Không'], ['continuous', 'Liên tục'], ['page', 'Bắt đầu lại mỗi trang'], ['section', 'Bắt đầu lại mỗi section']] as const).map(([v, l]) => ({ label: l, icon: lineNumIcon(v), checked: setup.lineNums === v, onClick: () => setSetup((s) => ({ ...s, lineNums: v })) })) })],
            [sm({ id: 'hyph', label: 'Gạch nối', icon: WrapText, menu: () => [{ label: 'Không', icon: hyphenIcon(false), checked: !setup.hyphen, onClick: () => setSetup((s) => ({ ...s, hyphen: false })) }, { label: 'Tự động', icon: hyphenIcon(true), checked: setup.hyphen, onClick: () => setSetup((s) => ({ ...s, hyphen: true })) }] })],
          ),
        ] },
        { id: 'para2', label: 'Đoạn văn', launcher: () => setDialog('para'), items: [stack(
          [sel(spin('indL', 'Thụt trái', 'cm', ['0', '0,5', '1', '1,5', '2'], fmt.indL, (n) => blockStyle({ marginLeft: n + 'cm' })()))],
          [sel(spin('spB', 'Trước', 'pt', ['0', '6', '12', '18'], fmt.spB, (n) => blockStyle({ marginTop: n + 'pt' })()))],
          [sel(spin('spA', 'Sau', 'pt', ['0', '6', '12', '18'], fmt.spA, (n) => blockStyle({ marginBottom: n + 'pt' })()))],
        )] },
        { id: 'arrange', label: 'Sắp xếp', items: [] }, // thay bằng arrangeGroup bên dưới (Vị trí, Ngắt chữ, Căn chỉnh, Nhóm, Xoay)
      ],
    },
    {
      id: 'refs', label: 'Tham chiếu', keytip: 'S',
      groups: [
        { id: 'toc', label: 'Mục lục', items: [big({ id: 'toc', label: 'Mục lục', icon: ListChecks, tip: 'Chèn mục lục tự cập nhật', onClick: () => { insertHTML('<div class="toc" contenteditable="false" data-toc="3"></div><p><br></p>'); setTimeout(() => relayoutRef.current(), 0); }, menu: () => [
          { label: 'Tùy chỉnh mục lục…', onClick: () => { savedRange.current = window.getSelection()?.rangeCount ? window.getSelection()!.getRangeAt(0).cloneRange() : savedRange.current; setTocDlg(bodyRef.current?.querySelector<HTMLElement>('.toc[data-toc]') ?? 'new'); } },
          { sep: true },
          // mẫu nhanh theo số cấp đề mục đang có trong tài liệu (tối đa = cấp sâu nhất)
          ...(() => { const mx = docHeadDepth(); const ns = mx > 3 ? [mx, 3, 2, 1] : mx >= 1 ? Array.from({ length: mx }, (_, i) => mx - i) : [3, 2, 1];
            return ns.map((n) => ({ label: n === 1 ? 'Mục lục tự động – chỉ cấp 1' : n === mx && mx > 3 ? `Mục lục tự động – đủ ${n} cấp đang có` : `Mục lục tự động – ${n} cấp`, icon: tocMenuIcon(n),
              onClick: () => { insertHTML(`<div class="toc" contenteditable="false" data-toc="${n}"></div><p><br></p>`); setTimeout(() => relayoutRef.current(), 0); } })); })(),
          { sep: true },
          { label: 'Xóa mục lục', onClick: () => { bodyRef.current?.querySelectorAll('.toc:not([data-tof])').forEach((t) => t.remove()); afterChange(); } },
          { label: 'Mục lục tự cập nhật khi sửa đề mục hoặc khi số trang thay đổi', disabled: true },
        ] })] },
        { id: 'fn', label: 'Chú thích', items: [big({ id: 'fn', label: 'Chú thích cuối trang', icon: Superscript, shortcut: 'Ctrl+Alt+F', onClick: insertFootnote })] },
        { id: 'cap', label: 'Chú thích hình, bảng', items: [stack([sm({ id: 'caption', label: 'Chèn chú thích', icon: Type, tip: 'Thêm dòng chú thích có số tự chạy cho bảng (phía trên) hoặc hình (phía dưới)', menu: [{ label: 'Chú thích bảng', onClick: () => insertCaption('Bảng') }, { label: 'Chú thích hình', onClick: () => insertCaption('Hình') }, { sep: true }, { label: 'Đánh số chú thích…', icon: lucideMenuIcon(ListOrdered), onClick: () => setDialog('capnum') }], onClick: () => insertCaption(selObjs.length && !curCell() ? 'Hình' : 'Bảng') })], [sm({ id: 'tof', label: 'Danh mục hình, bảng', icon: List, menu: [{ label: 'Danh mục bảng', onClick: () => insertTof('Bảng') }, { label: 'Danh mục hình', onClick: () => insertTof('Hình') }, { label: 'Cập nhật danh mục', onClick: () => { updateFields(true); notify('Đã cập nhật danh mục.'); } }, { label: 'Xóa danh mục hình, bảng', onClick: () => { const l = bodyRef.current?.querySelectorAll('.toc[data-tof]'); if (!l?.length) return notify('Tài liệu chưa có danh mục hình, bảng.'); l.forEach((t) => t.remove()); afterChange(); } }] })])] },
        { id: 'cite', label: 'Trích dẫn và Tài liệu tham khảo', items: [
          big({ id: 'cite', label: 'Chèn trích dẫn', icon: Quote, tip: 'Trích dẫn một nguồn (sách, bài báo, trang web…) tại con trỏ; thêm nguồn mới hoặc chỗ giữ chỗ', menu: citeMenu }),
          stack(
            [sm({ id: 'bibmgr', label: 'Quản lý nguồn', icon: Library, tip: 'Thêm, sửa, xóa nguồn; chép nguồn giữa Danh sách chính và tài liệu này', onClick: () => setBibDlg({ k: 'mgr' }) })],
            [sel({ id: 'bibstyle', label: 'Kiểu trích dẫn', labeled: true, options: BIB_STYLES.map((x) => x.label), value: BIB_STYLES.find((x) => x.id === bib.style)!.label, width: 120, onChange: (v) => { const st = BIB_STYLES.find((x) => x.label === v)?.id; if (st) setBibAll({ ...bibRef.current, style: st }); } })],
            [sm({ id: 'biblio', label: 'Tài liệu tham khảo', icon: FileStack, tip: 'Chèn danh mục tài liệu tham khảo tự cập nhật từ các nguồn', menu: biblioMenu })],
          ),
        ] },
      ],
    },
    {
      id: 'mail', label: 'Thư tín', keytip: 'M',
      groups: [
        { id: 'mmstart', label: 'Bắt đầu trộn thư', items: [
          big({ id: 'start', label: 'Bắt đầu trộn thư', icon: Mail, tip: 'Chọn loại tài liệu trộn: Thư (mỗi người nhận một thư) hoặc Thư mục (nối liền)', menu: () => [
            { label: 'Thư', icon: lucideMenuIcon(Mail), checked: mm.type === 'letters', onClick: () => mmStart('letters') },
            { label: 'Thư mục', icon: lucideMenuIcon(List), checked: mm.type === 'directory', onClick: () => mmStart('directory') },
            { sep: true },
            { label: 'Tài liệu thường', icon: lucideMenuIcon(FileText), checked: !mm.type, onClick: () => mmStart(null) },
          ] }),
          big({ id: 'recip', label: 'Chọn người nhận', icon: BookUser, tip: 'Chọn danh sách người nhận: bảng tính (XLSX), CSV hoặc nhập danh sách mới', menu: () => [
            { label: 'Nhập danh sách mới…', icon: lucideMenuIcon(UserPlus), onClick: () => setMmDlg({ k: 'newlist' }) },
            { label: 'Dùng danh sách có sẵn…', icon: lucideMenuIcon(FolderOpen), onClick: () => void mmOpenList() },
          ] }),
          big({ id: 'editrecip', label: 'Sửa danh sách người nhận', icon: UserPen, disabled: !mmOn, tip: 'Chọn/bỏ người nhận, lọc, sắp xếp, tìm trùng lặp', onClick: mmNeed(() => setMmDlg({ k: 'recip' })) }),
        ] },
        { id: 'mmwrite', label: 'Ghi và chèn trường', items: [
          big({ id: 'mmhl', label: 'Tô sáng trường trộn', icon: Highlighter, active: mm.hl, disabled: !mmOn, onClick: () => setMm((x) => ({ ...x, hl: !x.hl })) }),
          big({ id: 'addrblk', label: 'Khối địa chỉ', icon: IdCard, disabled: !mmOn, onClick: mmNeed(() => setMmDlg({ k: 'addr' })) }),
          big({ id: 'greet', label: 'Dòng chào', icon: MessageSquareQuote, disabled: !mmOn, onClick: mmNeed(() => setMmDlg({ k: 'greet' })) }),
          big({ id: 'mfield', label: 'Chèn trường trộn', icon: Braces, disabled: !mmOn, shortcut: 'Alt+Shift+F', onClick: mmNeed(() => setMmDlg({ k: 'field' })),
            menu: () => (mm.data?.fields ?? []).map((f) => ({ label: f, icon: lucideMenuIcon(Braces), onClick: () => mmInsertField(f) })) }),
        ] },
        { id: 'mmprev', label: 'Xem trước kết quả', items: [
          big({ id: 'mmpv', label: 'Xem trước kết quả', icon: ScanEye, active: mm.preview, disabled: !mmOn, shortcut: 'Alt+Shift+K', onClick: () => setMm((x) => ({ ...x, preview: !x.preview })) }),
          stack(
            [
              { id: 'mmfirst', label: 'Người nhận đầu tiên', icon: ChevronFirst, size: 'icon', disabled: !mm.preview || mmRec <= 0, onClick: () => mmSetRec(0) },
              { id: 'mmprevrec', label: 'Người nhận trước', icon: ChevronLeft, size: 'icon', disabled: !mm.preview || mmRec <= 0, onClick: () => mmSetRec(mmRec - 1) },
              { id: 'mmrec', label: 'Người nhận', size: 'input', width: 34, disabled: !mm.preview, value: mmOn ? String(mmRec + 1) : '', onChange: (v) => { const n = parseInt(v, 10); if (n >= 1) mmSetRec(n - 1); } },
              { id: 'mmnext', label: 'Người nhận sau', icon: ChevronRight, size: 'icon', disabled: !mm.preview || mmRec >= mmRows.length - 1, onClick: () => mmSetRec(mmRec + 1) },
              { id: 'mmlast', label: 'Người nhận cuối cùng', icon: ChevronLast, size: 'icon', disabled: !mm.preview || mmRec >= mmRows.length - 1, onClick: () => mmSetRec(mmRows.length - 1) },
            ],
            [sm({ id: 'mmfind', label: 'Tìm người nhận', icon: UserSearch, disabled: !mmOn, onClick: mmNeed(() => setMmDlg({ k: 'find' })) })],
            [sm({ id: 'mmcheck', label: 'Kiểm tra lỗi', icon: FileCheck2, disabled: !mmOn, onClick: mmNeed(mmCheck) })],
          ),
        ] },
        { id: 'mmfinish', label: 'Hoàn tất', items: [
          big({ id: 'finish', label: 'Hoàn tất và trộn', icon: MailCheck, disabled: !mmOn, menu: () => [
            { label: 'Sửa từng tài liệu…', icon: lucideMenuIcon(FilePen), shortcut: 'Alt+Shift+N', onClick: () => mmMergeCmd(false) },
            { label: 'In tài liệu…', icon: lucideMenuIcon(Printer), shortcut: 'Alt+Shift+M', onClick: () => mmMergeCmd(true) },
          ] }),
        ] },
      ],
    },
    {
      id: 'review', label: 'Xem lại', keytip: 'R',
      groups: [
        { id: 'proof', label: 'Soát lỗi', items: [
          big({ id: 'spell', label: 'Chính tả', icon: SpellCheck, shortcut: 'F7', onClick: () => openSpell() }),
          stack([sm({ id: 'spellAuto', label: 'Gạch đỏ khi gõ', icon: SpellCheck2, active: spellOn, tip: spellOn ? 'Đang bật kiểm tra chính tả khi gõ (gạch đỏ của hệ điều hành) – bấm để tắt' : 'Bật kiểm tra chính tả khi gõ (gạch đỏ của hệ điều hành). Tiếng Việt nên dùng Chính tả (F7)', onClick: () => setSpellOn(!spellOn) })]),
          stack([sm({ id: 'wc', label: 'Đếm từ', icon: Hash, onClick: () => setDialog('words') })], [sm({ id: 'thes', label: 'Từ đồng nghĩa', icon: BookA, shortcut: 'Shift+F7', active: !!thes, tip: 'Tra từ đồng nghĩa của từ đang chọn, chèn hoặc chép từ thay thế', onClick: () => (thes ? setThes(null) : void openThes()) })], [sm({ id: 'a11y', label: 'Kiểm tra trợ năng', icon: Accessibility, active: a11yOn && !thes, tip: 'Liệt kê ảnh thiếu mô tả, bảng thiếu hàng tiêu đề, chữ khó đọc, đề mục nhảy cấp để sửa từng chỗ', onClick: () => { setThes(null); setA11yOn((v) => !!thes || !v); } })]),
        ] },
        { id: 'cmts', label: 'Nhận xét', items: [
          big({ id: 'newc', label: 'Nhận xét mới', icon: MessageSquarePlus, shortcut: 'Ctrl+Alt+M', onClick: addComment }),
          stack([sm({ id: 'renc', label: 'Đổi tên người nhận xét', icon: UserPen, tip: 'Đổi tên người nhận xét: một nhận xét, mọi nhận xét của một người hoặc toàn bộ tài liệu; đặt tên cho nhận xét mới', onClick: () => { const r = revs.find((x) => x.id === curRev && x.kind === 'cmt'); const c = r ? comments.find((x) => x.id === r.el.dataset.cid) : undefined; setAuthorDlg(c ? { cid: c.id, author: c.author } : {}); } })]),
          stack(
            [sm({ id: 'delc', label: 'Xóa', icon: MessageSquareX, onClick: () => { const r = revs.find((x) => x.id === curRev && x.kind === 'cmt'); if (r) removeComment(r.el.dataset.cid!); else notify('Chọn một nhận xét bằng nút Trước/Tiếp.'); }, menu: () => [
              { label: 'Xóa nhận xét đang chọn', onClick: () => { const r = revs.find((x) => x.id === curRev && x.kind === 'cmt'); if (r) removeComment(r.el.dataset.cid!); } },
              { label: 'Xóa tất cả nhận xét đang hiển thị', onClick: () => revs.filter((r) => r.kind === 'cmt' && visible(r)).forEach((r) => removeComment(r.el.dataset.cid!)) },
              { label: 'Xóa tất cả nhận xét trong tài liệu', onClick: () => comments.forEach((c) => removeComment(c.id)) },
            ] }), sm({ id: 'resc', label: 'Giải quyết', icon: MessageSquareCheck, onClick: resolveCmt })],
            [sm({ id: 'prevc', label: 'Trước', icon: ChevronLeft, onClick: navRev(-1, ['cmt']) }), sm({ id: 'nextc', label: 'Tiếp', icon: ChevronRight, onClick: navRev(1, ['cmt']) })],
            [sm({ id: 'showc', label: 'Hiện nhận xét', icon: Eye, active: cmtShown, tip: 'Hiện hoặc ẩn ngăn Nhận xét ở bên phải', onClick: toggleCmtPane })],
          ),
        ] },
        { id: 'track', label: 'Theo dõi', items: [
          big({ id: 'track', label: 'Theo dõi thay đổi', icon: GitCompare, active: track, shortcut: 'Ctrl+Shift+E', onClick: toggleTrack, menu: () => [
            { label: 'Cho mọi người', checked: trackFor === 'all', onClick: () => { setTrackFor('all'); if (!track) setTrack(true); } },
            { label: 'Chỉ của tôi', checked: trackFor === 'me', onClick: () => { setTrackFor('me'); if (!track) setTrack(true); } },
            { sep: true },
            { label: trackLocked ? 'Mở khóa theo dõi' : 'Khóa theo dõi (không cho tắt)', onClick: () => { setTrackLocked((v) => !v); if (!track) setTrack(true); notify(trackLocked ? 'Đã mở khóa theo dõi thay đổi.' : 'Đã khóa theo dõi thay đổi.'); } },
          ] }),
          stack(
            [sel({ id: 'markup', label: 'Hiển thị đánh dấu', options: ['Tất cả đánh dấu', 'Đánh dấu đơn giản', 'Không đánh dấu', 'Bản gốc'], value: { all: 'Tất cả đánh dấu', simple: 'Đánh dấu đơn giản', none: 'Không đánh dấu', orig: 'Bản gốc' }[markup], width: 150, onChange: (v) => changeMarkup({ 'Tất cả đánh dấu': 'all', 'Đánh dấu đơn giản': 'simple', 'Không đánh dấu': 'none', 'Bản gốc': 'orig' }[v] ?? 'all') })],
            [sm({ id: 'showm', label: 'Hiện đánh dấu', icon: Eye, menu: () => [
              { label: 'Chèn và xóa', checked: showInsDel, keepOpen: true, onClick: () => setShowInsDel((v) => !v) },
              { label: 'Định dạng', checked: showFmtMarks, keepOpen: true, onClick: () => setShowFmtMarks((v) => !v) },
              { label: 'Nhận xét', checked: showCmtMarks, keepOpen: true, onClick: () => setShowCmtMarks((v) => !v) },
              { header: true, label: 'Người rà soát' },
              { label: 'Tất cả người rà soát', checked: !hiddenAuthors.length, onClick: () => setHiddenAuthors([]) },
              ...authors.map((a) => ({ label: a, icon: <span className={auClass(a)} style={{ display: 'grid' }}>{reviewerIcon('currentColor')}</span>, checked: !hiddenAuthors.includes(a), onClick: () => setHiddenAuthors((h) => (h.includes(a) ? h.filter((x) => x !== a) : [...h, a])) })),
            ] })],
            [sm({ id: 'rpane', label: 'Ngăn Xem lại', icon: PanelRight, active: reviewPane, onClick: () => setReviewPane((v) => !v) })],
          ),
        ] },
        { id: 'changes', label: 'Thay đổi', items: [
          big({ id: 'accept', label: 'Chấp nhận', icon: Check, tip: 'Chấp nhận và chuyển tới thay đổi tiếp', onClick: resolveCurrent(true, true), menu: () => [
            { label: 'Chấp nhận và chuyển tới thay đổi tiếp', onClick: resolveCurrent(true, true) },
            { label: 'Chấp nhận thay đổi này', onClick: resolveCurrent(true, false) },
            { label: 'Chấp nhận tất cả thay đổi đang hiển thị', onClick: resolveAll(true, true) },
            { label: 'Chấp nhận tất cả thay đổi', onClick: resolveAll(true, false) },
            { label: 'Chấp nhận tất cả và dừng theo dõi', onClick: resolveAll(true, false, true) },
          ] }),
          big({ id: 'reject', label: 'Từ chối', icon: XCircle, tip: 'Từ chối và chuyển tới thay đổi tiếp', onClick: resolveCurrent(false, true), menu: () => [
            { label: 'Từ chối và chuyển tới thay đổi tiếp', onClick: resolveCurrent(false, true) },
            { label: 'Từ chối thay đổi này', onClick: resolveCurrent(false, false) },
            { label: 'Từ chối tất cả thay đổi đang hiển thị', onClick: resolveAll(false, true) },
            { label: 'Từ chối tất cả thay đổi', onClick: resolveAll(false, false) },
            { label: 'Từ chối tất cả và dừng theo dõi', onClick: resolveAll(false, false, true) },
          ] }),
          stack([sm({ id: 'prevch', label: 'Trước', icon: ChevronUp, onClick: navRev(-1) })], [sm({ id: 'nextch', label: 'Tiếp', icon: ChevronDown, onClick: navRev(1) })], [sm({ id: 'cnt', label: `${changes.length} thay đổi`, icon: CheckCheck, onClick: () => setReviewPane(true) })]),
        ] },
        { id: 'compare', label: 'So sánh', items: [big({ id: 'cmp', label: 'So sánh', icon: GitCompare, menu: [{ label: 'So sánh hai phiên bản…', onClick: () => setCmpDlg('compare') }, { label: 'Kết hợp bản rà soát của nhiều người…', onClick: () => setCmpDlg('combine') }] })] },
        { id: 'protect', label: 'Bảo vệ', items: [
          big({ id: 'restrict', label: 'Hạn chế chỉnh sửa', icon: protect === 'none' ? Lock : ShieldCheck, active: protect !== 'none', menu: () => ([['none', 'Không hạn chế'], ['readonly', 'Chỉ đọc'], ['comments', 'Chỉ nhận xét'], ['tracked', 'Chỉ sửa có theo dõi thay đổi']] as const).map(([v, l]) => ({ label: l, checked: protect === v, onClick: () => void changeProtect(v, l) })) }),
          big({ id: 'block', label: 'Chặn tác giả', icon: UserLock, tip: 'Chặn tác giả khác sửa các đoạn đã chọn', onClick: blockAuthors, menu: () => {
            const n = bodyRef.current?.querySelectorAll(`[data-blk="${CSS.escape(meName)}"]`).length ?? 0;
            const others = [...new Set(Array.from(bodyRef.current?.querySelectorAll<HTMLElement>('[data-blk]') ?? []).map((e) => e.dataset.blk!).filter((a) => a !== meName))];
            return [
              { label: 'Chặn tác giả khác sửa vùng chọn', icon: lucideMenuIcon(UserLock), onClick: blockAuthors },
              { label: 'Bỏ chặn vùng chọn', icon: lucideMenuIcon(LockOpen), disabled: !n, onClick: () => unblock(false) },
              { label: `Bỏ tất cả vùng chặn của tôi${n ? ` (${n} đoạn)` : ''}`, icon: lucideMenuIcon(Users), disabled: !n, onClick: () => unblock(true) },
              ...(others.length ? [{ sep: true }, { header: true, label: `Đang bị chặn bởi: ${others.join(', ')}` }] : []),
            ];
          } }),
        ] },
      ],
    },
    {
      id: 'view', label: 'Xem', keytip: 'W',
      groups: [
        { id: 'views', label: 'Chế độ xem', items: [
          big({ id: 'read', label: 'Chế độ đọc', icon: BookOpen, onClick: () => setView('read') }),
          big({ id: 'print', label: 'Bố cục in', icon: Printer, active: view === 'print', onClick: () => setView('print') }),
          big({ id: 'web', label: 'Bố cục web', icon: Globe, active: view === 'web', onClick: () => setView('web') }),
          stack([sm({ id: 'outline', label: 'Dàn ý', icon: ListTree, active: view === 'outline', onClick: () => setView('outline') })], [sm({ id: 'draft', label: 'Bản nháp', icon: FileText, active: view === 'draft', onClick: () => setView('draft') })]),
        ] },
        { id: 'ppg', label: 'Xem trước', items: [big({ id: 'ppmode', label: 'Xem trước khi in', icon: FileSearch, shortcut: 'Ctrl+F2', active: ppMode, onClick: () => openPp() })] },
        { id: 'imm', label: 'Đắm chìm', items: [big({ id: 'focus', label: 'Tập trung', icon: Focus, onClick: () => { setView('print'); if (pane) pane.act().focus(); else setFocusMode(true); } })] },
        { id: 'show', label: 'Hiển thị', items: [
          stack(
            [sm({ id: 'ruler', label: 'Thước', icon: Ruler, active: showRuler, onClick: () => setShowRuler((v) => !v) })],
            [sm({ id: 'grid', label: 'Đường lưới', icon: Grid3x3, active: grid.on, onClick: () => setGrid((g) => ({ ...g, on: !g.on })), menu: () => [
              { label: 'Kẻ dòng ngang (như giấy kẻ)', checked: grid.mode === 'lines', onClick: () => setGrid({ ...grid, on: true, mode: 'lines' }) },
              { label: 'Lưới ô vuông (ngang + dọc)', checked: grid.mode === 'grid', onClick: () => setGrid({ ...grid, on: true, mode: 'grid' }) },
              { header: true, label: 'Khoảng cách' },
              { label: 'Theo dòng chữ', checked: grid.pitch === 'line', onClick: () => setGrid({ ...grid, on: true, pitch: 'line' }) },
              { label: '5 mm', checked: grid.pitch === '5', onClick: () => setGrid({ ...grid, on: true, pitch: '5' }) },
              { label: '1 cm', checked: grid.pitch === '10', onClick: () => setGrid({ ...grid, on: true, pitch: '10' }) },
            ] })],
            [sm({ id: 'nav', label: 'Ngăn Dẫn hướng', icon: PanelLeft, active: showNav, onClick: toggleNav })],
          ),
          stack(
            [sm({ id: 'bounds', label: 'Ranh giới văn bản', icon: SquareDashed, active: showBounds, onClick: () => setBounds((b) => ({ ...b, on: !b.on })), menu: () => [
              { label: 'Khung vùng soạn thảo của trang', checked: showArea, onClick: () => tickBounds('area') },
              { label: 'Khung từng đoạn văn', checked: showPara, onClick: () => tickBounds('para') },
            ] })],
            [sm({ id: 'crop', label: 'Vạch góc lề', icon: Maximize, active: showCrop, onClick: () => setShowCrop((v) => !v) })],
            [sm({ id: 'marks2', label: 'Ký tự định dạng', icon: Pilcrow, active: showMarks, onClick: () => setShowMarks((v) => !v) })],
          ),
        ] },
        { id: 'zoom', label: 'Thu phóng', items: [
          big({ id: 'zoomdlg', label: 'Thu phóng', icon: ZoomIn, menu: [50, 75, 100, 125, 150, 200].map((z) => ({ label: z + '%', checked: zoom === z, onClick: () => setZoom(z) })) }),
          big({ id: 'z100', label: '100%', icon: Search, shortcut: 'Ctrl+0', onClick: () => setZoom(100) }),
          stack([sm({ id: 'onepage', label: 'Một trang', icon: FileText, active: mpCols <= 1 && mpOne === zoom, tip: 'Thu phóng vừa một trang, mỗi hàng một trang', onClick: viewOnePage })], [sm({ id: 'multipage', label: 'Nhiều trang', icon: Files, active: mpCols > 1, tip: 'Xếp các trang cạnh nhau vừa khung nhìn (tự xếp khi thu nhỏ hoặc màn hình rộng)', onClick: viewMultiPage })], [sm({ id: 'pw', label: 'Độ rộng trang', icon: Columns2, onClick: () => { const w = (scrollEl?.clientWidth ?? 900) - 60; setZoom(Math.max(30, Math.min(200, Math.floor((w / pw) * 100)))); } })]),
        ] },
        { id: 'win', label: 'Cửa sổ', items: [stack([sm({ id: 'neww', label: 'Cửa sổ mới', icon: FileStack, onClick: openNewWindow })], [splitCmd(sbs, split ?? pane, splitDir, toggleSplit)], sbsRibbon(sbs)[0]), stack(...sbsRibbon(split || pane ? { ...sbs, self: split ?? pane } : sbs).slice(1))] },
      ],
    },
  ];
  const objAlignMenu = (): MenuItem[] => [
        ...([['l', 'Căn trái'], ['c', 'Căn giữa'], ['r', 'Căn phải'], ['t', 'Căn trên'], ['m', 'Căn giữa theo chiều dọc'], ['b', 'Căn dưới']] as const).map(([k, l]) => ({ label: l, onClick: onObjs((els) => align(els, k, alignRel, objGeo())) })),
        { sep: true },
        { label: 'Dàn đều theo chiều ngang', disabled: selObjs.length < 3 && alignRel === 'sel', onClick: onObjs((els) => align(els, 'dh', alignRel, objGeo())) },
        { label: 'Dàn đều theo chiều dọc', disabled: selObjs.length < 3 && alignRel === 'sel', onClick: onObjs((els) => align(els, 'dv', alignRel, objGeo())) },
        { sep: true },
        { label: 'Căn theo trang', checked: alignRel === 'page', onClick: () => setAlignRel('page') },
        { label: 'Căn theo lề', checked: alignRel === 'margin', onClick: () => setAlignRel('margin') },
        { label: 'Căn các ảnh, hình đã chọn với nhau', icon: alignToIcon('selected'), checked: alignRel === 'sel', onClick: () => setAlignRel('sel') },
      ];
  const objGroupMenu = (): MenuItem[] => [
        { label: 'Nhóm các ảnh, hình đã chọn', icon: lucideMenuIcon(Group), shortcut: 'Ctrl+G', disabled: selObjs.length < 2 || selObjs.some(isPart), onClick: () => { const g = group(selObjs, zoom / 100); if (g) { setSelObjs([g]); objChanged(); } } },
        { label: 'Bỏ nhóm', disabled: !selObjs.some((o) => canUngroup(o) || isPart(o)), onClick: ungroupSel },
      ];
  const objPosMenu = (): MenuItem[] => [
      ...POSITIONS.map((l, i) => ({ label: l, preview: <span className="pos-prev"><i style={{ left: ['8%', '38%', '68%'][i % 3], top: ['8%', '40%', '72%'][Math.floor(i / 3)] }} /></span>, onClick: onObjs((els) => els.forEach((o) => placeAt(o, i, objGeo()))) })),
      { label: 'Ảnh cùng dòng với chữ', onClick: onObjs((els) => els.forEach((o) => setWrap(o, 'inline', zoom / 100))) },
      { label: 'Vị trí chính xác (mm)…', icon: lucideMenuIcon(Settings2), onClick: objDlgOpen },
    ];
  const objWrapMenu = (): MenuItem[] => [
      ...WRAPS.map((w) => ({ label: w.label, checked: selObjs.length > 0 && wrapOf(rootObj(selObjs[0])) === w.id, onClick: onObjs((els) => els.forEach((o) => setWrap(o, w.id, zoom / 100))) })),
      { sep: true },
      { label: 'Ảnh nằm bên phải, chữ bao bên trái', onClick: onObjs((els) => els.map(rootObj).forEach((o) => { o.dataset.side = 'right'; setWrap(o, ['square', 'tight', 'through'].includes(wrapOf(o)) ? wrapOf(o) : 'square', zoom / 100); })) },
      { label: 'Ảnh nằm bên trái, chữ bao bên phải', onClick: onObjs((els) => els.map(rootObj).forEach((o) => { o.dataset.side = 'left'; setWrap(o, ['square', 'tight', 'through'].includes(wrapOf(o)) ? wrapOf(o) : 'square', zoom / 100); })) },
      { label: 'Tùy chọn bố trí khác…', onClick: objDlgOpen },
    ];
  const arrangeGroup = { id: 'arrange', label: 'Sắp xếp ảnh, hình', items: [
    big({ id: 'opos', label: 'Vị trí ảnh, hình', tip: 'Đặt ảnh, hình vẽ, hộp văn bản, biểu đồ đang chọn vào một chỗ cố định trên trang (chữ tự bao quanh). Chọn ảnh/hình trước khi bấm.', icon: LayoutGrid, menuCols: 3, menu: objPosMenu }),
    big({ id: 'owrap', label: 'Chữ bao quanh ảnh', tip: 'Cách chữ của đoạn văn chạy quanh ảnh/hình đang chọn: cùng dòng, hình vuông, khít, sau hoặc trước chữ…', icon: TextWrap, menu: objWrapMenu }),
    stack(
      [sm({ id: 'ofwd', label: 'Đưa ảnh lên trên', tip: 'Khi nhiều ảnh/hình chồng lên nhau: đưa ảnh/hình đang chọn lên lớp trên', icon: BringToFront, onClick: onObjs((els) => els.forEach((o) => order(o, 'fwd', zoom / 100))), menu: [
        { label: 'Đưa lên một lớp', onClick: onObjs((els) => els.forEach((o) => order(o, 'fwd', zoom / 100))) },
        { label: 'Đưa lên trên cùng', onClick: onObjs((els) => els.forEach((o) => order(o, 'front', zoom / 100))) },
        { label: 'Đưa ảnh lên trước chữ', icon: wrapIcon('front'), onClick: onObjs((els) => els.forEach((o) => order(o, 'aboveText', zoom / 100))) },
      ] })],
      [sm({ id: 'obwd', label: 'Đưa ảnh xuống dưới', tip: 'Khi nhiều ảnh/hình chồng lên nhau: đưa ảnh/hình đang chọn xuống lớp dưới', icon: SendToBack, onClick: onObjs((els) => els.forEach((o) => order(o, 'bwd', zoom / 100))), menu: [
        { label: 'Đưa xuống một lớp', onClick: onObjs((els) => els.forEach((o) => order(o, 'bwd', zoom / 100))) },
        { label: 'Đưa xuống dưới cùng', onClick: onObjs((els) => els.forEach((o) => order(o, 'back', zoom / 100))) },
        { label: 'Đưa ảnh ra sau chữ', icon: wrapIcon('behind'), onClick: onObjs((els) => els.forEach((o) => order(o, 'belowText', zoom / 100))) },
      ] })],
      [sm({ id: 'oselpane', label: 'Danh sách ảnh, hình', tip: 'Ngăn liệt kê mọi ảnh, hình trong tài liệu: chọn nhanh, đổi tên, ẩn/hiện, đổi lớp', icon: Layers, active: selPane, onClick: () => setSelPane((v) => !v) })],
    ),
    stack(
      [sm({ id: 'oalign', label: 'Căn ảnh, hình', tip: 'Căn ảnh/hình đang chọn theo trang, theo lề hoặc thẳng hàng với nhau', icon: AlignCenterHorizontal, menu: objAlignMenu })],
      [sm({ id: 'ogroup', label: 'Nhóm ảnh, hình', tip: 'Gộp nhiều ảnh/hình đang chọn thành một khối để di chuyển cùng nhau', icon: Group, menu: objGroupMenu })],
      [sm({ id: 'orot', label: 'Xoay, lật ảnh', tip: 'Xoay hoặc lật ảnh/hình đang chọn', icon: RotateCw, menu: () => [
        { label: 'Xoay phải 90°', onClick: onObjs((els) => els.forEach((o) => rotate(o, 90))) },
        { label: 'Xoay trái 90°', onClick: onObjs((els) => els.forEach((o) => rotate(o, -90))) },
        { label: 'Lật dọc', onClick: onObjs((els) => els.forEach((o) => flip(o, 'v'))) },
        { label: 'Lật ngang', onClick: onObjs((els) => els.forEach((o) => flip(o, 'h'))) },
        { label: 'Tùy chọn xoay khác…', onClick: objDlgOpen },
      ] })],
    ),
  ] };
  { const lt = tabs.find((t) => t.id === 'layout'); if (lt) lt.groups = lt.groups.map((g) => (g.id === 'arrange' ? arrangeGroup : g)); }
  if (selObjs.length && !ppMode && !locked) {
    const h = shapeHost(selObjs);
    if (h) tabs.push({ ...shapeTab(h, { arrangeHead: [stack(
      [sm({ id: 'opos2', label: 'Vị trí', icon: LayoutGrid, tip: 'Đặt hình vào một chỗ cố định trên trang, chữ tự chạy quanh', menuCols: 3, menu: objPosMenu })],
      [sm({ id: 'owrap2', label: 'Chữ quanh hình', icon: TextWrap, tip: 'Cách chữ của đoạn văn chạy quanh hình: cùng dòng, hình vuông, khít, sau hoặc trước chữ', menu: objWrapMenu })],
      [sm({ id: 'olayout', label: 'Bố trí', icon: Scaling, tip: 'Cỡ, góc xoay và cách chữ chạy quanh hình', onClick: () => selObjs[0] && setObjDlg(selObjs[0]) })],
    )] }), id: 'objfmt', keytip: 'JP' });
    else tabs.push({ id: 'objfmt', label: 'Định dạng hình', keytip: 'JP', contextual: true, groups: [
      ...(selObjs.some((o) => o.dataset.svg) ? [{ id: 'ogfx', label: 'Đồ họa', items: [
        ...(selObjs.length === 1 && diagramOf(selObjs[0]) ? [big({ id: 'odg', label: 'Sửa sơ đồ', icon: Workflow, tip: 'Thêm, bớt nhánh, sửa chữ và đổi loại sơ đồ', onClick: () => setDiagram({ el: selObjs[0] }) })] : []),
        big({ id: 'ogclr', label: 'Màu hình', icon: Palette, tip: 'Đổi màu biểu tượng hoặc sơ đồ đang chọn', menu: () => colorItems(gfxColor, { none: 'Đen' }), menuCols: 10 }),
      ] }] : []),
      ...(selObjs.some((o) => o.dataset.m3) ? [{ id: 'om3', label: 'Mô hình 3D', items: [big({ id: 'om3v', label: 'Góc nhìn', icon: Box, tip: 'Đặt mô hình nhìn từ trước, sau, trên, dưới, hai bên hoặc chếch', menu: () => modelViews(selObjs.filter((o) => o.dataset.m3)) })] }] : []),
      ...(selObjs.length === 1 && smartOfEl(selObjs[0]) ? [{ id: 'osmart', label: 'Sơ đồ', items: [big({ id: 'osm', label: 'Sửa sơ đồ', icon: Workflow, tip: 'Thêm, bớt nhánh, sửa chữ và đổi loại sơ đồ', onClick: () => setSmart({ el: selObjs[0], sh: smartOfEl(selObjs[0])! }) })] }] : []),
      arrangeGroup,
      { id: 'osize', label: 'Kích thước', launcher: () => selObjs[0] && setObjDlg(selObjs[0]), items: [
        big({ id: 'olayout', label: 'Bố trí', icon: Scaling, onClick: () => selObjs[0] && setObjDlg(selObjs[0]) }),
        big({ id: 'odel', label: 'Xóa', icon: Trash2, shortcut: 'Delete', onClick: () => { dropObjs(selObjs); setSelObjs([]); afterChange(); } }),
      ] },
    ] });
  }
  if (eqSel) {
    const el = eqSel;
    const disp = el.classList.contains('disp');
    tabs.push({ id: 'eqtab', label: 'Phương trình', keytip: 'JE', contextual: true, groups: [
      { id: 'eqtools', label: 'Công cụ', items: [
        big({ id: 'eqgal', label: 'Phương trình', icon: Sigma, tip: 'Chèn phương trình có sẵn hoặc phương trình mới', menu: eqGallery }),
        stack(
          [sm({ id: 'eqpro', label: 'Chuyên nghiệp', icon: EqIcons.professional, active: el.dataset.view !== 'lin', tip: 'Hiển thị phương trình dạng dựng sẵn hai chiều (phân số, căn, chỉ số…)', onClick: () => eqSetView('pro'), menu: () => [{ label: 'Phương trình hiện tại – Chuyên nghiệp', onClick: () => eqSetView('pro') }, { label: 'Tất cả phương trình – Chuyên nghiệp', onClick: () => eqSetView('pro', true) }] })],
          [sm({ id: 'eqlin', label: 'Tuyến tính', icon: EqIcons.linear, active: el.dataset.view === 'lin', tip: 'Hiển thị phương trình thành một dòng chữ (dạng tuyến tính) để sửa nhanh', onClick: () => eqSetView('lin'), menu: () => [{ label: 'Phương trình hiện tại – Tuyến tính', onClick: () => eqSetView('lin') }, { label: 'Tất cả phương trình – Tuyến tính', onClick: () => eqSetView('lin', true) }] })],
          [sm({ id: 'eqtext', label: 'Văn bản thường', icon: EqIcons.normalText, tip: 'Gõ chữ thường (không nghiêng) trong phương trình: chèn cặp ngoặc kép "…"', onClick: () => eqIns('""') })],
        ),
        stack(
          [sm({ id: 'eqdisp', label: disp ? 'Đổi thành Cùng dòng' : 'Đổi thành Hiển thị', icon: disp ? EqIcons.inline : EqIcons.display, tip: disp ? 'Đặt phương trình nằm cùng dòng với chữ' : 'Đưa phương trình ra một đoạn riêng, căn giữa', onClick: () => eqSetDisp(el, !disp) })],
          [sm({ id: 'eqjc', label: 'Căn lề', icon: AlignCenter, disabled: !disp, tip: 'Căn lề phương trình Hiển thị', menu: () => eqJcMenu(el) })],
          [sm({ id: 'eqsave', label: 'Lưu phương trình', icon: Save, tip: 'Lưu làm phương trình mới (Chèn › Phương trình › Phương trình của tôi)', onClick: () => setEqSaveDlg(el) })],
        ),
      ] },
      { id: 'eqsym', label: 'Ký hiệu', items: [{ type: 'gallery', cls: 'gal-sym', width: 300, entries: Array.from(EQ_SYMBOLS[0].chars).map((ch) => ({ label: ch, title: ch, preview: <span className="eq-sym">{ch}</span>, onClick: () => eqIns(ch) })), more: () => symMenu(eqIns) }] },
      { id: 'eqstruct', label: 'Cấu trúc', items: EQ_STRUCTS.map((st) => big({ id: 'eqs-' + st.id, label: st.label, icon: st.icon, tip: st.tip, menu: () => structMenu(st, eqIns), menuCols: 3 })) },
    ] });
  }
  /* Thẻ ngữ cảnh Danh sách (dự thảo 3.22): cùng lệnh, cùng thứ tự ở Ribbon máy tính và hàng lệnh di động */
  if (listInfo && !ppMode && !locked) {
    const L = listInfo;
    const LIST_BU = ['•', '◦', '▪', '–', '✓', '➢'];
    const LIST_NUM = ['n1', 'n2', 'n6', 'n5', 'n7', 'n3'].map((id) => NUM_LIB.find((f) => f.id === id)!).filter(Boolean);
    const cmTxt = (v: number) => (Math.round(v * 100) / 100).toFixed(2).replace('.', ',') + ' cm';
    /** Vị trí dấu / Chữ cách dấu: − / + bước 0,25 cm cho mọi mục cùng cấp của danh sách */
    const listGeo = (which: 'num' | 'gap', d: 1 | -1) => {
      restore();
      const n = window.getSelection()?.anchorNode;
      const li = ((n?.nodeType === 1 ? n : n?.parentElement) as HTMLElement | null)?.closest<HTMLElement>('li');
      if (!li?.parentElement || !editorOf(li)) return;
      const step = 0.25 * 37.795;
      const items = Array.from(li.parentElement.children).filter((x): x is HTMLElement => x.tagName === 'LI');
      const g0 = liGeo(li);
      const num = which === 'num' ? Math.max(0, g0.num + d * step) : g0.num;
      const gap = which === 'gap' ? Math.max(0, g0.text - g0.num + d * step) : g0.text - g0.num;
      items.forEach((x) => setLiGeo(x, num, num + gap));
      refresh(); afterChange();
    };
    /** Như Word: con trỏ trong danh sách, chọn kiểu dấu/số → đổi CẢ danh sách cùng cấp (không tách riêng mục đang đứng) */
    const listStyle = (kind: 'ul' | 'ol', sym: string | null, f: NumFmt | null) => {
      restore();
      const s = window.getSelection();
      const r0 = s?.rangeCount ? s.getRangeAt(0) : null;
      const n = s?.anchorNode;
      const li = ((n?.nodeType === 1 ? n : n?.parentElement) as HTMLElement | null)?.closest<HTMLElement>('li');
      let lst = li?.parentElement ?? null;
      const many = selBlocks().filter((b) => b.tagName === 'LI').some((b) => b.parentElement !== lst);
      if (!li || !lst || !editorOf(li) || many || !/^(UL|OL)$/.test(lst.tagName)) { if (kind === 'ul') applyBullet(sym); else applyNum(f); return; }
      if (lst.tagName.toLowerCase() !== kind) {
        const keep = r0 ? [r0.startContainer, r0.startOffset, r0.endContainer, r0.endOffset] as const : null;
        const nw = document.createElement(kind);
        for (const a of Array.from(lst.attributes)) if (!/^(data-(bu|nf|cont|bu-edit|buc)|start)$/.test(a.name)) nw.setAttribute(a.name, a.value);
        ['--start', '--bu', '--buc'].forEach((v) => nw.style.removeProperty(v));
        while (lst.firstChild) nw.appendChild(lst.firstChild);
        lst.replaceWith(nw); lst = nw;
        if (keep && s) { try { const r = document.createRange(); r.setStart(keep[0], keep[1]); r.setEnd(keep[2], keep[3]); s.removeAllRanges(); s.addRange(r); } catch { /* bỏ qua */ } }
      }
      if (kind === 'ul' && sym) { setUlBullet(lst, sym); setLastBu(sym); setRecentBu((r) => [sym, ...r.filter((x) => x !== sym)].slice(0, 6)); }
      if (kind === 'ol' && f) { lst.dataset.nf = f.id; markListEdit(lst); lst.classList.remove('ml-dec'); if (!lst.style.getPropertyValue('--start') && !lst.parentElement?.closest('ol')) lst.dataset.cont = ''; setRecentNum((r) => [f.id, ...r.filter((x) => x !== f.id)].slice(0, 3)); }
      refresh(); afterChange();
    };
    tabs.push({ id: 'listtab', label: 'Danh sách', keytip: 'JD', contextual: true, autoOpen: true, groups: [
      { id: 'lkind', label: 'Kiểu dấu, kiểu số', items: [stack(
        LIST_BU.map((b, i) => ic({ id: 'lbu' + i, label: 'Dấu đầu dòng ' + b, glyph: b, active: L.kind === 'ul' && L.sym === b, onClick: () => listStyle('ul', b, null) })),
        LIST_NUM.map((f) => ic({ id: 'lnum-' + f.id, label: 'Đánh số ' + numLabel(f, 1) + ' ' + numLabel(f, 2), glyph: numLabel(f, 1), active: L.kind === 'ol' && L.nf === f.id, onClick: () => listStyle('ol', null, f) })),
      )] },
      { id: 'llevel', label: 'Cấp', items: [
        big({ id: 'lup', label: 'Lên cấp', icon: ChevronLeft, shortcut: 'Shift+Tab', tip: 'Đưa mục đang chọn lên một cấp (ra ngoài)', disabled: L.level <= 1, onClick: () => indentPara(-1) }),
        big({ id: 'ldown', label: 'Xuống cấp', icon: ChevronRight, shortcut: 'Tab', tip: 'Đưa mục đang chọn xuống một cấp (thụt vào)', onClick: () => indentPara(1) }),
      ] },
      { id: 'lnums', label: 'Đánh số', items: [stack(
        [sm({ id: 'lrestart', label: 'Đánh số lại từ 1', icon: ListRestart, disabled: L.kind !== 'ol', onClick: restartNum })],
        [sm({ id: 'lcont', label: 'Tiếp tục số phía trên', icon: ListEnd, disabled: L.kind !== 'ol', onClick: continueNum })],
        [{ id: 'lstart', label: 'Bắt đầu từ', size: 'stepper', tip: 'Số của mục đầu danh sách', value: String(L.start), disabled: L.kind !== 'ol', onChange: (d) => setNumValue('new', Math.max(0, L.start + (d === '+1' ? 1 : -1))) }],
      )] },
      { id: 'lind', label: 'Thụt lề', launcher: openNumPos, items: [stack(
        [{ id: 'lnumpos', label: 'Vị trí dấu', size: 'stepper', tip: 'Khoảng cách từ lề trái tới dấu/số (bước 0,25 cm, cả danh sách cùng cấp)', value: cmTxt(L.num), onChange: (d) => listGeo('num', d === '+1' ? 1 : -1) }],
        [{ id: 'lgap', label: 'Chữ cách dấu', size: 'stepper', tip: 'Khoảng cách từ dấu/số tới chữ (bước 0,25 cm, cả danh sách cùng cấp)', value: cmTxt(L.gap), onChange: (d) => listGeo('gap', d === '+1' ? 1 : -1) }],
      )] },
      { id: 'loff', label: 'Gỡ', items: [
        big({ id: 'loffbtn', label: 'Bỏ danh sách', icon: ListX, tip: 'Đưa các mục đang chọn về đoạn văn thường', onClick: () => (L.kind === 'ul' ? applyBullet(null) : applyNum(null)) }),
      ] },
    ] });
  }
  if (inTable) {
    tabs.push(
      { id: 'tdesign', label: 'Thiết kế bảng', keytip: 'JT', contextual: true, groups: [
        { id: 'tstyles', label: 'Kiểu bảng', items: [{ type: 'gallery', width: 260, entries: [
          { label: 'Lưới thường (bỏ màu)', style: { fontSize: 11 }, onClick: tableStyle('grid') },
          { label: 'Tiêu đề xanh', style: { fontSize: 11, color: '#3C81B5', fontWeight: 700 }, onClick: tableStyle('blue') },
          { label: 'Dải màu', style: { fontSize: 11, color: '#0F766E', fontWeight: 700 }, onClick: tableStyle('band') },
        ] }] },
        { id: 'tshade', label: 'Tô nền', items: [big({ id: 'tshadebtn', label: 'Tô nền ô', icon: PaintBucket, swatch: lastClr.bg, tip: 'Tô màu nền cho các ô đang chọn (hoặc ô có con trỏ)', onClick: shade(lastClr.bg, true), menu: () => colorMenu((c) => { if (c) setLastClr((x) => ({ ...x, bg: c })); shade(c, true)(); }, 'Không màu', lastClr.bg), menuCols: 10 })] },
        { id: 'tbd', label: 'Viền', items: [big({ id: 'tbdbtn', label: 'Viền và tô nền', icon: Grid3x3, tip: 'Kẻ viền cho bảng, ô hoặc đoạn văn: chọn từng cạnh, đường trong, đường chéo, kiểu nét, độ dày, màu nét và màu nền', onClick: openBorders('obj') })] },
      ] },
      { id: 'tlayout', label: 'Bố cục bảng', keytip: 'JL', contextual: true, groups: [
        { id: 'tsel', label: 'Bảng', items: [big({ id: 'tselect', label: 'Chọn', icon: MousePointer2, menu: [
          { label: 'Chọn ô', onClick: tableAction('selCell') }, { label: 'Chọn cột', onClick: tableAction('selCol') }, { label: 'Chọn hàng', onClick: tableAction('selRow') }, { label: 'Chọn bảng', onClick: tableAction('selTable') },
        ] }), big({ id: 'tprops', label: 'Thuộc tính', icon: Settings2, tip: 'Thuộc tính bảng: độ rộng, căn chỉnh, chữ bao quanh, chiều cao hàng, độ rộng cột, căn dọc và lề ô, văn bản thay thế', onClick: openTableProps('table') })] },
        { id: 'tdraw', label: 'Vẽ', items: [
          big({ id: 'tdrawbtn', label: 'Vẽ bảng', icon: Pencil, active: drawTbl === 'draw', tip: 'Vẽ bảng: kéo để vẽ khung bảng, kẻ đường ngang/dọc trong bảng để tách ô (Esc để thoát)', onClick: () => setDrawTbl((m) => (m === 'draw' ? null : 'draw')) }),
          big({ id: 'terase', label: 'Tẩy', icon: Eraser, active: drawTbl === 'erase', tip: 'Tẩy: bấm lên đường kẻ giữa hai ô để gộp ô (Esc để thoát)', onClick: () => setDrawTbl((m) => (m === 'erase' ? null : 'erase')) }),
        ] },
        { id: 'rc', label: 'Hàng và cột', items: [
          big({ id: 'tdel', label: 'Xóa', icon: Trash2, menu: [
            { label: 'Xóa nội dung ô', onClick: tableAction('clear') }, { label: 'Xóa cột', onClick: tableAction('delCol') }, { label: 'Xóa hàng', onClick: tableAction('delRow') }, { label: 'Xóa bảng', onClick: tableAction('delTable') },
          ] }),
          stack([sm({ id: 'ra', label: 'Chèn phía trên', icon: BetweenHorizontalStart, onClick: tableAction('rowAbove') })], [sm({ id: 'rb', label: 'Chèn phía dưới', icon: BetweenHorizontalEnd, onClick: tableAction('rowBelow') })]),
          stack([sm({ id: 'cl', label: 'Chèn bên trái', icon: BetweenVerticalStart, onClick: tableAction('colLeft') })], [sm({ id: 'cr', label: 'Chèn bên phải', icon: BetweenVerticalEnd, onClick: tableAction('colRight') })]),
        ] },
        { id: 'mg', label: 'Gộp', items: [stack([sm({ id: 'merge', label: 'Gộp ô', icon: Merge, onClick: tableAction('merge') })], [sm({ id: 'split', label: 'Tách ô', icon: Split, onClick: tableAction('split') })])] },
        { id: 'sz', label: 'Kích thước ô', launcher: openTableProps('row'), items: [stack([sm({ id: 'dist', label: 'Phân phối đều cột', icon: Columns3, onClick: tableAction('dist') })], [sm({ id: 'fit', label: 'Tự vừa nội dung', icon: Table2, onClick: tableAction('fit') })])] },
        { id: 'data', label: 'Dữ liệu', items: [stack([sm({ id: 'rep', label: 'Lặp lại hàng tiêu đề', icon: Rows3, active: (() => { const r = curCell()?.parentElement as HTMLTableRowElement | undefined; return !!r && isHdrRow(r); })(), tip: 'Hàng tiêu đề (từ hàng đầu tới hàng đang chọn) hiện lại ở đầu mỗi trang khi bảng chạy sang trang sau. Bấm lần nữa để bỏ.', onClick: tableAction('repeat') })], [sm({ id: 'rowsplit', label: 'Cho phép hàng ngắt qua trang', icon: SeparatorHorizontal, active: (() => { const r = curCell()?.parentElement as HTMLTableRowElement | undefined; return !!r && r.dataset.nosplit !== '1'; })(), tip: 'Bật (mặc định): hàng cao vắt qua cuối trang thì chữ trong hàng chạy tiếp sang trang sau. Tắt: cả hàng sang trang sau.', onClick: tableAction('nosplit') })], [sm({ id: 't2x', label: 'Chuyển bảng thành văn bản', icon: LetterText, onClick: openTableToText })]), stack([sm({ id: 'tmove', label: 'Nút chọn/di chuyển bảng', icon: Move, onClick: () => notify('Rê chuột vào bảng: nút ở góc trên trái chọn cả bảng, ô vuông ở góc dưới phải đổi kích thước.') })])] },
      ] },
    );
  }
  if (hfEdit) {
    const v = variantOf(hfEdit.k);
    const sec = secOfPage(hfEdit.k);
    const sd = secs[sec];
    const part = hfEdit.part;
    const partName = part === 'hdr' ? 'đầu trang' : 'chân trang';
    const lk = (pp: HfPart, x: number) => sec > 0 && sd.link[pp][x];
    const allOf = (cells: [HfPart, number][]) => cells.every(([pp, x]) => lk(pp, x));
    const HCELLS: [HfPart, number][] = [['hdr', 0], ['hdr', 1], ['hdr', 2]];
    const FCELLS: [HfPart, number][] = [['ftr', 0], ['ftr', 1], ['ftr', 2]];
    const SLOT_NAME = ['trái', 'giữa', 'phải'];
    const ls = lastSlot.current;
    const linkMenu = (): MenuItem[] => sec === 0 ? [{ label: 'Section đầu tiên không có section trước để liên kết', disabled: true }] : [
      { header: true, label: `${secName(sec)} – theo ${secName(sec - 1)}` },
      { label: 'Toàn bộ đầu trang và chân trang', desc: allOf(ALL_CELLS) ? 'Đang giống phần trước. Bấm để tách thành nội dung riêng.' : 'Bấm để dùng lại toàn bộ đầu/chân trang của section trước.', icon: lucideMenuIcon(allOf(ALL_CELLS) ? Link2 : Link2Off), checked: allOf(ALL_CELLS), onClick: () => hfRun('link', sec, ALL_CELLS, !allOf(ALL_CELLS)) },
      { label: 'Chỉ đầu trang', checked: allOf(HCELLS), icon: lucideMenuIcon(PanelTop), onClick: () => hfRun('link', sec, HCELLS, !allOf(HCELLS)) },
      { label: 'Chỉ chân trang', checked: allOf(FCELLS), icon: lucideMenuIcon(PanelBottom), onClick: () => hfRun('link', sec, FCELLS, !allOf(FCELLS)) },
      { header: true, label: 'Từng ô (dữ liệu chọn riêng)' },
      ...HCELLS.map(([pp, x]) => ({ label: `Đầu trang – ô ${SLOT_NAME[x]}`, checked: lk(pp, x), icon: hfIcon('hdr', x === 0 ? 'two' : x === 1 ? 'center' : 'right-rule'), onClick: () => hfRun('link', sec, [[pp, x]], !lk(pp, x)) })),
      ...FCELLS.map(([pp, x]) => ({ label: `Chân trang – ô ${SLOT_NAME[x]}`, checked: lk(pp, x), icon: hfIcon('ftr', x === 0 ? 'two' : x === 1 ? 'center' : 'right-rule'), onClick: () => hfRun('link', sec, [[pp, x]], !lk(pp, x)) })),
      { sep: true },
      ...(ls && ls.i < 3 ? [{ label: `Ô đang chọn (${ls.part === 'hdr' ? 'đầu' : 'chân'} trang – ${SLOT_NAME[ls.i]}): ${lk(ls.part, ls.i) ? 'tách riêng' : 'liên kết'}`, icon: lucideMenuIcon(lk(ls.part, ls.i) ? Link2Off : Link2), onClick: () => hfRun('link', sec, [[ls.part, ls.i]], !lk(ls.part, ls.i)) }] : []),
      { label: 'Độc lập hoàn toàn (bỏ mọi liên kết)', icon: lucideMenuIcon(Link2Off), onClick: () => hfRun('link', sec, ALL_CELLS, false) },
    ];
    const partCells = part === 'hdr' ? HCELLS : FCELLS, designNowOf = designOf(effHF(secs, sec)[v], part);
    tabs.push({ id: 'hftab', label: 'Đầu trang & Chân trang', keytip: 'JH', contextual: true, autoOpen: true, groups: [
      { id: 'hfg', label: 'Đầu & chân trang', items: [
        big({ id: 'hdrp', label: 'Đầu trang', icon: PanelTop, menu: () => hfGallery('hdr') }),
        big({ id: 'ftrp', label: 'Chân trang', icon: PanelBottom, menu: () => hfGallery('ftr') }),
        big({ id: 'pn2', label: 'Số trang', icon: Hash, menu: pnumMenu }),
      ] },
      { id: 'hflogog', label: 'Ảnh', items: [
        big({ id: 'hflogo', label: 'Ảnh / Logo', tip: 'Chèn ảnh hoặc logo vào ô đang chọn. Định dạng chữ (phông, cỡ, đậm, màu) dùng các nút ở tab Trang đầu; Enter để xuống dòng.', icon: Image, onClick: () => logoInput.current?.click() }),
        ...(hfPic || hfSelShape()?.k === 'pic' ? [stack([sm({ id: 'hfpsz', label: 'Cỡ ảnh', icon: Scaling, tip: 'Đổi chiều cao của ảnh đang chọn, giữ tỉ lệ', menu: () => (hfPic ? hfPicMenu() : hfShapeMenu(hfSel!)).find((m) => m.label === 'Cỡ ảnh')!.sub as MenuItem[] })], [sm({ id: 'hfpfr', label: hfPic ? 'Đặt tự do' : 'Đưa vào dòng', icon: Move, tip: hfPic ? 'Tách ảnh khỏi dòng chữ để kéo tới chỗ bất kỳ trên trang' : 'Đưa ảnh trở lại ô chữ gần nhất', onClick: () => { const m = (hfPic ? hfPicMenu() : hfShapeMenu(hfSel!)).find((x) => /^Đặt tự do|^Đưa vào dòng/.test(x.label ?? '')); m?.onClick?.(); } })], [sm({ id: 'hfpdx', label: 'Xóa ảnh', icon: Trash2, onClick: () => (hfPic ? hfPicDel() : hfDelShape(hfSel!)) })])] : []),
      ] },
      fadeGroup(hfFadeRows, hfPickPct),
      ...hfDesignGroups({
        part, x: designNowOf, accent: pal.c[0], tool: hfTool, pen: hfPen, shape: hfSel ? (hfSel.part === 'hdr' ? effHF(secs, sec)[v].hx : effHF(secs, sec)[v].fx)?.sh?.[hfSel.i] : undefined,
        cell: ls && ls.part === part && ls.i >= HF_CELL ? [Math.floor((ls.i - HF_CELL) / 20), (ls.i - HF_CELL) % 20] : null,
        setTool: (t) => { const a = document.activeElement as HTMLElement | null; if (t !== 'sel' && a?.closest('.hf .slot')) flushSync(() => a.blur()); setHfTool(t); if (t !== 'sel') setHfSel(null); },
        setPen: (d) => setHfPen((o) => ({ ...o, ...d })), edit: (f) => hfRun('design', part, f), apply: (x) => hfRun('design', part, (o: HfDeco) => ({ ...(o.sh ? { sh: o.sh } : {}), ...(o.tb ? { tb: o.tb } : {}), ...(o.cols !== undefined ? { cols: o.cols } : {}), ...x, v: 1 })),
        editShape: (f) => { if (hfSel) hfRun('shapes', hfSel.part, (l: HfShape[]) => { if (l[hfSel.i]) f(l[hfSel.i]); }); }, delShape: () => { if (!hfSel) return; const q = hfSel; setHfSel(null); hfRun('shapes', q.part, (l: HfShape[]) => { l.splice(q.i, 1); }); },
        setCols: (n) => hfRun('cols', part, n), save: () => void saveHfTpl(part), mine: hfTpls.some((t) => t.part === part) ? [{ header: true, label: 'Mẫu của tôi' }, ...hfTpls.filter((t) => t.part === part).map((t) => ({ label: t.name, icon: hfIcon(part, t.st === 'band' ? 'band' : t.st === 'line' ? 'right-rule' : 'three'), onClick: applyHfPreset(part, t.s, t.st, t.x ?? bandDeco(t.st)) }))] : [],
        pickMm: (a, u, val, max, ok) => void askNum(a, u, val, max, ok), color: colorMenu, dist: part === 'hdr' ? setup.hdrDist : setup.ftrDist, setDist: (d) => setHfDist(part === 'hdr' ? 'hdrDist' : 'ftrDist', d),
      }),
      { id: 'hfins', label: 'Chèn', items: [stack([sm({ id: 'fpage', label: 'Số trang tại con trỏ', icon: Hash, onClick: insertField('PAGE') })], [sm({ id: 'fpages', label: 'Tổng số trang', icon: Hash, onClick: insertField('PAGES') })], [sm({ id: 'fdate', label: 'Ngày', icon: CalendarDays, onClick: insertField('DATE') }), sm({ id: 'ftitle', label: 'Tên tài liệu', icon: FileText, onClick: insertField('TITLE') })])] },
      { id: 'hfnav', label: 'Dẫn hướng', items: [
        stack([sm({ id: 'secprev', label: 'Section trước', icon: ChevronUp, disabled: sec === 0, onClick: () => hfRun('goto', -1) })], [sm({ id: 'secnext', label: 'Section sau', icon: ChevronDown, disabled: sec >= lastSec, onClick: () => hfRun('goto', 1) })], [sm({ id: 'seclab', label: `${secName(sec)} (${sec + 1}/${lastSec + 1})`, icon: FileStack, disabled: true })]),
        big({ id: 'hflink', label: 'Liên kết với trước', tip: sec === 0 ? 'Section đầu tiên không có section trước' : `Bật: ${partName} của ${secName(sec)} giống ${secName(sec - 1)} (sửa một nơi, đổi cả hai). Tắt: nội dung riêng. Mũi tên: chọn toàn bộ, chỉ đầu/chân trang hoặc từng ô.`, icon: allOf(partCells) ? Link2 : Link2Off, active: allOf(partCells), disabled: sec === 0, onClick: () => hfRun('link', sec, partCells, !allOf(partCells)), menu: linkMenu }),
      ] },
      { id: 'hfopt', label: 'Tùy chọn', items: [stack(
        [sm({ id: 'dfirst', label: 'Trang đầu khác', tip: `Trang đầu của ${secName(sec)} có đầu/chân trang riêng`, icon: sd.first ? SquareCheck : Square, active: sd.first, onClick: () => hfRun('first', sec) })],
        [sm({ id: 'doe', label: 'Trang chẵn và lẻ khác', tip: 'Áp dụng cho cả tài liệu', icon: setup.diffOddEven ? SquareCheck : Square, active: setup.diffOddEven, onClick: () => hfRun('oe') })],
        [sm({ id: 'vlab', label: `Đang sửa: ${lastSec ? secName(sec) + ' · ' : ''}${v === 'first' ? 'trang đầu' : v === 'even' ? 'trang chẵn' : setup.diffOddEven ? 'trang lẻ' : 'mọi trang'}`, icon: Eye, disabled: true })],
      )] },
      { id: 'hfclose', label: 'Đóng', items: [big({ id: 'hfx', label: 'Đóng', tip: 'Đóng đầu trang và chân trang (Esc)', icon: X, onClick: closeHf })] },
    ] });
  }

  /* ---------- trang ---------- */
  const vAlign = { top: 'flex-start', center: 'center', justify: 'space-between', bottom: 'flex-end' }[setup.coverVAlign];
  const marginsPx = { t: mt, r: mr, b: mb, l: ml };
  const linePx = ((docFont?.size ?? 13) * docLh * lhf * 96) / 72; // chiều cao một dòng chuẩn của tài liệu (px)
  const gridPitch = grid.pitch === 'line' ? linePx : +grid.pitch * MM;
  const lineGrid = grid.on && grid.pitch === 'line' && grid.mode === 'lines';
  /** đường kẻ dưới từng dòng chữ thật của trang k; phần trống còn lại kẻ tiếp theo chiều cao dòng chuẩn */
  const ruleYs = (k: number) => {
    const tk = effTop(k), bk = effBot(k), pt = pageTopOf(k), hk = pgPx(k).h;
    const top = pt + tk, bot = pt + hk - bk;
    const ys = textLines.filter((y) => y > top + 1 && y <= bot + 1).map((y) => y - pt);
    let y = ys.length ? ys[ys.length - 1] : tk;
    for (let i = 0; i < 400 && y + linePx <= hk - bk + 0.5; i++) { y += linePx; ys.push(y); }
    return ys;
  };
  const pageBorderAt = (k: number): PageBorder => {
    const ps = pageSecs[k];
    const b = !ps || ps.b === 'final' ? borders.body : ps.b;
    const first = ps ? ps.first : k === 0;
    if (!b || (b.pages === 'first' && !first) || (b.pages === 'notFirst' && first)) return NO_BORDER;
    return b;
  };
  /** vùng chữ (pt) của trang theo thiết lập chung: khung tự động của hình mờ */
  const wmArea = useMemo(() => ({ w: ((pw - ml - mr) * 72) / 96, h: ((ph - mt - mb) * 72) / 96 }), [pw, ph, ml, mr, mt, mb]);
  const sheetDecor = (cover: boolean, k = 0) => { const g = cover ? basePx : sidePx(k), ml = g.ml, mr = g.mr, mt = g.mt, mb = g.mb, pw = g.w; return (
    <>
      {!cover && lineGrid && <div className="ruled-lines" style={{ left: ml, right: mr }}>{ruleYs(k).map((y, i) => <i key={i} style={{ top: y }} />)}</div>}
      {showArea && <div className="bounds area" style={{ top: cover ? mt : effTop(k), left: ml, right: mr, bottom: cover ? mb : effBot(k) }} />}
      {watermark && <WmLayer w={watermark} area={wmArea} dx={(ml - mr) / 2} dy={(mt - mb) / 2} />}
      {!cover && grid.on && !lineGrid && <div className="ruled" style={{ top: effTop(k), left: ml, right: mr, bottom: effBot(k), backgroundSize: grid.mode === 'grid' ? `${gridPitch}px ${gridPitch}px` : `100% ${gridPitch}px`, backgroundImage: grid.mode === 'grid' ? 'linear-gradient(to bottom, var(--rule) 1px, transparent 1px), linear-gradient(to right, var(--rule) 1px, transparent 1px)' : 'linear-gradient(to top, var(--rule) 1px, transparent 1px)' }} />}
      {showBounds && !cover && <div className="bounds hfb" style={{ top: g.hd, left: ml, right: mr, height: Math.max(0, effTop(k) - g.hd - 6) }} />}
      {showBounds && !cover && <div className="bounds hfb" style={{ bottom: g.fd, left: ml, right: mr, height: Math.max(0, effBot(k) - g.fd - 6) }} />}
      {showCrop && !showBounds && (
        <>
          <i className="crop tl" style={{ top: cover ? mt : effTop(k), left: ml }} /><i className="crop tr" style={{ top: cover ? mt : effTop(k), right: mr }} />
          <i className="crop bl" style={{ bottom: cover ? mb : effBot(k), left: ml }} /><i className="crop br" style={{ bottom: cover ? mb : effBot(k), right: mr }} />
        </>
      )}
    </>
  ); };
  const hfBlock = (k: number, part: 'hdr' | 'ftr') => {
    const sec = secOfPage(k);
    const v = variantOf(k);
    const data = effHF(secs, sec)[v];
    const editing = hfEdit?.k === k && hfEdit.part === part;
    const st = part === 'hdr' ? data.hs : data.fs;
    const linked = sec > 0 ? secs[sec].link[part] : [false, false, false];
    const label = `${part === 'hdr' ? 'Đầu trang' : 'Chân trang'} – ${secName(sec)}${v === 'first' ? ' (trang đầu)' : v === 'even' ? ' (trang chẵn)' : setup.diffOddEven ? ' (trang lẻ)' : ''}`;
    const num = pageLabel(k), x = part === 'hdr' ? data.hx : data.fx, even = mirror && pageNo(k) % 2 === 0, ml = even ? pgPx(k).mr : pgPx(k).ml, mr = even ? pgPx(k).ml : pgPx(k).mr;
    const frame = x?.v ? hfFrame(x, part === 'hdr', ml, mr) : null, pagesS = String(pagesN + (hasCover ? 1 : 0));
    return (
      <div
        className={`hf ${part} st-${st}${frame ? ` st-x cols${x!.cols ?? 3}` : ''}${hfEdit ? ' hf-mode' : ''}${editing ? ' editing' : ''}`}
        style={{ ...(part === 'hdr' ? { top: pgPx(k).hd } : { bottom: pgPx(k).fd }), left: ml, right: mr, ['--bandc' as string]: pal.c[0], ...(frame ? frame.css : hfDecoCss(x, part === 'hdr')) }}
        onClick={(e) => { // bấm vào ảnh trong ô: chọn ảnh (kéo đổi cỡ, đặt tự do, đậm nhạt); bấm chỗ khác: bỏ chọn
          const im = hfEdit && !locked && (e.target as HTMLElement).tagName === 'IMG' ? e.target as HTMLElement : null, sl = im?.closest<HTMLElement>('.slot'), ls = lastSlot.current;
          if (!im || !sl || !ls || ls.el !== sl) { if (hfPic) setHfPic(null); return; }
          const n = Array.from(sl.querySelectorAll('img')).indexOf(im as HTMLImageElement), i = ls.i; sl.blur(); setHfSel(null); setHfPic({ k, part, i, n });
        }}
        onContextMenu={(e) => hfContext(e, k, part)}
        onDoubleClick={(e) => { if (editing) return; hfAt.current = { x: e.clientX, y: e.clientY }; setHfEdit({ k, part }); }}
        title={hfEdit ? undefined : 'Nhấp đúp để sửa ' + (part === 'hdr' ? 'đầu trang' : 'chân trang')}
      >
        {data[part].map((t, i) => (
          <div
            key={i}
            className={'slot s' + i + (hfEdit && linked[i] ? ' linked' : '')}
            contentEditable={!!hfEdit}
            suppressContentEditableWarning
            data-ph={hfEdit ? t18('[Nhập văn bản]') : ''}
            title={hfEdit && linked[i] ? `Ô này đang giống ${secName(sec - 1)}: sửa ở đây là sửa cả ${secName(sec - 1)}. Bỏ "Liên kết với trước" để có nội dung riêng.` : undefined}
            onFocus={(e) => {
              lastSlot.current = { sec, v, part, i, el: e.currentTarget };
              // đang sửa chân trang mà bấm sang ô đầu trang (hoặc sang trang khác): lệnh trên Ribbon theo ô vừa bấm
              if (hfEdit && !editing) setHfEdit({ k, part });
              if (hfSel) setHfSel(null); if (hfPic) setHfPic(null);
              setHfCell(null);
            }}
            onMouseUp={slotCaretFix}
            onKeyDown={(e) => {
              // Ctrl+A trong ô: chọn hết nội dung ô (không chọn cả trang)
              if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'a') { e.preventDefault(); const r = document.createRange(); r.selectNodeContents(e.currentTarget); const sl = getSelection(); sl?.removeAllRanges(); sl?.addRange(r); return; }
              slotCaretFix();
            }}
            onBlur={(e) => saveSlot(sec, v, part, i, e.currentTarget)}
            dangerouslySetInnerHTML={{ __html: slotHtml(t, num, String(pagesN + (hasCover ? 1 : 0)), docTitle) }}
          />
        ))}
        {frame?.dec}
        {/* bảng dựng bằng khối, không bằng <table>: các lệnh bảng của thân văn bản không được đụng vào */}
        {x?.v && x.tb && (() => { const tb = faded(x).tb!, S = tb.ws.reduce((a, b) => a + b, 0) || 1, b = tb.ln, bw = Math.max(1, Math.round((b.w * 96) / 72)) * (b.s === 'double' ? 3 : 1), css = b.s === 'none' ? undefined : `${bw}px ${b.s === 'double' ? 'double' : b.s === 'dash' ? 'dashed' : b.s === 'dot' ? 'dotted' : 'solid'} ${b.c}`; return (
          <div className="hf-tb">{tb.t.map((row, r) => <div key={r} className="hf-tr">{row.map((q: HfCell, c) => { const id = HF_CELL + r * 20 + c; return (
            <div key={c} className={'hf-td' + (hfEdit && hfCell === `${part}${id}` ? ' cur' : '')} style={{ width: `${(tb.ws[c] / S) * 100}%`, border: css, background: q.f, color: q.f ? inkOn(q.f) : undefined, textAlign: q.a === 'c' ? 'center' : q.a === 'r' ? 'right' : 'left' }} onMouseDown={(e) => { const s = e.currentTarget.querySelector<HTMLElement>('.slot'); if (hfEdit && s && e.target !== s && !s.contains(e.target as Node)) { e.preventDefault(); s.focus({ preventScroll: true }); } }}>
              {q.d ? <svg className="hf-dg" aria-hidden="true">{q.d & 1 ? <line x1="0" y1="0" x2="100%" y2="100%" stroke={b.c} strokeWidth={Math.max(1, (b.w * 96) / 72)} /> : null}{q.d & 2 ? <line x1="0" y1="100%" x2="100%" y2="0" stroke={b.c} strokeWidth={Math.max(1, (b.w * 96) / 72)} /> : null}</svg> : null}
              <div className="slot cell" contentEditable={!!hfEdit} suppressContentEditableWarning onFocus={(e) => { lastSlot.current = { sec, v, part, i: id, el: e.currentTarget }; if (hfEdit && !editing) setHfEdit({ k, part }); if (hfSel) setHfSel(null); if (hfPic) setHfPic(null); setHfCell(part + id); }} onMouseUp={slotCaretFix}
                onKeyDown={(e) => {
                  if (e.key === 'Tab') { e.preventDefault(); const l = Array.from(e.currentTarget.closest('.hf-tb')!.querySelectorAll<HTMLElement>('.slot')); l[(l.indexOf(e.currentTarget) + (e.shiftKey ? l.length - 1 : 1)) % l.length].focus(); return; }
                  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'a') { e.preventDefault(); getSelection()?.selectAllChildren(e.currentTarget); return; }
                  slotCaretFix();
                }}
                onBlur={(e) => saveSlot(sec, v, part, id, e.currentTarget)} dangerouslySetInnerHTML={{ __html: slotHtml(q.t, num, pagesS, docTitle) }} />
            </div>); })}</div>)}</div>); })()}
        {hfEdit && <span className="hf-tag">{label}</span>}
        {hfEdit && linked.some(Boolean) && <span className="hf-tag link">{linked.every(Boolean) ? 'Giống phần trước' : 'Giống phần trước (một số ô)'}</span>}
      </div>
    );
  };
  /** Hình vẽ của đầu và chân trang trên trang k; back: hình nằm sau chữ (vẽ ở lớp giấy) */
  const hfShapesAt = (k: number, back: boolean) => { const h = effHF(secs, secOfPage(k))[variantOf(k)]; return h.hx?.sh || h.fx?.sh ? <><HfShapes list={h.hx?.sh} part="hdr" back={back} /><HfShapes list={h.fx?.sh} part="ftr" back={back} /></> : null; };
  const hfDrawAt = (k: number) => {
    const h = effHF(secs, secOfPage(k))[variantOf(k)];
    return <HfDrawLayer k={k} w={pgPx(k).w} h={pgPx(k).h} lists={{ hdr: h.hx?.sh ?? NO_SH, ftr: h.fx?.sh ?? NO_SH }} band={{ hdr: h.hs === 'band', ftr: h.fs === 'band' }} part={hfEdit!.part} tool={hfTool} pen={hfPen} sel={hfSel} onTool={setHfTool}
      onSel={(s) => { setHfSel(s); if (s) setHfPic(null); if (s && s.part !== hfEdit!.part) setHfEdit({ k, part: s.part }); }} onEdit={(part, f) => hfRun('shapes', part, f)} onMenu={(e, s) => setCtx({ x: e.clientX, y: e.clientY, items: hfShapeMenu(s) })} />;
  };
  /** Số trang ở vị trí tùy chỉnh trên trang k (đo từ mép giấy) */
  const pnPosEl = (k: number) => {
    const p = setup.pnPos!;
    const side = pnPosSide(p, pageNo(k));
    const fpx = ((p.size ?? 11) * 96) / 72;
    const html = slotHtml(p.tpl, pageLabel(k), String(pagesN + (hasCover ? 1 : 0)), docTitle);
    const st: React.CSSProperties = { fontSize: fpx, fontFamily: 'var(--hfont, inherit)' };
    if (p.zone === 'side') {
      const x = p.side * MM + fpx * 0.65;
      Object.assign(st, { top: pgPx(k).h / 2, left: side === 'left' ? x : pgPx(k).w - x, transform: `translate(-50%, -50%) rotate(${side === 'left' ? 90 : -90}deg)` });
    } else {
      Object.assign(st, p.zone === 'hdr' ? { top: p.edge * MM } : { bottom: p.edge * MM });
      if (side === 'center') Object.assign(st, { left: 0, right: 0, textAlign: 'center' });
      else Object.assign(st, side === 'left' ? { left: p.side * MM } : { right: p.side * MM });
    }
    return <span className={'pn-pos' + (p.zone === 'side' ? ' side' : '')} style={st} title="Số trang vị trí tùy chỉnh – nhấp đúp để sửa" onDoubleClick={() => setDialog('pnpos')} dangerouslySetInnerHTML={{ __html: html }} />;
  };
  /** Vùng chú thích ở chân trang k: vạch ngăn + các chú thích của trang, sát trên lề dưới (chia trang đã chừa chỗ) */
  useLayoutEffect(() => { const d = flowRef.current?.closest('.doc'); if (d && fnPages.length) justifyNotes(d); }, [fnPages, footnotes, zoom]);
  const fnByPage = useMemo(() => new Map(fnPages.map((x) => [x.pg, x.items] as const)), [fnPages]);
  const fnArea = (k: number, items: { i: number; label: string }[]) => (
    <div className="fn-area" style={{ bottom: effM.b[k] ?? pgPx(k).mb, ...(mirror && pageNo(k) % 2 === 0 ? { left: pgPx(k).mr, right: pgPx(k).ml } : { left: pgPx(k).ml, right: pgPx(k).mr }), ['--fnsz' as string]: (fnOpts?.size ?? 10) + 'pt' }}>
      <div className="fn-sep" style={{ height: fnSepPx }} />
      {items.map((it) => (
        <div key={it.i + '|' + it.label + '|' + (footnotes[it.i] ?? '')} className="fn-note" data-i={it.i} contentEditable suppressContentEditableWarning spellCheck={false} title="Chú thích cuối trang – bấm để sửa"
          onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Enter') { e.preventDefault(); e.currentTarget.blur(); } else if (e.key === 'Escape') e.currentTarget.blur(); }}
          onBlur={(e) => { const c = e.currentTarget.cloneNode(true) as HTMLElement; const no = c.querySelector('sup'), par = !!no?.dataset.par; no?.remove(); const tx = (c.textContent ?? '').replace(/\u200b/g, ''), t = par ? '()' + tx : tx.replace(/^[ \u00a0]/, ''); if (t !== (footnotes[it.i] ?? '')) setFootnotes((f) => f.map((x, j) => (j === it.i ? t : x))); }}
          dangerouslySetInnerHTML={{ __html: fnNoteHtml(it.label, footnotes[it.i] ?? '').replace(/^<div class="fn-note">|<\/div>$/g, '') }} />
      ))}
    </div>
  );
  /* lớp giấy (nền, lưới, viền) và lớp đầu/chân trang của từng trang: chỉ dựng lại khi dữ liệu trang đổi – gõ phím trên tài liệu
     vài trăm trang không vẽ lại cả trăm trang (deps = mọi dữ liệu các hàm bên dưới đọc; secs gồm hf, brkData, setup) */
  const pageLayers = useMemo(() => ({
    sheets: paged ? Array.from({ length: pagesN }, (_, k) => (
      <div key={'s' + k} data-hk={k} className="sheet" style={{ top: pageTopOf(k), ...(mixed ? { left: pageX(k) } : {}), width: pgPx(k).w, height: pgPx(k).h, background: pageColor ?? '#ffffff' }}>
        {sheetDecor(false, k)}
        {hfShapesAt(k, true)}
      </div>
    )) : null,
    overlays: paged ? Array.from({ length: pagesN }, (_, k) => (
      <div key={'o' + k} data-hk={k} className="sheet-ov" style={{ top: pageTopOf(k), ...(mixed ? { left: pageX(k) } : {}), width: pgPx(k).w, height: pgPx(k).h }}>
        <PageFrame b={pageBorderAt(k)} margins={mixed ? { t: pgPx(k).mt, r: pgPx(k).mr, b: pgPx(k).mb, l: pgPx(k).ml } : marginsPx} />
        {hfBlock(k, 'hdr')}
        {hfBlock(k, 'ftr')}
        {hfShapesAt(k, false)}
        {fnByPage.get(k) && fnArea(k, fnByPage.get(k)!)}
        {setup.pnPos && pnPosEl(k)}
        {hfEdit?.k === k && hfDrawAt(k)}
        {hfPic?.k === k && hfEdit && <HfPicBox host={scrollEl} key={`${hfPic.part}${hfPic.i}-${hfPic.n}`} sel={hfPic} w={pgPx(k).w} find={(b) => hfPicEl(b, hfPic, hfTbCols(hfPic.part), HF_CELL)} onSize={(h) => hfPicEdit((im) => { im.style.height = h + 'px'; })} onFree={hfPicFree} onDel={hfPicDel} onClose={() => setHfPic(null)} onMenu={(e) => { e.preventDefault(); e.stopPropagation(); setCtx({ x: e.clientX, y: e.clientY, items: hfPicMenu() }); }} />}
        <span className="sec-tag">{secName(secOfPage(k))} · Trang {pageLabel(k)}</span>
      </div>
    )) : null,
  }), [paged, pagesN, PITCH, pw, ph, pageColor, wmArea, mt, mb, ml, mr, effM, textLines, linePx, grid, showBounds, bounds, watermark, showCrop, setup, secs, hf, brkData, pageSecs, pnums, lastSec, hfEdit, hfTool, hfPen, hfSel, hfPic, hfCell, pal, mirror, docTitle, borders, hasCover, PG, mixed, W_ALL, fnByPage, footnotes, fnOpts, fnSepPx]); // eslint-disable-line react-hooks/exhaustive-deps
  /* W32: khung bọc .doc mang kích thước đã thu phóng (transform không đổi chỗ chiếm trong khung cuộn) */
  const docRef = useRef<HTMLDivElement | null>(null);
  /* tay nắm ⋮⋮ kéo ngang đổi cấp mục danh sách (chuột và ngón tay) */
  const gripLevelRef = useRef<(d: 1 | -1) => void>(() => undefined);
  gripLevelRef.current = (d) => { refresh(); indentPara(d); };
  useEffect(() => installListGrip({ root: () => docRef.current, level: (d) => gripLevelRef.current(d) }), []);
  const [docBox, setDocBox] = useState({ w: 0, h: 0 });
  const [scW, setScW] = useState(0);
  const [scH, setScH] = useState(0);
  const docMinW = scW ? scW / (zoom / 100) : undefined;
  useLayoutEffect(() => {
    const d = docRef.current, sc = scrollEl; if (!d || !sc) return;
    const m = () => { setDocBox((o) => (o.w === d.offsetWidth && o.h === d.offsetHeight ? o : { w: d.offsetWidth, h: d.offsetHeight })); setScW(sc.clientWidth); setScH(sc.clientHeight); };
    m();
    const ro = new ResizeObserver(m); ro.observe(d); ro.observe(sc);
    return () => ro.disconnect();
  }, [scrollEl, zoom]);
  const docClass = `doc view-${view} markup-${markup}${tblGrid ? ' tbl-lines' : ''}${showMarks ? ' show-marks' : ''}${!showInsDel ? ' hide-insdel' : ''}${!showFmtMarks ? ' hide-fmt' : ''}${!showCmtMarks ? ' hide-cmt' : ''}${setup.hyphen ? ' hyph' : ''}${hfEdit ? ' hf-editing' : ''}${headNum ? ' hnum' : ''}${showPara ? ' show-bounds' : ''}${painter ? ' painting' : ''}`;
  // Cờ bật luật co khoảng trắng dòng căn đều của Word 2013+ (chế độ tương thích 15) – mức co từng dòng do layout.ts fixJustify tính
  const jws = useMemo(() => (compat < 15 ? '' : '-0.125ch'), [compat]);
  /* Chế độ đọc: hai cột rộng bằng vùng chữ của trang (hẹp hơn khi cửa sổ nhỏ); bảng giữ nguyên bố cục của trang in, thu nhỏ đều cho vừa cột
     (--rz) nên không tràn sang cột bên và chữ trong ô không ngắt khác đi */
  const read = (() => {
    const tw = pw - ml - mr, avail = Math.max(280, Math.round((scW || 900) / (zoom / 100)) - 40), n = avail >= 2 * 420 + 48 ? 2 : 1;
    const col = Math.floor(Math.min(tw, (avail - (n - 1) * 48) / n));
    const vw = Math.max(320, (scW || 900) / (zoom / 100)), gap = n === 2 ? (vw - 2 * col) / 2 : vw - col; // bước lật = đúng bề rộng màn: cột của màn bên không ló ra mép
    return { W: n * col + (n - 1) * gap, col, gap, z: Math.min(1, col / tw) };
  })();
  const [readWide, setReadWide] = useState('');
  useLayoutEffect(() => {
    const ed = bodyRef.current; if (view !== 'read' || !ed) { setReadWide(''); return; }
    // bảng rộng hơn vùng chữ (trang ngang xen trong tài liệu): mỗi bảng một mức thu riêng
    const k = zoom / 100; let css = '';
    Array.from(ed.children).filter((e) => e.tagName === 'TABLE').forEach((t, i) => {
      const z = parseFloat(getComputedStyle(t).zoom) || 1, w = t.getBoundingClientRect().width / k / z;
      if (w * read.z > read.col + 9) css += `.view-read .body-ed > table:nth-of-type(${i + 1}){zoom:${(read.col / w).toFixed(4)}}`;
    });
    setReadWide(css);
  }, [view, read.col, read.z, zoom, loading]); // eslint-disable-line react-hooks/exhaustive-deps
  // cỡ cột, mức thu bảng đã có hiệu lực: đặt lại hình nổi theo cột chứa đoạn neo
  useEffect(() => {
    if (view !== 'read' || !docActive) return;
    const id = requestAnimationFrame(() => { const ed = bodyRef.current, flow = flowRef.current; if (ed && flow) placeShapes(ed, sgeoOf(flow, 0, false)); });
    return () => cancelAnimationFrame(id);
  }, [view, readWide, read.col, read.gap, scH, zoom, loading, docActive]); // eslint-disable-line react-hooks/exhaustive-deps
  const docVars = {
    // biến đổi theo mức thu phóng chỉ đặt ở chế độ dùng tới: đổi một biến trên .doc là trình duyệt tính lại kiểu của cả tài liệu (Mac: 1 giây mỗi nấc ở tệp 176 trang)
    ...(view === 'read' ? { '--readw': read.W + 'px', '--readc': read.col + 'px', '--readg': read.gap.toFixed(3) + 'px', '--rz': read.z.toFixed(4),
      '--readh': Math.max(280, Math.round((scH || 800) / (zoom / 100)) - 96) + 'px' } : {}),
    ...(jws ? { '--jws': jws } : {}),
    ...(jws && feLay ? { '--jfe': '1' } : {}),
    '--dtab': (defTab / 15).toFixed(3) + 'px',
    /* Bố cục web: trang rộng theo khung nhìn; Chế độ đọc: trang cao ít nhất bằng khung nhìn (như Word) – tính bằng px theo mức thu phóng
       vì .doc phóng bằng transform và co theo nội dung (phần trăm bề rộng ra 0) */
    ...(view === 'web' ? { '--webw': Math.max(280, Math.round((scW || 900) / (zoom / 100)) - 40) + 'px' } : {}),
    /* W32: thu phóng = phóng to như ảnh (transform), bố cục luôn tính ở 100% – ngắt dòng, ngắt trang, bảng không đổi theo mức thu phóng
       như Word (CSS zoom tính lại cỡ chữ theo từng mức nên chữ nhảy dòng, trang lệch tệp gốc) */
    ...(zoom !== 100 || HI_ZOOM > 1 ? { transform: `scale(${zoom / 100 / HI_ZOOM})`, transformOrigin: '0 0', width: 'max-content', minWidth: docMinW } : {}),
    // Mac: dàn trang ở cỡ gấp nhiều lần rồi thu lại (HI_ZOOM); --hz, --hzt cho trang in và ảnh thu nhỏ dùng đúng cách đó
    ...(HI_ZOOM > 1 ? { zoom: HI_ZOOM, '--hz': String(HI_ZOOM), '--hzt': `scale(${1 / HI_ZOOM})` } : {}),
    '--a1': pal.c[0], '--a2': pal.c[1], '--a3': pal.c[2], '--hfont': `'${fp.head}'`, '--bfont': `'${fp.body}'`,
    ...(fontVMetrics(docFont?.family ?? fp.body) ? vmetricVars(fontVMetrics(docFont?.family ?? fp.body)!) : {}),
    '--lhf': String(lhf), '--pb': (paraDef ? paraDef.before : sp.before) + 'pt', '--pa': (paraDef ? paraDef.after : sp.after) + 'pt', '--lh': String(docLh),
    ...(paraDef ? { '--ti': paraDef.special === 'first' ? paraDef.by + 'cm' : '0', '--palign': paraDef.align } : {}),
    ...(docFont ? { '--bfont': `'${docFont.family}'`, '--bsize': docFont.size + 'pt', ...(docFont.kern ? { '--kern': 'normal' } : {}) } : {}),
    ...(hfWord && docFont ? { '--hfsz': (typeof hfWord === 'number' ? hfWord : docFont.size) + 'pt', '--hfc': '#000' } : {}),
  } as React.CSSProperties;
  const hiddenAuthorCss = hiddenAuthors.map((a) => `.doc ins.tc[data-author="${a}"]{color:inherit;text-decoration:none;border:0}.doc del.tc[data-author="${a}"]{display:none}.doc mark.cmt[data-author="${a}"]{background:none;border:0}.doc .fc[data-author="${a}"]{background:none}.doc [data-pfa="${a}"]{box-shadow:none}`).join('');

  const docPages = (
    <div className="doc-zoom" style={zoom !== 100 || HI_ZOOM > 1 ? { width: docBox.w * zoom / 100, height: docBox.h * zoom / 100 } : undefined}>
    <div className={docClass + (mirN > 1 ? ' has-mir' : '')} style={docVars} ref={docRef}>
      {/* luật CSS có hiệu lực toàn trang: tài liệu ở thẻ khác đang mở có kiểu trùng tên thì không được dính sang nhau */}
      {hiZoomCss && <style>{hiZoomCss + '\n' + colZoomCss() + '\n' + lhZoomCss()}</style>}
      {hiddenAuthorCss && <style media={docActive ? 'all' : 'not all'}>{scoped(hiddenAuthorCss)}</style>}
      {readWide && <style media={docActive ? 'all' : 'not all'}>{scoped(readWide)}</style>}
      <style media={docActive ? 'all' : 'not all'}>{docCssIn}</style>
      {mirN > 1 && <div className="mp-mirror" ref={mirRef} onMouseDown={(e) => e.preventDefault()} onClick={onMirrorClick} title="Bấm vào trang để soạn thảo tại chỗ đó"
        style={{ width: Math.max(W_ALL, mirW), columnGap: MPG, rowGap: GAP }} />}
      <div className={'mp-wrap' + (mpCols > 1 ? ' on' : '') + (mirN > 1 ? ' mirrored' : '')} ref={mpRef} style={mpCols > 1 ? { width: mpCols * W_ALL + (mpCols - 1) * MPG, ['--mp-n' as string]: mpCols, ['--mp-g' as string]: MPG + 'px', ['--mp-h' as string]: (mixed ? PG.top(1) : PITCH) + 'px', ['--mp-cg' as string]: (mixed ? PG.top(1) : PITCH) - ph + 'px' } : undefined}>
      {/* trang bìa nằm TRONG lưới nhiều trang: là ô đầu tiên của hàng đầu như Word (trước đây đứng riêng một hàng ở giữa) */}
      {view !== 'web' && view !== 'outline' && view !== 'draft' && hasCover && (
        <section className="page cover" style={{ width: pw, height: view === 'read' ? undefined : ph, padding: `${mt}px ${mr}px ${mb}px ${ml}px`, background: pageColor ?? '#ffffff', justifyContent: vAlign }}>
          {view === 'print' && sheetDecor(true)}
          <Editable html={sample ? INITIAL_COVER : '<p><br></p>'} className="ed cover-ed" innerRef={setCoverEl} label="Trang bìa" />
          {view === 'print' && <PageFrame b={borders.cover} margins={marginsPx} />}
          <div className="sec-tag">Section 1 · Trang bìa · căn dọc: {{ top: 'trên', center: 'giữa', justify: 'đều', bottom: 'dưới' }[setup.coverVAlign]}</div>
        </section>
      )}
      <section
        className={'body-sec' + (paged ? ' paged' : ' page flat')}
        style={paged ? { width: W_ALL, height: mixed ? PG.top(pagesN - 1) + pgPx(pagesN - 1).h : pagesN * PITCH - GAP } : { width: view === 'web' || view === 'draft' ? undefined : pw, padding: view === 'web' || view === 'draft' ? undefined : `${mt}px ${mr}px ${mb}px ${ml}px`, background: pageColor ?? '#ffffff' }}
      >
        {pageLayers.sheets}
        <div className={'body-flow page-text' + (mm.hl ? ' mf-hl' : '')} ref={flowRef} onMouseDown={(e) => { paperDown.current = e.button === 0 && e.target === e.currentTarget ? e.nativeEvent : null; }} onClick={onPaperClick} style={paged ? { padding: `${edTop}px ${W_ALL - X_BASE - pw + mr + 0.03}px ${mb}px ${X_BASE + ml}px` } : undefined}>{/* + 0,03 px: dòng vừa khít mép phải thì Word xuống dòng (như lề ô bảng, docx-read) */}
          <Editable html={sample ? INITIAL_BODY : '<p><br></p>'} className="ed body-ed" innerRef={(el) => (bodyRef.current = el)} label="Nội dung tài liệu" />
          {footnotes.length > 0 && !paged && (
            <div className="footnotes">
              {footnotes.map((f, i) => <div key={i} contentEditable suppressContentEditableWarning><sup>{i + 1}</sup> {f}</div>)}
            </div>
          )}
        </div>
        {pageLayers.overlays}
        {paged && cmtIcons.length > 0 && (
          <div className="cmt-icons">
            {cmtIcons.map((ic) => (
              <button key={ic.cid} className="cmt-ic" style={{ top: ic.y, left: pw - mr + 12 }} title="Nhận xét – bấm để xem" onClick={() => { setShowComments(true); setCmtPick(null); focusRev(revs.find((r) => r.el.dataset.cid === ic.cid)); }}>
                <MessageSquareText size={15} />
              </button>
            ))}
          </div>
        )}
        {paged && lineNos.length > 0 && (
          <div className="ln-layer">
            {lineNos.map((l, i) => <span key={i} style={{ top: l.y - 15, left: ml - 34 }}>{l.n}</span>)}
          </div>
        )}
      </section>
      </div>
    </div>
    </div>
  );

  /* Thước như Word: số đo tính từ lề trái; con trỏ Thụt dòng đầu (tam giác trên), Thụt treo (tam giác dưới), Thụt lề trái (ô vuông:
     dời cả đoạn), Thụt lề phải; kéo để chỉnh nhanh đoạn đang chọn (bước 0,25 cm, giữ Alt để chỉnh mịn), nhấp đúp mở hộp Đoạn văn;
     kéo ranh giới vùng xám để đổi lề trang. */
  const rulerDrag = (e: React.MouseEvent, kind: 'first' | 'hang' | 'left' | 'right' | 'ml' | 'mr') => {
    if (e.button !== 0) return;
    e.preventDefault(); e.stopPropagation();
    const z = zoom / 100, x0 = e.clientX;
    const gy = (e.currentTarget as HTMLElement).closest('.ruler')?.getBoundingClientRect().bottom ?? 0;
    const LABEL = { first: 'Thụt dòng đầu', hang: 'Thụt treo', left: 'Thụt lề trái', right: 'Thụt lề phải', ml: 'Lề trái', mr: 'Lề phải' }[kind];
    const fmtCm = (px: number) => `${(Math.round((px / MM / 10) * 100) / 100).toLocaleString('vi-VN')} cm`;
    if (kind === 'ml' || kind === 'mr') {
      // lề của section chứa con trỏ (tài liệu một section: cả tài liệu) – như Word
      const g0 = curGeo();
      const side = (kind === 'ml') !== !!rul?.even ? 'l' : 'r'; // trang chẵn của lề đối xứng: cạnh trái là lề ngoài
      const m0 = g0.m[side];
      const wMm = pageSize({ ...setup, ...g0 })[0];
      let v = m0;
      const mm = (ev: MouseEvent) => {
        const d = (ev.clientX - x0) / z / MM;
        v = Math.max(0, Math.min(wMm / 2 - 10, Math.round((kind === 'ml' ? m0 + d : m0 - d) * (ev.altKey ? 10 : 2)) / (ev.altKey ? 10 : 2)));
        setRulDrag({ x: ev.clientX, y: gy, label: `${LABEL}: ${(v / 10).toLocaleString('vi-VN')} cm` });
      };
      const up = () => {
        window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up); setRulDrag(null);
        if (v !== m0) geoCmd((g) => ({ ...g, m: { ...g.m, [side]: v } }))();
      };
      window.addEventListener('mousemove', mm); window.addEventListener('mouseup', up);
      return;
    }
    const r0 = rul; const blocks = selBlocks();
    if (!r0 || !blocks.length) return;
    const orig = blocks.map((b) => { const om = ownMargins(b); return { b, st: b.getAttribute('style'), ml: om.l, ti: parseFloat(getComputedStyle(b).textIndent) || 0, mr: om.r }; });
    const cm = (px: number) => +(px / MM / 10).toFixed(3) + 'cm';
    const step = 0.25 * 10 * MM; // 0,25 cm
    const snap = (x: number, fine: boolean) => (fine ? Math.round(x * 4) / 4 : r0.cl + Math.round((x - r0.cl) / step) * step);
    let moved = false;
    const mm = (ev: MouseEvent) => {
      const dx = (ev.clientX - x0) / z;
      if (!moved && Math.abs(dx) < 1) return;
      moved = true;
      const fine = ev.altKey;
      // vị trí mới của con trỏ đang kéo (theo thước), giới hạn trong vùng chứa
      const lim = (x: number) => Math.max(r0.cl - 40 * MM, Math.min(r0.cr - 2 * MM, x));
      let dl = 0, dt = 0, dr = 0, show = 0;
      if (kind === 'first') { const x = lim(snap(r0.first + dx, fine)); dt = x - r0.first; show = x - r0.cl; }
      else if (kind === 'hang') { const x = lim(snap(r0.left + dx, fine)); dl = x - r0.left; dt = -dl; show = x - r0.cl; }
      else if (kind === 'left') { const x = lim(snap(r0.left + dx, fine)); dl = x - r0.left; show = x - r0.cl; }
      else { // lề phải tính từ mép phải vùng chứa (bước 0,25 cm theo mép phải)
        const raw = r0.right + dx; const x0r = fine ? Math.round(raw * 4) / 4 : r0.cr - Math.round((r0.cr - raw) / step) * step;
        const x = Math.max(r0.left + 10 * MM, Math.min(r0.cr + 40 * MM, x0r)); dr = r0.right - x; show = r0.cr - x;
      }
      orig.forEach((o) => {
        const ti = o.ti + dt;
        if (dl || kind === 'left' || kind === 'hang') { o.b.style.marginLeft = cm(o.ml + dl); if (!borderOut(o.b, 'left')) o.b.style.paddingLeft = ''; if (o.b.dataset.sx !== undefined) o.b.style.setProperty('--oml', o.b.style.marginLeft); }
        if (kind !== 'right' && kind !== 'left') { o.b.style.textIndent = Math.abs(ti) < 0.5 ? '' : cm(ti); setHang(o.b, ti < -0.5 ? +(-ti / MM / 10).toFixed(3) : ti > 0.5 ? 0 : undefined); }
        if (kind === 'right') { o.b.style.marginRight = cm(o.mr + dr); if (o.b.dataset.sx !== undefined) o.b.style.setProperty('--omr', o.b.style.marginRight); }
      });
      setRulDrag({ x: ev.clientX, y: gy, label: `${LABEL}: ${fmtCm(show)}` });
      const s = window.getSelection(); const a = s?.anchorNode;
      const el = (a?.nodeType === 1 ? a : a?.parentElement) as HTMLElement | null;
      if (el) { const nr = rulerOf(el); if (nr) setRul(nr); }
    };
    const up = () => {
      window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up); setRulDrag(null);
      if (moved) afterChange();
    };
    window.addEventListener('mousemove', mm); window.addEventListener('mouseup', up);
  };
  /** kéo con trỏ cột bảng trên thước: cột bên trái vạch rộng hay hẹp đi, các cột khác giữ nguyên, cả bảng rộng hẹp theo (L42-01; i = 0: cạnh trái bảng, cuối: cạnh phải; được tràn ra ngoài lề như Word) */
  const tcolDrag = (e: React.MouseEvent, i: number) => {
    if (e.button !== 0) return;
    e.preventDefault(); e.stopPropagation();
    const a = window.getSelection()?.anchorNode;
    const el = (a?.nodeType === 1 ? a : a?.parentElement) as HTMLElement | null;
    const t = el?.closest('td,th')?.closest<HTMLTableElement>('table');
    if (!el || !t) return;
    const gy = (e.currentTarget as HTMLElement).closest('.ruler')?.getBoundingClientRect().bottom ?? 0;
    const cm = (px: number) => `${(Math.round((px / MM / 10) * 100) / 100).toLocaleString('vi-VN')} cm`;
    beginColDrag(t, i, e.clientX, zoom / 100, {
      shift: true, // trên thước: cột bên trái vạch giãn ra, cả bảng rộng theo (kéo đường kẻ trong bảng mới là chia lại giữa hai cột)
      onMove: (d) => {
        const k = i === 0 ? 0 : i - 1, lv = liveEl(el);
        setRulDrag({ x: d.xs?.[i] ?? colEdges(liveOf(t), lv.closest('tr'))[i] ?? e.clientX, y: gy, label: `Cột ${k + 1}: ${cm(d.widths[k])} · Bảng: ${cm(d.widths.reduce((x, y) => x + y, 0))}` });
        const nt = rulerTable(lv); if (nt) setRulT(nt);
        const nr = rulerOf(lv); if (nr) setRul(nr);
      },
      onEnd: (ch) => { setRulDrag(null); if (ch) afterChange(); },
    });
  };
  const RM = (kind: 'first' | 'hang' | 'left' | 'right', x: number, tip: string) => (
    <i className={'rm rm-' + kind} style={{ left: x * zoom / 100 }} title={tip} onMouseDown={(e) => rulerDrag(e, kind)} onDoubleClick={() => setDialog('para')}>
      <svg viewBox="0 0 10 9" preserveAspectRatio="none" aria-hidden="true"><path d={kind === 'first' ? 'M0.5,0.5 H9.5 V3.5 L5,8.5 L0.5,3.5 Z' : kind === 'left' ? 'M0.5,0.5 H9.5 V8.5 H0.5 Z' : 'M5,0.5 L9.5,5.5 V8.5 H0.5 V5.5 Z'} /></svg>
    </i>
  );
  // thước theo khổ trang chứa con trỏ (trang ngang xen trang dọc: bề rộng, lề của trang đó)
  // chưa đặt con trỏ: theo trang đầu, không theo khổ chung (khổ của section cuối có thể là trang ngang)
  const rg0 = rul ? null : mixed || mirror ? sidePx(0) : null;
  const rw = rul?.w ?? rg0?.w ?? pw, rml = rul?.ml ?? rg0?.ml ?? ml, rmr = rul?.mr ?? rg0?.mr ?? mr;
  // như Word: thu phóng chỉ giãn khoảng cách vạch/số đo, thước giữ nguyên chiều cao và cỡ chữ (không dùng CSS zoom)
  const rz = zoom / 100;
  // thanh thước rộng bằng khung tài liệu đã phóng: khung (trang ngang rộng hơn, nhiều trang) lớn hơn màn hình thì thước vẫn thẳng tâm với trang
  const rulW = Math.max(mpCols * W_ALL + (mpCols - 1) * MPG, docBox.w) * rz;
  const ruler = showRuler && view === 'print' && (
    <div className="ruler sticky" style={{ minWidth: `max(100%, ${rulW}px)` }}>
      <div className="ruler-in" style={mpCols > 1 ? { width: rw * rz, position: 'relative', left: (Math.min(rulCol, mpCols - 1) - (mpCols - 1) / 2) * (W_ALL + MPG) * rz } : { width: rw * rz }}>
        <div className="ruler-margin" style={{ width: rml * rz }}><b className="rm-edge" title="Lề trái – kéo để đổi" onMouseDown={(e) => rulerDrag(e, 'ml')} onDoubleClick={() => setDialog('setup')} /></div>
        {rul && rul.cl > rml + 1 && <div className="ruler-cell" style={{ left: rml * rz, width: (rul.cl - rml) * rz }} />}
        {rul && rul.cr < rw - rmr - 1 && <div className="ruler-cell" style={{ left: rul.cr * rz, width: (rw - rmr - rul.cr) * rz }} />}
        {/* số đo tính từ lề trái (hoặc mép trái ô bảng) như Word: bên trái lề đếm ngược */}
        {(() => {
          const z0 = rul?.cl ?? rml, out: JSX.Element[] = [];
          for (let i = -Math.floor(z0 / (10 * MM)); z0 + i * 10 * MM <= rw; i++) {
            const x = z0 + i * 10 * MM;
            if (i && (x * rz < 8 || (rw - x) * rz < 8)) continue; // số ngay mép trang chìa nửa chữ ra ngoài thước
            out.push(i ? <span key={i} style={{ left: x * rz }}>{Math.abs(i)}</span> : <span key={i} className="rz" style={{ left: x * rz }} />);
            if (x + 5 * MM < rw) out.push(<em key={'h' + i} style={{ left: (x + 5 * MM) * rz }} />);
          }
          return out;
        })()}
        <div className="ruler-margin r" style={{ width: rmr * rz }}><b className="rm-edge" title="Lề phải – kéo để đổi" onMouseDown={(e) => rulerDrag(e, 'mr')} onDoubleClick={() => setDialog('setup')} /></div>
        {rulT && rulT.map((x, i) => (
          <i key={'tc' + i} className={'rm-tcol' + (i === 0 || i === rulT.length - 1 ? ' edge' : '')} style={{ left: x * rz }} title={i === 0 ? 'Cạnh trái bảng – kéo để đổi (được kéo ra ngoài lề)' : i === rulT.length - 1 ? 'Cạnh phải bảng – kéo để đổi (được kéo ra ngoài lề)' : 'Kéo để đổi độ rộng cột bên trái, cả bảng rộng hoặc hẹp theo'} onMouseDown={(e) => tcolDrag(e, i)} />
        ))}
        {rul && RM('first', rul.first, 'Thụt dòng đầu')}
        {rul && RM('hang', rul.left, 'Thụt treo')}
        {rul && RM('left', rul.left, 'Thụt lề trái')}
        {rul && RM('right', rul.right, 'Thụt lề phải')}
      </div>
      {rulDrag && createPortal(<div className="rul-guide" style={{ left: rulDrag.x, top: rulDrag.y }}><span>{rulDrag.label}</span></div>, document.body)}
    </div>
  );

  /* ---------- ngăn Dẫn hướng: làm việc với đề mục như Word (thu gọn, kéo dời cả mục, chuột phải) ---------- */
  const headEls = () => Array.from(bodyRef.current?.querySelectorAll<HTMLElement>(HEAD_QUERY) ?? []);
  /** Đề mục và toàn bộ nội dung của nó (tới đề mục cùng cấp hoặc cao hơn) – chỉ đề mục đứng trực tiếp trong thân văn bản */
  const headSection = (h: HTMLElement): HTMLElement[] | null => {
    const root = bodyRef.current;
    if (!root || h.parentElement !== root) return null;
    const lv = headLevelOf(h), out = [h];
    for (let n = h.nextElementSibling as HTMLElement | null; n; n = n.nextElementSibling as HTMLElement | null) {
      if (n.matches(HEAD_QUERY) && headLevelOf(n) <= lv) break;
      if (!/\b(pg-gap|obj-layer|ln-layer|pg-ovl|pg-und|bnd-ovl|toc-fr|mk-hl)\b/.test(n.className || '')) out.push(n);
    }
    return out;
  };
  const navSel = (a: Node, b: Node) => { bodyRef.current?.focus({ preventScroll: true }); const r = document.createRange(); r.setStartBefore(a); r.setEndAfter(b); const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r); savedRange.current = r.cloneRange(); };
  const navSelect = (i: number) => { const h = headEls()[i]; const sec = h && headSection(h); if (!sec) return; navSel(sec[0], sec[sec.length - 1]); reveal(h, { block: 'start' }); };
  const navDelete = (i: number) => {
    const h = headEls()[i]; const sec = h && headSection(h); if (!sec) return;
    const nx = sec[sec.length - 1].nextElementSibling;
    sec.forEach((x) => x.remove());
    const root = bodyRef.current!;
    if (!root.querySelector('p,h1,h2,h3,li,table,blockquote,[data-outline]')) root.insertAdjacentHTML('afterbegin', '<p><br></p>');
    const t = (nx as HTMLElement | null) ?? (root.lastElementChild as HTMLElement | null);
    if (t) { bodyRef.current?.focus({ preventScroll: true }); placeCaret(t); }
    afterChange(); notify('Đã xóa đề mục và nội dung của nó.');
  };
  /** Đề mục mới trước/sau (cùng cấp) hoặc đề mục con (cấp dưới, cuối phần nội dung) */
  const navNew = (i: number, where: 'before' | 'after' | 'child') => {
    const h = headEls()[i]; const sec = h && headSection(h); if (!sec) return;
    const lv = Math.min(9, headLevelOf(h) + (where === 'child' ? 1 : 0));
    const p = document.createElement('p'); p.textContent = 'Đề mục mới';
    if (where === 'before') h.before(p); else sec[sec.length - 1].after(p);
    const [out] = applyStyle([p], 'Heading' + lv, allStRef.current);
    bodyRef.current?.focus({ preventScroll: true });
    const r = document.createRange(); r.selectNodeContents(out); const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r); savedRange.current = r.cloneRange();
    reveal(out, { block: 'center' });
    refresh(); afterChange();
  };
  /** Nâng/hạ cấp đề mục; cả mục con đi theo nếu chọn kèm nội dung (Word: kéo theo cấp dưới) */
  const navLevel = (i: number, dir: -1 | 1, withSubs: boolean) => {
    const h = headEls()[i]; if (!h) return;
    const lv = headLevelOf(h);
    if ((dir < 0 && lv <= 1) || (dir > 0 && lv >= 9)) return;
    const sec = withSubs ? headSection(h) ?? [h] : [h];
    const hs = sec.filter((x) => x.matches(HEAD_QUERY));
    if (hs.some((x) => headLevelOf(x) + dir < 1 || headLevelOf(x) + dir > 9)) return notify('Không thể đổi cấp: có đề mục con đã ở cấp ' + (dir < 0 ? '1.' : '9.'));
    hs.forEach((x) => applyStyle([x], 'Heading' + (headLevelOf(x) + dir), allStRef.current));
    refresh(); afterChange();
  };
  /** Kéo đề mục trong ngăn Dẫn hướng: dời cả đề mục và nội dung tới trước/sau đề mục đích */
  const navMove = (from: number, to: number, after: boolean) => {
    const hs = headEls(); const h = hs[from], t = hs[to];
    const sec = h && headSection(h); const tsec = t && headSection(t);
    if (!sec || !tsec || sec.includes(t)) return;
    const anchor = after ? tsec[tsec.length - 1] : t;
    if (after) { let a: Element = anchor; for (const x of sec) { a.after(x); a = x; } } else sec.forEach((x) => anchor.before(x));
    bodyRef.current?.focus({ preventScroll: true }); placeCaret(h);
    refresh(); afterChange();
  };
  const navFoldTo = (lvl: number) => setNavFold(new Set(heads.filter((h, k) => h.level >= lvl && heads[k + 1]?.level > h.level).map((h) => h.idx)));
  const navMenu = (i: number): MenuItem[] => {
    const lv = heads[i]?.level ?? 1;
    return [
      { label: 'Đề mục mới phía trước', onClick: () => navNew(i, 'before') },
      { label: 'Đề mục mới phía sau', onClick: () => navNew(i, 'after') },
      { label: 'Đề mục con mới', disabled: lv >= 9, onClick: () => navNew(i, 'child') },
      { sep: true },
      { label: 'Nâng cấp (cả mục con)', disabled: lv <= 1, onClick: () => navLevel(i, -1, true) },
      { label: 'Hạ cấp (cả mục con)', disabled: lv >= 9, onClick: () => navLevel(i, 1, true) },
      { sep: true },
      { label: 'Chọn đề mục và nội dung', onClick: () => navSelect(i) },
      { label: 'Xóa đề mục và nội dung', onClick: () => navDelete(i) },
      { sep: true },
      { label: 'Mở rộng tất cả', onClick: () => setNavFold(new Set()) },
      { label: 'Thu gọn tất cả', onClick: () => navFoldTo(1) },
      { label: 'Hiện tới cấp', sub: () => [1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => ({ label: 'Cấp ' + n, onClick: () => navFoldTo(n) })) },
    ];
  };
  /** đi tới đề mục thứ i (ngăn Dẫn hướng, Ctrl+bấm mục lục) như Word: con trỏ về đầu đề mục, cuộn đề mục lên đầu khung nhìn */
  /* cuộn trang: đề mục ở đầu vùng xem được tô, danh sách trượt theo */
  useEffect(() => {
    const sc = scrollEl; if (!sc || !showNav) return;
    let raf = 0;
    const now = () => { raf = 0; const b = bodyRef.current, st = navAt.current; if (!b || performance.now() < st.hold) return; st.byView = true; st.cur = headInView(sc, b.querySelectorAll<HTMLElement>(HEAD_QUERY), !!mpRef.current?.classList.contains('on')); markNav(navListRef.current, st.cur); };
    const on = () => { if (!raf) raf = requestAnimationFrame(now); };
    const user = (e: Event) => { if (e.type !== 'pointerdown' || e.target === sc) navAt.current.hold = 0; }; // người dùng tự lăn chuột, vuốt, kéo thanh cuộn
    if (navAt.current.byView) on();
    sc.addEventListener('scroll', on, { passive: true }); for (const t of ['wheel', 'touchmove', 'pointerdown']) sc.addEventListener(t, user, { passive: true });
    return () => { cancelAnimationFrame(raf); sc.removeEventListener('scroll', on); for (const t of ['wheel', 'touchmove', 'pointerdown']) sc.removeEventListener(t, user); };
  }, [scrollEl, showNav, heads]);
  const goHeading = (i: number) => {
    const h = bodyRef.current?.querySelectorAll<HTMLElement>(HEAD_QUERY)[i];
    if (!h) return;
    if (!ppMode && view !== 'read') { bodyRef.current?.focus({ preventScroll: true }); placeCaret(h); }
    reveal(h, { block: 'start' });
  };
  const navPane = showNav && (<>
    <aside className="pane left nav-pane" style={{ width: navW }}>
      <div className="pane-h nav-h">Dẫn hướng<button className="nav-x" title="Đóng ngăn Dẫn hướng" aria-label="Đóng ngăn Dẫn hướng" onClick={() => { setNavWant(false); bodyRef.current?.focus({ preventScroll: true }); }}><X size={15} strokeWidth={1.6} /></button></div>
      <div className="nav-search">
        <input ref={navInput} className="pane-search" placeholder="Tìm trong tài liệu" value={navQ} aria-label="Tìm trong tài liệu"
          onChange={(e) => { const q = e.target.value; setNavQ(q); clearTimeout(navWait.current); if (q) navWait.current = window.setTimeout(() => runNav(q), 180); else runNav(q); }}
          onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); navGo(e.shiftKey ? 'prev' : 'next', false); } else if (e.key === 'Escape') { const r = savedRange.current; setNavQ(''); runNav(''); bodyRef.current?.focus(); if (r && editorOf(r.startContainer)) { const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r); } } }} />
        <button title="Kết quả trước" disabled={!navRes.n} onClick={() => navGo('prev')}><ChevronUp size={14} /></button>
        <button title="Kết quả tiếp" disabled={!navRes.n} onClick={() => navGo('next')}><ChevronDown size={14} /></button>
      </div>
      {navQ && <div className="nav-count muted small">{navRes.n ? `Kết quả ${navRes.cur + 1 > 0 ? navRes.cur + 1 + '/' : ''}${navRes.n.toLocaleString('vi-VN')}` : 'Không có kết quả'} · <button className="link-btn" onClick={() => openFind('find')}>Tìm nâng cao…</button> · <button className="link-btn" onClick={() => openFind('replace')}>Thay thế…</button></div>}
      <div className="seg nav-tabs">
        <button className={navTab === 'head' ? 'on' : ''} onClick={() => setNavTab('head')}>{pick('Đề mục', 'Headings')}</button>
        <button className={navTab === 'page' ? 'on' : ''} onClick={() => setNavTab('page')}>{pick('Trang', 'Pages')}</button>
        <button className={navTab === 'res' ? 'on' : ''} disabled={!navQ} onClick={() => setNavTab('res')}>{pick('Kết quả', 'Results')}</button>
      </div>
      {navTab === 'head' && (
        <label className="nav-lv">Hiện
          <select value={navMax} aria-label="Số cấp đề mục hiện" onChange={(e) => { const v = +e.target.value; setNavMax(v); localStorage.setItem('poffice.writerNavMax', String(v)); }}>
            <option value={0}>Tất cả các cấp</option>
            {[1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => <option key={n} value={n}>{n === 1 ? 'Chỉ cấp 1' : `${n} cấp`}</option>)}
          </select>
        </label>
      )}
      {navTab === 'page' ? (
        <NavPages doc={() => docRef.current} pages={pagesN + (hasCover ? 1 : 0)} cur={Math.max(0, curPage - 1 + (hasCover ? 1 : 0))} ver={revTick * 1000 + pagesN} flat={withFlat} sc={scrollEl}
          boxes={() => Array.from({ length: pagesN }, (_, i) => ({ x: W_ALL > pgPx(i).w ? pageX(i) : 0, y: pageTopOf(i), w: pgPx(i).w, h: pgPx(i).h }))}
          onGo={(k) => { const ki = hasCover ? k - 1 : k; const el = ki < 0 ? docRef.current?.querySelector('.page.cover') : docRef.current?.querySelectorAll('.body-sec > .sheet')[ki]; reveal(el, { block: 'start' }); }} />
      ) : navTab === 'head' || !navQ ? (
        <div className="nav-list" ref={navListRef}>
          {(() => {
            const rows: JSX.Element[] = [];
            let hideBelow = 0; // đang trong đề mục thu gọn: bỏ qua các đề mục cấp sâu hơn
            heads.forEach((h, k) => {
              if (navMax && h.level > navMax) return; // chỉ hiện số cấp đã chọn
              if (hideBelow && h.level > hideBelow) return;
              hideBelow = 0;
              const kids = (heads[k + 1]?.level ?? 0) > h.level && (!navMax || h.level < navMax), folded = kids && navFold.has(h.idx);
              if (folded) hideBelow = h.level;
              const drop = navDrop?.i === h.idx ? (navDrop.after ? ' drop-after' : ' drop-before') : '';
              rows.push(
                <button key={h.idx} className={'lvl' + h.level + drop} data-i={h.idx} draggable title={rawA(h.text)}
                  style={{ paddingLeft: 4 + (h.level - 1) * 9, fontFamily: h.font, fontStyle: h.italic ? 'italic' : undefined }}
                  onClick={() => goHeading(h.idx)}
                  onContextMenu={(e) => { e.preventDefault(); setCtx({ x: e.clientX, y: e.clientY, items: navMenu(h.idx) }); }}
                  onDragStart={(e) => { navDrag.current = h.idx; e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/x-po-head', String(h.idx)); }}
                  onDragOver={(e) => { if (navDrag.current === null) return; e.preventDefault(); const r = e.currentTarget.getBoundingClientRect(); const after = e.clientY > r.top + r.height / 2; if (navDrop?.i !== h.idx || navDrop.after !== after) setNavDrop({ i: h.idx, after }); }}
                  onDragLeave={() => setNavDrop((d) => (d?.i === h.idx ? null : d))}
                  onDrop={(e) => { e.preventDefault(); const f = navDrag.current; navDrag.current = null; setNavDrop(null); if (f !== null && f !== h.idx) navMove(f, h.idx, !!navDrop?.after); }}
                  onDragEnd={() => { navDrag.current = null; setNavDrop(null); }}>
                  {kids ? <span className="nav-tw" role="button" aria-label={folded ? 'Mở rộng' : 'Thu gọn'} onClick={(e) => { e.stopPropagation(); setNavFold((f) => { const n = new Set(f); if (n.has(h.idx)) n.delete(h.idx); else n.add(h.idx); return n; }); }}>{folded ? <ChevronRight size={12} /> : <ChevronDown size={12} />}</span> : <span className="nav-tw" />}
                  <span className="nav-t">{h.num && <span className="nav-num">{raw(h.num)}</span>}{h.caps ? raw(h.text.toLocaleUpperCase('vi')) : raw(h.text)}</span>
                </button>,
              );
            });
            return rows;
          })()}
        </div>
      ) : (
        <div className="nav-list nav-res">
          {navRes.list.map((x, i) => (
            <button key={i} className={i === navRes.cur ? 'on' : ''} onClick={() => navGo(i)}>{raw(x.pre)}<b>{raw(x.hit)}</b>{raw(x.post)}</button>
          ))}
          {navRes.n > navRes.list.length && <div className="muted small">Còn {navRes.n - navRes.list.length} kết quả nữa – dùng mũi tên để đi tiếp.</div>}
        </div>
      )}
    </aside>
    <div className="pane-split" title="Kéo để đổi độ rộng ngăn Dẫn hướng (bấm đúp: mặc định)" onPointerDown={navDragW} onDoubleClick={() => { setNavW(240); localStorage.removeItem('poffice.writerNavW'); }} />
  </>);

  const fmtTime = (t: string) => (t ? new Date(t).toLocaleString('vi-VN', { hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit' }) : 'vừa xong');
  const counts = { ins: revs.filter((r) => r.kind === 'ins').length, del: revs.filter((r) => r.kind === 'del').length, fmt: revs.filter((r) => r.kind === 'fmt').length, cmt: revs.filter((r) => r.kind === 'cmt').length };
  /** Đổi tên người nhận xét: một nhận xét / mọi nhận xét của một người / toàn bộ; tùy chọn đổi cả thay đổi theo dõi và đặt làm tên mặc định */
  const renameAuthor = (o: AuthorChange) => {
    const hit = (author: string, cid?: string) => (o.scope === 'one' ? cid === o.cid : o.scope === 'author' ? author === o.from : true);
    const n = comments.filter((c) => hit(c.author, c.id)).length;
    setComments((cs) => cs.map((c) => (hit(c.author, c.id) ? { ...c, author: o.to } : c)));
    let k = 0;
    if (o.alsoTc && o.scope !== 'one') {
      [bodyRef.current, coverRef.current].forEach((ed) => ed?.querySelectorAll<HTMLElement>('ins.tc, del.tc, .fc').forEach((el) => {
        if (!hit(el.dataset.author ?? meName)) return;
        el.dataset.author = o.to;
        el.className = el.className.replace(/\bau-\d+\b/g, '').trim() + ' ' + auClass(o.to);
        k++;
      }));
      [bodyRef.current, coverRef.current].forEach((ed) => ed?.querySelectorAll<HTMLElement>('[data-pf], [data-pm], tr[data-rv]').forEach((el) => {
        for (const key of ['pfa', 'pma', 'rva']) if (el.dataset[key] !== undefined && hit(el.dataset[key]!)) { el.dataset[key] = o.to; k++; }
      }));
    }
    if (o.setDefault) { setUserName(o.to); setMeName(o.to); }
    setAuthorDlg(null);
    afterChange();
    notify(`Đã đổi tên người nhận xét thành “${o.to}” cho ${n} nhận xét${k ? ` và ${k} thay đổi theo dõi` : ''}.`);
  };
  const commentCard = (c: Comment) => (
    <div key={c.id} className={'cmt-card' + (c.resolved ? ' resolved' : '') + (revs.find((r) => r.id === curRev)?.el.dataset.cid === c.id ? ' cur' : '')} onClick={() => focusRev(revs.find((r) => r.el.dataset.cid === c.id))}>
      <button className={'cmt-author ' + auClass(c.author)} title="Đổi tên người nhận xét (nhận xét này, mọi nhận xét của người này hoặc toàn bộ)" onClick={(e) => { e.stopPropagation(); if (!lockedNow()) setAuthorDlg({ cid: c.id, author: c.author }); }}>{raw(c.author)}</button> <small className="muted">{fmtTime(c.time)}</small>
      <div className="quote">“{raw(c.quote)}”</div>
      <textarea placeholder="Nhập nhận xét…" value={c.text} onChange={(e) => setComments((cs) => cs.map((x) => (x.id === c.id ? { ...x, text: e.target.value } : x)))} autoFocus={!c.text} />
      <div className="cmt-actions">
        <button onClick={() => setComments((cs) => cs.map((x) => (x.id === c.id ? { ...x, resolved: !x.resolved } : x)))}>{c.resolved ? 'Mở lại' : 'Giải quyết'}</button>
        <button onClick={() => removeComment(c.id)}>Xóa</button>
      </div>
    </div>
  );
  const a11y = useMemo(() => (a11yOn ? checkA11y(bodyRef.current) : []), [a11yOn, revTick, changeTick]);
  const otherPane = ((thes || a11yOn || selPane || stylesPane) && !ppMode) || reviewPane; // ngăn khác đang chiếm bên phải: nút Nhận xét đổi sang ngăn Nhận xét
  function toggleCmtPane() {
    const on = !(cmtShown && !otherPane);
    if (on) { setThes(null); setA11yOn(false); setSelPane(false); setStylesPane(false); setReviewPane(false); setShowCmtMarks(true); if (markup === 'none' || markup === 'orig') setMarkup('simple'); }
    setCmtPick(on); setShowComments(on);
  }
  const rightPane = thes && !ppMode ? (
    <ThesPane word={thes.w} n={thes.n} onInsert={thesInsert} onCopy={(w) => { void navigator.clipboard.writeText(w).then(() => notify('Đã chép từ.'), () => notify('Không ghi được vào bộ nhớ tạm.')); }} onClose={() => setThes(null)} />
  ) : a11yOn && !ppMode ? (
    <A11yPane issues={a11y} onClose={() => setA11yOn(false)}
      onGo={(e) => { reveal(e, { block: 'center' }); if (objOf(e)) { setSelObjs([objOf(e)!]); return; } const r = document.createRange(); r.selectNodeContents(e.matches('table') ? (e as HTMLTableElement).rows[0]?.cells[0] ?? e : e); r.collapse(true); const sl = window.getSelection(); sl?.removeAllRanges(); sl?.addRange(r); }}
      onAlt={(e, v, deco) => { if (locked) return notify('Tài liệu đang hạn chế chỉnh sửa.'); setAlt(e, v, deco); afterChange(); }}
      onHeader={(t) => { if (locked) return notify('Tài liệu đang hạn chế chỉnh sửa.'); const c = (t as HTMLTableElement).rows[0]?.cells[0]; if (c) tableAction('repeat', c)(); }} />
  ) : selPane && !ppMode ? (
    <SelectionPane ed={bodyRef.current} sel={selObjs} tick={objTick} zoom={zoom} onClose={() => setSelPane(false)} onChange={objChanged}
      onSelect={(els, add) => { setSelObjs((cur) => (add ? [...cur.filter((x) => !els.includes(x)), ...els] : els)); reveal(els[0], { block: 'center', behavior: 'smooth' }); setRequestTab({ id: 'objfmt', n: Date.now() }); }} />
  ) : stylesPane && !ppMode ? (
    <StylesPane all={allSt} cur={fmt.psMix ? '' : fmt.cs || fmt.ps} count={countStyle} pal={pal.c[0]} onApply={applyStyleId} onEdit={editStyle} onNew={newStyle} onDelete={(id) => void deleteStyle(id)}
      onSelectAll={selectStyled} onToggleQuick={toggleQuick} onClose={() => setStylesPane(false)} onManage={() => setManageSt(true)}
      onInspect={() => inspectBlock(selBlocks()[0] ?? null, allSt)}
      onClearDirect={() => { selBlocks().forEach((b) => { for (const k of ['text-align', 'margin-left', 'margin-right', 'text-indent', 'padding-left', 'margin-top', 'margin-bottom', 'line-height']) b.style.removeProperty(k); if (!b.getAttribute('style')) b.removeAttribute('style'); }); afterChange(); }} />
  ) : reviewPane ? (
    <aside className="pane right review-pane">
      <div className="pane-h">Ngăn Xem lại <button className="icon-btn" onClick={() => setReviewPane(false)}><X size={14} /></button></div>
      <div className="rv-sum">
        <b>{counts.ins + counts.del + counts.fmt + counts.cmt} bản sửa đổi</b>
        <span>{counts.ins} chèn · {counts.del} xóa · {counts.fmt} định dạng · {counts.cmt} nhận xét</span>
      </div>
      {track && <div className="track-banner">Đang theo dõi thay đổi{trackLocked ? ' (đã khóa)' : ''}</div>}
      {revs.filter(visible).map((r) => {
        if (r.kind === 'cmt') { const c = comments.find((x) => x.id === r.el.dataset.cid); return c ? commentCard(c) : null; }
        return (
          <div key={r.id} className={'rv-item' + (r.id === curRev ? ' cur' : '')} onClick={() => focusRev(r)}>
            <div><b className={auClass(r.author)}>{raw(r.author)}</b> <span className={'rv-kind ' + r.kind}>{r.kind === 'ins' ? 'Đã chèn' : r.kind === 'fmt' ? 'Đã định dạng' : 'Đã xóa'}</span> <small className="muted">{fmtTime(r.time)}</small></div>
            <div className={'rv-text ' + r.kind}>{raw(r.text) || '(khoảng trắng)'}</div>
            <div className="rv-act">
              <button title="Chấp nhận" onClick={(e) => { e.stopPropagation(); if (lockedNow()) return; resolveRev(r, true); afterChange(); }}><Check size={13} /> Chấp nhận</button>
              <button title="Từ chối" onClick={(e) => { e.stopPropagation(); if (lockedNow()) return; resolveRev(r, false); afterChange(); }}><XCircle size={13} /> Từ chối</button>
            </div>
          </div>
        );
      })}
      {!revs.length && <div className="muted">Không có bản sửa đổi nào.</div>}
    </aside>
  ) : cmtShown ? (
    <aside className="pane right cmt-pane">
      <div className="pane-h">Nhận xét <span className="pane-acts">
        <button className="icon-btn" title="Nhận xét mới cho đoạn chữ đang chọn" onMouseDown={(e) => e.preventDefault()} onClick={addComment}><MessageSquarePlus size={14} /></button>
        <button className="icon-btn" title="Đóng ngăn Nhận xét" onClick={toggleCmtPane}><X size={14} /></button>
      </span></div>
      {track && <div className="track-banner">Đang theo dõi thay đổi{trackLocked ? ' (đã khóa)' : ''}</div>}
      {comments.map(commentCard)}
      {!comments.length && <div className="muted">Chưa có nhận xét. Chọn đoạn chữ rồi bấm nút Nhận xét mới ở trên.</div>}
    </aside>
  ) : null;

  const cur = revs.find((r) => r.id === curRev);
  const curList = cur ? revs.filter((r) => (cur.kind === 'cmt' ? r.kind === 'cmt' : r.kind !== 'cmt') && visible(r)) : [];
  const changeBar = cur && (
    <div className="change-bar">
      <b>{cur.kind === 'cmt' ? 'Nhận xét' : 'Thay đổi'} {curList.findIndex((r) => r.id === cur.id) + 1}/{curList.length}</b>
      <span className={'rv-kind ' + cur.kind}>{cur.kind === 'ins' ? 'Chèn' : cur.kind === 'del' ? 'Xóa' : cur.kind === 'fmt' ? 'Định dạng' : 'Nhận xét'}</span>
      <span className={auClass(cur.author)}>{raw(cur.author)}</span>
      <small className="muted">{fmtTime(cur.time)}</small>
      <span className="cb-text">“{raw(cur.text.slice(0, 40))}{cur.text.length > 40 ? '…' : ''}”</span>
      {cur.kind !== 'cmt' && <><button onClick={resolveCurrent(true, true)}><Check size={13} /> Chấp nhận</button><button onClick={resolveCurrent(false, true)}><XCircle size={13} /> Từ chối</button></>}
      <button title="Trước" onClick={navRev(-1, cur.kind === 'cmt' ? ['cmt'] : ['ins', 'del', 'fmt'])}><ChevronUp size={14} /></button>
      <button title="Tiếp" onClick={navRev(1, cur.kind === 'cmt' ? ['cmt'] : ['ins', 'del', 'fmt'])}><ChevronDown size={14} /></button>
      <button title="Đóng" onClick={() => focusRev(undefined)}><X size={14} /></button>
    </div>
  );

  /* ---------- bản xem trước khi in: chụp đúng bố cục đang hiển thị ---------- */
  const [ppKey, setPpKey] = useState(0);
  useEffect(() => {
    const h = () => setPpKey((k) => k + 1);
    window.addEventListener('poffice:print', h);
    return () => window.removeEventListener('poffice:print', h);
  }, []);
  // đổi Hướng, Khổ giấy, Đánh dấu ngay ở trang In: bản xem trước cập nhật theo sau khi dàn trang xong
  useEffect(() => {
    if (!document.querySelector('.doc-host.act .print-preview')) return;
    const t = setTimeout(() => setPpKey((k) => k + 1), 350);
    return () => clearTimeout(t);
  }, [markup, setup, showInsDel, showFmtMarks, showCmtMarks, pagesN]);
  /* ---------- tài liệu in thật: từng trang theo bố cục đang hiển thị (trang bìa + các trang nội dung) ---------- */
  const buildPrintJob = (): PrintJob => {
    const title = displayName.replace(/\.[^.]+$/, '');
    const d = docRef.current; // tài liệu của chính tab này: nhiều tab cùng nằm trong một trang, tìm cả trang thì luôn trúng tab đầu
    if (!d) return { title, wMm: pwMm, hMm: phMm, pages: [] };
    const clean = (h: string) => h.replace(/ contenteditable="(true|false)"/g, '').replace(/zoom:\s*[\d.]+;?/, '').replace(/transform:\s*scale\([\d.]+\);?\s*transform-origin:\s*0px 0px;?/, '');
    // luật kiểu của tài liệu ghi một lần cho cả lệnh in (bản xem trước nằm trong trang nên đã có sẵn)
    const css = Array.from(d.querySelectorAll(':scope > style')).map((x) => x.textContent ?? '').join('\n');
    // công cụ hiển thị trên màn hình (khung ranh giới, ký tự định dạng, đang sửa đầu trang) không in ra – như Word
    const cls = d.className.replace(/\b(show-bounds|show-marks|hf-editing|tbl-lines)\b/g, '').replace(/\s+/g, ' ').trim();
    const shell = { cls: `${cls} po-print-doc`, style: d.getAttribute('style') ?? '' };
    const open = `<div class="${shell.cls}" style="${shell.style.replace(/&/g, '&amp;').replace(/"/g, '&quot;')}">`;
    let pages: string[] = [];
    const meta: PageMeta[] = [];
    const sizes: ([number, number] | null)[] = [];
    const cover = d.querySelector(':scope > .page.cover, :scope > .mp-wrap > .page.cover');
    if (cover) { pages.push(open + clean(cover.outerHTML) + '</div>'); sizes.push(null); meta.push({ label: 'bìa', sec: 1, secPage: 1, cur: curPage === 0 }); }
    const body = d.querySelector(':scope > .body-sec, :scope > .mp-wrap > .body-sec') as HTMLElement | null;
    if (body) {
      const n = paged ? Math.max(1, body.querySelectorAll(':scope > .sheet').length) : 1;
      const boxes: PageBox[] = [];
      const secStart = new Map<number, number>();
      for (let k = 0; k < n; k++) {
        // trang ngang xen trang dọc: trang k nằm ở (pageX, pageTop) trong khung rộng W_ALL, in đúng khổ của nó
        if (mixed) { const g = pgPx(k); sizes.push(samePx(g, basePx) ? null : [g.w / MM, g.h / MM]); }
        boxes.push({ x: mixed ? pageX(k) : 0, y: pageTopOf(k), w: pgPx(k).w, h: pgPx(k).h });
        const sc = secOfPage(k);
        if (!secStart.has(sc)) secStart.set(sc, k);
        // số section như Word: trang bìa là section 1 → "p2s3" = trang 2 của section 3
        meta.push({ n: pageNo(k), label: pageLabel(k), sec: sc + (cover ? 2 : 1), secPage: k - secStart.get(sc)! + 1, cur: k === curPage - 1 });
      }
      const own = slicePages(shell, body, boxes, clean), c0 = pages;
      pages = c0.length ? lazyPages(c0.length + n, (i) => (i < c0.length ? c0[i] : own[i - c0.length])) : own;
    }
    return { title, css, wMm: pwMm, hMm: phMm, pages, meta, sizes: sizes.some(Boolean) ? sizes : undefined };
  };
  const doPrint = (mode: 'print' | 'pdf', o?: PrintOpts) => runPrint(buildPrintJob(), mode, o);
  const preview = <PrintPreview key={ppKey} build={() => { const j = buildPrintJob(); return { pages: j.pages, pw: j.wMm, ph: j.hMm, meta: j.meta, sizes: j.sizes }; }} />;
  const printSettings = (
    <>
      <label className="field">Hướng <select value={setup.landscape ? 'n' : 'd'} onChange={(e) => setSetup((s) => ({ ...s, landscape: e.target.value === 'n' }))}><option value="d">Hướng dọc</option><option value="n">Hướng ngang</option></select></label>
      <label className="field">Khổ giấy <select value={setup.paper} onChange={(e) => setSetup((s) => ({ ...s, paper: e.target.value }))}>{Object.keys(PAPERS).map((k) => <option key={k}>{k}</option>)}</select></label>
      <label className="field">Đánh dấu <select value={markup} onChange={(e) => setMarkup(e.target.value)}><option value="all">In kèm đánh dấu</option><option value="none">Không in đánh dấu</option></select></label>
      <button className="link-btn" onClick={() => setPpKey((k) => k + 1)}>Cập nhật bản xem trước</button>
      <button className="link-btn" onClick={() => { window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' })); openPp(); }}>Mở toàn màn hình để nhận xét, duyệt thay đổi (Ctrl+F2)</button>
      <button className="link-btn" onClick={() => setDialog('setup')}>Thiết lập trang…</button>
    </>
  );

  /* Ribbon riêng của chế độ Xem trước khi in: Xem trước · Xem lại · Xem (như Word) */
  const reviewTab = tabs.find((t) => t.id === 'review')!;
  const ppTabs: Tab[] = [
    { id: 'ppv', label: 'Xem trước khi in', keytip: 'P', groups: [
      { id: 'pprint', label: 'In', items: [
        big({ id: 'ppprint', label: 'In', icon: Printer, shortcut: 'Ctrl+P', onClick: () => window.dispatchEvent(new KeyboardEvent('keydown', { key: 'p', ctrlKey: true })) }),
        big({ id: 'ppsetup', label: 'Thiết lập trang', icon: SlidersHorizontal, onClick: () => setDialog('setup') }),
      ] },
      { id: 'ppnav', label: 'Trang', items: [stack([sm({ id: 'ppprev', label: 'Trang trước', icon: ChevronUp, shortcut: 'PgUp', onClick: () => goPage(-1) })], [sm({ id: 'ppnext', label: 'Trang sau', icon: ChevronDown, shortcut: 'PgDn', onClick: () => goPage(1) })], [sm({ id: 'ppcnt', label: `Trang ${curPage + (hasCover ? 1 : 0)}/${pagesN + (hasCover ? 1 : 0)}`, icon: FileText, onClick: () => undefined })])] },
      { id: 'ppzoom', label: 'Thu phóng', items: [
        big({ id: 'ppz', label: 'Thu phóng', icon: ZoomIn, menu: [50, 75, 100, 125, 150, 200].map((z) => ({ label: z + '%', checked: zoom === z, onClick: () => setZoom(z) })) }),
        stack([sm({ id: 'pp1', label: 'Một trang', icon: FileText, onClick: fitOne })], [sm({ id: 'ppw', label: 'Độ rộng trang', icon: Columns2, onClick: fitWidth })], [sm({ id: 'pp100', label: '100%', icon: Search, onClick: () => setZoom(100) })]),
      ] },
      { id: 'ppshow', label: 'Hiển thị', items: [stack(
        [sm({ id: 'ppruler', label: 'Thước', icon: Ruler, active: showRuler, onClick: () => setShowRuler((v) => !v) })],
        [sm({ id: 'ppmark', label: 'Hiện đánh dấu khi in', icon: Eye, active: markup === 'all', onClick: () => setMarkup((m) => (m === 'all' ? 'none' : 'all')) })],
        [sm({ id: 'ppcm', label: 'Hiện nhận xét', icon: MessageSquarePlus, active: cmtShown, onClick: toggleCmtPane })],
      )] },
      { id: 'ppclose', label: 'Xem trước', items: [big({ id: 'ppx', label: 'Đóng xem trước', icon: X, shortcut: 'Esc', onClick: () => setPpMode(false) })] },
    ] },
    { ...reviewTab, groups: reviewTab.groups.filter((g) => g.id !== 'proof' && g.id !== 'protect').map((g) => (g.id === 'track' ? { ...g, items: [...g.items, big({ id: 'pprpane', label: 'Ngăn Xem lại', icon: PanelRight, active: reviewPane, onClick: () => setReviewPane((v) => !v) })] } : g)) },
    { id: 'view', label: 'Xem', keytip: 'W', groups: [
      { id: 'ppviews', label: 'Chế độ xem', items: [
        big({ id: 'ppread', label: 'Chế độ đọc', icon: BookOpen, onClick: () => { setPpMode(false); setView('read'); } }),
        big({ id: 'ppedit', label: 'Bố cục in (sửa)', icon: Printer, onClick: () => setPpMode(false) }),
        big({ id: 'ppcur', label: 'Xem trước khi in', icon: FileSearch, active: true, onClick: () => undefined }),
      ] },
      { id: 'ppshow2', label: 'Hiển thị', items: [stack(
        [sm({ id: 'ppruler2', label: 'Thước', icon: Ruler, active: showRuler, onClick: () => setShowRuler((v) => !v) })],
        [sm({ id: 'ppnav2', label: 'Ngăn Dẫn hướng', icon: PanelLeft, active: showNav, onClick: toggleNav })],
        [sm({ id: 'ppcm2', label: 'Ngăn Nhận xét', icon: MessageSquarePlus, active: cmtShown, onClick: toggleCmtPane })],
      )] },
      { id: 'ppzoom2', label: 'Thu phóng', items: [
        big({ id: 'ppz2', label: 'Thu phóng', icon: ZoomIn, menu: [50, 75, 100, 125, 150, 200].map((z) => ({ label: z + '%', checked: zoom === z, onClick: () => setZoom(z) })) }),
        big({ id: 'pp1002', label: '100%', icon: Search, onClick: () => setZoom(100) }),
        stack([sm({ id: 'pp12', label: 'Một trang', icon: FileText, onClick: fitOne })], [sm({ id: 'ppw2', label: 'Độ rộng trang', icon: Columns2, onClick: fitWidth })]),
      ] },
    ] },
  ];

  const toggleFocus = () => { if (pane) pane.act().focus(); else setFocusMode((v) => !v); };
  const hideChrome = view === 'read' || focusMode || paneMode;
  const seePage = viewPage ?? curPage;
  const status = (
    <>
      <span>{seePage > 0 ? `${lastSec ? secName(secOfPage(seePage - 1)) + ' · ' : ''}Trang ${pageLabel(seePage - 1)} / ${pagesN}` : hasCover ? 'Trang bìa' : `Trang 1 / ${pagesN}`} (tổng {pagesN + (hasCover ? 1 : 0)})</span>
      <span>{seePage > 0 ? secName(secOfPage(seePage - 1)) : 'Section 1'}</span>
      <span>{words.toLocaleString('vi-VN')} từ</span>
      <span>Tiếng Việt</span>
      {ppMode && <span className="st-badge">Xem trước khi in<span className="st-esc"> · Esc để đóng</span></span>}
      {track && <span className="st-badge">Theo dõi thay đổi: Bật{trackLocked ? ' (khóa)' : ''}</span>}
      {protect0 !== 'none' && <span className="st-badge warn">Đang hạn chế chỉnh sửa</span>}
      {painter && <span className="st-badge">{painter.sticky ? 'Chép định dạng hàng loạt – Esc để dừng' : 'Chép định dạng – Esc để hủy'}</span>}
      {multiN > 0 && <span className="st-badge" title="Lệnh định dạng áp cho mọi vùng. Bấm chuột không giữ phím, gõ chữ hoặc Esc để bỏ.">{multiN + 1} vùng đang chọn ({IS_MAC ? '⌘' : 'Ctrl'})</span>}
    </>
  );
  const statusRight = (
    <>
      <button className={'st-view' + (view === 'read' ? ' on' : '')} title="Chế độ đọc" onClick={() => setView('read')}><BookOpen size={14} /></button>
      <button className={'st-view' + (view === 'print' ? ' on' : '')} title="Bố cục in" onClick={() => setView('print')}><Printer size={14} /></button>
      <button className={'st-view' + (view === 'web' ? ' on' : '')} title="Bố cục web" onClick={() => setView('web')}><Globe size={14} /></button>
      <button className={'st-view' + (ppMode ? ' on' : '')} title="Xem trước khi in (Ctrl+F2)" onClick={() => (ppMode ? setPpMode(false) : openPp())}><FileSearch size={14} /></button>
      <button className={'st-view' + (focusMode ? ' on' : '')} title="Tập trung" onClick={toggleFocus}><Focus size={14} /></button>
    </>
  );

  // vùng dưới của Chia đôi mượn khung chung
  const Outer = (pane ? PaneShell : SplitShell) as (p: ShellProps & { host: SplitHost | null }) => ReactNode;
  return (
    <>
      <Outer
        host={pane ?? split}
        meta={APPS.writer}
        loading={loading}
        fileName={displayName}
        fileProt={fprot.api}
        docInfo={{
          st: dprops, path: fileRef?.path, onTitle: setDocTitle,
          stats: [['Số trang', String(pagesN + (hasCover ? 1 : 0))], ['Số từ', words.toLocaleString('vi-VN')], ['Nhận xét', String(comments.length)], ['Thay đổi chưa xử lý', String(changes.length)]],
          onInspect: () => {
            const hid = hiddenText();
            return [
              ...(comments.length ? [{ label: `${comments.length} nhận xét`, act: 'Xóa', run: () => comments.forEach((c) => removeComment(c.id)) }] : []),
              ...(changes.length ? [{ label: `${changes.length} thay đổi được theo dõi`, act: 'Chấp nhận hết', run: resolveAll(true, false, true) }] : []),
              ...(hid.length ? [{ label: `Chữ ẩn ở ${hid.length} chỗ`, act: 'Xóa', run: dropHidden }] : []),
              ...(watermark ? [{ label: 'Hình mờ', act: 'Bỏ hình mờ', run: () => applyWatermark(null) }] : []),
            ];
          },
        }}
        onOpen={doOpen}
        onSave={() => void doSave(false)}
        onSaveAs={() => void doSave(true)}
        share={{ ext: 'docx', bytes: async () => { syncShapes(); return fprot.seal(await dprops.apply(await writeDocx(buildModel(), {}), { title: docTitle })); } }}
        exports={[{ label: 'Xuất TXT', hint: 'Ghi phần chữ của tài liệu ra tệp văn bản thuần (UTF-8). Định dạng, hình ảnh không được ghi.', run: () => void exportTxt() }]}
        onNew={newDoc ? () => newDoc() : undefined}
        templates={TEMPLATES.map((t) => ({ id: t.id, name: t.name }))}
        onNewTemplate={newDoc ? (id) => newDoc(id) : undefined}
        dirty={dirty}
        autoSave={{ on: autoSave, toggle: toggleAutoSave, ready: canAutoSave }}
        belowRibbon={unsupported.length > 0 ? (
          <div className="info-bar" role="status">
            <Info size={14} /> Tệp có thành phần P.Office chưa chỉnh sửa được: {unsupported.join(', ')}. Các phần này được giữ nguyên khi lưu.
            <button className="link-btn" onClick={() => setUnsupported([])}>Đóng</button>
          </div>
        ) : undefined}
        tabs={ppMode ? ppTabs : lockTabs(tabs, protect)}
        leftPane={navPane}
        rightPane={rightPane}
        statusLeft={status}
        statusRight={statusRight}
        zoom={zoom}
        fit={{ width: 794, def: 100 }}
        setZoom={setZoom}
        hideChrome={hideChrome}
        zen={focusMode && view !== 'read'}
        onZenExit={() => setFocusMode(false)}
        printPreview={preview}
        printSettings={printSettings}
        onPrint={doPrint}
        printCur
        requestPage={printReq ? { page: 'print', n: printReq } : undefined}
        theme={theme}
        setTheme={setTheme}
        onHome={onHome}
        onUndo={() => undoRedo(false)}
        onRedo={() => undoRedo(true)}
        canUndo={histRef.current?.canUndo ?? true}
        canRedo={histRef.current?.canRedo ?? true}
        onComments={toggleCmtPane}
        requestTab={requestTab}
      >
        <div
          className={'writer-scroll' + (SEL_EACH ? ' sel-each' : '') + (ppMode ? ' pp-mode' : '') + (mpCols > 1 ? ' mp' : '') + (mirN > 1 ? ' mir' : '')}
          ref={setScrollEl}
          onPointerDownCapture={split ? () => split.use(false) : undefined} onFocusCapture={split ? () => split.use(false) : undefined}
          onContextMenu={onContext}
          onClick={(e) => {
            const te = (e.target as Element).closest('.toc[data-tedit]') as HTMLElement | null;
            // bấm thẳng vào chữ của một dòng mục lục: gõ sửa ngay tại chỗ (chỉ đổi trong mục lục)
            if (!te && !locked && !ppMode && view !== 'read' && !e.ctrlKey && !e.metaKey && !e.shiftKey && !e.altKey && e.detail < 2) {
              const cell = (e.target as Element).closest<HTMLElement>('.toc[data-toc] :is(.toc-t, .toc-p)'), rw = cell?.closest<HTMLElement>('.toc-row'), ow = cell?.closest<HTMLElement>('.toc'), sl = window.getSelection();
              if (cell && rw && ow && bodyRef.current?.contains(ow) && (!sl || sl.isCollapsed)) { e.preventDefault(); tocType(ow, rw, cell.classList.contains('toc-p') ? 'p' : 't', e.clientX); return; }
            }
            if (te) { // đang Sửa mục lục: bấm dòng = bỏ/khôi phục, Shift+bấm = cả đoạn từ dòng bấm trước
              e.preventDefault();
              const act = (e.target as Element).closest('[data-act]')?.getAttribute('data-act');
              if (act === 'done') { tocEdit(te, false); return; }
              if (act === 'all') { tocSkip(te, null); return; }
              const row = (e.target as Element).closest('.toc-row[data-k]') as HTMLElement | null;
              if (!row) return;
              const rows = Array.from(te.querySelectorAll<HTMLElement>('.toc-row[data-k]'));
              const i = rows.indexOf(row), j = e.shiftKey && tocLast.current >= 0 ? tocLast.current : i;
              const off = !row.classList.contains('off');
              tocLast.current = i;
              tocSkip(te, rows.slice(Math.min(i, j), Math.max(i, j) + 1).map((r) => r.dataset.k!), off);
              return;
            }
            { const la = (e.target as Element).closest('a[href]') as HTMLElement | null; if (la && !la.closest('.toc') && bodyRef.current?.contains(la) && (e.ctrlKey || e.metaKey || ppMode || view === 'read')) { e.preventDefault(); followLink(la); return; } }
            // Ctrl+bấm dòng mục lục (như Word): con trỏ tới đầu đề mục đó và cuộn tới
            const r = (e.target as Element).closest('.toc [data-hi]') as HTMLElement | null;
            if (!r || !(e.ctrlKey || e.metaKey || ppMode || view === 'read')) return;
            e.preventDefault();
            const hi = +(r.dataset.hi ?? 0);
            if (hi < 0) { const el = Array.from(bodyRef.current?.querySelectorAll<HTMLElement>('[data-ps]') ?? []).filter((x) => !x.closest('.toc'))[-1 - hi]; if (el) { bodyRef.current?.focus({ preventScroll: true }); placeCaret(el); el.scrollIntoView({ block: 'start' }); } return; }
            goHeading(hi);
          }}
          onDoubleClick={(e) => { if (locked) return; const t0 = (e.target as Element).closest('.obj-layer') && selObjs[0] ? selObjs[0] : e.target as Element; const tc = t0.closest('.toc[data-toc]') as HTMLElement | null; if (tc?.dataset.tedit) return; if (tc && !ppMode) { setTocDlg(tc); return; } const dg = t0.closest<HTMLElement>('img[data-svg]'); if (dg && !ppMode && diagramOf(dg)) { setDiagram({ el: dg }); return; } const sh2 = t0.closest<HTMLElement>('.wsh'); if (sh2 && !ppMode && !shpTx(sh2) && wsOf(sh2)?.k === 'sp' && !isLineShape(wsOf(sh2)!)) { typeInShape(sh2); return; } const ch = t0.closest('.chart') as HTMLElement | null; if (ch && !ppMode) { const sp = decodeSpec(ch.dataset.chart ?? ''); if (sp) setChartEdit({ el: ch, spec: sp }); } }}
          onMouseDown={(e) => {
            const t = e.target as HTMLElement;
            { const te = bodyRef.current?.querySelector<HTMLElement>('.toc[data-tedit]'); if (te && !te.contains(t) && e.button === 0) tocEdit(null, false); }
            if (tocPick.current && e.button === 0) { e.preventDefault(); tocPicked(t); return; }
            // trường (ngày, số trang…) là khối không gõ vào được, trình duyệt không bôi đen khi bấm đúp, bấm ba: đúp chọn cả trường, ba chọn cả đoạn
            { const fd = e.button === 0 && e.detail >= 2 && !e.shiftKey ? t.closest<HTMLElement>('.fld:not(.cite)') : null, sl = window.getSelection(), pr = fd?.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, td, th');
              if (fd && sl && bodyRef.current?.contains(fd)) { const r = document.createRange(); if (e.detail > 2 && pr) r.selectNodeContents(pr); else r.selectNode(fd); e.preventDefault(); sl.removeAllRanges(); sl.addRange(r); return; } }
            if (t.closest('.toc[data-tedit]')) { if (e.button === 0) e.preventDefault(); return; }
            if (!e.shiftKey && !e.defaultPrevented && !t.closest('.tt-layer') && !(e.button === 2 && t.closest('td.tsel, th.tsel'))) clearCellSel(); // chuột phải trên ô đã chọn: giữ vùng chọn cho menu
            if (t.closest('.obj-layer')) return;
            // bấm vào số, ký tự đầu dòng: tô đậm số đó và các số cùng cấp, con trỏ về đầu mục (Tab, Shift+Tab đổi cấp được ngay)
            if (e.button === 0 && !e.shiftKey && !ppMode && !locked) { const m = view === 'read' ? null : markAt(t, e.clientX, e.clientY, markFrom, currentFormFactor() === 'desktop' ? 2 : 6); if (m && editorOf(m.el)) { e.preventDefault(); mkCaret(m.el); pickMark(m); return; } pickMark(null); if (currentFormFactor() === 'desktop' && view !== 'read' && t.matches('td, th, td *, th *')) { const l = tlineAt(e.clientX, e.clientY, 2); if (l) { e.preventDefault(); pickTline(l); return; } } }
            const eqEl = t.closest('.eq') as HTMLElement | null;
            if (eqEl && !ppMode && (bodyRef.current?.contains(eqEl) || coverRef.current?.contains(eqEl))) {
              if (e.button === 0) { e.preventDefault(); openEq(eqEl); }
              return;
            }
            if (eqSel) closeEq('blur');
            const top = ppMode || locked ? null : objOf(t), part = top && e.button === 0 ? partUnder(top, e.clientX, e.clientY, e.ctrlKey || e.metaKey) : top ? selObjs.find((q) => isPart(q) && q.contains(t)) ?? null : null, o = part ?? top;
            if (o) {
              const inMulti = partMulti && e.button === 0 && selObjs.some((q) => rootObj(q) === top || rootObj(q) === rootObj(o)), add = e.ctrlKey || e.metaKey || e.shiftKey || inMulti;
              if (add && e.button === 0 && (part ? isPart(part) : inMulti)) { e.preventDefault(); bodyRef.current?.focus({ preventScroll: true }); if (!selObjs.length) setRequestTab({ id: 'objfmt', n: Date.now() }); if (part) { caretAtObj(part); pickPart(part, true); } refresh(); return; }
              setSelObjs((cur) => (e.button === 2 && cur.includes(o) ? cur : add ? (cur.includes(o) ? cur.filter((x) => x !== o) : [...cur.filter((x) => x !== top && (!part || isPart(x))), o]) : [o]));
              if (!selObjs.length) setRequestTab({ id: 'objfmt', n: Date.now() });
              // chọn CẢ hình: ảnh, đường kẻ, sơ đồ, nhóm hình (bấm lần đầu). Chữ trong sơ đồ, nhóm thì bấm lần nữa mới đặt con trỏ, như Word
              const tx = t.closest('.wsh-tx'), ob = o.getBoundingClientRect(), rim = !(part && e.detail > 1) && Math.min(e.clientX - ob.left, ob.right - e.clientX, e.clientY - ob.top, ob.bottom - e.clientY) <= 4; // bấm sát viền: chọn cả hình như Word, kể cả khi đang sửa chữ trong hình
              const whole = !tx || rim || (!selObjs.includes(o) && !isTextBox(o) && !(part && e.detail > 1));
              if (e.button === 0 && !add && whole && o.matches('.wsh, .obj-group')) { e.preventDefault(); bodyRef.current?.focus({ preventScroll: true }); caretAtObj(o); refresh(); }
            } else if (selObjs.length) setSelObjs([]);
          }}
        >
          {ruler}
          {docPages}
          {multiRects.length > 0 && <div className="multi-sel-layer" aria-hidden="true">{multiRects.map((r, i) => <div key={i} style={{ left: r.l, top: r.t, width: r.w, height: r.h }} />)}</div>}
          {selObjs.length > 0 && !cropEl && !ppMode && <ObjTools host={scrollEl} sel={selObjs} zoom={zoom} tick={objTick} geo={objGeo} onChange={objChanged} onWhole={(o) => { bodyRef.current?.focus({ preventScroll: true }); caretAtObj(o); refresh(); }} onTap={(o, x, y, add0) => { const k = partUnder(rootObj(o), x, y), add = add0 || partMulti; if (!k) return; if (k === o && !add) { if (shpTx(k)) typeInShape(k); return; } bodyRef.current?.focus({ preventScroll: true }); caretAtObj(k); if (isPart(k)) pickPart(k, add); else setSelObjs([k]); refresh(); }} />}
          {view === 'print' && !ppMode && <TableTools host={scrollEl} zoom={zoom} onLine={(x, y) => { const l = tlineAt(x, y, 6); if (l) pickTline(l); }} onChange={() => { afterChange(); revealRef.current = false; }} disabled={protect === 'readonly' || protect === 'comments' || !!drawTbl} />}
          {drawTbl && <DrawTableLayer host={scrollEl} root={bodyRef.current} zoom={zoom} mode={drawTbl} onChange={() => { viewNote.current.clear(); afterChange(); /* bảng nằm đúng chỗ vừa vẽ, trang không trượt theo đoạn phía dưới */ }} onExit={() => setDrawTbl(null)} notify={notify} />}
        </div>
        {eqSel && <EqEditor el={eqSel} api={eqApi} onInput={eqInput} onDone={closeEq} />}
        {bibDlg?.k === 'new' && <SourceDialog used={new Set(bib.sources.map((x) => x.tag))} onClose={() => setBibDlg(null)} onOk={(src) => { setBibDlg(null); addSourceAndCite(src); }} />}
        {bibDlg?.k === 'ph' && <PlaceholderDialog used={new Set(bib.sources.map((x) => x.tag))} onClose={() => setBibDlg(null)} onOk={(tag) => { setBibDlg(null); addSourceAndCite({ tag, type: 'Misc', authors: [], title: '' }); }} />}
        {bibDlg?.k === 'src' && (() => { const src = bib.sources.find((x) => x.tag === bibDlg.tag); return <SourceDialog init={src ?? { tag: bibDlg.tag, type: 'Misc', authors: [], title: '' }} used={new Set(bib.sources.map((x) => x.tag))} onClose={() => setBibDlg(null)} onOk={(ns) => { setBibDlg(null); const old = bibDlg.tag; if (ns.tag !== old) citeEls().forEach((el) => { const r = parseCite(el.dataset.instr ?? ''); if (r.tags.includes(old)) { const r2 = { ...r, tags: r.tags.map((x) => (x === old ? ns.tag : x)) }; el.dataset.instr = citeInstr(r2); el.dataset.cite = r2.tags.join(';'); } }); setBibAll({ ...bibRef.current, sources: src ? bibRef.current.sources.map((x) => (x.tag === old ? ns : x)) : [...bibRef.current.sources, ns] }); }} />; })()}
        {bibDlg?.k === 'cite' && <CiteEditDialog init={parseCite(bibDlg.el.dataset.instr ?? '')} onClose={() => setBibDlg(null)} onOk={(r) => { const el = bibDlg.el; setBibDlg(null); el.dataset.instr = citeInstr(r); refreshBib(); }} />}
        {bibDlg?.k === 'mgr' && <SourceManager current={bib.sources} master={bibMaster} style={bib.style} cited={new Set(citedTags())} onClose={() => setBibDlg(null)} onApply={(cur, mas) => { setBibDlg(null); setBibMaster(mas); saveMaster(mas); setBibAll({ ...bibRef.current, sources: cur }); }} />}
        {stockDlg && <StockImagesDialog onClose={() => setStockDlg(false)} onInsert={insertStock} />}
        {cmpDlg && <CompareDialog mode={cmpDlg} curName={displayName} me={meName} notify={notify} onClose={() => setCmpDlg(null)} onOk={(ch) => void runCompare(cmpDlg, ch)} />}
        {eqSaveDlg && <EqSaveDialog lin={eqSaveDlg.dataset.lin ?? ''} disp={eqSaveDlg.classList.contains('disp')} onClose={() => setEqSaveDlg(null)} onSave={(name) => { const v = [...myEqs.filter((q) => q.name !== name), { name, lin: eqSaveDlg.dataset.lin ?? '', disp: eqSaveDlg.classList.contains('disp') }]; setMyEqs(v); saveMyEqs(v); setEqSaveDlg(null); notify(`Đã lưu phương trình "${name}" vào Chèn › Phương trình › Phương trình của tôi.`); }} />}
        {split && <SplitView pct={splitPct} setPct={setSplitPct} host={split} dir={splitDir}><Writer theme={theme} setTheme={setTheme} onHome={onHome} fileName={displayName} openExternal={openExternal} pane={split} /></SplitView>}
        {changeBar}
        {view === 'read' && (
          <div className="read-bar">
            <b>Chế độ đọc</b>
            <span className="muted">Rà soát ngay khi đọc:</span>
            <button onMouseDown={(e) => e.preventDefault()} onClick={addComment}><MessageSquarePlus size={14} /> Nhận xét</button>
            <button className={track ? 'on' : ''} onClick={toggleTrack}><GitCompare size={14} /> Theo dõi</button>
            <button onClick={navRev(-1)}><ChevronUp size={14} /></button>
            <button onClick={navRev(1)}><ChevronDown size={14} /> Thay đổi tiếp</button>
            <button onClick={resolveCurrent(true, true)}><Check size={14} /> Chấp nhận</button>
            <button onClick={resolveCurrent(false, true)}><XCircle size={14} /> Từ chối</button>
            <ReadPager host={scrollEl} tick={`${read.W}|${zoom}|${scH}|${loading}`} />
            <button onClick={() => setView('print')}>Thoát (Esc)</button>
          </div>
        )}
        {focusMode && view !== 'read' && (
          <FocusExit hint="Chỉ còn trang soạn thảo" onExit={() => setFocusMode(false)} />
        )}
        {focusMode && view !== 'read' && touchUi && scrollEl && <ScrollPages scroller={scrollEl} pages={zenPages} />}
      </Outer>
      {fprot.dialogs}
      {shpGrad && <FillEffectsDialog kinds={['h', 'v', 'up', 'down', 'center']} init={fillToGrad(wsOf(shpGrad[0])?.fill)} base={fillColorOf(wsOf(shpGrad[0]) ?? { k: 'sp', w: 0, h: 0 }) || '#4472C4'} theme={pal.c} onClose={() => setShpGrad(null)}
        onOk={(g) => { const els = shpGrad; setShpGrad(null); editShapes((ws) => { if (!isLineShape(ws)) ws.fill = gradWith(ws.fill, g); }, els); }} />}
      {ctx && <PopupMenu key={ctx.n ?? 0} x={ctx.x} y={ctx.y} items={ctx.items} onClose={() => setCtx(null)} />}
      <input ref={fileInput} type="file" accept="image/*" hidden onChange={(e) => {
        const f = e.target.files?.[0];
        if (!f) return;
        const r = new FileReader();
        r.onload = () => void insertImage(String(r.result));
        r.readAsDataURL(f);
        e.target.value = '';
      }} />
      <input ref={markPic} type="file" accept="image/*" hidden onChange={(e) => { const f = e.target.files?.[0]; e.target.value = ''; if (f) void markPicFile(f); }} />
      <input ref={swapInput} type="file" accept="image/*" hidden onChange={(e) => {
        const f = e.target.files?.[0], el = swapEl.current; e.target.value = ''; if (!f || !el?.isConnected) return;
        const r = new FileReader(); r.onload = () => void swapPic(el, String(r.result)).then((ok) => { if (ok) objChanged(); else notify('Không đọc được tệp ảnh này.'); }); r.readAsDataURL(f);
      }} />
      {cropEl?.isConnected && flowRef.current && createPortal(<CropBox key={cropEl.src.length} img={cropEl} host={flowRef.current} onDone={(ch) => { setCropEl(null); if (ch) objChanged(); else setObjTick((t) => t + 1); }} />, flowRef.current)}
      <input ref={m3Input} type="file" accept=".glb,.stl,.obj" hidden onChange={(e) => { const f = e.target.files?.[0]; e.target.value = ''; if (f) void insertModel(f); }} />
      <input ref={shpImg} type="file" accept="image/*" hidden onChange={(e) => { const f = e.target.files?.[0], to = shpImgTo.current.filter((o) => o.isConnected || viewOf.current.get(o)?.root.isConnected); e.target.value = ''; if (f && to.length) void readImage(f).then((src) => editShapes((w) => { w.fill = { kind: 'img', src, n: Date.now() }; }, to), () => notify('Không đọc được ảnh này.')); }} />
      <input ref={logoInput} type="file" accept="image/png,image/jpeg,image/gif,image/svg+xml,image/webp" hidden onChange={(e) => {
        const f = e.target.files?.[0];
        if (!f) return;
        const r = new FileReader();
        r.onload = () => insertLogo(String(r.result));
        r.readAsDataURL(f);
        e.target.value = '';
      }} />
      {dialog === 'symbol' && <SymbolDialog onClose={() => setDialog(null)} onInsert={(c, sy) => { const h = symSpan(c, sy); if (h) insertText(c, h); else { restore(); document.execCommand('insertText', false, c); } }} />}
      {dialog === 'find' && <FindReplaceDialog tab={findTab} shared={findSharedOpen.current} roots={docRoots} savedRange={() => savedRange.current} onClose={() => { shareFind({ open: false }); setDialog(null); clearMarks(); }} onChanged={() => { afterChange(); }} replaceHf={replaceHf} track={track ? trackStamp : null} onPick={(r) => { savedRange.current = r; }} goto={gotoItem} bookmarks={bookmarks} />}
      {objDlg && <ObjLayoutDialog el={objDlg} zoom={zoom} onClose={() => setObjDlg(null)} onDone={() => { setObjDlg(null); objChanged(); }} />}
      {chartEdit && <ChartDialog init={chartEdit.spec} theme={pal.c} onClose={() => setChartEdit(null)} onDone={(spec) => {
        if (chartEdit.el) { chartEdit.el.dataset.chart = encodeSpec(spec); chartEdit.el.innerHTML = chartSvg(spec, pal.c); afterChange(); }
        else insertHTML(chartHtml(spec, pal.c) + '&nbsp;');
        setChartEdit(null);
      }} />}
      {smart && <SmartDialog look={wrLook()} edit={smart.sh} onClose={() => setSmart(null)} onOk={putSmart} />}
      {shot && <ScreenshotPanel at={shot} onClose={() => setShot(null)} onShot={(u, n) => { restore(); void insertImage(u, n); }} />}
      {diagram && <DiagramDialog init={diagramOf(diagram.el)} color={pal.c[0]} onClose={() => setDiagram(null)} onInsert={(svg) => { const el = diagram.el; setDiagram(null); if (el) void editGfx(el, svg); else void insertGfx(svg, 'Sơ đồ'); }} />}
      {t2t && <TextToTableDialog blocks={t2t} onClose={() => setT2t(null)} onOk={(o) => doTextToTable(t2t, o)} />}
      {splitDlg && <SplitCellsDialog cells={splitDlg} onClose={() => setSplitDlg(null)} onOk={(c, r, m) => doSplit(splitDlg, c, r, m)} />}
      {t2x && <TableToTextDialog table={t2x} hasNested={!!t2x.querySelector('table')} onClose={() => setT2x(null)} onOk={(sep, n) => doTableToText(t2x, sep, n)} />}
      {tprops && <TablePropsDialog table={tprops.t} cells={tprops.cells} tab={tprops.tab} onClose={() => setTprops(null)} onDone={() => { setTprops(null); clearCellSel(); afterChange(); }} onBorders={() => setBdlg({ tab: 'obj', obj: { table: tprops.t, cells: tprops.cells, paras: [] } })} />}
      {dialog === 'table' && <TableDialog onClose={() => setDialog(null)} onInsert={(r, c) => { setDialog(null); insertTableAt(r, c); }} />}
      {dialog === 'spell' && <SpellDialog segments={spellSegs} onReplace={spellReplace} onClose={() => setDialog(null)} />}
      {dialog === 'bm' && <BookmarkDialog list={bookmarks()} onAdd={(n) => { setDialog(null); addBookmark(n); }} onGo={(id) => { setDialog(null); goBookmark(id); }} onRemove={removeBookmark} onClose={() => setDialog(null)} />}
      {dialog === 'xref' && <XrefDialog targets={xrefTargets()} onInsert={(t, what) => { setDialog(null); insertXref(t, what); }} onClose={() => setDialog(null)} />}
      {dialog === 'link' && <LinkDialog places={xrefTargets().filter((t) => t.kind === 'Đề mục' || t.kind === 'Dấu trang')} initText={savedRange.current && !savedRange.current.collapsed ? savedRange.current.toString() : ''} onClose={() => setDialog(null)}
        onInsert={(url, text) => { setDialog(null); insertHTML(`<a href="${encodeURI(url)}">${(text || url).replace(/&/g, '&amp;').replace(/</g, '&lt;')}</a>`); }}
        onPlace={(t, text) => { setDialog(null); const ed = bodyRef.current; if (!ed) return; restore(); const sl = window.getSelection(); const keep = sl?.rangeCount ? sl.getRangeAt(0).cloneRange() : null; const id = t.el.matches('a.bm') ? t.id : ensureAnchor(t.el, ed); if (keep) { sl!.removeAllRanges(); sl!.addRange(keep); } insertHTML(`<a href="#${encodeURIComponent(id)}">${(text || t.text).replace(/&/g, '&amp;').replace(/</g, '&lt;')}</a>`); }} />}
      {bdlg && <BorderDialog value={curBorder} scope={borderScope} hasCover={hasCover} tab={bdlg.tab} obj={bdlg.obj} onClose={() => setBdlg(null)} onApply={(pg, ob) => { if (pg) applyBorder(pg.b, pg.scope); if (ob && bdlg.obj) { applyObj(bdlg.obj, ob); if (ob.setting === 'none' && ob.scope !== 'para') setTblGrid(true); afterChange(); } setBdlg(null); }} />}
      {dialog === 'setup' && (() => {
        const brks = secBrkEls();
        const geos = [...brks.map((b) => readSecGeo(b) ?? geoOf(setup)), geoOf(setup)];
        const cur = caretSec();
        return <PageSetupDialog value={{ ...setup, ...geos[Math.min(cur, geos.length - 1)] }} multiSec={brks.length > 0}
          groups={{ portrait: geos.find((g) => !isLand(g)), landscape: geos.find((g) => isLand(g)) }}
          onClose={() => setDialog(null)}
          onApply={(s, to) => {
            setDialog(null);
            const g = geoOf(s);
            const { paper: _p, custom: _c, landscape: _l, m: _m, hdrDist: _h, ftrDist: _f, ...extra } = s; // eslint-disable-line @typescript-eslint/no-unused-vars
            applyGeo(() => (to === 'portrait' ? orientGeo(g, false) : to === 'landscape' ? orientGeo(g, true) : g), to === 'sec' && !brks.length ? 'all' : to, extra);
          }} onBorders={openBorders('border')} />;
      })()}
      {dialog === 'pnpos' && <PnPosDialog value={setup.pnPos ?? null} pw={pwMm} ph={phMm} oddEven={setup.diffOddEven} onClose={() => setDialog(null)} onApply={(p) => { applyPnPos(p); setDialog(null); }} />}
      {dialog === 'capnum' && <CapNumDialog init={capNow()} chapters={(l) => { const hs = Array.from(bodyRef.current?.querySelectorAll<HTMLElement>(HEAD_QUERY) ?? []).filter((h) => !h.closest('.toc') && headLevelOf(h) === l); return hs.some((h) => headNumeral(h)); }} onClose={() => setDialog(null)} onApply={(n) => { applyCapNum(n); setDialog(null); }} />}
      {dialog === 'pnum' && <PnumDialog secs={secs.map((d, i) => { const r = secPages(i); return { name: secName(i), pages: r ? `trang ${pageLabel(r[0])}–${pageLabel(r[1])}` : '', pn: d.pn }; })} cur={curSec()} hasCover={hasCover} onClose={() => setDialog(null)} onApply={(target, pn) => { applyPn(target, pn); setDialog(null); }} />}
      {pasteUi && scrollEl && <PasteOptions key={pasteUi.key} at={pasteUi.at} x={pasteUi.x} host={scrollEl} mode={pasteUi.mode} onPick={repaste} onClose={() => setPasteUi(null)} />}
      {dialog === 'wm' && <WatermarkDialog value={watermark} area={wmArea} page={{ w: pw * 0.75, h: ph * 0.75 }} onClose={() => setDialog(null)} onApply={(w) => { applyWatermark(w); setDialog(null); }} />}
      {dialog === 'pspace' && <SpacingDialog init={{ before: paraDef ? paraDef.before : sp.before, after: paraDef ? paraDef.after : sp.after, ls: docLh }} onClose={() => setDialog(null)} onApply={(v) => { setDialog(null); oneChange(() => applySpacing(v, 'custom')); }} />}
      {altDlg && <AltDialog el={altDlg} onClose={() => setAltDlg(null)} onApply={(v, deco) => { setAlt(altDlg, v, deco); setAltDlg(null); afterChange(); }} />}
      {dialog === 'words' && <WordsDialog roots={[coverRef.current, bodyRef.current]} notes={footnotes} pages={pagesN + (hasCover ? 1 : 0)} range={savedRange.current} onClose={() => setDialog(null)} />}
      {buDlg && <BulletDialog init={(() => { const u = curUls()[0]; return u ? readBullets(u) : null; })()} onClose={() => { mkAct.current = null; setBuDlg(false); }}
        onApply={(o) => { setBuDlg(false); const mk = mkAct.current; mkAct.current = null; if (mk && o.scope === 'level') { markKind(mk, { sym: o.lv[0] }); if (o.color) { markSame(mk).forEach((e) => setMarkFmt(e, { c: o.color })); markDone(mk.el); } return; } restore(); let uls = curUls(); if (!uls.length) { if (!relistSel('ul')) document.execCommand('insertUnorderedList'); uls = curUls(); }
          uls.forEach((u) => { if (o.scope === 'level') setUlBullet(u, o.lv[0], o.color); else setListBullets(u, o.lv, o.color); });
          setLastBu(o.lv[0]); setRecentBu((r) => [o.lv[0], ...r.filter((x) => x !== o.lv[0])].slice(0, 6)); afterChange(); refresh(); }} />}
      {headDlg && <HeadNumDialog init={headNum} onClose={() => setHeadDlg(false)} onApply={(sp) => { setHeadDlg(false); toggleHeadNum(sp); }} />}
      {authorDlg && <AuthorDialog init={authorDlg} me={meName} authors={[...new Set([meName, ...comments.map((c) => c.author), ...revs.filter((r) => r.kind !== 'cmt').map((r) => r.author)])]} count={(a) => comments.filter((c) => c.author === a).length} total={comments.length} onClose={() => setAuthorDlg(null)} onApply={renameAuthor} />}
      {dialog === 'font' && <FontDialog fonts={FONTS} init={{ ...defaultFontSpec(fmt.font, +fmt.size.replace(',', '.') || 13), style: fmt.b && fmt.i ? 'bi' : fmt.b ? 'b' : fmt.i ? 'i' : 'r', sup: fmt.sup, sub: fmt.sub, strike: fmt.s, ul: fmt.u ? 'single' : 'none', ...fontAtSel() }}
        onClose={() => setDialog(null)}
        mixStrike={mixedStrike()}
        onApply={(f, css, deco) => { setDialog(null); if (Object.keys(css).length || deco?.hidden !== undefined) styleSelection(css as Partial<CSSStyleDeclaration>, deco?.hidden ? 'hid' : undefined, deco); }}
        onDefault={(f, scope) => { const v = { family: f.family, size: f.size }; setDocFont((p) => ({ ...v, ...(p?.kern ? { kern: true } : {}) })); touchFonts(); if (scope === 'all') { try { localStorage.setItem('poffice.writer.font', JSON.stringify(v)); } catch { /* bỏ qua */ } } notify(`Phông mặc định: ${f.family}, ${String(f.size).replace('.', ',')} pt${scope === 'all' ? ' (mọi tài liệu mới)' : ' (tài liệu này)'}.`); }} />}
      {dialog === 'para' && <ParaDialog blocks={selBlocks()} subs={(() => { const b = selBlocks(); return selParas().filter((x) => !b.includes(x)); })()} MM={MM} onClose={() => setDialog(null)} onDone={() => { setDialog(null); afterChange(); }} onTabs={() => setTabsDlg(true)}
        onDefault={(st, scope) => { setParaDef(st); if (scope === 'all') { try { localStorage.setItem('poffice.writer.para', JSON.stringify(st)); } catch { /* bỏ qua */ } } notify('Đã đặt thụt lề và giãn cách mặc định cho đoạn văn thường.'); }} />}
      {numPos && (
        <Dialog title="Vị trí dấu đầu dòng/số và chữ" onClose={() => setNumPos(null)} width={520}
          footer={<><button className="btn" onClick={() => setNumPos(null)}>Hủy</button><button className="btn primary" onClick={applyNumPos}>Đồng ý</button></>}>
          <div className="sd-grid">
            <NumPosFields marker={numPos.styleId ? styleMarker(numPos.styleId, allSt) : (getComputedStyle(numPos.blocks[0], '::before').content.replace(/^"|"$/g, '').replace(/^none$|^normal$/, '•') || '1.')} left={numPos.left} first={numPos.first} onChange={(left, first) => setNumPos({ ...numPos, left, first })} />
            {numPos.styleId && <div className="sd-f wide">Áp dụng cho
              <div className="sd-row">
                <button type="button" className={'sd-chip' + (numPos.scope === 'para' ? ' on' : '')} onClick={() => setNumPos({ ...numPos, scope: 'para' })}>{numPos.blocks.length > 1 ? `${numPos.blocks.length} đoạn đang chọn` : 'Đoạn đang chọn'}</button>
                <button type="button" className={'sd-chip' + (numPos.scope === 'style' ? ' on' : '')} onClick={() => setNumPos({ ...numPos, scope: 'style' })}>Mọi đoạn dùng kiểu “{allSt.find((x) => x.id === numPos.styleId)?.name ?? numPos.styleId}”</button>
              </div>
            </div>}
            <p className="sd-hint wide">Dòng con: chọn đoạn rồi bấm Cấp 2, Cấp 3… (dấu lùi vào, chữ vẫn cách dấu như cũ). Chỉnh cho cả kiểu để mọi đoạn cùng kiểu đổi theo.</p>
          </div>
        </Dialog>
      )}
      {styleDlg && <StyleDialog init={styleDlg.init} isNew={styleDlg.isNew} tab={styleDlg.tab} lvl={styleDlg.lvl} all={allSt} fonts={FONTS} doc={{ family: docFont?.family ?? fp.body, size: docFont?.size ?? 13 }} accent={pal.c[0]} onClose={() => setStyleDlg(null)} onSave={(d, o) => saveStyle(d, styleDlg.isNew, styleDlg.from, o)} />}
      {mmDialogs}
      {manageSt && <ManageStylesDialog all={allSt} count={countStyle} onEdit={(id) => { setManageSt(false); editStyle(id); }} onDelete={(id) => void deleteStyle(id)} onNew={() => { setManageSt(false); newStyle(); }} onClose={() => setManageSt(false)} />}
      {tabsDlg && <TabsDialog init={(() => { try { return JSON.parse(selBlocks()[0]?.dataset.tabs ?? '[]'); } catch { return []; } })()} onClose={() => setTabsDlg(false)} onApply={(t) => { selBlocks().forEach((b) => (b.dataset.tabs = JSON.stringify(t))); setTabsDlg(false); notify(t.length ? `Đã đặt ${t.length} điểm dừng tab.` : 'Đã xóa điểm dừng tab.'); }} />}
      {tocDlg && <TocDialog fonts={FONTS} docLevels={docHeadDepth()} init={tocDlg === 'new' ? DEFAULT_TOC : readTocCfg(tocDlg)} onClose={() => setTocDlg(null)} onApply={(c0: TocCfg) => {
        const { ps: _ps, ...c } = c0; void _ps; // đã tùy chỉnh trong hộp → định dạng theo hộp, thôi theo kiểu TOC n của tệp Word
        const json = JSON.stringify(c).replace(/'/g, '&#39;');
        if (tocDlg === 'new') insertHTML(`<div class="toc" contenteditable="false" data-toc="${c.levels}" data-cfg='${json}'></div><p><br></p>`);
        else { tocDlg.dataset.cfg = JSON.stringify(c); tocDlg.dataset.toc = String(c.levels); }
        setTocDlg(null);
        setTimeout(() => relayoutRef.current(), 0);
      }} />}
      {numDlg === 'new' && <NumFormatDialog onClose={() => { mkAct.current = null; setNumDlg(null); }} onApply={(f) => { setNumDlg(null); setNumFmts((x) => [...x, f]); const m = mkAct.current; mkAct.current = null; if (m) markKind(m, { f }); else applyNum(f); }} />}
      {numDlg === 'value' && <SetValueDialog onClose={() => { mkAct.current = null; setNumDlg(null); }} onApply={(mode, v) => { setNumDlg(null); const m = mkAct.current; mkAct.current = null; if (m) markValue(m, mode, v); else setNumValue(mode, v); }} />}
    </>
  );
}

/* ================= hộp thoại và thành phần phụ ================= */

function DiagramDialog(p: { init: DiagramSpec | null; color: string; onClose: () => void; onInsert: (svg: string) => void }) {
  const [kind, setKind] = useState<DiagramKind>(p.init?.k ?? 'process');
  const [text, setText] = useState(p.init ? p.init.t.join('\n') : 'Lập kế hoạch\nThiết kế\nXây dựng\nKiểm thử');
  const color = p.init?.c ?? p.color;
  const items = text.split('\n').map((x) => x.trim()).filter(Boolean).slice(0, 8);
  const svg = diagramSvg(kind, items, color), done = () => p.onInsert(tagDiagram(fixSvg(svg)?.svg ?? svg, { k: kind, t: items, c: color }));
  const kinds: [DiagramKind, string][] = [['process', 'Quy trình'], ['cycle', 'Chu trình'], ['hierarchy', 'Phân cấp (dòng đầu là gốc)'], ['list', 'Danh sách đánh số']];
  return (
    <Dialog title={p.init ? 'Sửa sơ đồ' : 'Chèn sơ đồ'} onClose={p.onClose} width={760} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!items.length} onClick={done}>{p.init ? 'Cập nhật' : 'Chèn'}</button></>}>
      <div className="ch-dlg" style={{ gridTemplateColumns: '170px 1fr' }}>
        <div className="ch-types">{kinds.map(([k, l]) => <button key={k} className={kind === k ? 'on' : ''} onClick={() => setKind(k)}>{l}</button>)}</div>
        <div>
          <label className="field">Nội dung (mỗi dòng một ô, tối đa 8)<textarea rows={5} value={text} onChange={(e) => setText(e.target.value)} /></label>
          <div className="ch-prev" style={{ overflow: 'auto' }} dangerouslySetInnerHTML={{ __html: svg }} />
        </div>
      </div>
    </Dialog>
  );
}

/** Chèn › Bảng như Word: kiểu Table Grid – mọi ô trống, viền đen nét liền 0,5 pt (ghi rõ trên từng ô để tệp mở ở chế độ
    "bảng không viền theo tệp gốc" vẫn hiện viền, và lưu DOCX ra đúng tcBorders single 0,5 pt). Không có hàng tiêu đề tô màu. */
function makeTable(r: number, c: number) {
  const bd = 'border:0.5pt solid #000000';
  const rows = Array.from({ length: r }, () => '<tr>' + `<td style="${bd}"><br></td>`.repeat(c) + '</tr>').join('');
  return `<table class="tb"><tbody>${rows}</tbody></table><p><br></p>`;
}

function TableDialog(p: { onClose: () => void; onInsert: (r: number, c: number) => void }) {
  const [hover, setHover] = useState<[number, number] | null>(null);
  const [rows, setRows] = useState('3'), [cols, setCols] = useState('3');
  const r = Math.round(+rows), c = Math.round(+cols), ok = r >= 1 && r <= 1000 && c >= 1 && c <= 63;
  const [hr, hc] = hover ?? [r, c];
  const go = () => { if (ok) p.onInsert(r, c); };
  return (
    <Dialog title="Chèn bảng" onClose={p.onClose} width={300} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!ok} onClick={go}>OK</button></>}>
      <div className="tgrid" onMouseLeave={() => setHover(null)}>
        {Array.from({ length: 8 }, (_, y) => Array.from({ length: 10 }, (_, x) => (
          <i key={`${y}-${x}`} className={y < hr && x < hc ? 'on' : ''} onMouseEnter={() => setHover([y + 1, x + 1])} onClick={() => p.onInsert(y + 1, x + 1)} />
        )))}
      </div>
      <div className="muted center">Bảng {hover ? hover[1] : cols || '…'} × {hover ? hover[0] : rows || '…'}</div>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginTop: 10 }} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); go(); } }}>
        <label className="field">Số cột (1–63)<input type="number" min={1} max={63} value={cols} onChange={(e) => setCols(e.target.value)} /></label>
        <label className="field">Số hàng (1–1000)<input type="number" min={1} max={1000} value={rows} onChange={(e) => setRows(e.target.value)} /></label>
      </div>
    </Dialog>
  );
}

function LinkDialog(p: { places: XrefTarget[]; initText: string; onClose: () => void; onInsert: (url: string, text: string) => void; onPlace: (t: XrefTarget, text: string) => void }) {
  const [mode, setMode] = useState<'web' | 'doc'>('web');
  const [url, setUrl] = useState('https://');
  const [text, setText] = useState(p.initText);
  const [sel, setSel] = useState(0);
  const ok = mode === 'web' ? /\S/.test(url.replace(/^https?:\/\/$/, '')) : !!p.places[sel];
  return (
    <Dialog title="Chèn liên kết" onClose={p.onClose} width={520} footer={<><button className="btn" onClick={p.onClose}>Đóng</button><button className="btn primary" disabled={!ok} onClick={() => (mode === 'web' ? p.onInsert(url, text) : p.onPlace(p.places[sel], text))}>Chèn</button></>}>
      <div className="seg" role="tablist" style={{ marginBottom: 8 }}>
        <button role="tab" aria-selected={mode === 'web'} className={mode === 'web' ? 'on' : ''} onClick={() => setMode('web')}>Trang web hoặc thư điện tử</button>
        <button role="tab" aria-selected={mode === 'doc'} className={mode === 'doc' ? 'on' : ''} onClick={() => setMode('doc')}>Vị trí trong tài liệu này</button>
      </div>
      <label className="field">Văn bản hiển thị<input value={text} placeholder={mode === 'doc' ? 'Để trống: dùng tên vị trí được chọn' : ''} onChange={(e) => setText(e.target.value)} /></label>
      {mode === 'web' ? <label className="field">Địa chỉ<input value={url} onChange={(e) => setUrl(e.target.value)} /></label>
        : !p.places.length ? <p className="muted">Tài liệu chưa có đề mục hay dấu trang. Đặt con trỏ ở nơi cần dẫn tới rồi dùng Chèn › Dấu trang để tạo vị trí.</p>
          : <div className="xref-list">{p.places.map((t, i) => <button key={i} className={'xref-item' + (i === sel ? ' on' : '')} onClick={() => setSel(i)} onDoubleClick={() => p.onPlace(t, text)}><span className="xref-kind">{t.kind}</span> {raw(t.label)}</button>)}</div>}
    </Dialog>
  );
}

/** Như Word: đầu trang (chân trang) cách mép + chiều cao một dòng đầu trang lớn hơn lề trên (dưới) → chữ trong trang bị đẩy vào;
    nếu phần còn lại cho chữ quá ít thì không cho áp dụng (vượt khoảng cách tối đa). hfLine = chiều cao một dòng đầu/chân trang (mm). */
export function hfMarginCheck(s: PageSetup, hfLine = 5): { hdr: boolean; ftr: boolean; error?: string } {
  const [, h] = pageSize(s);
  const top = s.m.t + (s.gutterPos === 'top' ? s.m.gutter : 0);
  const hdr = s.hdrDist + hfLine > top + 0.05, ftr = s.ftrDist + hfLine > s.m.b + 0.05;
  const effT = Math.max(top, s.hdrDist + hfLine), effB = Math.max(s.m.b, s.ftrDist + hfLine);
  const room = h - effT - effB;
  const MIN = 10;
  if (top + s.m.b > h - MIN) return { hdr, ftr, error: `Lề trên và lề dưới quá lớn so với chiều cao trang (${Math.round(h)} mm): phải chừa ít nhất ${MIN} mm cho chữ.` };
  if (room < MIN) {
    const maxH = Math.max(0, Math.floor(h - MIN - effB - hfLine)), maxF = Math.max(0, Math.floor(h - MIN - effT - hfLine));
    return { hdr, ftr, error: `Khoảng cách đầu/chân trang vượt quá mức tối đa của lề: trang chỉ còn ${Math.max(0, Math.round(room))} mm cho chữ. Đầu trang cách mép tối đa ${maxH} mm, chân trang tối đa ${maxF} mm.` };
  }
  return { hdr, ftr };
}
type SetupScope = 'all' | 'sec' | 'fwd' | 'portrait' | 'landscape';
function PageSetupDialog(p: { value: PageSetup; multiSec?: boolean; groups?: { portrait?: SecGeo; landscape?: SecGeo }; onClose: () => void; onApply: (s: PageSetup, to: SetupScope) => void; onBorders: () => void }) {
  const [s, setS] = useState(p.value);
  const [tab, setTab] = useState<'m' | 'p' | 'l'>('m');
  // đơn vị đo dùng chung cho cả ba thẻ Lề, Giấy, Bố cục (như Word: một đơn vị cho cả hộp thoại), nhớ cho lần mở sau
  const [unit, setUnitS] = useState<'cm' | 'mm'>(() => (localStorage.getItem('poffice.writer.unit') === 'cm' ? 'cm' : 'mm'));
  const setUnit = (u: 'cm' | 'mm') => { setUnitS(u); try { localStorage.setItem('poffice.writer.unit', u); } catch { /* bỏ qua */ } };
  const f = unit === 'cm' ? 10 : 1;
  const ustep = unit === 'cm' ? 0.05 : 0.5;
  const m = (k: keyof Margins, v: number) => setS({ ...s, m: { ...s.m, [k]: Math.max(0, v * f) } });
  const uv = (v: number) => +(v / f).toFixed(2);
  const mir = s.multi === 'mirror' || s.multi === 'book';
  const [applyTo, setApplyToS] = useState<SetupScope>(p.multiSec ? 'sec' : 'all');
  // Mọi trang dọc / Mọi trang ngang: nạp khổ, lề đang có của nhóm trang đó để sửa một lần cho cả nhóm
  const setApplyTo = (v: SetupScope) => {
    setApplyToS(v);
    const g = v === 'portrait' ? p.groups?.portrait : v === 'landscape' ? p.groups?.landscape : undefined;
    if (g) setS((o) => ({ ...o, ...g, m: { ...g.m }, custom: [g.custom[0], g.custom[1]] }));
    else if (v === 'portrait' || v === 'landscape') setS((o) => rotateSetup(o, v === 'landscape'));
  };
  const group = applyTo === 'portrait' || applyTo === 'landscape';
  const [w, h] = pageSize(s);
  const sc = 120 / Math.max(w, h);
  const unitSel = <label className="field">Đơn vị<select value={unit} onChange={(e) => setUnit(e.target.value as 'cm' | 'mm')}><option value="mm">milimét (mm)</option><option value="cm">xentimét (cm)</option></select></label>;
  const chk = hfMarginCheck(s);
  const fmtU = (mm: number) => `${String(uv(mm)).replace('.', ',')} ${unit}`;
  return (
    <Dialog title="Thiết lập trang" onClose={p.onClose} width={600} footer={<><button className="btn" onClick={() => { try { localStorage.setItem('poffice.writer.setup', JSON.stringify(s)); } catch { /* bỏ qua */ } notify('Đã đặt làm mặc định cho tài liệu mới.'); }}>Đặt làm mặc định</button><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!!chk.error} title={chk.error} onClick={() => p.onApply(s, applyTo)}>OK</button></>}>
      <div className="seg">
        <button className={tab === 'm' ? 'on' : ''} onClick={() => setTab('m')}>Lề</button>
        <button className={tab === 'p' ? 'on' : ''} onClick={() => setTab('p')}>Giấy</button>
        <button className={tab === 'l' ? 'on' : ''} onClick={() => setTab('l')}>Bố cục</button>
      </div>
      <div className="ps-grid">
        <div>
          {tab === 'm' && (
            <div className="form-grid">
              {unitSel}
              <span />
              <label className="field">Trên ({unit})<input type="number" step={ustep} value={uv(s.m.t)} onChange={(e) => m('t', +e.target.value)} /></label>
              <label className="field">Dưới ({unit})<input type="number" step={ustep} value={uv(s.m.b)} onChange={(e) => m('b', +e.target.value)} /></label>
              <label className="field">{mir ? 'Trong' : 'Trái'} ({unit})<input type="number" step={ustep} value={uv(s.m.l)} onChange={(e) => m('l', +e.target.value)} /></label>
              <label className="field">{mir ? 'Ngoài' : 'Phải'} ({unit})<input type="number" step={ustep} value={uv(s.m.r)} onChange={(e) => m('r', +e.target.value)} /></label>
              <label className="field">Lề đóng gáy ({unit})<input type="number" step={ustep} value={uv(s.m.gutter)} onChange={(e) => m('gutter', +e.target.value)} /></label>
              <label className="field">Vị trí gáy<VisualSelect value={s.gutterPos ?? 'left'} disabled={mir} onChange={(v) => setS({ ...s, gutterPos: v })} options={[{ value: 'left' as const, label: 'Trái', icon: gutterIcon(false) }, { value: 'top' as const, label: 'Trên', icon: gutterIcon(true) }]} /></label>
              <label className="field">Hướng<VisualSelect value={s.landscape ? 'n' : 'd'} disabled={group} onChange={(v) => setS(rotateSetup(s, v === 'n'))} options={[{ value: 'd', label: 'Dọc', icon: orientIcon(false) }, { value: 'n', label: 'Ngang', icon: orientIcon(true) }]} /></label>
              <label className="field">Nhiều trang<VisualSelect value={s.multi ?? 'normal'} onChange={(v) => setS({ ...s, multi: v, gutterPos: v === 'normal' ? s.gutterPos : 'left', landscape: v === 'book' ? true : s.landscape })} options={([['normal', 'Bình thường'], ['mirror', 'Lề đối xứng (in 2 mặt)'], ['two', '2 trang trên một tờ'], ['book', 'Gấp sách']] as [NonNullable<PageSetup['multi']>, string][]).map(([v, l]) => ({ value: v, label: l, icon: multiPageIcon(v) }))} /></label>
              {s.multi === 'book' && <div className="muted small" style={{ gridColumn: '1 / -1' }}>Gấp sách: khổ ngang, mỗi tờ in 2 trang, gấp đôi ở giữa; lề trong/ngoài đối xứng.</div>}
            </div>
          )}
          {tab === 'p' && (
            <div className="form-grid">
              <label className="field">Khổ giấy<select value={s.paper} onChange={(e) => setS({ ...s, paper: e.target.value })}>{Object.keys(PAPERS).map((k) => <option key={k}>{k}</option>)}<option>Tùy chỉnh</option></select></label>
              <span />
              {unitSel}
              <span />
              <label className="field">Rộng ({unit})<input type="number" step={ustep} value={uv(s.paper === 'Tùy chỉnh' ? s.custom[0] : PAPERS[s.paper][0])} disabled={s.paper !== 'Tùy chỉnh'} onChange={(e) => setS({ ...s, custom: [Math.max(10, +e.target.value * f), s.custom[1]] })} /></label>
              <label className="field">Cao ({unit})<input type="number" step={ustep} value={uv(s.paper === 'Tùy chỉnh' ? s.custom[1] : PAPERS[s.paper][1])} disabled={s.paper !== 'Tùy chỉnh'} onChange={(e) => setS({ ...s, custom: [s.custom[0], Math.max(10, +e.target.value * f)] })} /></label>
              <label className="field">Nguồn giấy – trang đầu<select><option>Khay mặc định</option><option>Khay 1</option><option>Nạp tay</option></select></label>
              <label className="field">Các trang khác<select><option>Khay mặc định</option><option>Khay 1</option></select></label>
            </div>
          )}
          {tab === 'l' && (
            <div className="form-grid">
              <label className="field">Section bắt đầu<select><option>Trang mới</option><option>Liên tục</option><option>Trang chẵn</option><option>Trang lẻ</option></select></label>
              <span />
              <label className="check"><input type="checkbox" checked={s.diffOddEven} onChange={(e) => setS({ ...s, diffOddEven: e.target.checked })} /> Đầu/chân trang khác ở trang chẵn và lẻ</label>
              <label className="check"><input type="checkbox" checked={s.diffFirst} onChange={(e) => setS({ ...s, diffFirst: e.target.checked })} /> Trang đầu khác</label>
              {unitSel}
              <span />
              <label className="field">Đầu trang cách mép ({unit})<input type="number" step={ustep} min={0} value={uv(s.hdrDist)} onChange={(e) => setS({ ...s, hdrDist: Math.max(0, +e.target.value * f) })} /></label>
              <label className="field">Chân trang cách mép ({unit})<input type="number" step={ustep} min={0} value={uv(s.ftrDist)} onChange={(e) => setS({ ...s, ftrDist: Math.max(0, +e.target.value * f) })} /></label>
              {(chk.hdr || chk.ftr) && !chk.error && (
                <div className="dlg-note warn" role="status" style={{ gridColumn: '1 / -1' }}>
                  {chk.hdr && <div>Đầu trang cách mép {fmtU(s.hdrDist)} cộng chiều cao đầu trang vượt lề trên {fmtU(s.m.t)}: chữ trong trang tự đẩy xuống dưới đầu trang.</div>}
                  {chk.ftr && <div>Chân trang cách mép {fmtU(s.ftrDist)} cộng chiều cao chân trang vượt lề dưới {fmtU(s.m.b)}: chữ cuối trang tự đẩy lên trên chân trang.</div>}
                </div>
              )}
              <label className="field">Căn dọc (section 1 – trang bìa)<VisualSelect value={s.coverVAlign} onChange={(v) => setS({ ...s, coverVAlign: v })} options={([['top', 'Trên'], ['center', 'Giữa'], ['justify', 'Đều'], ['bottom', 'Dưới']] as [PageSetup['coverVAlign'], string][]).map(([v, l]) => ({ value: v, label: l, icon: vAlignIcon(v) }))} /></label>
              <label className="field">Số dòng<VisualSelect value={s.lineNums} onChange={(v) => setS({ ...s, lineNums: v })} options={([['none', 'Không'], ['continuous', 'Liên tục'], ['page', 'Bắt đầu lại mỗi trang'], ['section', 'Bắt đầu lại mỗi section']] as [PageSetup['lineNums'], string][]).map(([v, l]) => ({ value: v, label: l, icon: lineNumIcon(v) }))} /></label>
              <button className="btn" onClick={p.onBorders}>Viền trang…</button>
            </div>
          )}
          {chk.error && <div className="dlg-note err" role="alert" style={{ marginTop: 10 }}>{chk.error}</div>}
          <label className="field ps-apply" style={{ marginTop: 10 }}>Áp dụng cho<select value={applyTo} onChange={(e) => setApplyTo(e.target.value as SetupScope)}>
            <option value="all">Toàn bộ tài liệu</option>
            {p.multiSec && <option value="sec">Section này</option>}
            <option value="fwd">Từ điểm này trở đi (tạo section mới)</option>
            <option value="portrait">Mọi trang dọc{p.groups?.portrait ? '' : ' (tài liệu chưa có)'}</option>
            <option value="landscape">Mọi trang ngang{p.groups?.landscape ? '' : ' (tài liệu chưa có)'}</option>
          </select></label>
          {group && <div className="muted small" style={{ marginTop: 4 }}>Khổ giấy, lề, khoảng cách đầu/chân trang đặt ở đây dùng chung cho mọi trang {applyTo === 'portrait' ? 'dọc' : 'ngang'} của tài liệu; trang {applyTo === 'portrait' ? 'ngang' : 'dọc'} giữ nguyên.</div>}
        </div>
        <div className="ps-prev">
          <div className="muted small">Xem trước</div>
          <div style={{ display: 'flex', gap: 4 }}>
            {(mir || s.multi === 'two' ? [0, 1] : [0]).map((i) => {
              const gt = s.gutterPos === 'top' && !mir;
              const flip = mir && i === 0; // trang trái (chẵn) của cặp đối xứng
              const sc2 = mir || s.multi === 'two' ? sc * 0.75 : sc;
              const L = (flip ? s.m.r : s.m.l + (gt ? 0 : s.m.gutter)), R = (flip ? s.m.l + s.m.gutter : s.m.r);
              return (
                <div key={i} className="ps-page" style={{ width: w * sc2, height: h * sc2 }}>
                  <div className="ps-text" style={{ top: (s.m.t + (gt ? s.m.gutter : 0)) * sc2, bottom: s.m.b * sc2, left: L * sc2, right: R * sc2 }} />
                  {s.m.gutter > 0 && <div className="ps-gutter" style={gt ? { width: '100%', height: s.m.gutter * sc2, bottom: 'auto' } : flip ? { width: s.m.gutter * sc2, left: 'auto', right: 0 } : { width: s.m.gutter * sc2 }} />}
                </div>
              );
            })}
          </div>
        </div>
      </div>
    </Dialog>
  );
}

/** đổi hướng giấy trong hộp Thiết lập trang: lề xoay theo trang như Word */
function rotateSetup(s: PageSetup, land: boolean): PageSetup {
  if (s.landscape === land) return s;
  const m = s.m;
  return { ...s, landscape: land, m: land ? { ...m, t: m.l, b: m.r, l: m.b, r: m.t } : { ...m, t: m.r, b: m.l, l: m.t, r: m.b } };
}

const PN_TPLS: [string, string][] = [['{PAGE}', '1'], ['Trang {PAGE}', 'Trang 1'], ['– {PAGE} –', '– 1 –'], ['{PAGE}/{PAGES}', '1/9'], ['Trang {PAGE}/{PAGES}', 'Trang 1/9']];
/** Vị trí số trang tùy chỉnh: chọn vùng, căn, khoảng cách tới mép giấy (mm); xem trước hai trang đối diện */
function PnPosDialog(p: { value: PnPos | null; pw: number; ph: number; oddEven: boolean; onClose: () => void; onApply: (v: PnPos | null) => void }) {
  const [v, setV] = useState<PnPos>(p.value ?? { zone: 'ftr', align: 'outside', side: 25, edge: 10, tpl: '{PAGE}', size: 11 });
  const set = (x: Partial<PnPos>) => setV((o) => { const n = { ...o, ...x }; if (n.zone === 'side' && n.align === 'center') n.align = 'outside'; return n; });
  const side = v.zone === 'side';
  const ZONES: [PnPos['zone'], string, string][] = [['hdr', 'Đầu trang', 'Trên cùng trang'], ['ftr', 'Chân trang', 'Dưới cùng trang'], ['side', 'Cạnh bên', 'Chữ xoay 90° – trang ngang đóng quyển']];
  const ALIGNS: [PnPos['align'], string][] = [['left', 'Trái'], ['center', 'Giữa'], ['right', 'Phải'], ['inside', 'Bên trong (gáy)'], ['outside', 'Bên ngoài']];
  // xem trước: trang chẵn (trái) và trang lẻ (phải) của quyển đóng gáy giữa
  const W = 120, sc = W / p.pw, H = p.ph * sc;
  const mark = (n: number, ox: number) => {
    const sd = pnPosSide(v, n);
    const fs = Math.max(6, (v.size ?? 11) * 0.3528 * sc * 1.1);
    const label = v.tpl.replace('{PAGE}', String(n)).replace('{PAGES}', '9');
    if (side) {
      const x = ox + (sd === 'left' ? v.side * sc + fs * 0.6 : W - v.side * sc - fs * 0.6);
      return <text x={x} y={H / 2} fontSize={fs} textAnchor="middle" dominantBaseline="middle" fill="var(--acc)" fontWeight={700} transform={`rotate(${sd === 'left' ? 90 : -90} ${x} ${H / 2})`}>{label}</text>;
    }
    const y = v.zone === 'hdr' ? v.edge * sc + fs : H - v.edge * sc;
    const x = sd === 'left' ? ox + v.side * sc : sd === 'right' ? ox + W - v.side * sc : ox + W / 2;
    return <text x={x} y={y} fontSize={fs} textAnchor={sd === 'left' ? 'start' : sd === 'right' ? 'end' : 'middle'} fill="var(--acc)" fontWeight={700}>{label}</text>;
  };
  return (
    <Dialog title="Vị trí số trang" onClose={p.onClose} width={600} footer={<>{p.value && <button className="btn" onClick={() => p.onApply(null)}>Bỏ vị trí tùy chỉnh</button>}<span style={{ flex: 1 }} /><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(v)}>OK</button></>}>
      <div className="pnpos">
        <div className="pnpos-form">
          <div className="field">Vùng đặt số trang
            <div className="pnpos-tiles">{ZONES.map(([z, l, d]) => <button key={z} type="button" title={d} className={'pn-fmt' + (v.zone === z ? ' on' : '')} onClick={() => set({ zone: z })}>{pageNumIcon(z === 'hdr' ? 'tc' : z === 'ftr' ? 'bc' : 'fmt')}<span>{l}</span></button>)}</div>
          </div>
          <div className="field">Căn
            <div className="pnpos-tiles five">{ALIGNS.filter(([a]) => !(side && a === 'center')).map(([a, l]) => <button key={a} type="button" className={'pn-fmt' + (v.align === a ? ' on' : '')} onClick={() => set({ align: a })}><span>{l}</span></button>)}</div>
          </div>
          <div className="form-grid">
            <label className="field">{side ? 'Cách mép giấy bên (mm)' : 'Cách mép giấy trái/phải (mm)'}<input type="number" min={0} max={80} step={0.5} value={v.side} disabled={!side && v.align === 'center'} onChange={(e) => set({ side: Math.max(0, +e.target.value || 0) })} /></label>
            {!side && <label className="field">{v.zone === 'hdr' ? 'Cách mép giấy trên (mm)' : 'Cách mép giấy dưới (mm)'}<input type="number" min={0} max={80} step={0.5} value={v.edge} onChange={(e) => set({ edge: Math.max(0, +e.target.value || 0) })} /></label>}
            <label className="field">Mẫu<select value={v.tpl} onChange={(e) => set({ tpl: e.target.value })}>{PN_TPLS.map(([t, l]) => <option key={t} value={t}>{l}</option>)}</select></label>
            <label className="field">Cỡ chữ (pt)<input type="number" min={6} max={36} value={v.size ?? 11} onChange={(e) => set({ size: Math.max(6, +e.target.value || 11) })} /></label>
          </div>
        </div>
        <div className="pnpos-prev">
          <svg width={W * 2 + 14} height={H + 26} viewBox={`-2 -2 ${W * 2 + 14} ${H + 26}`}>
            <rect x={0} y={0} width={W} height={H} fill="#fff" stroke="#94a3b8" />
            <rect x={W + 10} y={0} width={W} height={H} fill="#fff" stroke="#94a3b8" />
            <line x1={W + 5} x2={W + 5} y1={-2} y2={H + 2} stroke="var(--acc)" strokeDasharray="3 2" />
            {[0.25, 0.4, 0.55, 0.7].map((f) => <g key={f}><line x1={W * 0.2} x2={W * 0.85} y1={H * f} y2={H * f} stroke="#cbd5e1" strokeWidth={3} /><line x1={W + 10 + W * 0.15} x2={W + 10 + W * 0.8} y1={H * f} y2={H * f} stroke="#cbd5e1" strokeWidth={3} /></g>)}
            {mark(2, 0)}{mark(3, W + 10)}
            <text x={W / 2} y={H + 16} fontSize={10} textAnchor="middle" fill="#64748b">Trang chẵn</text>
            <text x={W + 10 + W / 2} y={H + 16} fontSize={10} textAnchor="middle" fill="#64748b">Trang lẻ</text>
          </svg>
          <div className="muted small">Gáy sách ở giữa (nét đứt). {v.align === 'inside' || v.align === 'outside' ? (p.oddEven ? 'Số trang đổi bên theo trang chẵn/lẻ.' : 'Khi bấm OK sẽ bật "Trang chẵn và lẻ khác" để số trang đổi bên.') : ''} Khoảng cách tính từ mép giấy, không phụ thuộc lề.</div>
        </div>
      </div>
    </Dialog>
  );
}
const PN_FMTS: [PageSetup['numFmt'], string][] = [['1', '1, 2, 3'], ['i', 'i, ii, iii'], ['I', 'I, II, III'], ['a', 'a, b, c'], ['A', 'A, B, C']];
/** Chương bắt đầu bằng kiểu nào, dấu phân cách – dùng chung cho số trang và số chú thích */
function ChapFields(p: { l?: number; s?: string; onChange: (l: number, s: string) => void }) {
  return (
    <div className="chap-f">
      <label className="field">Chương bắt đầu bằng kiểu<select disabled={!p.l} value={p.l ?? 1} onChange={(e) => p.onChange(+e.target.value, p.s ?? '-')}>{[1, 2, 3, 4, 5, 6].map((l) => <option key={l} value={l}>Đề mục {l}</option>)}</select></label>
      <label className="field">Dấu phân cách<select disabled={!p.l} value={p.s ?? '-'} onChange={(e) => p.onChange(p.l ?? 1, e.target.value)}>{CAP_SEPS.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select></label>
    </div>);
}
/** Đánh số chú thích Hình, Bảng */
function CapNumDialog(p: { init: CapNum; chapters: (l: number) => boolean; onClose: () => void; onApply: (n: CapNum) => void }) {
  const [n, setN] = useState<CapNum>(p.init);
  const ex = (c: number, i: number) => (n.l ? c + (n.l > 1 ? '.1'.repeat(n.l - 1) : '') + n.sep : '') + fmtNumber(i, ({ ROMAN: 'upper-roman', roman: 'lower-roman', ALPHABETIC: 'upper-alpha', alphabetic: 'lower-alpha' } as Record<string, string>)[n.f] ?? 'decimal');
  return (
    <Dialog title="Đánh số chú thích" width={400} onClose={p.onClose} footer={<><button className="btn primary" onClick={() => p.onApply(n)}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <label className="field">Định dạng<select value={n.f} onChange={(e) => setN({ ...n, f: e.target.value })}>{CAP_FMTS.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select></label>
      <label className="check"><input type="checkbox" checked={!!n.l} onChange={(e) => setN(e.target.checked ? { f: n.f, l: 1, sep: '-' } : { f: n.f })} /> Kèm số chương</label>
      <ChapFields l={n.l} s={n.sep} onChange={(l, sep) => setN({ ...n, l, sep })} />
      <div className="muted small">Ví dụ: Hình {ex(2, 1)}, Bảng {ex(1, 3)}</div>
      {!!n.l && !p.chapters(n.l) && <div className="cap-warn">Tài liệu chưa có đề mục cấp {n.l} được đánh số, nên số chương sẽ là 0. Hãy đánh số đề mục trước.</div>}
    </Dialog>);
}
function PnumDialog(p: { secs: { name: string; pages: string; pn: SecPn }[]; cur: number; hasCover: boolean; onClose: () => void; onApply: (target: number | 'all', pn: SecPn) => void }) {
  const [target, setTarget] = useState<number | 'all'>(p.secs.length > 1 ? p.cur : 0);
  const base = p.secs[target === 'all' ? 0 : target]?.pn ?? { restart: true, start: 1, fmt: '1' as const };
  const [f, setF] = useState(base.fmt);
  const [restart, setRestart] = useState(target === 0 || target === 'all' ? true : base.restart);
  const [st, setSt] = useState(base.start), [chap, setChap] = useState(base.chap);
  const pick = (t: number | 'all') => { const b = p.secs[t === 'all' ? 0 : t].pn; setTarget(t); setF(b.fmt); setRestart(t === 0 || t === 'all' ? true : b.restart); setSt(b.start); setChap(b.chap); };
  const first = target === 0 || target === 'all';
  return (
    <Dialog title="Định dạng số trang" onClose={p.onClose} width={440} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(target, { restart: first || restart, start: st, fmt: f, ...(chap ? { chap } : {}) })}>OK</button></>}>
      {p.secs.length > 1 && (
        <label className="field">Áp dụng cho
          <select value={String(target)} onChange={(e) => pick(e.target.value === 'all' ? 'all' : +e.target.value)}>
            {p.secs.map((x, i) => <option key={i} value={i}>{raw(x.name)}{x.pages ? ` (${x.pages})` : ''}</option>)}
            <option value="all">Cả tài liệu (đánh số liên tục)</option>
          </select>
        </label>
      )}
      <div className="field">Kiểu số
        <div className="pn-fmts">
          {PN_FMTS.map(([v, l]) => <button key={v} type="button" className={'pn-fmt' + (f === v ? ' on' : '')} onClick={() => setF(v)}><b>{l.split(', ')[0]}</b><span>{l}, …</span></button>)}
        </div>
      </div>
      <div className="field">Đánh số trang
        <label className="check"><input type="radio" name="pnr" disabled={first} checked={!first && !restart} onChange={() => setRestart(false)} /> Tiếp theo section trước{first ? ' (không có section trước)' : ''}</label>
        <label className="check"><input type="radio" name="pnr" checked={first || restart} onChange={() => setRestart(true)} /> Bắt đầu từ <input type="number" min={0} value={st} onChange={(e) => { setSt(Math.max(0, +e.target.value || 0)); setRestart(true); }} style={{ width: 70 }} /></label>
      </div>
      <label className="check"><input type="checkbox" checked={!!chap} onChange={(e) => setChap(e.target.checked ? { l: 1, s: '-' } : undefined)} /> Kèm số chương</label>
      <ChapFields l={chap?.l} s={chap?.s} onChange={(l, s) => setChap({ l, s })} />
      <div className="muted small">{target === 'all' ? 'Mọi section dùng cùng kiểu số, đánh liên tục từ section đầu.' : `Chỉ áp dụng cho ${p.secs[target]?.name}.`}{p.hasCover ? ' Trang bìa không đánh số.' : ''}</div>
    </Dialog>
  );
}

export type { ReactNode };


/* ---------- hộp thoại Dấu trang ---------- */
function BookmarkDialog(p: { list: string[]; onAdd: (name: string) => void; onGo: (id: string) => void; onRemove: (id: string) => void; onClose: () => void }) {
  const [name, setName] = useState('');
  const [list, setList] = useState(p.list);
  return (
    <Dialog title="Dấu trang" width={440} onClose={p.onClose} footer={<><button className="btn" onClick={p.onClose}>Đóng</button><button className="btn primary" disabled={!name.trim()} onClick={() => p.onAdd(name)}>Thêm</button></>}>
      <label className="field">Tên dấu trang<input autoFocus value={name} onChange={(e) => setName(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && name.trim() && p.onAdd(name)} placeholder="vd: muc_bang" /></label>
      <div className="bm-list">
        {list.length === 0 && <div className="muted">Chưa có dấu trang nào trong tài liệu.</div>}
        {list.map((b) => <div key={b} className="bm-row"><span>{b}</span><button className="link-btn" onClick={() => p.onGo(b)}>Đi tới</button><button className="link-btn" onClick={() => { p.onRemove(b); setList((l) => l.filter((x) => x !== b)); }}>Xóa</button></div>)}
      </div>
      <p className="muted">Dấu trang được ghi vào DOCX (bookmark) và dùng cho Tham chiếu chéo, Liên kết trong tài liệu.</p>
    </Dialog>
  );
}
/* ---------- hộp thoại Tham chiếu chéo ---------- */
type XrefT = XrefTarget;
function XrefDialog(p: { targets: XrefT[]; onInsert: (t: XrefT, what: 'text' | 'num' | 'page') => void; onClose: () => void }) {
  const kinds = Array.from(new Set(p.targets.map((t) => t.kind)));
  const [kind, setKind] = useState(kinds[0] ?? 'Đề mục');
  const [what, setWhat] = useState<'text' | 'num' | 'page'>('text');
  const list = p.targets.filter((t) => t.kind === kind);
  const [sel, setSel] = useState(0);
  return (
    <Dialog title="Tham chiếu chéo" width={560} onClose={p.onClose} footer={<><button className="btn" onClick={p.onClose}>Đóng</button><button className="btn primary" disabled={!list[sel]} onClick={() => p.onInsert(list[sel], what)}>Chèn</button></>}>
      {!p.targets.length ? <p className="muted">Tài liệu chưa có đề mục, chú thích, dấu trang hay chú thích cuối trang để tham chiếu.</p> : (
        <>
          <div className="row" style={{ gap: 10 }}>
            <label className="field">Loại tham chiếu<select value={kind} onChange={(e) => { setKind(e.target.value); setSel(0); }}>{kinds.map((k) => <option key={k}>{k}</option>)}</select></label>
            <label className="field">Chèn tham chiếu tới<select value={what} onChange={(e) => setWhat(e.target.value as typeof what)}><option value="text">Nội dung (tên đề mục, chú thích)</option><option value="num">Số (số đề mục, "Bảng 3", "Hình 2")</option><option value="page">Số trang</option></select></label>
          </div>
          <div className="xref-list">{list.map((t, i) => <button key={t.id + i} className={'xref-item' + (i === sel ? ' on' : '')} onClick={() => setSel(i)} onDoubleClick={() => p.onInsert(t, what)}>{raw(t.label)}</button>)}</div>
          <p className="muted">Tham chiếu tự đổi theo khi số đề mục, tên đề mục hoặc số trang thay đổi. Ctrl+bấm vào tham chiếu để nhảy tới nơi được dẫn.</p>
        </>
      )}
    </Dialog>
  );
}

type AuthorChange = { scope: 'one' | 'author' | 'all'; cid?: string; from?: string; to: string; alsoTc: boolean; setDefault: boolean };
/** Hộp thoại Đổi tên người nhận xét (sửa một, sửa hàng loạt theo người, sửa toàn bộ) */
function AuthorDialog(p: { init: { cid?: string; author?: string }; me: string; authors: string[]; count: (a: string) => number; total: number; onClose: () => void; onApply: (o: AuthorChange) => void }) {
  const [scope, setScope] = useState<AuthorChange['scope']>(p.init.cid ? 'one' : 'author');
  const [from, setFrom] = useState(p.init.author ?? p.me);
  const [to, setTo] = useState(p.init.author ?? p.me);
  const [alsoTc, setAlsoTc] = useState(true);
  const [setDefault, setSetDefault] = useState(!p.init.cid);
  const ok = to.trim().length > 0;
  return (
    <Dialog title="Đổi tên người nhận xét" onClose={p.onClose} width={460}
      footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!ok} onClick={() => p.onApply({ scope, cid: p.init.cid, from, to: to.trim(), alsoTc, setDefault })}>Đổi tên</button></>}>
      <div className="form-grid one">
        <label>Tên mới<input autoFocus value={to} onChange={(e) => setTo(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && ok) p.onApply({ scope, cid: p.init.cid, from, to: to.trim(), alsoTc, setDefault }); }} /></label>
        <fieldset className="radio-col">
          <legend>Áp dụng cho</legend>
          {p.init.cid && <label><input type="radio" checked={scope === 'one'} onChange={() => setScope('one')} /> Chỉ nhận xét đang chọn</label>}
          <label><input type="radio" checked={scope === 'author'} onChange={() => setScope('author')} /> Mọi nhận xét của
            <select value={from} onChange={(e) => { setFrom(e.target.value); setScope('author'); }} style={{ marginLeft: 6 }}>
              {p.authors.map((a) => <option key={a} value={a}>{a} ({p.count(a)})</option>)}
            </select>
          </label>
          <label><input type="radio" checked={scope === 'all'} onChange={() => setScope('all')} /> Toàn bộ nhận xét trong tài liệu ({p.total})</label>
        </fieldset>
        <label className="chk"><input type="checkbox" checked={alsoTc} disabled={scope === 'one'} onChange={(e) => setAlsoTc(e.target.checked)} /> Đổi cả tên ở các thay đổi được theo dõi (chèn/xóa)</label>
        <label className="chk"><input type="checkbox" checked={setDefault} onChange={(e) => setSetDefault(e.target.checked)} /> Dùng tên này cho nhận xét và thay đổi mới (tên người dùng)</label>
      </div>
    </Dialog>
  );
}

/** Văn bản thay thế của ảnh, hình, biểu đồ: đọc cho người dùng phần mềm đọc màn hình, hiện khi ảnh không tải được */
function AltDialog(p: { el: HTMLElement; onClose: () => void; onApply: (v: string, deco: boolean) => void }) {
  const [v, setV] = useState(altOf(p.el));
  const [deco, setDeco] = useState(p.el.dataset.deco === '1');
  return (
    <Dialog title="Văn bản thay thế" width={420} onClose={p.onClose}
      footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(v.trim(), deco)}>OK</button></>}>
      <label className="field">Mô tả nội dung hình trong một, hai câu<textarea aria-label="Mô tả" rows={4} autoFocus disabled={deco} value={deco ? '' : v} onChange={(e) => setV(e.target.value)} /></label>
      <label className="chk"><input type="checkbox" checked={deco} onChange={(e) => setDeco(e.target.checked)} /> Hình trang trí, không cần mô tả</label>
    </Dialog>
  );
}

/** Bọc chữ trong vùng chọn bằng dấu (nhận xét) mà không đụng tới đoạn, ô bảng: vùng qua nhiều đoạn thì mỗi khúc chữ một dấu, như Word.
 *  Trả về phần chữ đã bọc */
function markRange(r: Range, mk: () => HTMLElement): string {
  const root = r.commonAncestorContainer, el = (root.nodeType === 1 ? root : root.parentElement!) as HTMLElement;
  if (el.closest('p, h1, h2, h3, h4, h5, h6, li') && !Array.from(el.querySelectorAll('p, h1, h2, h3, h4, h5, h6, li, table')).some((b) => r.intersectsNode(b))) {
    const m = mk(); m.appendChild(r.extractContents()); r.insertNode(m); return m.textContent ?? '';
  }
  const ts: Text[] = [], tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  for (let n = tw.nextNode(); n; n = tw.nextNode()) if (r.intersectsNode(n) && !n.parentElement!.closest('.pg-gap, .toc, [contenteditable="false"]') && n.parentElement!.closest('p, h1, h2, h3, h4, h5, h6, li, td, th')) ts.push(n as Text);
  const { startContainer: a, startOffset: i, endContainer: z, endOffset: j } = r, out: string[] = [];
  for (const t0 of ts) {
    let t = t0; const e = t0 === z ? j : t0.length, s = t0 === a ? i : 0; if (e <= s || !t0.data.slice(s, e).replace(/\u200b/g, '')) continue;
    if (e < t.length) t.splitText(e); if (s > 0) t = t.splitText(s);
    const m = mk(); t.before(m); m.appendChild(t); out.push(t.data);
  }
  return out.join(' ');
}
