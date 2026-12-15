import { useEffect, useMemo, useRef, useState } from 'react';
import {
  ClipboardPaste, Scissors, Copy, Paintbrush, Plus, LayoutTemplate, Bold, Italic, Underline, AlignLeft, AlignCenter,
  AlignRight, List, ListOrdered, RectangleHorizontal, Circle, ArrowRight, Star, Triangle, Table, Image, ChartColumn,
  Type, Omega, Monitor, Play, Presentation, Timer, Sparkles, Trash2, CopyPlus, Layers, PaintBucket, Frame,
  Grid2x2, StickyNote, BookOpen, Search, Replace, MousePointer2, Film, Music, MessageSquarePlus, SpellCheck, Eye,
  FolderPlus, ChevronDown, ChevronRight, ChevronUp, RotateCcw, Settings2, X, Calendar, Hash,
  PanelRight, Wand2, Pencil, LayoutPanelTop, Heading, SquareDashed, Palette, Clock, MousePointerClick, Repeat, Brush, Info,
} from 'lucide-react';
import { Shell } from '../shell/Shell';
import { APPS, big, ic, sel, sm, stack, type Tab } from '../shell/types';
import type { MenuItem } from '../shell/Menu';
import { colorItems } from '../shell/colors';
import { useActiveRef } from '../shell/docs';
import { Dialog, SymbolDialog, notify, soon } from '../shell/ui';
import { SpellDialog } from '../shell/SpellDialog';
import type { AppProps } from './Writer';
import {
  CLS_COLOR, CLS_LABEL, DIRS, EFFECTS, FONTS, LAYOUT_PRESETS, START_LABEL, THEMES, TRANSITIONS, animStyle, defaultMaster, expand,
  makeLayouts, newAnim, newTransition, timeline, uid, type Anim, type AnimClass, type HF, type Layout, type Master, type Ph,
  type Shape, type ShowSetup, type SlideT,
} from './slide/model';
import { SlideView, type Deck } from './slide/SlideView';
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

export default function Slide({ theme: uiTheme, setTheme, onHome, fileName, initialFile, onFileName, onDirty, openExternal, newDoc }: AppProps) {
  const activeRef = useActiveRef();
  const [slides, setSlides] = useState<SlideT[]>(() => (initialFile ? blankDeck() : initial()));
  const [cur, setCur] = useState(0);
  const [multi, setMulti] = useState<Set<number>>(new Set());
  const [objSel, setObjSel] = useState<string | null>(null);
  const [master, setMaster] = useState<Master>(defaultMaster);
  const [layouts, setLayouts] = useState<Layout[]>(makeLayouts);
  const [hf, setHf] = useState<HF>({ date: false, dateAuto: true, dateFixed: '15/12/2026', num: true, footer: true, footerText: 'P.OFFICE – Báo cáo tổng kết', notOnTitle: true });
  const [zoom, setZoom] = useState(72);
  const [view, setView] = useState<'normal' | 'sorter' | 'notes' | 'master'>('normal');
  const [masterSel, setMasterSel] = useState<string>('master');
  const [phSel, setPhSel] = useState<number | null>(null);
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set());
  const [show, setShow] = useState<null | { i: number; presenter: boolean }>(null);
  const [setup, setSetup] = useState<ShowSetup>({ loop: false, useTimings: true, showHidden: false, mode: 'full' });
  const [dlg, setDlg] = useState<null | 'spell' | 'hf' | 'setup' | 'secAdd' | 'secRename' | 'layoutRename'>(null);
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
  const snapshot = useMemo(() => JSON.stringify({ slides, master, layouts, hf }), [slides, master, layouts, hf]);
  const [savedSnap, setSavedSnap] = useState<string | null>(null);
  useEffect(() => { if (savedSnap === null && !initialFile) setSavedSnap(snapshot); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const dirty = savedSnap !== null && snapshot !== savedSnap;
  useEffect(() => { onDirty?.(dirty); }, [dirty]); // eslint-disable-line react-hooks/exhaustive-deps
  const displayName = fileRef?.name ?? fileName ?? 'Bao_cao_tong_ket.pptx';
  const picInput = useRef<HTMLInputElement>(null);
  const loadFile = async (f: OpenedFile) => {
    try {
      const x = await readPptx(f.data);
      setSlides(x.slides); setMaster(x.master); setLayouts(x.layouts); setHf(x.hf);
      setCur(0); setMulti(new Set()); setObjSel(null); setAnimSel(null); setView('normal');
      setDocKeep({ keep: x.keep, objs: x.objs, layoutParts: x.layoutParts, masterPart: x.masterPart, size: x.size, scale: x.scale, offX: x.offX, offY: x.offY });
      setUnsupported(x.unsupported); setDocTitle(x.title);
      setSavedSnap(JSON.stringify({ slides: x.slides, master: x.master, layouts: x.layouts, hf: x.hf }));
      const ref = { name: f.name, path: f.path, handle: f.handle }; setFileRef(ref); onFileName?.(f.name); addRecent(f.name, 'slide', f.path);
      if (x.unsupported.length) notify(`Đã mở ${f.name}. Có ${x.unsupported.length} loại thành phần P.Office chưa chỉnh sửa được, sẽ giữ nguyên khi lưu.`); else notify(`Đã mở ${f.name}`);
    } catch (e) { notify(`Không đọc được tệp ${f.name}: ${(e as Error).message}`); }
  };
  useEffect(() => { if (initialFile) void loadFile(initialFile); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const doSave = async (forceDialog = false) => {
    try {
      const bytes = await writePptx({ slides, master, layouts, hf, title: docTitle ?? displayName.replace(/\.[^.]+$/, ''), ...(docKeep ?? {}) });
      const ref = await saveFile(bytes, withExt(displayName, 'pptx'), [FT.pptx], fileRef ?? undefined, forceDialog);
      if (!ref) return;
      setFileRef(ref); setSavedSnap(snapshot);
      // lần lưu sau ghi lại trên chính tệp vừa ghi (master/bố cục/ảnh đã nằm trong đó)
      const again = await readPptx(bytes);
      setDocKeep({ keep: again.keep, objs: again.objs, layoutParts: again.layoutParts, masterPart: again.masterPart, size: again.size, scale: again.scale, offX: again.offX, offY: again.offY });
      setSlides((ss) => ss.map((x, i) => ({ ...x, part: again.slides[i]?.part, trRaw: undefined, timingRaw: undefined })));
      onFileName?.(ref.name); addRecent(ref.name, 'slide', ref.path);
      notify(`Đã lưu ${ref.name}`);
    } catch (e) { notify(`Không lưu được: ${(e as Error).message}`); }
  };
  const doOpen = async () => { const f = await openFile([FT.pptx, FT.docx, FT.xlsx]); if (!f) return; if (openExternal) openExternal(f); else void loadFile(f); };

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
        const sh: Shape = { id: uid(), kind: 'image', x: Math.round((960 - w) / 2), y: Math.round((540 - h) / 2), w, h, fill: 'transparent', stroke: 'transparent', src, name: file.name };
        patch({ shapes: [...s.shapes, sh] }); setObjSel(sh.id);
      };
      img.src = src;
    };
    r.readAsDataURL(file);
  };

  const deck: Deck = { master, layouts, hf };
  const s = slides[cur];
  const layoutOf = (x: SlideT) => layouts.find((l) => l.id === x.layout) ?? layouts[0];

  /* ---------- thao tác trang chiếu ---------- */
  const patch = (p: Partial<SlideT>, i = cur) => setSlides((ss) => ss.map((x, k) => (k === i ? { ...x, ...p } : x)));
  const patchSel = (fn: (x: SlideT) => Partial<SlideT>) => {
    const set = multi.size > 1 ? multi : new Set([cur]);
    setSlides((ss) => ss.map((x, k) => (set.has(k) ? { ...x, ...fn(x) } : x)));
  };
  const patchShape = (id: string, p: Partial<Shape>) => patch({ shapes: s.shapes.map((x) => (x.id === id ? { ...x, ...p } : x)) });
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
    };
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  });

  /* ---------- Ribbon ---------- */
  const shape = s.shapes.find((x) => x.id === objSel);
  const layoutMenu = (): MenuItem[] => layouts.map((l) => ({ label: l.name, checked: l.id === s.layout, onClick: () => patchSel(() => ({ layout: l.id })) }));
  const newMenu = (): MenuItem[] => [{ header: true, label: 'Chọn bố cục' }, ...layouts.map((l) => ({ label: l.name, onClick: () => newSlide(l.id) }))];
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
  const addFxMenu = (): MenuItem[] => (['in', 'em', 'out'] as AnimClass[]).flatMap((c): MenuItem[] => [{ header: true, label: CLS_LABEL[c] }, ...EFFECTS[c].map((e) => ({ label: '★ ' + e, onClick: () => setEffect(c, e, true) }))]);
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
        [sel({ id: 'tfont', label: 'Phông tiêu đề', options: FONTS, value: master.titleFont, width: 120, onChange: (v) => applyTheme({ titleFont: v }) })],
        [sel({ id: 'bfont', label: 'Phông nội dung', options: FONTS, value: master.bodyFont, width: 120, onChange: (v) => applyTheme({ bodyFont: v }) })],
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
      { id: 'clip', label: 'Bộ nhớ tạm', items: [big({ id: 'paste', label: 'Dán', icon: ClipboardPaste, onClick: soon('Dán') }), stack([sm({ id: 'cut', label: 'Cắt', icon: Scissors, onClick: soon('Cắt') })], [sm({ id: 'copy', label: 'Sao chép', icon: Copy, onClick: soon('Sao chép') })], [sm({ id: 'fp', label: 'Chép định dạng', icon: Paintbrush, onClick: soon('Chép định dạng') })])] },
      { id: 'slides', label: 'Trang chiếu', items: [big({ id: 'new', label: 'Trang mới', icon: Plus, shortcut: 'Ctrl+M', onClick: () => newSlide(), menu: newMenu }), stack(
        [sm({ id: 'layout', label: 'Bố cục', icon: LayoutTemplate, menu: layoutMenu })],
        [sm({ id: 'reset', label: 'Đặt lại', icon: RotateCcw, onClick: () => notify('Đã đặt lại chỗ giữ chỗ theo bố cục “' + layoutOf(s).name + '”') })],
        [sm({ id: 'section', label: 'Phần', icon: FolderPlus, menu: sectionMenu })],
      ), stack([sm({ id: 'dup', label: 'Nhân bản', icon: CopyPlus, shortcut: 'Ctrl+D', onClick: dup })], [sm({ id: 'del', label: 'Xóa trang', icon: Trash2, onClick: del })])] },
      { id: 'font', label: 'Phông chữ', items: [stack([sel({ id: 'fn', label: 'Phông', options: FONTS, value: master.bodyFont, width: 110 }), sel({ id: 'fs', label: 'Cỡ', options: ['18', '24', '28', '32', '40'], value: '28', width: 52 })], [ic({ id: 'b', label: 'Đậm', icon: Bold, onClick: () => document.execCommand('bold') }), ic({ id: 'i', label: 'Nghiêng', icon: Italic, onClick: () => document.execCommand('italic') }), ic({ id: 'u', label: 'Gạch chân', icon: Underline, onClick: () => document.execCommand('underline') })])] },
      { id: 'para', label: 'Đoạn văn', items: [stack([ic({ id: 'ul', label: 'Dấu đầu dòng', icon: List, onClick: soon('Dấu đầu dòng') }), ic({ id: 'ol', label: 'Đánh số', icon: ListOrdered, onClick: soon('Đánh số') })], [ic({ id: 'al', label: 'Căn trái', icon: AlignLeft, onClick: () => document.execCommand('justifyLeft') }), ic({ id: 'ac', label: 'Căn giữa', icon: AlignCenter, onClick: () => document.execCommand('justifyCenter') }), ic({ id: 'ar', label: 'Căn phải', icon: AlignRight, onClick: () => document.execCommand('justifyRight') })])] },
      { id: 'draw', label: 'Vẽ', items: [stack(
        [ic({ id: 'r', label: 'Hình chữ nhật', icon: RectangleHorizontal, onClick: addShape('rect') }), ic({ id: 'e', label: 'Hình elip', icon: Circle, onClick: addShape('ellipse') }), ic({ id: 't', label: 'Tam giác', icon: Triangle, onClick: addShape('triangle') })],
        [ic({ id: 'a', label: 'Mũi tên khối', icon: ArrowRight, onClick: addShape('arrow') }), ic({ id: 's', label: 'Ngôi sao', icon: Star, onClick: addShape('star') }), ic({ id: 'tb', label: 'Hộp văn bản', icon: Type, onClick: addShape('text') })],
      ), stack([sm({ id: 'arr', label: 'Sắp xếp', icon: Layers, onClick: soon('Sắp xếp đối tượng') })], [sm({ id: 'qs', label: 'Kiểu nhanh', icon: Palette, onClick: soon('Kiểu nhanh') })])] },
      { id: 'edit', label: 'Chỉnh sửa', items: [stack([sm({ id: 'find', label: 'Tìm', icon: Search, onClick: soon('Tìm') })], [sm({ id: 'rep', label: 'Thay thế', icon: Replace, onClick: soon('Thay thế') })], [sm({ id: 'sel', label: 'Chọn', icon: MousePointer2, onClick: soon('Ngăn Chọn') })])] },
    ] },
    { id: 'insert', label: 'Chèn', keytip: 'N', groups: [
      { id: 'sl', label: 'Trang chiếu', items: [big({ id: 'new2', label: 'Trang mới', icon: Plus, onClick: () => newSlide(), menu: newMenu })] },
      { id: 'tables', label: 'Bảng', items: [big({ id: 'table', label: 'Bảng', icon: Table, onClick: soon('Bảng') })] },
      { id: 'img', label: 'Hình ảnh', items: [big({ id: 'pic', label: 'Ảnh', icon: Image, onClick: () => picInput.current?.click() })] },
      { id: 'ill', label: 'Minh họa', items: [stack([sm({ id: 'shapes', label: 'Hình khối', icon: RectangleHorizontal, onClick: addShape('rect') })], [sm({ id: 'chart', label: 'Biểu đồ', icon: ChartColumn, onClick: soon('Biểu đồ') })])] },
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
      { id: 'cust', label: 'Tùy chỉnh', items: [big({ id: 'size', label: 'Kích thước trang chiếu', icon: Monitor, onClick: soon('Kích thước 4:3 / tùy chỉnh') }), big({ id: 'bg', label: 'Định dạng nền', icon: PaintBucket, menu: colorMenu((c) => { if (c) applyTheme({ bg: c }); }, master.bg), menuCols: 10 }), big({ id: 'gomaster', label: 'Slide Master', icon: LayoutTemplate, onClick: enterMaster })] },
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
      { id: 'c', label: 'Nhận xét', items: [big({ id: 'nc', label: 'Nhận xét mới', icon: MessageSquarePlus, onClick: soon('Nhận xét') })] },
    ] },
    { id: 'view', label: 'Xem', keytip: 'W', groups: [
      { id: 'pv', label: 'Chế độ xem bản trình bày', items: [
        big({ id: 'normal', label: 'Thường', icon: Presentation, active: view === 'normal', onClick: () => setView('normal') }),
        big({ id: 'sorter', label: 'Sắp xếp trang', icon: Grid2x2, active: view === 'sorter', onClick: () => setView('sorter') }),
        big({ id: 'notesv', label: 'Trang ghi chú', icon: StickyNote, active: view === 'notes', onClick: () => setView('notes') }),
        big({ id: 'reading', label: 'Chế độ đọc', icon: BookOpen, onClick: () => { setSetup({ ...setup, mode: 'window' }); setShow({ i: cur, presenter: false }); } }),
      ] },
      { id: 'master', label: 'Chế độ xem mẫu', items: [big({ id: 'sm', label: 'Slide Master', icon: LayoutTemplate, active: view === 'master', onClick: () => (view === 'master' ? closeMaster() : enterMaster()) })] },
    ] },
  );
  if (shape && view !== 'master') {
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
            <div className={'thumb' + (i === cur ? ' on' : '') + (multi.has(i) ? ' multi' : '') + (x.hidden ? ' hidden' : '')} onClick={(e) => select(i, e)} {...dnd(i)}>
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
      <div className={'slide-stage' + (painter ? ' painter' : '')}>
        {painter && <div className="master-note">Chép hiệu ứng: bấm vào đối tượng đích (Esc để hủy)</div>}
        <div key={trKey} style={trStyle}>
          {preview && previewTl ? (
            <SlideView key={preview.key} s={s} deck={deck} scale={scale} num={cur + 1} animOf={(t) => animStyle(previewTl.items, t, previewTl.groups, previewTl.groupLen, true)} />
          ) : (
            <SlideView s={s} deck={deck} scale={scale} num={cur + 1} editable onEdit={(p) => patch(p)} selected={objSel} onSelect={pickTarget} onShapeDrag={patchShape} badges={animPane ? badges : undefined} />
          )}
        </div>
        <textarea className="notes" style={{ width: 960 * scale, height: view === 'notes' ? 220 : 70 }} placeholder="Bấm để thêm ghi chú của người thuyết trình" value={s.notes} onChange={(e) => patch({ notes: e.target.value })} />
      </div>
    );
  }

  const secLabel = secStart >= 0 ? ` · Phần: ${slides[secStart].section}` : '';
  return (
    <>
      <Shell
        meta={APPS.slide}
        fileName={displayName}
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
        rightPane={view === 'normal' && animPane && animList}
        statusLeft={<><span>{view === 'master' ? 'Slide Master' : `Trang chiếu ${cur + 1}/${slides.length}${secLabel}`}</span>{multi.size > 1 && <span>Đã chọn {multi.size} trang</span>}<span>Tiếng Việt</span></>}
        statusRight={<>
          <button className={'st-view' + (view === 'normal' ? ' on' : '')} title="Thường" onClick={() => setView('normal')}><Presentation size={14} /></button>
          <button className={'st-view' + (view === 'sorter' ? ' on' : '')} title="Sắp xếp trang" onClick={() => setView('sorter')}><Grid2x2 size={14} /></button>
          <button className="st-view" title="Chế độ đọc" onClick={() => { setSetup({ ...setup, mode: 'window' }); setShow({ i: cur, presenter: false }); }}><BookOpen size={14} /></button>
          <button className="st-view" title="Trình chiếu (F5)" onClick={() => setShow({ i: cur, presenter: false })}><Play size={14} /></button>
        </>}
        zoom={zoom}
        setZoom={setZoom}
        printPreview={<div className="pp-pages">{slides.map((x, i) => <div key={x.id} className="pp-slide"><SlideView s={x} deck={deck} scale={0.4} num={i + 1} /></div>)}</div>}
        printSettings={<label className="field">Bố cục in<select><option>Trang chiếu toàn trang</option><option>Trang ghi chú</option><option>Tài liệu phát tay: 3 trang/tờ</option><option>Tài liệu phát tay: 6 trang/tờ</option></select></label>}
        theme={uiTheme}
        setTheme={setTheme}
        onHome={onHome}
        onUndo={() => document.execCommand('undo')}
        onRedo={() => document.execCommand('redo')}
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
