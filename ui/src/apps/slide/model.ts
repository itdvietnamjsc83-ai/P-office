/* Mô hình dữ liệu P.Office Slide 0.5: Slide Master, bố cục, phần, chuyển tiếp, hiệu ứng (kế hoạch dự thảo 2.9, Mục 6.7–6.12). */
import type { CSSProperties } from 'react';
import type { ChartSpec } from '../writer/chart';

export const uid = () => Math.random().toString(36).slice(2, 9);

export type PhType = 'title' | 'body' | 'body2' | 'pic';
export type Ph = { type: PhType; x: number; y: number; w: number; h: number; size: number; align?: 'left' | 'center' };
export type LayoutKind = 'title' | 'content' | 'section' | 'two' | 'compare' | 'titleOnly' | 'blank' | 'picture' | 'custom';
export type Layout = {
  id: string; name: string; kind: LayoutKind; ph: Ph[]; hideBg?: boolean; showFooter: boolean;
  /** bố cục nhân bản từ bố cục nào của tệp (chép XML gốc khi ghi) */
  from?: string;
  /** tệp PowerPoint: hình trang trí của master + bố cục (logo, dải màu, đường kẻ…) và nền (CSS) */
  deco?: Shape[]; bgCss?: string;
  /** chữ mẫu của chỗ giữ chỗ theo bố cục (định dạng đoạn/cỡ/màu kế thừa) – dùng khi trang chưa có chữ */
  phRich?: Partial<Record<'title' | 'body' | 'body2', Rich>>;
  /** phRich tính từ Slide Master của P.Office (template.ts), không đọc từ tệp */
  tpl?: boolean;
};

export type Master = {
  bg: string; titleColor: string; textColor: string; accent: string;
  titleFont: string; bodyFont: string;
  showBar: boolean; logo: string; showLogo: boolean;
  /** nền không phải màu trơn (chuyển sắc, ảnh) đọc từ tệp */
  bgCss?: string;
};

/* ---------- chữ nhiều định dạng đọc từ PowerPoint (giữ nguyên cỡ/màu/phông từng đoạn, dấu đầu dòng, giãn dòng) ---------- */
export type Run = {
  t: string; sz: number; b?: boolean; i?: boolean; u?: boolean; strike?: boolean; color: string; font: string;
  /** chỉ số trên/dưới (%), xuống dòng mềm (a:br), trường (số trang chiếu, ngày) */
  base?: number; br?: boolean; fld?: { id: string; type: string };
  /** XML gốc a:rPr và dấu vân tay các thuộc tính lúc đọc (không đổi → ghi lại nguyên XML) */
  raw?: string; o?: string;
  /** liên kết gắn vào chữ: URL, next/prev/first/last, part:<phần slide> */
  href?: string;
  /** hiệu ứng chữ nghệ thuật: viền chữ, tô chuyển sắc, họa tiết, bóng */
  fx?: import('./text-fx').TextFx;
};
export type Bullet = { ch?: string; auto?: string; start?: number; font?: string; color?: string; szPct?: number; szPts?: number };
export type Spacing = { pct?: number; pts?: number };
export type Para = {
  runs: Run[]; lvl: number; algn: 'l' | 'ctr' | 'r' | 'just' | 'dist';
  /** lề trái, thụt dòng đầu (px canvas); dấu đầu dòng (null = không có) */
  marL: number; indent: number; bu: Bullet | null;
  ln?: Spacing; bef?: Spacing; aft?: Spacing;
  /** giãn dòng chỉ để hiển thị (chữ thường chuyển sang Rich giữ đúng dáng cũ) – không ghi vào tệp */
  lnView?: number;
  /** định dạng chữ mặc định của đoạn (kế thừa master → bố cục → hình) – dùng cho đoạn trống và khi ghi lại */
  sz: number; color: string; font: string; b?: boolean; i?: boolean; u?: boolean;
  pRaw?: string; eRaw?: string; o?: string;
  /** đoạn dựng từ nội dung dán vào: khung mới không có kiểu nền nên khi ghi phải ghi đủ cỡ, màu, phông của chữ */
  own?: boolean;
};
export type Rich = {
  paras: Para[]; anchor: 't' | 'ctr' | 'b'; ins: [number, number, number, number]; wrap: boolean; vert?: string;
  /** tự co chữ (normAutofit): tỉ lệ cỡ chữ và mức giảm giãn dòng */
  scale?: number; lnRed?: number;
  /** sau khi sửa: text = co chữ cho vừa khung, shape = khung cao theo chữ */
  fit?: 'text' | 'shape';
  /** 1 pt = ptPx px canvas */
  ptPx: number;
  bRaw?: string; lRaw?: string;
};

export type CellFmt = { fill?: string; bd?: [string | undefined, string | undefined, string | undefined, string | undefined]; rich?: Rich; anchor?: 't' | 'ctr' | 'b'; mar?: [number, number, number, number]; span?: [number, number]; merged?: boolean };
/** đầu đường nối bám vào hình id tại điểm nối thứ idx; u, v: vị trí riêng (tỷ lệ trong khung) khi tệp đặt lệch điểm chuẩn */
export type Glue = { id: string; idx: number; u?: number; v?: number };
export type ShapeKind = 'rect' | 'ellipse' | 'arrow' | 'star' | 'triangle' | 'text' | 'image' | 'line' | 'keep' | 'table' | 'chart';
export type Shape = {
  id: string; kind: ShapeKind; x: number; y: number; w: number; h: number; fill: string; stroke: string; text?: string; name?: string; /** văn bản thay thế; nhóm sơ đồ: dàn ý của sơ đồ */ alt?: string;
  /** ảnh: data URL; keep: nhãn hiển thị; prst: tên hình PPTX gốc (giữ khi ghi lại); kobj: khóa XML gốc giữ nguyên; rot: góc xoay */
  src?: string; label?: string; prst?: string; kobj?: string; rot?: number; textColor?: string; textSize?: number; textAlign?: 'left' | 'center' | 'right';
  font?: string; bold?: boolean; italic?: boolean;
  /** bảng: ô theo hàng, độ rộng cột (tỷ lệ, tổng 1), hàng đầu là tiêu đề; biểu đồ: đặc tả dùng chung với Writer */
  rows?: string[][]; colW?: number[]; hdr?: boolean; chart?: ChartSpec;
  /** bảng đọc từ PowerPoint: định dạng từng ô (tô, viền 4 cạnh, chữ nhiều định dạng, neo dọc, lề trong px) – hiển thị như tệp gốc */
  cellFmt?: (CellFmt | null)[][];
  /** bảng vẽ theo kiểu bảng (hàng tiêu đề, dải màu); cellFmt chỉ ghi phần khác kiểu của từng ô */
  over?: boolean;
  /** bảng của tệp sau khi chèn/xóa hàng, cột: hàng/cột đang hiện lấy từ hàng/cột nào của tệp (số âm -(i+1) = mới chèn, chép kiểu từ i); cellFmt0: định dạng ô lúc đọc */
  tmap?: { r: number[]; c: number[] }; cellFmt0?: (CellFmt | null)[][];
  /** chiều cao hàng bảng (px) đọc từ tệp; chỉ dùng khi số hàng không đổi */
  rowH?: number[];
  /** bảng chỉ dùng kiểu bảng: ô gộp [số cột, số hàng], 0 = ô bị gộp vào ô khác; band: dải màu hàng xen kẽ (mặc định bật như bảng mới của PowerPoint) */
  span?: ([number, number] | 0 | null)[][]; band?: boolean;
  /** ẩn (ngăn Chọn); liên kết: URL hoặc "slide:N" / "next" / "prev" / "first" / "last"; orig: bản chụp nội dung lúc đọc để biết có sửa không (giữ XML gốc nếu không sửa) */
  hidden?: boolean; href?: string; orig?: string;
  /** liên kết lúc đọc từ tệp (URL, next/prev/first/last hoặc part:<phần trang chiếu>) – không đổi thì giữ XML gốc */
  hrefO?: string;
  /** đọc từ PowerPoint: chữ nhiều định dạng, tô chuyển sắc/ảnh, đường viền, bóng, hình tự vẽ, nhóm hình, cắt ảnh */
  rich?: Rich; fillX?: import('./dml').Fill; lineX?: import('./dml').Line | null; shadow?: string; adj?: number[]; path?: string;
  kids?: Shape[]; flipH?: boolean; flipV?: boolean; crop?: [number, number, number, number]; deco?: boolean;
  /** đường nối: hình mà đầu/cuối đường đang bám; sp: số hiệu của hình trong tệp gốc */
  cx?: { st?: Glue; end?: Glue }; sp?: string;
  /** phần trang chiếu chứa XML gốc (kobj) – XML có r:id chỉ dùng lại đúng trang đó */
  kpart?: string;
  /** video/âm thanh (Chèn › Video/Âm thanh): hình là ảnh bìa (src), tệp phương tiện và tùy chọn phát ở đây */
  media?: Media;
  /** video/âm thanh liên kết tới tệp ngoài mà bài trình bày không chứa: chọn lại tệp để nhúng vào bài */
  lost?: { type: 'video' | 'audio'; file: string };
};
export type MediaStart = 'seq' | 'auto' | 'click';
/** Phương tiện như PowerPoint: Bắt đầu = Theo trình tự bấm (seq) / Tự động (auto) / Khi bấm vào (click); thời gian tính bằng giây */
export type Media = {
  type: 'video' | 'audio'; src: string; mime: string; file?: string;
  start: MediaStart; vol: number; mute?: boolean; loop?: boolean; rewind?: boolean;
  /** video: Phát toàn màn hình; hide: video Ẩn khi không phát / âm thanh Ẩn khi trình chiếu; across: âm thanh Phát qua các trang chiếu */
  full?: boolean; hide?: boolean; across?: boolean;
  fadeIn?: number; fadeOut?: number; trimSt?: number; trimEnd?: number; dur?: number;
  /** đọc từ tệp: dấu vân tay phần nằm trong XML hình (tệp, cắt, mờ dần, ảnh bìa) – không đổi thì giữ XML gốc */
  orig?: string;
};
/** w luôn 960 px, h theo tỉ lệ; cx = bề rộng thật (EMU) – quyết định 1 pt bằng bao nhiêu px */
export type SlideSize = { w: number; h: number; cx?: number; /** chiều cao thật (EMU) khi không đúng bằng h đã làm tròn */ cy?: number };
export const DEFAULT_CX = 12192000;
export const DEFAULT_SIZE: SlideSize = { w: 960, h: 540, cx: DEFAULT_CX };
export const ptPxOf = (z: SlideSize) => (z.w * 12700) / (z.cx ?? DEFAULT_CX);
export const sameSize = (a: SlideSize, b: SlideSize) => a.w === b.w && a.h === b.h && (a.cx ?? DEFAULT_CX) === (b.cx ?? DEFAULT_CX);
export const SIZE_PRESETS: { name: string; w: number; h: number; cx: number }[] = [
  { name: 'Màn hình rộng (16:9)', w: 960, h: 540, cx: DEFAULT_CX }, { name: 'Chuẩn (4:3)', w: 960, h: 720, cx: 9144000 }, { name: 'Màn hình rộng (16:10)', w: 960, h: 600, cx: 9144000 }, { name: 'Khổ A4 ngang', w: 960, h: 679, cx: 10692000 },
];
export type Comment = { id: string; author: string; text: string; time: string; x: number; y: number; replies?: { author: string; text: string; time: string }[] };

export type AnimClass = 'in' | 'em' | 'out';
export type Anim = {
  id: string; target: string; cls: AnimClass; effect: string;
  start: 'click' | 'with' | 'after'; dur: number; delay: number; dir: Dir; byPara?: boolean;
};
export type Dir = 'left' | 'right' | 'top' | 'bottom';
export type Transition = { type: string; dir: Dir; dur: number; onClick: boolean; after: number | null };
export type Stroke = { tool: 'pen' | 'hl'; color: string; pts: [number, number][] };

export type SlideT = {
  id: string; layout: string;
  title: string; body: string; body2: string;
  notes: string; shapes: Shape[]; anims: Anim[]; transition: Transition;
  hidden?: boolean; section?: string; ink?: Stroke[]; comments?: Comment[];
  /** tệp PPTX đã mở: đường dẫn phần gốc, XML chuyển tiếp/hiệu ứng gốc (giữ nếu không sửa) và bản chụp để so sánh */
  /** trang nhân bản: phần trang gốc trong tệp (XML gốc của trang này lấy quan hệ ở đó) */
  phFrom?: string;
  part?: string; trRaw?: string; timingRaw?: string; trOrig?: string; animsOrig?: string; bgRaw?: string; cmtOrig?: string;
  /** dấu vân tay tùy chọn phát của phương tiện lúc đọc (phần nằm trong p:timing) */
  mediaOrig?: string;
  /** chỗ giữ chỗ đọc từ PowerPoint: chữ nhiều định dạng, vị trí riêng của trang (nếu khác bố cục), XML gốc */
  phRich?: Partial<Record<'title' | 'body' | 'body2', Rich>>; phBox?: Partial<Record<'title' | 'body' | 'body2', { x: number; y: number; w: number; h: number }>>;
  phRaw?: Partial<Record<'title' | 'body' | 'body2', string>>; phOrig?: Partial<Record<'title' | 'body' | 'body2', string>>;
  /** nền riêng của trang (CSS); chỗ giữ chỗ nằm ngay sau hình nào (thứ tự lớp gốc, '' = dưới cùng) */
  bgCss?: string; /** vị trí riêng của chỗ giữ chỗ lúc đọc (JSON) */ phBoxO?: string; phAfter?: Partial<Record<'title' | 'body' | 'body2', string>>;
};
export type HF = { date: boolean; dateAuto: boolean; dateFixed: string; num: boolean; footer: boolean; footerText: string; notOnTitle: boolean };
export type ShowSetup = { loop: boolean; useTimings: boolean; showHidden: boolean; mode: 'full' | 'window' };

export const FONTS = ['Arial', 'Calibri', 'Segoe UI', 'Times New Roman', 'Tahoma', 'Georgia', 'Verdana'];

export const THEMES: { name: string; m: Partial<Master> }[] = [
  { name: 'Trắng', m: { bg: '#ffffff', titleColor: '#000000', textColor: '#000000', accent: '#9D174D', titleFont: 'Arial', bodyFont: 'Arial' } },
  { name: 'Đại dương', m: { bg: '#0f2a43', titleColor: '#ffffff', textColor: '#cbd5e1', accent: '#38bdf8', titleFont: 'Segoe UI', bodyFont: 'Segoe UI' } },
  { name: 'Giấy kem', m: { bg: '#fbf7ef', titleColor: '#3f2d20', textColor: '#5b4636', accent: '#b45309', titleFont: 'Georgia', bodyFont: 'Georgia' } },
  { name: 'Hành chính', m: { bg: '#ffffff', titleColor: '#3C81B5', textColor: '#000000', accent: '#C00000', titleFont: 'Times New Roman', bodyFont: 'Times New Roman' } },
  { name: 'Ngọc', m: { bg: '#f0fdfa', titleColor: '#0F766E', textColor: '#134e4a', accent: '#0F766E', titleFont: 'Tahoma', bodyFont: 'Tahoma' } },
];

export const defaultMaster: Master = { bg: '#ffffff', titleColor: '#000000', textColor: '#000000', accent: '#9D174D', titleFont: 'Arial', bodyFont: 'Arial', showBar: true, logo: 'P.OFFICE', showLogo: true };

const T = (y: number, h = 80, size = 38): Ph => ({ type: 'title', x: 70, y, w: 820, h, size });
export const LAYOUT_PRESETS: Record<Exclude<LayoutKind, 'custom'>, { name: string; ph: Ph[] }> = {
  title: { name: 'Trang tiêu đề', ph: [{ type: 'title', x: 70, y: 150, w: 820, h: 100, size: 48, align: 'left' }, { type: 'body', x: 70, y: 265, w: 820, h: 60, size: 26 }] },
  content: { name: 'Tiêu đề và nội dung', ph: [T(85), { type: 'body', x: 70, y: 175, w: 820, h: 300, size: 24 }] },
  section: { name: 'Đầu mục phần', ph: [{ type: 'title', x: 70, y: 230, w: 820, h: 80, size: 44 }, { type: 'body', x: 70, y: 320, w: 820, h: 50, size: 22 }] },
  two: { name: 'Hai nội dung', ph: [T(85), { type: 'body', x: 70, y: 175, w: 395, h: 300, size: 22 }, { type: 'body2', x: 495, y: 175, w: 395, h: 300, size: 22 }] },
  compare: { name: 'So sánh', ph: [T(85), { type: 'body', x: 70, y: 175, w: 395, h: 300, size: 20 }, { type: 'body2', x: 495, y: 175, w: 395, h: 300, size: 20 }] },
  titleOnly: { name: 'Chỉ tiêu đề', ph: [T(85)] },
  blank: { name: 'Trống', ph: [] },
  picture: { name: 'Ảnh có chú thích', ph: [{ type: 'pic', x: 430, y: 70, w: 460, h: 400, size: 18 }, { type: 'title', x: 70, y: 90, w: 330, h: 110, size: 30 }, { type: 'body', x: 70, y: 215, w: 330, h: 250, size: 18 }] },
};
export const makeLayouts = (): Layout[] =>
  (Object.keys(LAYOUT_PRESETS) as (keyof typeof LAYOUT_PRESETS)[]).map((k) => ({ id: k, name: LAYOUT_PRESETS[k].name, kind: k, ph: structuredClone(LAYOUT_PRESETS[k].ph), showFooter: k !== 'blank', hideBg: k === 'section' ? false : undefined }));

export const TRANSITIONS = ['Không', 'Mờ dần', 'Đẩy', 'Quét', 'Tách', 'Che', 'Hiện ra', 'Thu phóng'];
export const DIRS: [Dir, string][] = [['right', 'Từ phải'], ['left', 'Từ trái'], ['bottom', 'Từ dưới'], ['top', 'Từ trên']];
export const EFFECTS: Record<AnimClass, string[]> = {
  in: ['Xuất hiện', 'Mờ dần', 'Bay vào', 'Thu phóng', 'Nảy lên'],
  em: ['Phóng to', 'Nhấp nháy', 'Đổi màu chữ'],
  out: ['Biến mất', 'Mờ dần ra', 'Bay ra'],
};
export const CLS_LABEL: Record<AnimClass, string> = { in: 'Xuất hiện', em: 'Nhấn mạnh', out: 'Biến mất' };
export const CLS_COLOR: Record<AnimClass, string> = { in: '#16a34a', em: '#ca8a04', out: '#dc2626' };
export const START_LABEL = { click: 'Khi bấm', with: 'Cùng hiệu ứng trước', after: 'Sau hiệu ứng trước' } as const;

export const newTransition = (type = 'Không'): Transition => ({ type, dir: 'right', dur: 0.6, onClick: true, after: null });
export const newAnim = (target: string, cls: AnimClass, effect: string): Anim => ({ id: uid(), target, cls, effect, start: 'click', dur: effect === 'Xuất hiện' || effect === 'Biến mất' ? 0.01 : 0.6, delay: 0, dir: 'bottom' });

/** Tách hiệu ứng "theo từng đoạn" thành hiệu ứng riêng cho mỗi đoạn (đích body#i / body2#i) */
export function expand(s: SlideT): Anim[] {
  const out: Anim[] = [];
  for (const a of s.anims) {
    if (a.byPara && (a.target === 'body' || a.target === 'body2')) {
      const lines = (a.target === 'body' ? s.body : s.body2).split('\n');
      lines.forEach((_, i) => out.push({ ...a, id: a.id + '#' + i, target: `${a.target}#${i}`, start: i === 0 ? a.start : 'click' }));
    } else out.push(a);
  }
  return out;
}

/** Tính dòng thời gian: mỗi hiệu ứng thuộc nhóm bấm thứ g, bắt đầu sau t ms tính từ lúc bấm */
export type Timed = Anim & { g: number; t: number };
export function timeline(anims: Anim[]): { items: Timed[]; groups: number; groupLen: number[] } {
  const items: Timed[] = [];
  let g = -1, prevStart = 0, prevEnd = 0;
  const groupLen: number[] = [];
  anims.forEach((a, i) => {
    const d = a.dur * 1000, dl = a.delay * 1000;
    let t: number;
    if (a.start === 'click' || g < 0) {
      // hiệu ứng đầu tiên "Cùng/Sau" chạy ngay khi vào slide → nhóm 0 tự chạy
      if (a.start === 'click' || i > 0) g++;
      else g = 0;
      t = dl;
    } else if (a.start === 'with') t = prevStart + dl;
    else t = prevEnd + dl;
    prevStart = t; prevEnd = t + d;
    groupLen[g] = Math.max(groupLen[g] ?? 0, prevEnd);
    items.push({ ...a, g, t });
  });
  return { items, groups: g + 1, groupLen };
}
/** Nhóm 0 tự chạy khi hiệu ứng đầu tiên không phải "Khi bấm" */
export const autoFirst = (anims: Anim[]) => anims.length > 0 && anims[0].start !== 'click';

export function keyframe(a: Anim): string {
  const d = a.dir;
  switch (a.effect) {
    case 'Xuất hiện': return 'fx-appear';
    case 'Mờ dần': return 'fx-fade';
    case 'Bay vào': return 'fx-fly-' + d;
    case 'Thu phóng': return 'fx-zoom';
    case 'Nảy lên': return 'fx-bounce';
    case 'Phóng to': return 'fx-grow';
    case 'Nhấp nháy': return 'fx-blink';
    case 'Đổi màu chữ': return 'fx-color';
    case 'Biến mất': return 'fx-out';
    case 'Mờ dần ra': return 'fx-fadeout';
    case 'Bay ra': return 'fx-flyout-' + d;
  }
  return 'fx-fade';
}

/** Kiểu CSS cho một đối tượng tại thời điểm "đã chạy đến nhóm played" (played = số nhóm đã kích hoạt).
 *  absolute: cộng dồn thời gian các nhóm (dùng cho Phát thử trong ngăn hiệu ứng). */
export function animStyle(items: Timed[], target: string, played: number, groupLen: number[], absolute = false): CSSProperties | undefined {
  const mine = items.filter((x) => x.target === target);
  if (!mine.length) return undefined;
  const run = mine.filter((x) => x.g < played);
  const offs = (g: number) => (absolute ? groupLen.slice(0, g).reduce((s, v) => s + v + 300, 0) : 0);
  const firstIn = mine[0].cls === 'in';
  if (!run.length) return firstIn ? { opacity: 0 } : undefined;
  return {
    animation: run.map((x) => `${keyframe(x)} ${Math.max(10, x.dur * 1000)}ms ease ${absolute || x.g === played - 1 ? x.t + offs(x.g) : 0}ms both`).join(', '),
  };
}

export const today = () => new Date().toLocaleDateString('vi-VN');
