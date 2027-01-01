import type { TsDxf } from './table-styles-data';
import type { ChartSpec } from '../writer/chart';
import type { ChartRefs } from '../ooxml/chart-xml';

/* Mô hình dữ liệu bảng tính của P.Office Sheet (dùng chung cho giao diện và bộ đọc/ghi XLSX) */
/** Kiểu đường viền – đúng 13 kiểu của Excel (tên như thuộc tính style của XLSX); 'thick' = đậm nhất (3px), 'medium' = vừa (2px) */
export type BorderK = 'hair' | 'dotted' | 'dashDotDot' | 'dashDot' | 'dashed' | 'thin' | 'mediumDashDotDot' | 'slantDashDot' | 'mediumDashDot' | 'mediumDashed' | 'medium' | 'thick' | 'double';
export const BORDER_KS: BorderK[] = ['hair', 'dotted', 'dashDotDot', 'dashDot', 'dashed', 'thin', 'mediumDashDotDot', 'slantDashDot', 'mediumDashDot', 'mediumDashed', 'medium', 'thick', 'double'];
/** Mẫu tô (patternType của XLSX, trừ solid/none) */
export type PatternK = 'gray125' | 'gray0625' | 'lightGray' | 'mediumGray' | 'darkGray' | 'darkHorizontal' | 'darkVertical' | 'darkDown' | 'darkUp' | 'darkGrid' | 'darkTrellis' | 'lightHorizontal' | 'lightVertical' | 'lightDown' | 'lightUp' | 'lightGrid' | 'lightTrellis';
export type Style = {
  b?: boolean; i?: boolean; u?: boolean;
  /** kiểu gạch chân khi u = true: kép, đơn kế toán, kép kế toán (bỏ trống = đơn) */
  ul?: 'double' | 'acc' | 'dacc';
  /** gạch ngang chữ; chỉ số trên/dưới */
  strike?: boolean; va?: 'sup' | 'sub';
  /** căn ngang: Chung (bỏ trống), Trái, Giữa, Phải, Lặp đầy, Căn đều, Giữa qua vùng chọn (ca), Phân bố */
  align?: 'left' | 'center' | 'right' | 'ca' | 'fill' | 'justify' | 'dist';
  valign?: 'top' | 'middle' | 'bottom' | 'justify' | 'dist'; shrink?: boolean; indent?: number;
  /** hướng chữ: −90…90 độ (dương = xoay ngược chiều kim đồng hồ), 255 = chữ xếp dọc */
  rot?: number;
  /** hướng đọc: trái sang phải / phải sang trái (bỏ trống = theo nội dung) */
  dir?: 'ltr' | 'rtl';
  fill?: string; color?: string; fmt?: string; wrap?: boolean; font?: string; size?: number;
  /** mẫu tô và màu mẫu (nền = fill) */
  pat?: PatternK; patC?: string;
  /** tô chuyển màu (thay cho fill, pat) */
  grad?: GradFill;
  bt?: BorderK; bb?: BorderK; bl?: BorderK; br?: BorderK;
  /** màu viền từng cạnh (bỏ trống = đen/tự động) */
  btC?: string; bbC?: string; blC?: string; brC?: string;
  /** đường chéo lên (dưới trái → trên phải), chéo xuống (trên trái → dưới phải); XLSX chỉ có một màu cho đường chéo */
  dgU?: BorderK; dgD?: BorderK; dgC?: string;
  /** Bảo vệ (Excel: ô mặc định "Khóa"): unlocked = bỏ khóa, sửa được khi trang được bảo vệ; fhide = ẩn công thức khi trang được bảo vệ */
  unlocked?: boolean; fhide?: boolean;
  /** tên Kiểu ô đã áp (Good, Heading 1, kiểu tùy chỉnh…; bỏ trống = Normal) */
  cs?: string;
};
/** Tô chuyển màu của Excel: deg = góc của kiểu thẳng (0 = trái sang phải, 90 = trên xuống); box = [trái, phải, trên, dưới] của kiểu từ góc, từ tâm; st = các mốc màu 0..1 */
export type GradFill = { deg?: number; box?: [number, number, number, number]; st: [number, string][] };
/** Kiểu bảng hoặc kiểu PivotTable tự tạo; raw = đoạn <tableStyle> gốc khi chưa sửa */
export type TsDef = { name: string; kind: 'table' | 'pivot' | 'both'; el: Record<string, TsDxf>; raw?: string };
/** Kịch bản (Scenario Manager): các ô thay đổi và giá trị thử; lưu ở trang tính như Excel */
export type Scenario = { name: string; cells: { a: string; v: string }[]; note?: string; user?: string; locked?: boolean; hidden?: boolean };
/** nhóm định dạng mà một Kiểu ô bao gồm (Số, Căn chỉnh, Phông, Viền, Tô màu, Bảo vệ) */
export type StyleCat = 'num' | 'align' | 'font' | 'border' | 'fill' | 'prot';
/** Kiểu ô có tên: builtin = builtinId của Excel (kiểu dựng sẵn); inc = các nhóm định dạng kiểu bao gồm; s = định dạng của kiểu */
export type NamedStyle = { name: string; builtin?: number; inc: StyleCat[]; s: Style };
/** v: nội dung thô ('=...' là công thức); cv: giá trị đã tính đọc từ tệp (dùng khi hàm chưa hỗ trợ) */
/** Nhận xét luồng (Excel 365 threaded comments): bài gốc + trả lời; done = đã giải quyết */
export type CmtPost = { id: string; author: string; time: string; text: string };
export type Thread = CmtPost & { done?: boolean; replies: CmtPost[] };
export type Cell = { v: string; /** công thức mảng của tệp {=…}: số hàng, cột của vùng kết quả; vals = giá trị các ô còn lại khi mở */ arr?: { r: number; c: number; vals?: string[] }; s?: Style; note?: string; link?: string; cv?: string; cmt?: Thread };
export const newCmtId = () => '{' + (globalThis.crypto?.randomUUID?.() ?? Math.random().toString(16).slice(2) + '-' + Date.now().toString(16)).toUpperCase() + '}';
export type Rect = { r0: number; c0: number; r1: number; c1: number };
/** Thao tác cho phép khi trang được bảo vệ (tên thuộc tính của <sheetProtection> trong XLSX) */
export type ProtKey = 'selectLockedCells' | 'selectUnlockedCells' | 'formatCells' | 'formatColumns' | 'formatRows' | 'insertColumns' | 'insertRows' | 'insertHyperlinks' | 'deleteColumns' | 'deleteRows' | 'sort' | 'autoFilter' | 'pivotTables' | 'objects' | 'scenarios';
export type SheetProt = { allow: ProtKey[]; pw?: string; hash?: { alg: string; value: string; salt: string; spin: number } };
/** Cho phép sửa vùng (Excel: Allow Edit Ranges / protectedRange): khi trang được bảo vệ, ô đã khóa trong vùng vẫn sửa được (có mật khẩu thì hỏi một lần) */
/** Slicer: khung nút lọc nổi trên trang tính, nối với một trường của PivotTable hoặc một cột của bảng */
export type Slicer = { id: string; /** PivotTable được lọc (tên) */ pv?: string; /** hoặc bảng (Định dạng như bảng) được lọc */ tbl?: string; f: string; cap?: string; x: number; y: number; w: number; h: number; cols?: number; color?: string; multi?: boolean; /** thông tin của slicer Excel giữ lại khi lưu: tên, kiểu, chiều cao nút (EMU), không hiện tiêu đề */ name?: string; style?: string; rowH?: number; noCap?: boolean };
export type EditRange = { title: string; refs: Rect[]; pw?: string; hash?: SheetProt['hash'] };
/** Định dạng áp khi quy tắc thỏa (dxf của XLSX): nền, màu chữ, đậm, nghiêng, gạch chân, gạch ngang, viền */
export type CfFmt = { fill?: string; color?: string; b?: boolean; i?: boolean; u?: boolean; s?: boolean; border?: string };
/** mốc của thang màu/thanh dữ liệu/bộ biểu tượng (cfvo của Excel): giá trị thấp nhất/cao nhất, số, phần trăm, phân vị, công thức; gt: "lớn hơn" thay vì "lớn hơn hoặc bằng" (biểu tượng) */
export type CfVo = { t: 'min' | 'max' | 'num' | 'percent' | 'percentile' | 'formula'; v?: string; gt?: boolean };
/** Quy tắc định dạng có điều kiện như Excel. Thứ tự mảng = thứ tự ưu tiên (đầu mảng ưu tiên cao nhất).
    a/b: toán hạng (số, chữ hoặc =công thức); v: ngưỡng số của bản cũ; more: các vùng áp dụng thêm (sqref nhiều vùng) */
export type CF = Rect & {
  type: 'gt' | 'lt' | 'ge' | 'le' | 'eq' | 'ne' | 'between' | 'notBetween' | 'text' | 'date' | 'dup' | 'uniq' | 'top' | 'bottom' | 'above' | 'below' | 'blank' | 'noBlank' | 'err' | 'noErr' | 'expr' | 'bar' | 'scale' | 'icons';
  v?: number; a?: string; b?: string;
  text?: string; textOp?: 'contains' | 'notContains' | 'begins' | 'ends';
  period?: 'yesterday' | 'today' | 'tomorrow' | 'last7Days' | 'lastWeek' | 'thisWeek' | 'nextWeek' | 'lastMonth' | 'thisMonth' | 'nextMonth';
  rank?: number; pct?: boolean; eqAvg?: boolean; formula?: string;
  fmt?: CfFmt; barColor?: string; barSolid?: boolean; colors?: string[]; iconSet?: string; thresholds?: number[]; reverse?: boolean; showValue?: boolean;
  /** mốc tùy chỉnh (bỏ trống = mặc định của Excel: thấp nhất / phân vị 50 / cao nhất; biểu tượng: thresholds phần trăm) */
  vo?: CfVo[];
  stop?: boolean; more?: Rect[];
  /** liên kết phần mở rộng x14 (thanh dữ liệu Excel 2010+) của tệp gốc */
  x14id?: string;
};
export type Outline = { r0: number; r1: number; collapsed?: boolean; /** độ rộng cột trước khi thu gọn (nhóm cột) */ saved?: Record<number, number> };
export type Valid = Rect & {
  list: string[];
  /** kiểu xác thực XLSX; mặc định 'list' */
  type?: 'none' | 'list' | 'whole' | 'decimal' | 'date' | 'time' | 'textLength' | 'custom';
  op?: string; f1?: string; f2?: string; allowBlank?: boolean;
  /** tắt: thông báo nhập, cảnh báo lỗi, mũi tên thả xuống */
  noPrompt?: boolean; noError?: boolean; noDrop?: boolean;
  promptTitle?: string; prompt?: string; errorTitle?: string; error?: string; errorStyle?: 'stop' | 'warning' | 'information';
};
/** Biểu đồ trên lưới (x, y px kể cả tiêu đề 40×24). refs: công thức vùng nguồn; raw/orig/rid/part: anchor XML, bản chụp spec và phần biểu đồ gốc trong XLSX (giữ nguyên khi chưa sửa) */
/** đi theo ô: 'two' dời và co giãn, 'one' chỉ dời, 'abs' đứng yên (biểu đồ mặc định 'two', ảnh mặc định 'one') */
export type Place = 'one' | 'two' | 'abs';
export type SChart = { place?: Place; spec: ChartSpec; x: number; y: number; refs?: ChartRefs; /** vùng nguồn lúc mở tệp, để biết phần biểu đồ gốc cần đổi tham chiếu nào khi lưu */ refs0?: ChartRefs; raw?: string; orig?: string; rid?: string; part?: string; /** tên trong Ngăn Chọn */ name?: string; /** ẩn (Ngăn Chọn) – vẫn lưu vào tệp, không in */ hidden?: boolean; /** PivotChart: tên PivotTable cấp số liệu */ pivot?: string; /** PivotChart: ẩn các nút trường */ noBtn?: boolean };
/** Ảnh hoặc đối tượng vẽ nổi trên lưới (px theo lưới 100%). raw: XML anchor gốc của đối tượng P.Office chưa hiểu (biểu đồ Excel, hình vẽ…) */
export type Pic = { place?: Place; id: string; x: number; y: number; w: number; h: number; src?: string; name?: string; rid?: string; raw?: string; label?: string; /** ẩn (Ngăn Chọn) – vẫn lưu vào tệp, không in */ hidden?: boolean; /** hình vẽ sửa được (cùng mô hình với hình của Slide); vị trí, cỡ lấy theo Pic. raw khi đó là neo gốc trong tệp, chỉ vá phần đã sửa */ shape?: import('../slide/model').Shape };
/** Nét vẽ tay (tab Vẽ) – tọa độ px theo lưới 100% */
export type Stroke = { tool: 'pen' | 'hl'; color: string; width?: number; pts: [number, number][] };
/** Ảnh của một phần đầu, chân trang; cỡ tính bằng pt, op = đậm nhạt %, nw × nh = cỡ gốc */
export type HfPic = { src: string; name?: string; w: number; h: number; nw: number; nh: number; op?: number; mode?: 'gray' | 'bw' };
export type Setup = {
  orient: 'portrait' | 'landscape';
  paper: 'A4' | 'A3' | 'A5' | 'Letter';
  /** co giãn khi in: 'pct' theo tỉ lệ pct %, 'fit' vừa fitW trang rộng × fitH trang cao (0 = tự động);
      fitSheet/fitCols/fitRows/none là cách ghi cũ (1×1, 1×tự động, tự động×1, 100%) */
  scale: 'none' | 'fitSheet' | 'fitCols' | 'fitRows' | 'pct' | 'fit';
  pct?: number; fitW?: number; fitH?: number;
  margins: [number, number, number, number];
  centerH: boolean; centerV: boolean; header: string; footer: string; gridlines: boolean; headings: boolean;
  printArea: string; titleRows: string; firstPage: string;
  /** cột lặp lại bên trái mỗi trang ($A:$B); thứ tự đánh số trang khi in nhiều trang (Excel pageOrder) */
  titleCols?: string; pageOrder?: 'downThenOver' | 'overThenDown';
  /** ô lỗi (#DIV/0!…) khi in: như hiển thị / để trống / -- / #N/A (Excel pageSetup errors) */
  errorsAs?: 'displayed' | 'blank' | 'dash' | 'NA';
  /** khoảng cách đầu trang / chân trang tới mép giấy (cm) – Lề › Đầu trang, Chân trang */
  hfMargins?: [number, number];
  /** đầu/chân trang: trang chẵn lẻ khác nhau, trang đầu khác, co giãn theo tài liệu (mặc định bật), căn theo lề trang (mặc định bật) */
  hfOddEven?: boolean; hfFirst?: boolean; hfScale?: boolean; hfAlign?: boolean;
  /** ảnh theo tên phần của Excel (LH, CH, RH, LF…, thêm EVEN, FIRST); chỉ hiện khi phần đó có mã &[Ảnh] */ hfPics?: Record<string, HfPic>;
  evenHeader?: string; evenFooter?: string; firstHeader?: string; firstFooter?: string;
  /** In đen trắng, chất lượng nháp, ghi chú (không in / cuối trang tính / như hiển thị) */
  blackWhite?: boolean; draft?: boolean; comments?: 'none' | 'end' | 'asDisplayed';
};
/** Co giãn khi in quy về một dạng: tỉ lệ % hoặc vừa w × h trang (0 = tự động) */
export function scaleOf(st: Setup): { kind: 'pct'; pct: number } | { kind: 'fit'; w: number; h: number } {
  switch (st.scale) {
    case 'fitSheet': return { kind: 'fit', w: 1, h: 1 };
    case 'fitCols': return { kind: 'fit', w: 1, h: 0 };
    case 'fitRows': return { kind: 'fit', w: 0, h: 1 };
    case 'fit': return { kind: 'fit', w: Math.max(0, st.fitW ?? 1), h: Math.max(0, st.fitH ?? 1) };
    case 'pct': return { kind: 'pct', pct: Math.max(10, Math.min(400, st.pct ?? 100)) };
    default: return { kind: 'pct', pct: 100 };
  }
}
/** Bảng như Excel: kiểu (TableStyleMedium2…; '' = không kiểu; bỏ trống = Trung bình 2) và các tùy chọn kiểu bảng.
    banded: hàng dải màu (mặc định bật); noHeader: tắt hàng tiêu đề (hdr giữ tên cột để bật lại) */
export type TableDef = Rect & { name?: string; style?: string; total?: boolean; banded?: boolean; noHeader?: boolean; firstCol?: boolean; lastCol?: boolean; bandCols?: boolean; hdr?: string[] };
/** cách xem riêng của từng trang tính, lưu theo tệp như Excel (sheetView); raw: thuộc tính gốc của tệp, gồm cả loại chưa dùng tới */
export interface SheetViewSt { gridlines?: boolean; zoom?: number; heads?: boolean; formulas?: boolean; mode?: 'normal' | 'layout' | 'break'; raw?: Record<string, string> }

export type SheetData = {
  name: string; cells: Record<string, Cell>; setup: Setup; color?: string; hidden?: boolean; veryHidden?: boolean; protected?: boolean; /** ba công tắc khi kéo (S86), chỉ chạy khi = true (S99): hàng tự co theo cột, cột tự co theo hàng, luôn hiện đủ nội dung */ fitRows?: boolean; fitCols?: boolean; full?: boolean; /** cột, hàng giữ cỡ đã đặt */ lockC?: Record<number, number>; lockR?: Record<number, number>; /** ảnh đầu, chân trang lúc mở tệp, để biết có phải ghi lại không */ hfSig?: string;
  /** thiết lập Bảo vệ trang tính (khi protected): thao tác cho phép, mật khẩu đã băm */
  prot?: SheetProt;
  /** kiểu ô tùy chỉnh của sổ (Kiểu ô mới…) – chép ở mọi trang tính, đọc qua customStyles(book) */
  cellStyles?: NamedStyle[];
  /** kiểu bảng, kiểu PivotTable tự tạo và kiểu mặc định của sổ (lưu chung ở mọi trang tính) */
  tstyles?: TsDef[]; defTs?: string; defPvs?: string;
  /** kịch bản (Phân tích giả định); shown = kịch bản hiện gần nhất, ref = các ô kết quả của bản tóm tắt */
  scen?: Scenario[]; scenAt?: { shown?: number; ref?: string };
  freeze?: { r: number; c: number }; colW?: Record<number, number>; rowH?: Record<number, number>; /** cỡ (điểm ảnh) của cột, hàng lúc bị ẩn: hiện lại thì trả đúng cỡ cũ như Excel (KB-014); chỉ có khi cỡ cũ khác mặc định */ hidW?: Record<number, number>; hidH?: Record<number, number>; merges?: Rect[];
  /** hàng có chiều cao do tự tính (Excel: ht không kèm customHeight) – đặt tay thì bỏ dấu */ autoRows?: Record<number, 1>;
  filter?: Rect & { hide: Record<number, string[]> }; cf?: CF[];
  /** các bảng (Định dạng như bảng); tableStyle: dữ liệu cũ chỉ có một bảng – đọc qua tablesOf() */
  tables?: TableDef[]; tableStyle?: TableDef;
  /** màu chủ đề của sổ (theme1.xml, thứ tự lt1, dk1, lt2, dk2, accent1–6, hlink, folHlink) – dùng cho kiểu bảng */
  theme?: string[];
  groups?: Outline[]; colGroups?: Outline[]; valid?: Valid[]; charts?: SChart[];
  /** phân cấp hàng: hàng tổng nằm TRÊN nhóm chi tiết (Excel outlinePr summaryBelow="0"); mặc định ở dưới */
  olAbove?: boolean; /** cột tổng nằm bên trái các cột chi tiết */ olLeft?: boolean;
  /** Cho phép sửa vùng (Xem lại › Bảo vệ) */
  editRanges?: EditRange[];
  /** PivotTable đặt trên trang này (sheet/pivot.ts) và Slicer (khung lọc nổi) */
  pivots?: import('./pivot').Pivot[];
  /** Sparkline (Chèn › Sparkline): nhóm sparkline của trang */
  sparks?: import('./sparkline').SparkGroup[];
  slicers?: Slicer[];
  /** ảnh và đối tượng vẽ; nét vẽ tay; chia cửa sổ tại ô (hàng, cột) */
  pics?: Pic[]; ink?: Stroke[]; /** chia cửa sổ: r, c là ô trên trái của ngăn dưới phải; y, x cỡ ngăn trên, ngăn trái không kể tiêu đề (điểm ảnh ở 100 %); t, l hàng, cột đầu của ngăn trên, ngăn trái */ split?: { r: number; c: number; y?: number; x?: number; t?: number; l?: number };
  /** ngắt trang thủ công (chỉ số hàng/cột bắt đầu trang mới) */
  breaks?: { rows: number[]; cols: number[] };
  /** phông mặc định của sổ (kiểu Normal của tệp Excel: Calibri 11, Aptos Narrow 11, Times New Roman 12…) – hiển thị, in và ghi theo đúng phông này */
  defFont?: { name: string; size: number };
  /** định dạng mặc định của cả cột (XLSX <col style>): ô trống trong cột hiện và nhận định dạng này khi nhập; ô đã có thì theo định dạng riêng của ô */
  colFmt?: ColFmt[];
  /** độ rộng cột / chiều cao hàng mặc định của trang (px), nếu khác CW/RH */
  defColW?: number; defRowH?: number;
  /** bề rộng chữ số (px) đơn vị độ rộng cột của tệp, chỉ ghi khi khác số tính từ phông chuẩn */
  mdw?: number;
  /** thiết lập hiển thị lưu trong tệp */
  view?: SheetViewSt;
  /** quy tắc XLSX chưa ánh xạ được vào mô hình, giữ nguyên dạng XML để ghi lại */
  raw?: { cf?: string[]; dv?: string[] };
  /** Ảnh nền trang tính (Bố cục trang › Nền): lát kín từ ô A1, chỉ hiện trên màn hình, không in; rid = quan hệ gốc trong tệp */
  bg?: { src: string; w: number; h: number; rid?: string };
  /** phần XLSX chưa hỗ trợ của trang tính này (giữ nguyên khi lưu) */
  extra?: string[];
};

/** Dạng xem tùy chỉnh (Xem › Dạng xem tùy chỉnh) như Excel: ảnh chụp thiết lập hiển thị (và tùy chọn: thiết đặt in;
    hàng/cột ẩn + lọc) của từng trang tính. raw: XML customSheetView gốc của Excel theo trang (ghi lại nguyên văn). */
export type CvSnap = { zoom?: number; freeze?: { r: number; c: number } | null; sel?: string; grid?: boolean; hidRows?: number[]; hidCols?: number[]; filter?: SheetData['filter'] | null; setup?: Setup; breaks?: SheetData['breaks'] | null };
export type CustomView = { guid: string; name: string; active: string; print: boolean; hidden: boolean; sheets: Record<string, CvSnap>; raw?: Record<string, string>; /** tạo trong P.Office: ảnh chụp đầy đủ (lưu thêm ở poffice.json) */ po?: boolean };

/** Phông mặc định của sổ mới tạo trong P.Office (sổ mở từ tệp dùng phông Normal của tệp) */
export const DEF_FONT = { name: 'Arial', size: 11 };
export const fontOfSheet = (s?: { defFont?: { name: string; size: number } }) => s?.defFont ?? DEF_FONT;
/** Đơn vị của Excel: độ rộng cột tính bằng số ký tự (chữ số của phông chuẩn rộng 7 px + lề 5 px), chiều cao hàng tính bằng điểm (pt) */
/** mức thụt lề có tác dụng: Excel chỉ tính khi căn trái, phải, phân bố (hoặc Chung); căn giữa, giữa qua vùng chọn, lặp đầy, căn đều thì bỏ qua số thụt còn ghi trong tệp */
export const indentOf = (s?: Style): number => (s?.indent && (!s.align || s.align === 'left' || s.align === 'right' || s.align === 'dist') ? s.indent : 0);
/** độ thụt lề (px) trong ô rộng w: ô Xuống dòng mà mức thụt chiếm hết ô (thường gặp khi vừa bỏ gộp) thì bớt thụt để chữ còn chỗ hiện ra (S82) */
export const indentPx = (s: Style | undefined, w: number): number => {
  const i = indentOf(s) * 10, sides = s?.align === 'dist' ? 2 : 1, wraps = !!s?.wrap || s?.align === 'dist' || s?.valign === 'justify' || s?.valign === 'dist';
  return !i || !wraps || s?.rot || w - 10 - i * sides >= 8 ? i : Math.max(0, Math.min(i, Math.round((w - 10 - 60) / sides)));
};
export type ColFmt = { c0: number; c1: number; s: Style };
/** định dạng mặc định của cột c (không có thì undefined) */
export const colStyleOf = (sd: { colFmt?: ColFmt[] } | undefined, c: number): Style | undefined => {
  const l = sd?.colFmt; if (!l) return undefined;
  for (let i = 0; i < l.length; i++) if (c >= l[i].c0 && c <= l[i].c1) return l[i].s;
  return undefined;
};
/** đặt định dạng mặc định cho các cột c0..c1 (chọn cả cột rồi định dạng như Excel): f nhận định dạng cũ của cột, trả định dạng mới; cột liền nhau cùng định dạng gộp một đoạn */
export function setColStyles(sd: SheetData, c0: number, c1: number, f: (old: Style, c: number) => Style) {
  const out: ColFmt[] = [];
  for (const x of sd.colFmt ?? []) { if (x.c1 < c0 || x.c0 > c1) { out.push(x); continue; } if (x.c0 < c0) out.push({ ...x, c1: c0 - 1 }); if (x.c1 > c1) out.push({ ...x, c0: c1 + 1 }); }
  for (let c = c0; c <= c1; c++) {
    const st = f({ ...(colStyleOf(sd, c) ?? {}) }, c), keep = Object.fromEntries(Object.entries(st).filter(([, v]) => v !== undefined)) as Style; if (!Object.keys(keep).length) continue;
    const last = out.find((x) => x.c1 === c - 1 && JSON.stringify(x.s) === JSON.stringify(keep)); if (last) last.c1 = c; else out.push({ c0: c, c1: c, s: keep });
  }
  out.sort((a, b) => a.c0 - b.c0); if (out.length) sd.colFmt = out; else delete sd.colFmt;
}
/** ô tại (a, cột c) để sửa: ô đã có, hoặc ô mới mang định dạng mặc định của cột */
export const cellOrCol = (sd: SheetData, a: string, c: number): Cell => { const x = sd.cells[a]; if (x) return x; const s = colStyleOf(sd, c); return s ? { v: '', s: { ...s } } : { v: '' }; };
const DIGIT_EM: [RegExp, number][] = [[/calibri|carlito/i, 0.507], [/times|tinos|cambria|caladea|georgia|garamond/i, 0.5], [/tahoma|segoe/i, 0.546], [/verdana/i, 0.636], [/courier|cousine|consolas|mono/i, 0.6], [/arial|helvetica|arimo|liberation sans|dejavu/i, 0.556]];
/** bề rộng chữ số của phông theo em */
export const digitEm = (name: string) => DIGIT_EM.find(([re]) => re.test(name))?.[1] ?? 0.55;
type MdwOf = { mdw?: number; defFont?: { name: string; size: number } };
/** bề rộng một chữ số (px nguyên) của phông chuẩn của sổ – đơn vị đo độ rộng cột của Excel: Calibri 11, Arial 10 là 7; Times New Roman 12, Arial 11 là 8 */
export const mdwOf = (s?: MdwOf): number => { if (s?.mdw) return s.mdw; const f = fontOfSheet(s); return Math.max(1, Math.round((digitEm(f.name) * f.size * 96) / 72)); };
/** độ rộng hiện cho người dùng (số ký tự, không kể 5 px lề hai bên) ↔ điểm ảnh */
export const px2w = (px: number, mdw = 7) => Math.round(((px - 5) / mdw) * 100) / 100;
export const w2px = (w: number, mdw = 7) => Math.round(w * mdw + 5);
/** thuộc tính width ghi trong tệp XLSX ĐÃ gồm 5 px lề (cột 64 px, hiện 8,43, ghi 9.140625) ↔ điểm ảnh – công thức của chuẩn OOXML 18.3.1.13 */
export const fw2px = (w: number, mdw: number) => Math.trunc(((256 * w + Math.trunc(128 / mdw)) / 256) * mdw);
export const px2fw = (px: number, mdw: number) => Math.trunc((px / mdw) * 256) / 256;
/** độ rộng cột mặc định khi tệp không ghi: n ký tự + 5 px lề, làm tròn lên bội số của 8 (Calibri 11 → 64 px) */
export const baseColPx = (mdw: number, n = 8) => Math.ceil((n * mdw + 5) / 8) * 8;
/** Bề rộng chữ số thật khi Excel ghi tệp: mọi độ rộng Excel ghi đều là số điểm ảnh nguyên chia cho nó. Ước tính theo phông không khớp mà số lân cận khớp hết thì lấy số lân cận. */
export const guessMdw = (est: number, widths: number[]): number => {
  const ws = widths.filter((w) => w > 0); if (!ws.length) return est;
  const fits = (m: number) => m > 3 && ws.every((w) => Math.abs(px2fw(Math.round(w * m), m) - w) < 0.0052);
  // tệp do công cụ khác ghi số tròn (13,5; 12,25) thì không suy ra được gì
  if (fits(est) || new Set(ws.filter((w) => w * 4 !== Math.trunc(w * 4))).size < 2) return est;
  return [est - 1, est + 1, est - 2, est + 2].find(fits) ?? est;
};
export const pt2px = (pt: number) => Math.round((pt * 96) / 72);
export const px2pt = (px: number) => Math.round(((px * 72) / 96) * 100) / 100;
/** Kích thước lưới tối thiểu và mặc định (px) */
export const MIN_ROWS = 200, MIN_COLS = 52, CW = 96, RH = 24;
export const PAPER_MM: Record<Setup['paper'], [number, number]> = { A4: [210, 297], A3: [297, 420], A5: [148, 210], Letter: [216, 279] };
export const defaultSetup = (): Setup => ({
  orient: 'portrait', paper: 'A4', scale: 'none', margins: [1.9, 1.8, 1.9, 1.8], centerH: false, centerV: false,
  header: '&[Tab]', footer: 'Trang &[Page] / &[Pages]', gridlines: false, headings: false, printArea: '', titleRows: '$1:$1', firstPage: 'Tự động',
});

/* Phạm vi bảng ô: một lượt duyệt cho cả vùng có ô (kể cả ô chỉ định dạng), vùng có giá trị, vùng cần in (giá trị, nền, viền)
   và số ô; nhớ theo đối tượng bảng ô (bảng ô mới sau mỗi lần sửa) – trước đây mỗi lần vẽ lại duyệt bảng ô 3–4 lần bằng biểu thức chính quy. */
type Extent = { all: [number, number]; val: [number, number]; ink: [number, number]; count: number };
const EXT = new WeakMap<object, Extent>();
export function cellsExtent(cells: Record<string, Cell>): Extent {
  const hit = EXT.get(cells);
  if (hit) return hit;
  let ar = -1, ac = -1, vr = -1, vc = -1, ir = -1, ic = -1, n = 0;
  for (const a in cells) {
    n++;
    let i = 0, c = 0, ch = a.charCodeAt(0);
    while (ch >= 65 && ch <= 90) { c = c * 26 + ch - 64; ch = a.charCodeAt(++i); }
    if (i === 0 || i === a.length) continue;
    let r = 0;
    for (; i < a.length; i++) { const d = a.charCodeAt(i) - 48; if (d < 0 || d > 9) { r = 0; break; } r = r * 10 + d; }
    if (r <= 0) continue;
    r--; c--;
    if (r > ar) ar = r; if (c > ac) ac = c;
    const cell = cells[a];
    if (cell?.v) { if (r > vr) vr = r; if (c > vc) vc = c; }
    if (cell && (cell.v || cell.s?.fill || cell.s?.bb || cell.s?.br)) { if (r > ir) ir = r; if (c > ic) ic = c; }
  }
  const e: Extent = { all: [ar, ac], val: [vr, vc], ink: [ir, ic], count: n };
  EXT.set(cells, e);
  return e;
}
const parseKey = (a: string): [number, number] | null => {
  let i = 0, c = 0, ch = a.charCodeAt(0);
  while (ch >= 65 && ch <= 90) { c = c * 26 + ch - 64; ch = a.charCodeAt(++i); }
  if (i === 0 || i === a.length) return null;
  let r = 0;
  for (; i < a.length; i++) { const d = a.charCodeAt(i) - 48; if (d < 0 || d > 9) return null; r = r * 10 + d; }
  return r > 0 ? [r - 1, c - 1] : null;
};
const inked = (c?: Cell) => !!c && !!(c.v || c.s?.fill || c.s?.bb || c.s?.br);
/** Phạm vi của bảng ô mới suy từ bảng cũ khi chỉ vài ô đổi (không phải duyệt lại cả bảng). Ô bị xóa/bị bỏ giá trị
    có thể làm phạm vi co lại → để lần gọi cellsExtent sau duyệt lại. */
export function deriveExtent(from: Record<string, Cell>, to: Record<string, Cell>, keys: string[]) {
  const pe = EXT.get(from);
  if (!pe || keys.length > 5000) return;
  const own = Object.prototype.hasOwnProperty;
  const e: Extent = { all: [...pe.all], val: [...pe.val], ink: [...pe.ink], count: pe.count };
  for (const k of keys) {
    const had = own.call(from, k), has = own.call(to, k);
    if (had && !has) return;
    if (!has) continue;
    const p = parseKey(k);
    if (!p) { if (!had) e.count++; continue; }
    if (!had) e.count++;
    const cell = to[k], old = from[k];
    const up = (x: [number, number]) => { if (p[0] > x[0]) x[0] = p[0]; if (p[1] > x[1]) x[1] = p[1]; };
    up(e.all);
    if (cell?.v) up(e.val); else if (old?.v) return;
    if (inked(cell)) up(e.ink); else if (inked(old)) return;
  }
  EXT.set(to, e);
}
