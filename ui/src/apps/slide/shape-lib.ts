/* Thư viện Hình khối (Chèn › Hình khối): tên, dạng PPTX, cỡ mặc định (px). Vẽ bằng đúng hình dạng sẽ ghi vào tệp. */
import { prstPath } from './dml';

export type LibShape = { name: string; prst: string; w: number; h: number; kind?: 'line'; adj?: number[]; head?: string; tail?: string; /** tự vẽ bằng chuột: đường cong qua từng điểm bấm, đa giác, nét tay */ free?: 'curve' | 'poly' | 'pen'; /** hộp để gõ chữ */ text?: 1 | 'v' };
const I = (name: string, prst: string, w = 160, h = 120): LibShape => ({ name, prst, w, h });
const C = (name: string, prst: string, h = 0, ends = '', adj?: number[]): LibShape => ({ name, prst, kind: 'line', w: h ? 180 : 200, h, ...(adj ? { adj } : {}), ...(ends.includes('<') ? { head: 'triangle' } : {}), ...(ends.includes('>') ? { tail: 'triangle' } : {}) });
const H = [50000];
export const SHAPE_LIB: { name: string; items: LibShape[] }[] = [
  { name: 'Đường kẻ', items: [
    C('Đường thẳng', 'line'), C('Mũi tên', 'line', 0, '>'), C('Mũi tên hai đầu', 'line', 0, '<>'),
    C('Đường nối gấp khúc', 'bentConnector3', 100, '', H), C('Đường nối gấp khúc có mũi tên', 'bentConnector3', 100, '>', H), C('Đường nối gấp khúc hai đầu mũi tên', 'bentConnector3', 100, '<>', H),
    C('Đường nối cong', 'curvedConnector3', 100, '', H), C('Đường nối cong có mũi tên', 'curvedConnector3', 100, '>', H), C('Đường nối cong hai đầu mũi tên', 'curvedConnector3', 100, '<>', H),
    { ...I('Đường cong tự vẽ', 'custom'), free: 'curve' }, { ...I('Hình tự do', 'custom'), free: 'poly' }, { ...I('Nét vẽ tay', 'custom'), free: 'pen' },
  ] },
  { name: 'Hình chữ nhật', items: [
    I('Hình chữ nhật', 'rect'), I('Chữ nhật bo góc', 'roundRect'), I('Chữ nhật cắt một góc', 'snip1Rect'), I('Chữ nhật cắt hai góc cùng phía', 'snip2SameRect'), I('Chữ nhật cắt hai góc chéo', 'snip2DiagRect'), I('Chữ nhật cắt một góc, bo một góc', 'snipRoundRect'), I('Chữ nhật bo một góc', 'round1Rect'), I('Chữ nhật bo hai góc cùng phía', 'round2SameRect'), I('Chữ nhật bo hai góc chéo', 'round2DiagRect'),
  ] },
  { name: 'Hình cơ bản', items: [
    { ...I('Hộp văn bản', 'rect', 200, 60), text: 1 }, { ...I('Hộp văn bản dọc', 'rect', 60, 200), text: 'v' }, I('Hình elip', 'ellipse'), I('Tam giác', 'triangle'), I('Tam giác vuông', 'rtTriangle'), I('Hình bình hành', 'parallelogram'), I('Hình thang', 'trapezoid'), I('Hình thoi', 'diamond', 140, 140),
    I('Ngũ giác', 'pentagon', 130, 130), I('Lục giác', 'hexagon', 150, 130), I('Hình bảy cạnh', 'heptagon', 130, 130), I('Bát giác', 'octagon', 130, 130), I('Hình mười cạnh', 'decagon', 130, 130), I('Hình mười hai cạnh', 'dodecagon', 130, 130), I('Hình quạt', 'pie', 130, 130), I('Hình viên phân', 'chord', 130, 130),
    I('Giọt nước', 'teardrop', 130, 130), I('Hình khung', 'frame', 150, 130), I('Nửa khung', 'halfFrame', 130, 130), I('Hình chữ L', 'corner', 130, 130), I('Sọc chéo', 'diagStripe', 130, 130), I('Dấu cộng', 'plus', 120, 120), I('Biển tên', 'plaque', 130, 130), I('Hình trụ', 'can', 100, 130),
    I('Hình hộp', 'cube', 130, 130), I('Khối vát cạnh', 'bevel', 130, 130), I('Vành khuyên', 'donut', 130, 130), I('Biển cấm', 'noSmoking', 130, 130), I('Cung dày', 'blockArc', 130, 130), I('Góc gấp', 'foldedCorner', 130, 130), I('Mặt cười', 'smileyFace', 120, 120), I('Trái tim', 'heart', 130, 120),
    I('Tia chớp', 'lightningBolt', 130, 130), I('Mặt trời', 'sun', 130, 130), I('Mặt trăng', 'moon', 70, 130), I('Đám mây', 'cloud', 170, 120), { ...C('Cung tròn', 'arc', 130), w: 130 }, { ...C('Cặp ngoặc vuông', 'bracketPair', 120), w: 160 }, { ...C('Cặp ngoặc nhọn', 'bracePair', 120), w: 160 },
    { ...C('Ngoặc vuông trái', 'leftBracket', 140), w: 20 }, { ...C('Ngoặc vuông phải', 'rightBracket', 140), w: 20 }, { ...C('Ngoặc nhọn trái', 'leftBrace', 140), w: 30 }, { ...C('Ngoặc nhọn phải', 'rightBrace', 140), w: 30 },
  ] },
  { name: 'Mũi tên khối', items: [
    I('Mũi tên phải', 'rightArrow', 180, 80), I('Mũi tên trái', 'leftArrow', 180, 80), I('Mũi tên lên', 'upArrow', 80, 160), I('Mũi tên xuống', 'downArrow', 80, 160), I('Mũi tên trái phải', 'leftRightArrow', 200, 80), I('Mũi tên lên xuống', 'upDownArrow', 80, 180), I('Mũi tên bốn hướng', 'quadArrow', 140, 140), I('Mũi tên trái, phải, lên', 'leftRightUpArrow', 160, 120),
    I('Mũi tên rẽ', 'bentArrow', 130, 130), I('Mũi tên quay đầu', 'uturnArrow', 140, 130), I('Mũi tên trái và lên', 'leftUpArrow', 130, 130), I('Mũi tên rẽ lên', 'bentUpArrow', 140, 120), I('Mũi tên cong sang phải', 'curvedRightArrow', 90, 150), I('Mũi tên cong sang trái', 'curvedLeftArrow', 90, 150), I('Mũi tên cong lên', 'curvedUpArrow', 160, 80), I('Mũi tên cong xuống', 'curvedDownArrow', 160, 80),
    I('Mũi tên phải có sọc', 'stripedRightArrow', 180, 80), I('Mũi tên phải có khấc', 'notchedRightArrow', 180, 80), I('Ngũ giác chỉ hướng', 'homePlate', 180, 90), I('Mũi tên chữ V', 'chevron', 150, 90), I('Khung có mũi tên phải', 'rightArrowCallout', 160, 120), I('Khung có mũi tên xuống', 'downArrowCallout', 130, 140), I('Khung có mũi tên trái', 'leftArrowCallout', 160, 120), I('Khung có mũi tên lên', 'upArrowCallout', 130, 140),
    I('Khung có mũi tên trái phải', 'leftRightArrowCallout', 180, 110), I('Khung có mũi tên lên xuống', 'upDownArrowCallout', 110, 170), I('Khung có mũi tên bốn hướng', 'quadArrowCallout', 150, 150), I('Mũi tên vòng', 'circularArrow', 140, 140),
  ] },
  { name: 'Dấu phép tính', items: [
    I('Dấu cộng dày', 'mathPlus', 120, 120), I('Dấu trừ', 'mathMinus', 120, 120), I('Dấu nhân', 'mathMultiply', 120, 120), I('Dấu chia', 'mathDivide', 120, 120), I('Dấu bằng', 'mathEqual', 120, 120), I('Dấu khác', 'mathNotEqual', 120, 120),
  ] },
  { name: 'Lưu đồ', items: [
    I('Quy trình', 'flowChartProcess', 160, 90), I('Quy trình thay thế', 'flowChartAlternateProcess', 160, 90), I('Quyết định', 'flowChartDecision', 160, 110), I('Dữ liệu', 'flowChartInputOutput', 170, 90), I('Quy trình định sẵn', 'flowChartPredefinedProcess', 160, 90), I('Bộ nhớ trong', 'flowChartInternalStorage', 130, 110), I('Tài liệu', 'flowChartDocument', 150, 100), I('Nhiều tài liệu', 'flowChartMultidocument', 160, 110),
    I('Bắt đầu hoặc kết thúc', 'flowChartTerminator', 160, 60), I('Chuẩn bị', 'flowChartPreparation', 170, 80), I('Nhập tay', 'flowChartManualInput', 150, 90), I('Thao tác tay', 'flowChartManualOperation', 160, 90), I('Điểm nối', 'flowChartConnector', 90, 90), I('Nối sang trang khác', 'flowChartOffpageConnector', 100, 100), I('Thẻ', 'flowChartPunchedCard', 140, 100), I('Băng đục lỗ', 'flowChartPunchedTape', 150, 110),
    I('Nút gộp', 'flowChartSummingJunction', 90, 90), I('Hoặc', 'flowChartOr', 90, 90), I('Đối chiếu', 'flowChartCollate', 90, 120), I('Sắp xếp', 'flowChartSort', 100, 120), I('Trích ra', 'flowChartExtract', 120, 110), I('Trộn lại', 'flowChartMerge', 120, 110), I('Dữ liệu đã lưu', 'flowChartOnlineStorage', 150, 90), I('Chờ', 'flowChartDelay', 140, 90),
    I('Lưu trữ tuần tự', 'flowChartMagneticTape', 110, 110), I('Cơ sở dữ liệu', 'flowChartMagneticDisk', 110, 110), I('Lưu trữ truy cập thẳng', 'flowChartMagneticDrum', 160, 90), I('Hiển thị', 'flowChartDisplay', 160, 90),
  ] },
  { name: 'Sao và biểu ngữ', items: [
    I('Vụ nổ 1', 'irregularSeal1', 150, 140), I('Vụ nổ 2', 'irregularSeal2', 160, 140), I('Sao 4 cánh', 'star4', 130, 130), I('Sao 5 cánh', 'star5', 130, 130), I('Sao 6 cánh', 'star6', 130, 130), I('Sao 7 cánh', 'star7', 130, 130), I('Sao 8 cánh', 'star8', 130, 130), I('Sao 10 cánh', 'star10', 130, 130),
    I('Sao 12 cánh', 'star12', 130, 130), I('Sao 16 cánh', 'star16', 130, 130), I('Sao 24 cánh', 'star24', 130, 130), I('Sao 32 cánh', 'star32', 130, 130), I('Dải băng cong lên', 'ribbon2', 220, 90), I('Dải băng cong xuống', 'ribbon', 220, 90), I('Dải băng uốn lên', 'ellipseRibbon2', 220, 100), I('Dải băng uốn xuống', 'ellipseRibbon', 220, 100),
    I('Cuộn giấy dọc', 'verticalScroll', 120, 150), I('Cuộn giấy ngang', 'horizontalScroll', 180, 110), I('Gợn sóng', 'wave', 170, 100), I('Gợn sóng đôi', 'doubleWave', 190, 100),
  ] },
  { name: 'Chú thích', items: [
    I('Chú thích chữ nhật', 'wedgeRectCallout', 170, 100), I('Chú thích bo góc', 'wedgeRoundRectCallout', 170, 100), I('Chú thích elip', 'wedgeEllipseCallout', 170, 110), I('Chú thích đám mây', 'cloudCallout', 170, 110),
    ...([['borderCallout', 'Chú thích đường dẫn'], ['accentCallout', 'Chú thích có vạch nhấn'], ['callout', 'Chú thích không viền'], ['accentBorderCallout', 'Chú thích có viền và vạch nhấn']] as const).flatMap(([p, n]) => [1, 2, 3].map((k) => I(`${n} ${k}`, p + k, 150, 90))),
  ] },
];
const RECENT = 'poffice.shapes.recent';
/** hình dùng gần đây (nhiều nhất 14) */
export const recentShapes = (): LibShape[] => { try { const all = SHAPE_LIB.flatMap((g) => g.items), l = JSON.parse(localStorage.getItem(RECENT) ?? '[]') as string[]; return Array.isArray(l) ? l.flatMap((n) => all.find((x) => x.name === n) ?? []).slice(0, 14) : []; } catch { return []; } };
export const usedShape = (it: LibShape) => { try { localStorage.setItem(RECENT, JSON.stringify([it.name, ...recentShapes().map((x) => x.name).filter((n) => n !== it.name)].slice(0, 14))); } catch { /* bỏ qua */ } };
/** hình có chỗ bắt đầu và kết thúc như một đường (kéo từ đầu này sang đầu kia) */
export const isDrawnLine = (it: LibShape) => it.kind === 'line' && /^line$|Connector/.test(it.prst);
/** hình thu nhỏ trong menu */
export function shapeThumb(it: LibShape): string {
  const W = 24, H = 20, svg = (x: string) => `<svg viewBox="0 0 ${W} ${H}" width="24" height="20"><g fill="none" stroke="currentColor" stroke-width="1.2" stroke-linejoin="round" stroke-linecap="round">${x}</g></svg>`;
  if (it.free) return svg(it.free === 'curve' ? '<path d="M3,14 C5,2 10,2 11,8 S15,20 21,5"/>' : it.free === 'poly' ? '<path d="M3,15 L7,4 L15,3 L13,9 L21,11 L17,17 Z"/>' : '<path d="M2,12 C5,4 8,4 7,10 S10,16 12,9 S16,5 16,11 S20,14 22,8"/>');
  if (it.text) return svg(`<path d="${it.text === 'v' ? 'M7,2 H17 V18 H7 Z M10,8 V6 H14 V8 M12,6 V14' : 'M2,4 H22 V16 H2 Z M9,8 V7 H15 V8 M12,7 V13'}"/>`);
  if (isDrawnLine(it)) {
    const a = (x: number, d: number) => `<path d="M${x + 4 * d},6 L${x},10 L${x + 4 * d},14" fill="none" stroke="currentColor" stroke-width="1.3"/>`;
    if (it.prst !== 'line') {
      const b = (x: number, y: number, d: number) => `<path d="M${x + 4 * d},${y - 3.5} L${x},${y} L${x + 4 * d},${y + 3.5}" fill="none" stroke="currentColor" stroke-width="1.3"/>`;
      return `<svg viewBox="0 0 ${W} ${H}" width="24" height="20"><path transform="translate(2 4)" d="${prstPath(it.prst, 20, 12, it.adj).d}" fill="none" stroke="currentColor" stroke-width="1.3"/>${it.head ? b(2, 4, 1) : ''}${it.tail ? b(22, 16, -1) : ''}</svg>`;
    }
    return `<svg viewBox="0 0 ${W} ${H}" width="24" height="20"><path d="M2,10 H22" stroke="currentColor" stroke-width="1.3"/>${it.head ? a(2, 1) : ''}${it.tail ? a(22, -1) : ''}</svg>`;
  }
  const pt = /allout/.test(it.prst) && !/Arrow/.test(it.prst), k = Math.min((pt ? 15 : 20) / it.w, (pt ? 11 : 16) / it.h), w = it.w * k, h = it.h * k; const g = prstPath(it.prst, w, h, it.adj);
  return `<svg viewBox="0 0 ${W} ${H}" width="24" height="20"><g transform="translate(${(W - w) / 2 + (pt && !/^wedge|^cloud/.test(it.prst) ? 3 : 0)} ${pt ? 2 : (H - h) / 2})" fill="none" stroke="currentColor" stroke-width="1.2" stroke-linejoin="round">${g.nb === 1 ? `<path d="${g.d}" stroke-opacity=".3"/>` : `<path d="${g.d}"/>`}${g.inner ? `<path d="${g.inner}"/>` : ''}</g></svg>`;
}
