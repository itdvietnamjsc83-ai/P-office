/* Thư viện Hình khối (Chèn › Hình khối): tên, dạng PPTX, cỡ mặc định (px). Vẽ bằng đúng hình dạng sẽ ghi vào tệp. */
import { prstPath } from './dml';

export type LibShape = { name: string; prst: string; w: number; h: number; kind?: 'line'; adj?: number[]; head?: string; tail?: string };
const I = (name: string, prst: string, w = 160, h = 120): LibShape => ({ name, prst, w, h });
export const SHAPE_LIB: { name: string; items: LibShape[] }[] = [
  { name: 'Đường kẻ', items: [
    { name: 'Đường thẳng', prst: 'line', kind: 'line', w: 200, h: 0 }, { name: 'Mũi tên', prst: 'line', kind: 'line', w: 200, h: 0, tail: 'triangle' },
    { name: 'Mũi tên hai đầu', prst: 'line', kind: 'line', w: 200, h: 0, head: 'triangle', tail: 'triangle' },
    { name: 'Đường nối gấp khúc', prst: 'bentConnector3', kind: 'line', w: 180, h: 100, adj: [50000] }, { name: 'Đường nối gấp khúc có mũi tên', prst: 'bentConnector3', kind: 'line', w: 180, h: 100, adj: [50000], tail: 'triangle' },
    { name: 'Đường nối gấp khúc hai đầu mũi tên', prst: 'bentConnector3', kind: 'line', w: 180, h: 100, adj: [50000], head: 'triangle', tail: 'triangle' },
    { name: 'Đường nối cong', prst: 'curvedConnector3', kind: 'line', w: 180, h: 100, adj: [50000] }, { name: 'Đường nối cong có mũi tên', prst: 'curvedConnector3', kind: 'line', w: 180, h: 100, adj: [50000], tail: 'triangle' },
  ] },
  { name: 'Hình cơ bản', items: [
    I('Hình chữ nhật', 'rect'), I('Chữ nhật bo góc', 'roundRect'), I('Hình elip', 'ellipse'), I('Tam giác', 'triangle'), I('Tam giác vuông', 'rtTriangle'), I('Hình thoi', 'diamond', 140, 140), I('Hình bình hành', 'parallelogram'), I('Hình thang', 'trapezoid'),
    I('Ngũ giác', 'pentagon', 130, 130), I('Lục giác', 'hexagon', 150, 130), I('Bát giác', 'octagon', 130, 130), I('Dấu cộng', 'plus', 120, 120), I('Hình trụ', 'can', 100, 130), I('Hình hộp', 'cube', 130, 130), I('Vành khuyên', 'donut', 130, 130), I('Hình khung', 'frame', 150, 130),
    I('Trái tim', 'heart', 130, 120), I('Đám mây', 'cloud', 170, 120), I('Mặt trời', 'sun', 130, 130), I('Mặt trăng', 'moon', 70, 130), I('Tia chớp', 'lightningBolt', 130, 130), I('Mặt cười', 'smileyFace', 120, 120), I('Góc gấp', 'foldedCorner', 130, 130), I('Ngoặc nhọn trái', 'leftBrace', 30, 140),
  ] },
  { name: 'Mũi tên khối', items: [
    I('Mũi tên phải', 'rightArrow', 180, 80), I('Mũi tên trái', 'leftArrow', 180, 80), I('Mũi tên lên', 'upArrow', 80, 160), I('Mũi tên xuống', 'downArrow', 80, 160), I('Mũi tên trái phải', 'leftRightArrow', 200, 80), I('Mũi tên lên xuống', 'upDownArrow', 80, 180), I('Ngũ giác chỉ hướng', 'homePlate', 180, 90), I('Mũi tên chữ V', 'chevron', 150, 90),
  ] },
  { name: 'Sơ đồ', items: [
    I('Quy trình', 'flowChartProcess', 160, 90), I('Quyết định', 'flowChartDecision', 160, 110), I('Bắt đầu hoặc kết thúc', 'flowChartTerminator', 160, 60), I('Dữ liệu', 'flowChartInputOutput', 170, 90), I('Tài liệu', 'flowChartDocument', 150, 100), I('Cơ sở dữ liệu', 'flowChartMagneticDisk', 110, 110), I('Chuẩn bị', 'flowChartPreparation', 170, 80), I('Nhập tay', 'flowChartManualInput', 150, 90),
  ] },
  { name: 'Sao và chú thích', items: [
    I('Sao 4 cánh', 'star4', 130, 130), I('Sao 5 cánh', 'star5', 130, 130), I('Sao 6 cánh', 'star6', 130, 130), I('Sao 8 cánh', 'star8', 130, 130), I('Chú thích chữ nhật', 'wedgeRectCallout', 170, 100), I('Chú thích bo góc', 'wedgeRoundRectCallout', 170, 100), I('Chú thích elip', 'wedgeEllipseCallout', 170, 110), I('Chú thích đám mây', 'cloudCallout', 170, 110),
  ] },
];
/** hình thu nhỏ trong menu */
export function shapeThumb(it: LibShape): string {
  const W = 24, H = 20;
  if (it.kind === 'line') {
    const a = (x: number, d: number) => `<path d="M${x + 4 * d},6 L${x},10 L${x + 4 * d},14" fill="none" stroke="currentColor" stroke-width="1.3"/>`;
    if (it.prst !== 'line') {
      const b = (x: number, y: number, d: number) => `<path d="M${x + 4 * d},${y - 3.5} L${x},${y} L${x + 4 * d},${y + 3.5}" fill="none" stroke="currentColor" stroke-width="1.3"/>`;
      return `<svg viewBox="0 0 ${W} ${H}" width="24" height="20"><path transform="translate(2 4)" d="${prstPath(it.prst, 20, 12, it.adj).d}" fill="none" stroke="currentColor" stroke-width="1.3"/>${it.head ? b(2, 4, 1) : ''}${it.tail ? b(22, 16, -1) : ''}</svg>`;
    }
    return `<svg viewBox="0 0 ${W} ${H}" width="24" height="20"><path d="M2,10 H22" stroke="currentColor" stroke-width="1.3"/>${it.head ? a(2, 1) : ''}${it.tail ? a(22, -1) : ''}</svg>`;
  }
  const k = Math.min(20 / it.w, 16 / it.h), w = it.w * k, h = it.h * k; const g = prstPath(it.prst, w, h);
  return `<svg viewBox="0 0 ${W} ${H}" width="24" height="20"><g transform="translate(${(W - w) / 2} ${(H - h) / 2})" fill="none" stroke="currentColor" stroke-width="1.2" stroke-linejoin="round"><path d="${g.d}"/>${g.inner ? `<path d="${g.inner}"/>` : ''}</g></svg>`;
}
