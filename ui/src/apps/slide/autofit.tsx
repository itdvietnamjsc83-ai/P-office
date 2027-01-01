/* Tự co chữ cho vừa khung (chỗ giữ chỗ) và tự giãn khung theo chữ (hộp văn bản) sau khi sửa chữ, cỡ chữ hoặc kích thước khung. */
import { createRoot } from 'react-dom/client';
import { flushSync } from 'react-dom';
import type { Rich } from './model';
import { RichText } from './SlideView';

/** các nấc co: tỉ lệ cỡ chữ, mức giảm giãn dòng */
const STEPS: [number, number][] = [[1, 0], [1, 0.1], [0.925, 0.1], [0.925, 0.2], [0.85, 0.2], [0.775, 0.2], [0.7, 0.2], [0.625, 0.2], [0.55, 0.2], [0.475, 0.2], [0.4, 0.2], [0.325, 0.2], [0.25, 0.2]];
const TITLE_STEPS: [number, number][] = [1, 0.9, 0.8, 0.7, 0.6, 0.5, 0.4, 0.3].map((k) => [k, 0]);

const FIT_EL = /<a:(normAutofit|spAutoFit|noAutofit)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/;
/** ghi mức co vào a:bodyPr gốc */
function withFit(raw: string | undefined, scale: number, lnRed: number): string {
  const el = scale === 1 && !lnRed ? '<a:normAutofit/>' : `<a:normAutofit${scale !== 1 ? ` fontScale="${Math.round(scale * 100000)}"` : ''}${lnRed ? ` lnSpcReduction="${Math.round(lnRed * 100000)}"` : ''}/>`;
  const x = raw || '<a:bodyPr/>';
  if (FIT_EL.test(x)) return x.replace(FIT_EL, el);
  if (/<a:bodyPr\b[^>]*\/>\s*$/.test(x)) return x.replace(/\/>\s*$/, `>${el}</a:bodyPr>`);
  const warp = /<a:prstTxWarp\b[^>]*?(?:\/>|>[\s\S]*?<\/a:prstTxWarp>)/.exec(x);
  return warp ? x.replace(warp[0], warp[0] + el) : x.replace(/(<a:bodyPr\b[^>]*>)/, `$1${el}`);
}

/** chiều cao chữ (px, gồm lề trong) khi đặt trong khung rộng w; dựng tạm ngoài màn hình bằng đúng cách vẽ của trang chiếu */
function measurer(stage: HTMLElement, w: number, h: number) {
  const host = document.createElement('div');
  host.style.cssText = `position:absolute;left:0;top:0;width:${w}px;height:${h}px;visibility:hidden;pointer-events:none`;
  host.className = 'sl-ph rich'; host.setAttribute('aria-hidden', 'true');
  stage.appendChild(host);
  const root = createRoot(host);
  return {
    height: (r: Rich) => { flushSync(() => root.render(<RichText r={r} />)); const e = host.querySelector<HTMLElement>('.rt'); return e ? Math.max(e.offsetHeight, e.scrollHeight) + r.ins[1] + r.ins[3] : 0; },
    end: () => { root.unmount(); host.remove(); },
  };
}

/** co chữ cho vừa khung w×h; trả về r nếu mức co không đổi */
export function shrinkToFit(stage: HTMLElement, r: Rich, w: number, h: number, title = false): Rich {
  if (r.vert || w < 4 || h < 4) return r;
  const m = measurer(stage, w, h);
  try {
    const list = title ? TITLE_STEPS : STEPS;
    const pick = list.find(([scale, lnRed]) => m.height({ ...r, scale, lnRed }) <= h + 1.5) ?? list[list.length - 1];
    const [scale, lnRed] = pick;
    if (scale === (r.scale ?? 1) && lnRed === (r.lnRed ?? 0)) return r;
    return { ...r, scale: scale === 1 ? undefined : scale, lnRed: lnRed || undefined, bRaw: withFit(r.bRaw, scale, lnRed) };
  } finally { m.end(); }
}
/** chiều cao khung vừa đúng chữ */
export function heightForText(stage: HTMLElement, r: Rich, w: number): number {
  const m = measurer(stage, w, 10);
  try { return Math.ceil(m.height({ ...r, anchor: 't' })); } finally { m.end(); }
}
