/* Viền đoạn như Word: viền trái/phải nằm NGOÀI chữ, chữ vẫn thẳng lề thụt. Lề của thẻ đoạn được lùi ra bằng khoảng cách chữ–viền cộng bề dày
   (data-bxl / data-bxr, tính bằng pt); nơi nào đọc hay đặt thụt lề của đoạn phải bù khoảng này. */
type Side = 'top' | 'bottom' | 'left' | 'right';
const PT = 96 / 72;
const key = (s: 'left' | 'right') => (s === 'left' ? 'bxl' : 'bxr') as 'bxl' | 'bxr';
/** khoảng lùi (px) do viền trái/phải */
export function borderOut(b: HTMLElement, s: 'left' | 'right'): number {
  const v = +(b.dataset[key(s)] ?? 0), st = b.style.getPropertyValue(`border-${s}-style`);
  return v && st && st !== 'none' ? v * PT : 0;
}
/** đặt thụt trái/phải theo Word (px) cho đoạn có thể đang có viền */
export function setIndent(b: HTMLElement, s: 'left' | 'right', px: number) {
  const m = px - borderOut(b, s); b.style.setProperty('margin-' + s, Math.abs(m) < 0.01 ? '0' : +(m / 96 * 2.54).toFixed(4) + 'cm');
}
export function setSideBorder(b: HTMLElement, sd: Side, line: string | null) {
  if (b.dataset.bxk) { // đang là nét ghép của Word (para-box.ts): các cạnh còn lại về nét liền cùng bề dày nét đậm
    const w = (+b.dataset.bxk.split('|')[1] || 4) / 8 + 'pt'; delete b.dataset.bxk;
    for (const k of ['top', 'right', 'bottom', 'left']) if (b.style.getPropertyValue(`border-${k}-width`)) b.style.setProperty(`border-${k}-width`, w);
  }
  if (sd === 'top' || sd === 'bottom') {
    if (line) { b.style.setProperty('border-' + sd, line); b.style.setProperty('padding-' + sd, '2pt'); } else { b.style.removeProperty('border-' + sd); b.style.removeProperty('padding-' + sd); }
    return;
  }
  const mp = 'margin-' + sd, base = (parseFloat(getComputedStyle(b).getPropertyValue(mp)) || 0) + borderOut(b, sd);
  b.style.removeProperty('border-' + sd); b.style.removeProperty('padding-' + sd); delete b.dataset[key(sd)];
  if (line) {
    b.style.setProperty('border-' + sd, line); b.style.setProperty('padding-' + sd, '4pt');
    if (b.tagName !== 'LI') { b.dataset[key(sd)] = String(+(4 + (parseFloat(line) || 1) * 0.75).toFixed(3)); setIndent(b, sd, base); }
  } else { // về lề của kiểu nếu trùng, không thì giữ thụt lề đang có
    b.style.removeProperty(mp); if (Math.abs((parseFloat(getComputedStyle(b).getPropertyValue(mp)) || 0) - base) > 0.3) setIndent(b, sd, base);
  }
}
