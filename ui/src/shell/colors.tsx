import type { MenuItem } from './Menu';

/* Bảng màu dùng chung cho cả ba ứng dụng (Writer, Sheet, Slide hiện cùng một bảng như Excel): hàng màu chủ đề + các sắc độ sáng/tối, màu chuẩn, màu gần đây và "Màu khác…" để tự chọn.
   Ô màu chỉ là ô vuông, tên màu tiếng Việt hiện khi rê chuột. */
const STD: [string, string][] = [
  ['#C00000', 'Đỏ sẫm'], ['#FF0000', 'Đỏ'], ['#FFC000', 'Cam vàng'], ['#FFFF00', 'Vàng'], ['#92D050', 'Xanh lá nhạt'],
  ['#00B050', 'Xanh lá'], ['#00B0F0', 'Xanh da trời'], ['#0070C0', 'Xanh dương'], ['#002060', 'Xanh đậm'], ['#7030A0', 'Tím'],
];
const BASE: [string, string][] = [['#FFFFFF', 'Trắng'], ['#000000', 'Đen'], ['#E7E6E6', 'Xám nhạt'], ['#44546A', 'Xám xanh']];
function mix(hex: string, to: string, t: number) {
  const a = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16)), b = [1, 3, 5].map((i) => parseInt(to.slice(i, i + 2), 16));
  return '#' + a.map((x, i) => Math.round(x + (b[i] - x) * t).toString(16).padStart(2, '0')).join('').toUpperCase();
}
const RECENT_KEY = 'poffice.recentColors';
const recent = (): string[] => { try { return JSON.parse(localStorage.getItem(RECENT_KEY) ?? '[]'); } catch { return []; } };
const remember = (c: string) => { try { localStorage.setItem(RECENT_KEY, JSON.stringify([c, ...recent().filter((x) => x !== c)].slice(0, 10))); } catch { /* bỏ qua */ } };

/** Mở hộp chọn màu của hệ điều hành để chọn màu bất kỳ. */
export function pickCustomColor(apply: (c: string) => void, initial = '#1F4E79') {
  const inp = document.createElement('input');
  inp.type = 'color';
  inp.value = initial;
  inp.style.cssText = 'position:fixed;left:50%;top:40%;opacity:0;width:1px;height:1px';
  document.body.appendChild(inp);
  const done = () => { remember(inp.value.toUpperCase()); apply(inp.value); inp.remove(); };
  inp.addEventListener('change', done, { once: true });
  inp.addEventListener('blur', () => setTimeout(() => inp.remove(), 300), { once: true });
  inp.click();
}

/** Các mục menu bảng màu (dùng với menuCols: 10). */
export function colorItems(apply: (c: string) => void, opts: { theme?: string[]; none?: string; current?: string } = {}): MenuItem[] {
  const theme = (opts.theme ?? []).slice(0, 6);
  const cols: [string, string][] = [...BASE, ...theme.map((c, i): [string, string] => [c.toUpperCase(), `Màu chủ đề ${i + 1}`])];
  while (cols.length < 10) cols.push(STD[cols.length][0] ? STD[cols.length] : ['#808080', 'Xám']);
  const it = (c: string, name: string): MenuItem => ({ swatch: c, label: `${name} (${c})`, checked: opts.current?.toUpperCase() === c.toUpperCase(), onClick: () => { remember(c); apply(c); } });
  const shades = [[0.8, 'sáng hơn 80%'], [0.6, 'sáng hơn 60%'], [0.4, 'sáng hơn 40%'], [-0.25, 'tối hơn 25%'], [-0.5, 'tối hơn 50%']] as const;
  const items: MenuItem[] = [{ header: true, label: 'Màu chủ đề' }, ...cols.map(([c, n]) => it(c, n))];
  shades.forEach(([t, l]) => cols.forEach(([c, n]) => { const v = t > 0 ? mix(c === '#FFFFFF' ? '#F2F2F2' : c, '#FFFFFF', t) : mix(c === '#000000' ? '#7F7F7F' : c, '#000000', -t); items.push(it(c === '#FFFFFF' && t > 0 ? mix('#FFFFFF', '#000000', 0.05 * (shades.findIndex((x) => x[0] === t) + 1)) : v, `${n}, ${l}`)); }));
  items.push({ header: true, label: 'Màu chuẩn' }, ...STD.map(([c, n]) => it(c, n)));
  const rc = recent();
  if (rc.length) items.push({ header: true, label: 'Màu gần đây' }, ...rc.map((c) => it(c, 'Màu đã dùng')));
  items.push({ sep: true });
  if (opts.none) items.push({ label: opts.none, onClick: () => apply('') });
  items.push({ label: 'Màu khác… (tự chọn bất kỳ màu nào)', onClick: () => pickCustomColor(apply, opts.current || '#1F4E79') });
  return items;
}
