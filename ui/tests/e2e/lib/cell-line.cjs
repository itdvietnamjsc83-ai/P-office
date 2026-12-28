/* Nét kẻ nhìn thấy ở một cạnh của ô Sheet. Mỗi ô chỉ vẽ cạnh phải và dưới; cạnh trên/trái do ô kề (hoặc tiêu đề hàng, cột) vẽ hộ. */
module.exports = (page, a, side, scope = '') => page.evaluate(({ a, side, scope }) => {
  const S = [...document.querySelectorAll(scope || '.sheet-scroll')].find((e) => e.offsetParent), m = /^([A-Z]+)(\d+)$/.exec(a);
  const num = (x) => [...x].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0), let_ = (n) => (n ? let_(Math.floor((n - 1) / 26)) + String.fromCharCode(65 + ((n - 1) % 26)) : '');
  const c = num(m[1]), r = +m[2], td = (cc, rr) => S.querySelector(`td[data-a="${let_(cc)}${rr}"]`);
  const line = (el, k) => { const i = [...el.querySelectorAll(':scope > i.ln-' + k)].pop(), s = getComputedStyle(i ?? el), p = i ? (k === 't' || k === 'b' ? 'Top' : 'Left') : { t: 'Top', b: 'Bottom', l: 'Left', r: 'Right' }[k]; return { w: s['border' + p + 'Width'], style: s['border' + p + 'Style'], color: s['border' + p + 'Color'] }; };
  const me = td(c, r), k = side[0];
  if (k === 'b' || k === 'r') return line(me, k);
  if (me.querySelector(':scope > i.ln-' + k)) return line(me, k);
  if (k === 't') return line(r > 1 ? td(c, r - 1) : S.querySelector('.cells thead tr').children[c], 'b');
  return line(c > 1 ? td(c - 1, r) : S.querySelector(`.cells tr[data-r="${r - 1}"] > th`), 'r');
}, { a, side, scope });
