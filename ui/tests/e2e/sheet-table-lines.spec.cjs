/* 31/12/2026 16:16 (S93): nét kẻ của kiểu bảng (Định dạng như bảng) phải là MỘT nét mảnh. Trước đây ô trên kẻ cạnh dưới, ô dưới kẻ cạnh trên
   thành hai nét sát nhau, nhìn dày và thô. Đo bằng điểm ảnh thật của màn hình. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process'); const zlib = require('node:zlib');
/** PNG 8 bit RGB(A) không xen kẽ → hàm lấy màu điểm ảnh */
function png(b) {
  let p = 8, w = 0, h = 0, bpp = 4; const id = [];
  while (p < b.length) { const n = b.readUInt32BE(p), t = b.toString('latin1', p + 4, p + 8), d = b.subarray(p + 8, p + 8 + n); if (t === 'IHDR') { w = d.readUInt32BE(0); h = d.readUInt32BE(4); bpp = d[9] === 6 ? 4 : 3; } if (t === 'IDAT') id.push(d); p += n + 12; }
  const z = zlib.inflateSync(Buffer.concat(id)), L = w * bpp, o = Buffer.alloc(L * h);
  for (let y = 0; y < h; y++) { const f = z[y * (L + 1)]; for (let x = 0; x < L; x++) { const a = x >= bpp ? o[y * L + x - bpp] : 0, u = y ? o[(y - 1) * L + x] : 0, c = x >= bpp && y ? o[(y - 1) * L + x - bpp] : 0, q = a + u - c, pa = Math.abs(q - a), pb = Math.abs(q - u), pc = Math.abs(q - c); o[y * L + x] = z[y * (L + 1) + 1 + x] + (f === 1 ? a : f === 2 ? u : f === 3 ? (a + u) >> 1 : f === 4 ? (pa <= pb && pa <= pc ? a : pb <= pc ? u : c) : 0); } }
  return { w, h, at: (x, y) => o.subarray((y * w + x) * bpp, (y * w + x) * bpp + 3).toString('hex') };
}
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const H = '.doc-host:not([hidden]) ', f = join(out, 'net-bang.xlsx'); execFileSync('python3', ['-I', join(fixtures, 'make_table_lines.py'), f]);
  await page.goto(baseURL); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(f); await page.waitForSelector(H + 'td[data-a="C6"]');
  await page.locator(H + 'td[data-a="H20"]').click(); await page.waitForTimeout(200);
  /** các đoạn cùng màu dọc theo một đường cắt qua vùng bảng: [màu, số điểm ảnh] */
  const cut = async (hor) => {
    const [a, b] = await page.evaluate((s) => ['C5', 'D10'].map((k) => { const r = document.querySelector(`${s}td[data-a="${k}"]`).getBoundingClientRect(); return { x: r.x, y: r.y, r: r.right, b: r.bottom }; }), H);
    const d = await page.evaluate(() => devicePixelRatio), im = png(await page.screenshot({ clip: { x: Math.round(a.x) - 6, y: Math.round(a.y) - 6, width: Math.round(b.r - a.x) + 12, height: Math.round(b.b - a.y) + 12 } })), run = [];
    const n = hor ? im.w : im.h, k = Math.round(hor ? 16 * d : 60 * d); for (let i = 0; i < n; i++) { const c = hor ? im.at(i, k) : im.at(k, i); if (run.at(-1)?.[0] === c) run.at(-1)[1]++; else run.push([c, 1]); }
    return run.slice(1, -1).filter((x) => x[1] < 8);
  };
  const thin = async (w) => { for (const hor of [false, true]) { const l = await cut(hor); expect.ok(l.length >= (hor ? 3 : 6), `${w}: phải thấy nét kẻ ${JSON.stringify(l)}`); expect.ok(l.every((x) => x[1] === 1), `${w}, đường ${hor ? 'dọc' : 'ngang'}: mọi nét dày đúng 1 điểm ảnh ${JSON.stringify(l)}`); } };
  step('Nét ngang, nét dọc trong bảng dày đúng 1 điểm ảnh'); await thin('100 %');
  step('Phóng to, thu nhỏ vẫn 1 nét');
  for (const t of ['Phóng to', 'Phóng to', 'Thu nhỏ', 'Thu nhỏ', 'Thu nhỏ']) { await page.locator(`button[title*="${t}"]:visible`).first().click(); await page.waitForTimeout(120); const l = await cut(false); expect.ok(l.length >= 5 && l.every((x) => x[1] <= 2), `${t}: ${JSON.stringify(l)}`); }
};
