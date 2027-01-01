const { expect } = { expect: require('assert') };
const { execFileSync } = require('child_process'), path = require('path'), os = require('os');
/* S67 – đường kẻ quanh ô gộp nằm đúng một hàng (cột) điểm ảnh với ô bên cạnh, không lệch, không có hai nét chồng */
module.exports = async ({ page: P0, baseURL, step }) => {
  const f = path.join(os.tmpdir(), 'gop-vien.xlsx'); execFileSync('python3', [path.join(__dirname, '../fixtures/make_merge_border.py'), f]);
  for (const dpr of [1, 1.25]) {
    if (dpr !== 1 && P0.context().browser().browserType().name() !== 'chromium') continue;
    const br = dpr === 1 ? null : await P0.context().browser().browserType().launch({ executablePath: process.env.PW_CHROMIUM || undefined, args: [`--force-device-scale-factor=${dpr}`, '--window-size=1200,760'] });
    const ctx = await (br ?? P0.context().browser()).newContext(br ? { viewport: null } : { viewport: { width: 1200, height: 760 } });
    const page = await ctx.newPage(); await page.goto(baseURL); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(f);
    await page.waitForSelector('td[data-a="B2"]'); await page.waitForTimeout(500); await page.fill('.namebox', 'H9'); await page.press('.namebox', 'Enter'); await page.waitForTimeout(400);
    step(`Màn hình ${dpr * 100} %: viền trên, dưới, trái, phải của ô gộp thẳng một mạch với ô bên cạnh`);
    const img = (await page.screenshot({ scale: 'device', ...(process.env.SHOT ? { path: `${process.env.SHOT}-${dpr}.png` } : {}) })).toString('base64');
    const r = await page.evaluate(async ({ img, dpr }) => {
      const im = new Image(); im.src = 'data:image/png;base64,' + img; await im.decode(); const cv = document.createElement('canvas'); cv.width = im.width; cv.height = im.height; const g = cv.getContext('2d'); g.drawImage(im, 0, 0);
      const at = (a) => document.querySelector(`td[data-a="${a}"]`).getBoundingClientRect();
      // điểm ảnh khác nền trong khoảng ±5 quanh mép, kèm độ tối
      const run = (cx, cy, hz) => { const n = 5, w = 2 * n + 1, X = Math.round(cx * dpr), Y = Math.round(cy * dpr), d = hz ? g.getImageData(X - n, Y, w, 1).data : g.getImageData(X, Y - n, 1, w).data; return [...Array(w)].map((_, i) => [i - n + (hz ? X : Y), Math.round(d[i * 4] * .3 + d[i * 4 + 1] * .6 + d[i * 4 + 2] * .1)]).filter(([, v]) => v < 100).map(([p]) => p).join(); };
      const o = {}; const B = at('A3').bottom, T = at('A2').top;
      o.duoi = ['A3', 'B2', 'C2', 'D2', 'E3'].map((a) => run(at(a).left + 12, B, false)); o.tren = ['A2', 'B2', 'C2', 'D2', 'E2'].map((a) => run(at(a).left + 12, T, false));
      o.phai = ['B', 'C', 'D'].map((c) => [2, 4].map((k) => run(at(c + k).right, at(c + k).top + 6, true)).join('|'));
      // cạnh giữa hai ô tô nền (E2, E3) không viền: không hiện đường lưới
      const y = Math.round(at('E2').bottom * dpr), px = [...g.getImageData(Math.round((at('E2').left + 12) * dpr), y - 4, 1, 8).data]; o.luoi = [...Array(8)].map((_, i) => px.slice(i * 4, i * 4 + 3).join()).filter((v, i, l) => l.indexOf(v) === i);
      return o;
    }, { img, dpr }).catch((e) => ({ loi: e.message }));
    expect.ok(!r.loi, r.loi); const one = (l, m) => { expect.ok(l[0] && l.every((x) => x === l[0]), `${m}: ${JSON.stringify(l)}`); };
    one(r.duoi, 'cạnh dưới'); one(r.tren, 'cạnh trên'); r.phai.forEach((x) => { const [a, b] = x.split('|'); one([a, b], 'cạnh phải'); }); expect.equal(r.luoi.length, 1, 'ô tô nền không hiện đường lưới: ' + r.luoi);
    step('Ô gộp có cạnh dưới, cạnh phải mỗi đoạn một kiểu: chỉ kẻ đúng đoạn có viền');
    const s = await page.evaluate(() => { const q = (a) => document.querySelector(`td[data-a="${a}"]`), R = (e) => e.getBoundingClientRect(), dark = (a) => [...q(a).querySelectorAll('.ln')].filter((e) => { const k = getComputedStyle(e); return [[k.borderTopWidth, k.borderTopColor], [k.borderLeftWidth, k.borderLeftColor]].some(([w, x]) => w !== '0px' && /rgb\((0, 0, 0|17, 17, 17)\)/.test(x)); }); const h = dark('B7'), v = dark('B10');
      return { h: h.length, hx: h[0] && [R(h[0]).left - R(q('C8')).left, R(h[0]).right - R(q('C8')).right, R(h[0]).bottom - R(q('C8')).top], v: v.length, vy: v[0] && [R(v[0]).top - R(q('C11')).top, R(v[0]).bottom - R(q('C11')).bottom, R(v[0]).right - R(q('C11')).left], top: q('C8').querySelectorAll('.ln-t, .ln-l').length }; });
    expect.equal(s.h, 1, JSON.stringify(s)); expect.equal(s.v, 1); expect.ok([...s.hx, ...s.vy].every((x) => Math.abs(x) <= 1.5), JSON.stringify(s)); expect.equal(s.top, 0);
    await ctx.close(); if (br) await br.close();
  }
};
