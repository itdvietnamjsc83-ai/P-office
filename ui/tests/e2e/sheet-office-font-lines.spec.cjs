/* 31/12/2026 17:09 (S94, S95): tệp Excel dùng Aptos Narrow, máy không có phông → chữ phải gọn như Excel (không thay bằng Arial rộng hơn);
   nét báo trang in mảnh, nằm đúng vạch ô ở mọi mức phóng. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const H = '.doc-host:not([hidden]) ', f = join(out, 'aptos.xlsx'); execFileSync('python3', ['-I', join(fixtures, 'make_aptos_sheet.py'), f]);
  await page.setViewportSize({ width: 1366, height: 768 }); await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(f); await page.waitForSelector(H + '.pb-area'); await page.waitForTimeout(400);
  step('Bề rộng chữ như Excel, tiêu đề nằm trọn trong ô');
  const w = await page.evaluate((H) => {
    const td = document.querySelector(H + 'td[data-a="L5"]'), g = document.createRange(); g.selectNodeContents(td); const cs = getComputedStyle(td), m = document.createElement('canvas').getContext('2d');
    const em = (fam) => { m.font = `bold 100px ${fam}`; return m.measureText('Số tiền rút lần 12').width / 100; };
    return { fam: cs.fontFamily, text: g.getBoundingClientRect().width, cell: td.getBoundingClientRect().width, em: em('"Aptos Narrow", Arial'), arial: em('Arial') };
  }, H);
  expect.ok(/Aptos Narrow/.test(w.fam), 'giữ tên phông của tệp: ' + w.fam);
  expect.ok(w.em > 6.7 && w.em < 7.4 && w.em < w.arial * 0.93, `bề rộng chữ ${w.em.toFixed(2)} em (Arial ${w.arial.toFixed(2)})`);
  expect.ok(w.text <= w.cell, `chữ ${w.text.toFixed(1)} tràn ô ${w.cell.toFixed(1)}`);
  step('Khung vùng in và đường ngắt trang phủ đúng vạch ô, dày 2 điểm ảnh');
  const look = () => page.evaluate((H) => {
    const q = (s) => document.querySelector(H + s), R = (e) => e.getBoundingClientRect(), z = parseFloat(getComputedStyle(q('.pb-l')).getPropertyValue('--gz')), out = [];
    const chk = (n, a, b, edge) => { const r = Math.round; /* trình duyệt vẽ theo điểm ảnh đã làm tròn; vạch ô là điểm ảnh ngay trước mép ô */ if (r(a) > r(edge) - 1 || r(b) < r(edge) || b - a > 2.2) out.push(`${n}: ${a.toFixed(2)}–${b.toFixed(2)} / ${edge.toFixed(2)}`); };
    const A = R(q('.pb-area')), bw = 2 / devicePixelRatio, o = R(q('td[data-a="O15"]'));
    chk('phải', A.right - bw, A.right, o.right); chk('dưới', A.bottom - bw, A.bottom, o.bottom);
    document.querySelectorAll(H + '.pb-line').forEach((l) => {
      const row = l.classList.contains('row'), s = getComputedStyle(l, '::before'), b = R(l), at = (row ? b.top : b.left) + parseFloat(row ? s.top : s.left) * z, t = parseFloat(row ? s.height : s.width) * z;
      const e = [...document.querySelectorAll(H + (row ? 'tbody tr' : 'tbody tr:first-child td'))].map((x) => (row ? R(x).bottom : R(x).right)).sort((x, y) => Math.abs(x - at - 1) - Math.abs(y - at - 1))[0];
      chk(l.className, at, at + t, e);
    });
    return { out, n: document.querySelectorAll(H + '.pb-line').length, man: getComputedStyle(q('.pb-line.man'), '::before').backgroundImage, au: getComputedStyle(q('.pb-line.col:not(.man)'), '::before').backgroundImage, wm: getComputedStyle(q('.page-wm')).borderTopWidth };
  }, H);
  /* đếm điểm ảnh thật ở góc khung: WebKit từng làm tròn border thành 1 điểm ảnh, nằm cạnh vạch ô đen chứ không phủ lên */
  const corner = async () => {
    const c = page.locator(H + 'td[data-a="O15"]'); await c.scrollIntoViewIfNeeded(); await page.waitForTimeout(100); const b = await c.boundingBox();
    const png = (await page.screenshot({ clip: { x: Math.round(b.x + b.width) - 20, y: Math.round(b.y + b.height) - 20, width: 30, height: 30 } })).toString('base64');
    return page.evaluate(async (png) => {
      const i = new Image(); i.src = 'data:image/png;base64,' + png; await i.decode(); const c = document.createElement('canvas'); c.width = i.width; c.height = i.height; const g = c.getContext('2d'); g.drawImage(i, 0, 0);
      const run = (x, y, w, h) => { const d = g.getImageData(x, y, w, h).data, r = []; for (let k = 0; k < d.length; k += 4) r.push(d[k + 2] - d[k] > 100 ? 'X' : d[k] < 60 ? 'd' : '.'); return r.join('').replace(/^\.+|\.+$/g, ''); };
      return run(15, 8, 15, 1) + '|' + run(8, 15, 1, 15);
    }, png);
  };
  for (const t of ['', 'Thu nhỏ', 'Thu nhỏ', 'Phóng to', 'Phóng to', 'Phóng to', 'Phóng to']) {
    if (t) { await page.locator(`button[title*="${t}"]:visible`).first().click(); await page.waitForTimeout(150); }
    expect.equal(await corner(), 'XX|XX', 'khung vùng in dày đúng 2 điểm ảnh, không lộ vạch ô bên cạnh, sau ' + t);
    const v = await look(); expect.equal(v.out.join('; '), '', 'nét lệch vạch ô sau ' + t); expect.ok(v.n >= 2, 'có đường ngắt');
    expect.equal(v.man, 'none', 'ngắt tay nét liền'); expect.ok(/gradient/.test(v.au), 'ngắt tự động nét đứt'); expect.equal(v.wm, '0px', 'không vẽ chồng khung từng trang');
  }
};
