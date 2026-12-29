/* 29/12/2026 16:48–16:51 (S69): bản in phải giống bảng đang thấy – dòng tên công ty (Alt+Enter trong ô gộp) in dồn thành một dòng,
   viền ngoài cùng sát phạm vi in bị mờ (mép vùng in cắt mất nửa nét). So từng ô: số dòng, chữ từng dòng, vị trí, khung ô, viền. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'print-same.xlsx');
  execFileSync('python3', ['-I', join(fixtures, 'make_print_same.py'), f]);
  await page.setViewportSize({ width: 1500, height: 1000 });
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(f);
  await page.waitForSelector('.cells td[data-a="A1"]'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(500);
  /** từng ô có chữ: khung (theo góc bảng) và các dòng chữ (theo góc ô), px ở 100 % */
  const read = (sel, a1) => page.evaluate(([sel, a1]) => {
    const t = document.querySelector(sel), trs = [...t.querySelectorAll('tbody tr')].filter((x) => !x.classList.contains('v-spacer'));
    const base = (a1 ? t.querySelector('td[data-a="A1"]') : t).getBoundingClientRect(), z = a1 ? 1 : base.width / parseFloat(t.style.width), res = [];
    trs.slice(0, 25).forEach((tr, r) => [...tr.querySelectorAll('td')].slice(0, 6).forEach((td, i) => {
      if (!td.textContent.trim()) return;
      const b = td.getBoundingClientRect(), w = document.createTreeWalker(td, 4), lines = [];
      while (w.nextNode()) { const n = w.currentNode; for (let k = 0; k < n.length; k++) { const g = document.createRange(); g.setStart(n, k); g.setEnd(n, k + 1); const q = g.getClientRects()[0]; if (!q || !q.width) continue; const L = lines[lines.length - 1]; if (L && Math.abs(L.y - q.top) < 3 * z) { L.s += n.data[k]; L.r = q.right; } else lines.push({ y: q.top, x: q.left, r: q.right, s: n.data[k] }); } }
      res.push({ k: r + 1 + ':' + i, box: [b.left - base.left, b.top - base.top, b.width, b.height].map((v) => v / z), lines: lines.map((L) => ({ s: L.s.trim(), x: (L.x - b.left) / z, y: (L.y - b.top) / z })) });
    }));
    return res;
  }, [sel, a1]);
  // cột in rộng hơn lưới theo cùng một tỉ lệ (bề rộng chữ số trên giấy so với điểm ảnh nguyên trên màn hình, như Excel; Calibri 11: 6,2 %).
  // Chữ căn trái giữ nguyên chỗ trong ô, căn giữa dời nửa phần rộng thêm, căn phải dời cả phần
  const KX = 7.436 / 7;
  const compare = (g, p, what) => {
    expect.equal(p.map((x) => x.k).join(' '), g.map((x) => x.k).join(' '), what + ': cùng các ô có chữ');
    const bad = [];
    g.forEach((a, i) => { const b = p[i];
      if (a.lines.map((l) => l.s).join('|') !== b.lines.map((l) => l.s).join('|')) { bad.push(`${a.k} dòng "${a.lines.map((l) => l.s).join('|')}" ≠ "${b.lines.map((l) => l.s).join('|')}"`); return; }
      a.lines.forEach((l, j) => { const ex = (a.k === '19:2' ? 357 : a.box[2]) * (KX - 1) /* hàng 19 căn giữa qua C:F */, d0 = b.lines[j].x - l.x, dx = [0, ex / 2, ex].map((v) => d0 - v).sort((u, v) => Math.abs(u) - Math.abs(v))[0], dy = b.lines[j].y - l.y; if (Math.abs(dx) > 2.5 || Math.abs(dy) > 2.5) bad.push(`${a.k} "${l.s.slice(0, 20)}" lệch ${dx.toFixed(1)}, ${dy.toFixed(1)}`); });
      const db = a.box.map((v, j) => b.box[j] - (j % 2 ? v : v * KX)); if (db.some((v) => Math.abs(v) > 3)) bad.push(`${a.k} khung lệch ${db.map((v) => v.toFixed(1)).join(', ')}`);
    });
    expect.ok(!bad.length, `${what}:\n${bad.join('\n')}`);
  };
  const G = '.doc-host:not([hidden]) .sheet-scroll:not(.pane) table.cells', P = '.pp-pages .po-page .po-grid';
  const g = await read(G, true);
  step('Ô gộp có Alt+Enter hiện hai dòng trên lưới');
  expect.equal(g.find((x) => x.k === '15:2').lines.length, 2);
  step('Xem trước khi in: mọi ô cùng số dòng, cùng chỗ xuống dòng, cùng vị trí chữ như lưới');
  await page.screenshot({ path: join(out, 'print-same-grid.png') }); await page.addStyleTag({ content: '.pp-scaled { zoom: 1 !important; }' }); /* đo ở cỡ thật, không theo bản thu nhỏ */ await page.keyboard.press('Control+p'); await page.waitForSelector(P); await page.waitForTimeout(600);
  await page.screenshot({ path: join(out, 'print-same.png') });
  compare(g, await read(P, false), 'bản in');
  step('29/12 17:33: máy in vẽ chữ rộng hoặc hẹp hơn màn hình một chút thì chỗ xuống dòng vẫn đúng như lưới');
  for (const v of ['0.25px', '-0.2px']) {
    await page.addStyleTag({ content: `.po-grid td { letter-spacing: ${v}; }` }); await page.waitForTimeout(150);
    const q = await read(P, false), L = (x) => x.filter((o) => o.lines.length > 1).map((o) => o.k + ' ' + o.lines.map((l) => l.s).join('|')).join('\n');
    expect.equal(L(q), L(g), 'chữ giãn ' + v);
  }
  await page.addStyleTag({ content: '.po-grid td { letter-spacing: normal; }' });
  step('Viền ngoài cùng (trái, phải) sát phạm vi in đậm như viền bên trong, không bị cắt');
  const box = await page.$eval(P, (t) => { const b = t.closest('.po-sheet-body').getBoundingClientRect(), q = t.getBoundingClientRect(), z = q.width / parseFloat(t.style.width); return { l: (q.left - b.left) / z, r: (b.right - q.right) / z, z }; });
  expect.ok(box.l >= 1 && box.r >= 0.9, 'còn chỗ cho nửa nét viền: ' + JSON.stringify(box));
  // đo điểm ảnh: chụp vùng quanh cạnh phải và một cạnh bên trong, so độ đậm nhất theo cột
  const ink = async (cell) => { const r = await page.$eval(P, (t, cell) => { const q = t.querySelectorAll('tr')[5].querySelectorAll('td')[cell].getBoundingClientRect(); return { x: q.right, y: q.top + 3, h: q.height - 6 }; }, cell);
    const png = await page.screenshot({ clip: { x: Math.floor(r.x) - 3, y: Math.ceil(r.y), width: 7, height: Math.max(4, Math.floor(r.h)) } });
    return page.evaluate(async (d) => { const im = new Image(); im.src = 'data:image/png;base64,' + d; await im.decode(); const c = document.createElement('canvas'); c.width = im.width; c.height = im.height; const x = c.getContext('2d'); x.drawImage(im, 0, 0); let s = 0; for (let i = 0; i < im.width; i++) s += 255 - x.getImageData(i, 1, 1, 1).data[1]; return s; }, png.toString('base64')); };
  const inner = await ink(2), right = await ink(5);
  expect.ok(right > inner * 0.8, `nét phải ${right} so với nét trong ${inner}`);
  await page.keyboard.press('Escape');
};
