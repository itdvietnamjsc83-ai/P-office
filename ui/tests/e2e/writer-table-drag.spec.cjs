/* Kéo bảng như Word (góp ý W27, 17/12/2026): "bảng trong P.o không thể kéo tràn ra ngoài vùng soạn thảo, trên Word kéo tự do…
   đưa chuột vào cạnh hoặc dòng của bảng để kéo… hoặc trên thước có biểu tượng mũi tên 2 hướng để kéo".
   - kéo cạnh phải/trái bảng ra ngoài lề (tới mép giấy, không quá), cột khác giữ nguyên
   - kéo đường kẻ trong: hai cột kề nhau đổi, bảng giữ bề rộng; giữ Shift: chỉ cột trái đổi, bảng rộng/hẹp theo
   - kéo đường kẻ hàng: hàng cao thêm; nút bốn mũi tên: kéo = dời bảng, bấm = chọn cả bảng
   - thước: con trỏ "Di chuyển cột bảng" ở mỗi mép cột, kéo đổi độ rộng, hiện số đo
   - từ 01/01/2027 (L42-01, người dùng yêu cầu): kéo vạch cột trên thước thì chỉ cột bên trái đổi, cả bảng rộng hẹp theo; chia lại giữa hai cột chỉ còn ở đường kẻ trong bảng
   - Hoàn tác; lưu DOCX: w:tblInd âm, lưới cột, chiều cao hàng; mở lại đúng vị trí */
const { execFileSync } = require('child_process');
const { join } = require('path');
const { readFileSync } = require('fs');
const JSZip = require('jszip');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'table-drag.docx');
  execFileSync('python3', ['-I', join(__dirname, '../fixtures/make_table_drag.py'), f]);
  await W.openDocx(page, baseURL, f, /Ô 3\.3/);

  const geo = () => page.evaluate(() => {
    const t = document.querySelector('.body-ed table');
    const fl = document.querySelector('.body-flow'); const fr = fl.getBoundingClientRect(); const z = fr.width / fl.offsetWidth;
    const cs = getComputedStyle(fl); const sec = document.querySelector('.body-sec').getBoundingClientRect();
    const r = t.getBoundingClientRect();
    const rows = [...t.rows].filter((x) => !x.classList.contains('pg-gap'));
    return {
      z, left: (r.left - fr.left) / z, right: (r.right - fr.left) / z, cl: parseFloat(cs.paddingLeft), cr: fl.offsetWidth - parseFloat(cs.paddingRight), pw: sec.width / z,
      cols: [...rows[0].cells].map((c) => c.getBoundingClientRect().width / z), rowH: rows.map((x) => x.getBoundingClientRect().height / z),
      ml: t.style.marginLeft, cx: r.left + r.width / 2, cy: r.top + r.height / 2,
    };
  });
  const near = (a, b, tol, msg) => expect.ok(Math.abs(a - b) <= tol, `${msg}: ${a.toFixed(1)} ≈ ${b.toFixed(1)}`);
  /** rê chuột vào bảng cho hiện công cụ, rồi kéo phần tử sel một đoạn (px màn hình) */
  const drag = async (sel, dx, dy = 0, mods = [], during) => {
    const g = await geo();
    await page.mouse.move(g.cx, g.cy);
    await page.waitForSelector(sel);
    const b = await page.locator(sel).first().boundingBox();
    const x = b.x + b.width / 2, y = b.y + b.height / 2;
    await page.mouse.move(x, y);
    for (const m of mods) await page.keyboard.down(m);
    await page.mouse.down();
    await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 4 });
    await page.mouse.move(x + dx, y + dy, { steps: 4 });
    const seen = during ? await during() : undefined;
    await page.mouse.up();
    for (const m of mods) await page.keyboard.up(m);
    await W.settle(page);
    return seen;
  };

  step('Mở tệp Word 2010 (tương thích 14): viền bảng lấn vào lề trái bằng lề ô (5,4 pt) như Word');
  const g0 = await geo();
  near(g0.left, g0.cl - 7.2, 1, 'viền trái bảng');
  step('Kéo cạnh phải bảng ra ngoài lề phải: cột cuối rộng thêm, hai cột đầu giữ nguyên');
  expect.ok(g0.right < g0.cr, 'ban đầu bảng nằm trong lề');
  await drag('.tt-colresize.edge-r', 80 * g0.z);
  let g = await geo();
  near(g.right, g0.right + 80, 2, 'cạnh phải dời 80px');
  expect.ok(g.right > g0.cr + 15, `bảng tràn ra ngoài lề phải (${g.right.toFixed(0)} > ${g0.cr.toFixed(0)})`);
  near(g.cols[2], g0.cols[2] + 80, 2, 'cột 3 rộng thêm');
  near(g.cols[0], g0.cols[0], 1, 'cột 1 giữ nguyên'); near(g.cols[1], g0.cols[1], 1, 'cột 2 giữ nguyên');

  step('Kéo cạnh trái bảng sang lề trái: bảng thụt âm, cột đầu rộng thêm, cạnh phải đứng yên');
  let g1 = g;
  await drag('.tt-colresize.edge-l', -70 * g0.z);
  g = await geo();
  near(g.left, g1.left - 70, 2, 'cạnh trái dời 70px');
  expect.ok(g.left < g.cl - 40, 'bảng tràn vào lề trái');
  near(g.right, g1.right, 1.5, 'cạnh phải đứng yên');
  near(g.cols[0], g1.cols[0] + 70, 2, 'cột 1 rộng thêm');
  expect.ok(parseFloat(g.ml) < 0, `thụt bảng âm (${g.ml})`);

  step('Kéo đường kẻ giữa cột 1 và 2: hai cột kề nhau đổi, bảng giữ bề rộng');
  g1 = g;
  await drag('.tt-colresize:not(.edge-l):not(.edge-r)', 30 * g0.z);
  g = await geo();
  near(g.cols[0], g1.cols[0] + 30, 2, 'cột 1 +30'); near(g.cols[1], g1.cols[1] - 30, 2, 'cột 2 −30');
  near(g.right - g.left, g1.right - g1.left, 1.5, 'bề rộng bảng giữ nguyên');

  step('Giữ Shift kéo đường kẻ giữa cột 2 và 3: chỉ cột 2 đổi, bảng hẹp lại');
  g1 = g;
  await page.mouse.move(g.cx, g.cy);
  await page.waitForSelector('.tt-colresize');
  const inner = page.locator('.tt-colresize:not(.edge-l):not(.edge-r)').nth(1);
  const ib = await inner.boundingBox();
  await page.mouse.move(ib.x + ib.width / 2, ib.y + ib.height / 2);
  await page.keyboard.down('Shift'); await page.mouse.down();
  await page.mouse.move(ib.x + ib.width / 2 - 20 * g0.z, ib.y + ib.height / 2, { steps: 5 });
  await page.mouse.up(); await page.keyboard.up('Shift');
  await W.settle(page);
  g = await geo();
  near(g.cols[1], g1.cols[1] - 20, 2, 'cột 2 −20'); near(g.cols[2], g1.cols[2], 1.5, 'cột 3 giữ nguyên');
  near(g.right, g1.right - 20, 2, 'cạnh phải lùi 20');

  step('Kéo quá mép giấy: cạnh phải dừng ở mép giấy');
  await drag('.tt-colresize.edge-r', 3000 * g0.z);
  g = await geo();
  expect.ok(g.right <= g.pw + 1 && g.right >= g.pw - 2, `cạnh phải tại mép giấy (${g.right.toFixed(1)} / ${g.pw.toFixed(1)})`);
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page);
  g = await geo();
  near(g.right, g1.right - 20, 2, 'Ctrl+Z trả cạnh phải về chỗ cũ');

  step('Kéo đường kẻ dưới hàng 1: hàng cao thêm, hàng khác giữ nguyên');
  g1 = g;
  await drag('.tt-rowresize', 0, 40 * g0.z);
  g = await geo();
  near(g.rowH[0], g1.rowH[0] + 40, 2, 'hàng 1 +40'); near(g.rowH[1], g1.rowH[1], 1, 'hàng 2 giữ nguyên');

  step('Nút bốn mũi tên: kéo sang phải dời cả bảng (bề rộng giữ nguyên); bấm không kéo = chọn cả bảng');
  g1 = g;
  await drag('.tt-handle', 50 * g0.z);
  g = await geo();
  near(g.left, g1.left + 50, 2, 'bảng dời 50px'); near(g.right - g.left, g1.right - g1.left, 1, 'bề rộng giữ nguyên');
  await page.mouse.move(g.cx, g.cy);
  await page.click('.tt-handle');
  expect.equal(await page.$$eval('.body-ed td.tsel', (e) => e.length), 9, 'chọn cả 9 ô');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page);
  g = await geo();
  near(g.left, g1.left, 2, 'Ctrl+Z trả bảng về chỗ cũ');
  await page.keyboard.press('ControlOrMeta+y'); await W.settle(page);
  g = await geo();
  near(g.left, g1.left + 50, 2, 'Ctrl+Y dời lại');

  step('Thước: con trỏ "Di chuyển cột bảng" ở 4 mép cột khi con trỏ trong bảng; kéo hiện số đo, đổi cột');
  await W.caretAt(page, /^Ô 2\.2$/, 'end');
  await page.waitForFunction(() => document.querySelectorAll('.ruler .rm-tcol').length === 4);
  const xs = await page.$$eval('.ruler .rm-tcol', (e) => e.map((x) => { const r = x.getBoundingClientRect(); return r.left + r.width / 2; }));
  const ex = await page.evaluate(() => [...document.querySelector('.body-ed table').rows[0].cells].map((c) => c.getBoundingClientRect().left));
  near(xs[1], ex[1], 2, 'con trỏ thước khớp đường kẻ cột 1|2'); near(xs[2], ex[2], 2, 'con trỏ thước khớp đường kẻ cột 2|3');
  g1 = await geo();
  const label = await drag('.ruler .rm-tcol >> nth=2', -25 * g0.z, 0, [], () => page.textContent('.rul-guide'));
  expect.ok(/Cột 2: [\d,]+ cm/.test(label || ''), `nhãn số đo: ${label}`);
  g = await geo();
  near(g.cols[1], g1.cols[1] - 25, 2, 'cột 2 −25'); near(g.cols[0], g1.cols[0], 1, 'cột 1 giữ nguyên'); near(g.cols[2], g1.cols[2], 1.5, 'cột 3 giữ nguyên'); near(g.right, g1.right - 25, 2, 'cả bảng hẹp lại 25');
  step('L42-01: kéo vạch cột trên thước sang phải thì cột đó giãn, cả bảng rộng ra, dừng ở mép giấy; Hoàn tác; bảng căn giữa, căn phải cũng vậy');
  const room = g.pw - g.right; await drag('.ruler .rm-tcol >> nth=1', 20 * g0.z); g = await geo(); near(g.cols[0], g1.cols[0] + 20, 2, 'cột 1 +20'); near(g.cols[1], g1.cols[1] - 25, 2, 'cột 2 giữ nguyên'); near(g.cols[2], g1.cols[2], 1.5, 'cột 3 giữ nguyên'); near(g.right, g1.right - 5, 2, 'cạnh phải dời 20'); near(g.left, g1.left, 1, 'cạnh trái đứng yên');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page); near((await geo()).right, g1.right - 25, 2, 'Hoàn tác');
  await drag('.ruler .rm-tcol >> nth=1', (room + 300) * g0.z); g = await geo(); near(g.right, g.pw, 2, 'dừng ở mép giấy'); near(g.cols[2], g1.cols[2], 1.5, 'mép giấy: cột 3 giữ nguyên'); await page.keyboard.press('ControlOrMeta+z'); await W.settle(page);
  await W.caretAt(page, /^Ô 2\.2$/, 'end'); await page.waitForTimeout(300);
  expect.equal(await page.$$eval('.ruler .rm-tcol', (e) => e.length), 4, 'vẫn 4 con trỏ cột');
  await page.click('.body-ed p >> nth=0');
  await page.waitForFunction(() => !document.querySelector('.ruler .rm-tcol'));

  step('Lưu DOCX: w:tblInd âm, lưới 3 cột theo độ rộng mới, chiều cao hàng 1; mở lại bảng đúng chỗ');
  const before = await geo();
  const saved = await W.saveDocx(page, join(out, 'table-drag-saved.docx'));
  const x = await (await JSZip.loadAsync(readFileSync(saved))).file('word/document.xml').async('string');
  const ind = +(x.match(/<w:tblInd w:w="(-?\d+)"/) || [])[1];
  // tệp mẫu (python-docx) ở chế độ tương thích Word 2010 (14): tblInd đo tới chữ ô đầu = viền + lề trái ô 108 tw (7,2 px)
  expect.ok(/compatibilityMode" w:uri="[^"]+" w:val="14"/.test(await (await JSZip.loadAsync(readFileSync(saved))).file('word/settings.xml').async('string')), 'giữ chế độ tương thích 14');
  near((ind - 108) / 20 * 96 / 72, parseFloat(before.ml) * (/pt$/.test(before.ml) ? 96 / 72 : 1), 1, 'tblInd − lề ô (px) = thụt bảng');
  const grid = [...x.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => +m[1] / 20 * 96 / 72);
  expect.equal(grid.length, 3, '3 cột lưới');
  grid.forEach((w, i) => near(w, before.cols[i], 1.5, `cột ${i + 1} trong tệp`));
  expect.ok(/<w:trHeight w:val="\d+" w:hRule="atLeast"\/>/.test(x), 'có chiều cao hàng');
  await W.openDocx(page, baseURL, saved, /Ô 3\.3/);
  const g2 = await geo();
  near(g2.left, before.left, 1.5, 'mở lại: cạnh trái'); near(g2.right, before.right, 1.5, 'mở lại: cạnh phải');
  near(g2.rowH[0], before.rowH[0], 1.5, 'mở lại: chiều cao hàng 1');

  step('L42-01: bảng căn giữa, căn phải: kéo vạch trên thước, cột giãn, bảng vẫn căn như cũ');
  await page.evaluate(() => { const t = document.querySelector('.body-ed table'); t.querySelectorAll('col').forEach((c) => (c.style.width = '100px')); t.style.width = '300px'; });
  for (const al of ['giữa', 'phải']) { await page.evaluate((al) => { const t = document.querySelector('.body-ed table'); t.style.marginLeft = 'auto'; t.style.marginRight = al === 'giữa' ? 'auto' : ''; t.closest('.body-ed').dispatchEvent(new Event('input', { bubbles: true })); }, al); await W.settle(page); await W.caretAt(page, /^Ô 2\.2$/, 'end'); await page.waitForTimeout(300); const b = await geo(); await drag('.ruler .rm-tcol >> nth=2', 40 * g0.z); g = await geo(); near(g.cols[1], b.cols[1] + 40, 2, `căn ${al}: cột 2 +40`); near(g.cols[0], b.cols[0], 1, `căn ${al}: cột 1`); near(g.cols[2], b.cols[2], 1.5, `căn ${al}: cột 3`); if (al === 'giữa') near((g.left + g.right) / 2, (b.left + b.right) / 2, 2, 'vẫn căn giữa'); else near(g.right, b.right, 2, 'vẫn căn phải'); }
};
