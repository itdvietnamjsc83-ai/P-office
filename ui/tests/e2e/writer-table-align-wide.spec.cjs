/* L40-01, L40-02 (01/01/2027): chọn cả bảng bằng nút góc trên trái rồi bấm căn trái/giữa/phải liên tiếp thì lần nào cũng căn cả bảng, kể cả bảng dài
   qua nhiều trang có hàng tiêu đề lặp lại; bảng kéo rộng ra ngoài lề căn phải thì mép phải ở lề phải, thò sang trái. Chọn cột, ô thì căn chữ. */
const { execFileSync } = require('child_process'); const { join } = require('path'); const { readFileSync } = require('fs'); const JSZip = require('jszip'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) ', f = join(out, 'table-align.docx');
  execFileSync('python3', ['-I', join(__dirname, '../fixtures/make_table_align.py'), f]); await W.openDocx(page, baseURL, f, /Ô 90\.3/);
  const geo = () => page.evaluate((H) => {
    const q = (s) => document.querySelector(H + s), t = q('.body-ed table'), p = q('.body-ed > p').getBoundingClientRect(), fl = q('.body-flow'), z = fl.getBoundingClientRect().width / fl.offsetWidth, r = t.getBoundingClientRect(), hd = [...document.querySelectorAll(H + '.pg-hdr')].map((x) => x.getBoundingClientRect());
    return { z, x: r.left, y: r.top, w: r.width / z, l: (r.left - p.left) / z, r: (r.right - p.right) / z, hl: hd.map((x) => (x.left - r.left) / z), hr: hd.map((x) => (x.right - r.right) / z), ta: [...new Set([...t.querySelectorAll('td p, th p')].map((x) => getComputedStyle(x).textAlign))].join(), sel: document.querySelectorAll('.tsel').length, cells: t.querySelectorAll('tr:not(.pg-gap) > :is(td, th)').length,
      on: [...document.querySelectorAll(H + '.ribbon button.active')].map((b) => b.title).filter((s) => /^Căn (trái|giữa|phải)/.test(s)).map((s) => s.slice(0, 8).trim()).join() };
  }, H);
  const near = (a, b, m, t = 2) => expect.ok(Math.abs(a - b) <= t, `${m}: ${a.toFixed(1)}, cần ${b.toFixed(1)}`);
  const top = async () => { await page.$eval(H + '.writer-scroll', (e) => { e.scrollTop = 0; }); await page.waitForTimeout(100); };
  const hot = async (sel) => { await top(); const g = await geo(); await page.mouse.move(g.x + g.w * g.z / 2, g.y + 40); await page.waitForSelector(H + sel); const b = await page.locator(H + sel).first().boundingBox(); return [b.x + b.width / 2, b.y + Math.min(b.height / 2, 60)]; };
  const selAll = async () => { const [x, y] = await hot('.tt-handle'); await page.mouse.click(x, y); await page.waitForTimeout(100); };
  const edge = async (sel, dx) => { const [x, y] = await hot(sel); await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + dx / 2, y, { steps: 4 }); await page.mouse.move(x + dx, y, { steps: 4 }); await page.mouse.up(); await W.settle(page, 500); };
  const al = async (n) => { await page.click(`${H}.ribbon button[title^="${n}"]`); await W.settle(page, 450); return geo(); };
  /** căn ba kiểu hai vòng, chỉ chọn bảng một lần */
  const round = async (ta) => { for (const n of ['Căn trái', 'Căn phải', 'Căn giữa', 'Căn phải', 'Căn trái', 'Căn giữa']) {
    const g = await al(n); expect.equal(g.ta, ta, n + ': chữ trong ô giữ nguyên'); expect.equal(g.sel, g.cells, n + ': vẫn chọn đúng cả bảng'); expect.equal(g.on, n);
    if (n === 'Căn phải') near(g.r, 0, 'mép phải ở lề phải'); else if (n === 'Căn giữa') near(g.l, -g.r, 'cách đều hai lề'); else near(g.l, 0, 'căn trái về lề trái');
    expect.ok(g.hl.length > 0); g.hl.forEach((v) => near(v, 0, n + ': hàng tiêu đề lặp thẳng bảng (trái)')); g.hr.forEach((v) => near(v, 0, n + ': hàng tiêu đề lặp thẳng bảng (phải)'));
  } };
  let g = await geo(); const ta = g.ta;
  step('Bảng dài, hẹp hơn vùng chữ: căn liên tiếp đều căn cả bảng');
  await edge('.tt-colresize.edge-r', -150 * g.z); g = await geo(); expect.ok(g.r < -100, 'bảng đã hẹp'); await selAll(); await round(ta);
  step('Kéo cạnh phải cho bảng tràn lề: căn phải thì bảng thò sang trái');
  await al('Căn trái'); await edge('.tt-colresize.edge-r', 210 * g.z); g = await geo(); expect.ok(g.r > 40, 'bảng đã tràn lề: ' + g.r); await selAll(); await round(ta);
  step('Hoàn tác, Làm lại từng lần căn');
  await al('Căn phải'); await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 500); g = await geo(); near(g.l, -g.r, 'Hoàn tác về căn giữa'); await page.keyboard.press('ControlOrMeta+y'); await W.settle(page, 500); g = await geo(); near(g.r, 0, 'Làm lại căn phải');
  step('Đang căn phải, tràn lề, kéo đường kẻ trong: mép phải vẫn ở lề phải');
  const w0 = g.w; await edge('.tt-colresize:not(.edge-l):not(.edge-r)', -20 * g.z); g = await geo(); near(g.w, w0, 'bề rộng giữ nguyên'); near(g.r, 0, 'mép phải sau khi kéo');
  step('Chỉ chọn vài ô: căn chữ trong ô, bảng đứng yên');
  await top(); const c = page.locator(H + '.body-ed table td'), a = await c.nth(4).boundingBox(), b = await c.nth(7).boundingBox(); await page.mouse.move(a.x + 15, a.y + 8); await page.mouse.down(); await page.mouse.move(b.x + 25, b.y + 8, { steps: 6 }); await page.mouse.up(); await page.waitForTimeout(100); const l0 = g.l;
  g = await al('Căn giữa'); near(g.l, l0, 'bảng đứng yên'); expect.ok(/center/.test(g.ta) && g.ta !== 'center', 'chỉ vài ô đổi: ' + g.ta);
  step('Lưu DOCX: jc right, không ghi thụt âm; mở lại đúng chỗ');
  const s = await W.saveDocx(page, join(out, 'table-align-saved.docx')), x = await (await JSZip.loadAsync(readFileSync(s))).file('word/document.xml').async('string'), pr = x.match(/<w:tblPr>.*?<\/w:tblPr>/s)[0];
  expect.ok(/<w:jc w:val="(right|end)"/.test(pr) && !/w:tblInd w:w="-/.test(pr), pr); await W.openDocx(page, baseURL, s, /Ô 90\.3/); g = await geo(); near(g.r, 0, 'mở lại: mép phải'); near(g.w, w0, 'mở lại: bề rộng');
  step('Mở lại rồi chọn cả bảng: nút Căn phải sáng');
  await selAll(); expect.equal((await geo()).on, 'Căn phải');
};
