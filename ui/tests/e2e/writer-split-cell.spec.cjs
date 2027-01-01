/* W141 (28/12/2026): Tách ô như Word – chia một ô đơn lẻ hay ô đã gộp thành số cột, số hàng tùy ý; nhiều ô thì gộp rồi chia hoặc chia từng ô.
   Các ô khác của bảng giữ nguyên chỗ và bề rộng; lưu DOCX mở lại không đổi; Hoàn tác một bước. */
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await W.openDocx(page, baseURL, W.makeAdminDoc(out, 'split.docx', 6));
  const H = '.doc-host:not([hidden])', D = '.dlg[aria-label="Tách ô"]';
  await page.evaluate((H) => { const t = document.querySelector(H + ' .body-ed table'); t.scrollIntoView({ block: 'center' }); }, H);
  // hình học của bảng: chữ, mép trái/phải/trên/dưới từng ô
  const geo = () => page.evaluate((H) => { const t = document.querySelector(H + ' .body-ed table'), b = t.getBoundingClientRect(); return { w: Math.round(b.width), n: t.rows.length, cells: [...t.querySelectorAll('td,th')].map((c) => { const q = c.getBoundingClientRect(); return { t: c.textContent.replace(/\u200b/g, '').trim(), r: c.parentElement.rowIndex, i: c.cellIndex, x0: q.left - b.left, x1: q.right - b.left, y0: q.top - b.top, y1: q.bottom - b.top, w: q.width, cs: c.colSpan, rs: c.rowSpan }; }) }; }, H);
  const cell = (r, i) => page.locator(`${H} .body-ed table`).first().locator('tr').nth(r).locator('td,th').nth(i);
  const near = (a, b, t = 2) => Math.abs(a - b) <= t;
  const split = async (cols, rows, how = 'menu') => {
    if (how === 'menu') { await page.click(`${H} nav.tabs button.tab:text-is("Bố cục bảng")`); await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Tách ô"))`); }
    await page.waitForSelector(D); await page.fill(`${D} input[aria-label="Số cột"]`, String(cols)); await page.fill(`${D} input[aria-label="Số hàng"]`, String(rows)); await page.click(`${D} .btn.primary`); await page.waitForSelector(D, { state: 'detached' }); await page.waitForTimeout(150);
  };
  /** mọi điểm trong bảng thuộc đúng một ô: không hở, không chồng */
  const tight = (g) => { const area = g.cells.reduce((a, c) => a + (c.x1 - c.x0) * (c.y1 - c.y0), 0), H1 = Math.max(...g.cells.map((c) => c.y1)); return Math.abs(area / (g.w * H1) - 1) < 0.03; };
  const others = (g, r, i) => g.cells.filter((c) => !(c.r === r && c.i === i)).map((c) => [c.t, Math.round(c.x0), Math.round(c.x1)].join());

  step('Chuột phải một ô đơn lẻ › Tách ô…: 3 cột × 1 hàng – ô chia ba phần bằng nhau, ô khác giữ nguyên');
  const g0 = await geo(), c0 = g0.cells.find((c) => c.r === 1 && c.i === 1);
  await cell(1, 1).click({ button: 'right' }); await page.locator('.pop-menu button:has-text("Tách ô…"), [role=menu] button:has-text("Tách ô…")').first().click(); await split(3, 1, 'open');
  let g = await geo(); const row1 = g.cells.filter((c) => c.r === 1);
  expect.equal(row1.length, g0.cells.filter((c) => c.r === 1).length + 2, 'hàng có thêm 2 ô'); expect.equal(g.n, g0.n, 'không thêm hàng'); expect.ok(near(g.w, g0.w), 'bề rộng bảng giữ nguyên');
  for (const k of [1, 2, 3]) expect.ok(near(row1[k].w, c0.w / 3), `ô ${k} rộng 1/3: ${row1[k].w} / ${c0.w}`); expect.equal(row1[1].t, c0.t, 'chữ ở ô đầu'); expect.equal(row1[2].t + row1[3].t, '', 'ô mới trống');
  const keep = others(g0, 1, 1), now = g.cells.filter((c) => !(c.r === 1 && c.i >= 1 && c.i <= 3)).map((c) => [c.t, Math.round(c.x0), Math.round(c.x1)]); expect.ok(keep.every((k, i) => { const [t, a, b] = k.split(/,(?=-?\d+,-?\d+$)|,(?=-?\d+$)/); return now[i][0] === t && near(now[i][1], +a) && near(now[i][2], +b); }), 'ô khác giữ chữ và mép'); expect.ok(tight(g), 'lưới kín');

  step('Gõ được ngay ở ô đầu; Hoàn tác trả lại bảng cũ, Làm lại được');
  await page.keyboard.type('X1'); expect.ok((await cell(1, 1).textContent()).includes('X1'), 'con trỏ ở ô đầu');
  await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(100); await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(200); expect.equal((await geo()).cells.length, g0.cells.length, 'Hoàn tác');
  await page.keyboard.press('ControlOrMeta+y'); await page.waitForTimeout(200); expect.equal((await geo()).cells.length, g0.cells.length + 2, 'Làm lại');

  step('Tách tiếp một ô con thành 2 cột × 3 hàng ngay trong ô: các ô cùng hàng cao thêm, không thêm ô ở cột khác');
  await cell(1, 2).click(); await split(2, 3); g = await geo();
  expect.equal(g.n, g0.n + 2, 'thêm 2 hàng lưới'); expect.equal(g.cells.length, g0.cells.length + 2 + 5, '6 ô thay cho 1 ô'); expect.equal(g.cells.find((c) => c.r === 1 && c.i === 0).rs, 3, 'ô đầu hàng cao 3 hàng'); expect.ok(tight(g), 'lưới kín: ' + JSON.stringify(g.cells.slice(4, 16)));

  step('Tách ô đã gộp thành số cột khác lúc gộp (3 ô gộp → 2 cột, rồi 5 cột)');
  const last = g.n - 1, nl = g.cells.filter((c) => c.r === last).length;
  await cell(last, 0).click(); await page.keyboard.down('Shift'); await cell(last, nl - 1).click(); await page.keyboard.up('Shift');
  await page.click(`${H} nav.tabs button.tab:text-is("Bố cục bảng")`); await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Gộp ô"))`); await page.waitForTimeout(150);
  expect.equal((await geo()).cells.filter((c) => c.r === last).length, 1, 'đã gộp cả hàng'); await cell(last, 0).click(); await split(2, 1); g = await geo();
  let rl = g.cells.filter((c) => c.r === last); expect.equal(rl.length, 2); expect.ok(near(rl[0].w, rl[1].w, 3), 'hai nửa bằng nhau: ' + rl.map((c) => c.w)); expect.ok(tight(g));
  await cell(last, 1).click(); await split(5, 1); g = await geo(); rl = g.cells.filter((c) => c.r === last); expect.equal(rl.length, 6); expect.ok(near(rl[1].w, rl[5].w, 3)); expect.ok(near(g.w, g0.w) && tight(g));

  step('Chọn hai ô: Gộp các ô trước khi tách → 2 ô thành 1 cột × 2 hàng, chữ của từng ô lần lượt vào ô mới');
  await cell(0, 0).click(); await page.keyboard.down('Shift'); await cell(0, 1).click(); await page.keyboard.up('Shift'); const a = g.cells[0].t, b = g.cells[1].t;
  await split(1, 2); g = await geo(); expect.equal(g.cells[0].t, a); expect.equal(g.cells.find((c) => c.r === 1 && c.i === 0).t, b, 'ô dưới nhận chữ ô thứ hai'); expect.ok(tight(g));

  step('Lưu DOCX rồi mở lại: đúng số ô, đúng cách gộp, đúng bề rộng');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]); const f = require('node:path').join(out, 'split-2.docx'); await dl.saveAs(f);
  const s1 = await geo(); await page.goto('about:blank'); await W.openDocx(page, baseURL, f); const s2 = await geo();
  expect.deepEqual(s2.cells.map((c) => [c.t, c.r, c.i, c.rs]), s1.cells.map((c) => [c.t, c.r, c.i, c.rs])); expect.ok(s2.cells.every((c, i) => near(c.x0, s1.cells[i].x0, 3) && near(c.x1, s1.cells[i].x1, 3)), 'mép ô sau khi mở lại');
};
