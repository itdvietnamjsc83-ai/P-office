/* 28/12/2026 (W138) – Đường lưới mờ như Word: cạnh bảng không viền là MỘT nét chấm dày một điểm ảnh (một chấm, một hở), không có hai nét sát
   nhau giữa hai ô; cạnh đã kẻ viền không có thêm nét chấm; đúng chỗ ở nhiều mức phóng, sau khi gõ thêm chữ và khi cuộn. Đo trên ảnh màn hình. */
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden]) ';
  await page.setViewportSize({ width: 1400, height: 900 }); await page.goto(baseURL + '#writer'); await page.waitForSelector(H + '.body-ed');
  await page.evaluate((H) => {
    const N = 'border:none', B = 'border:none;border-bottom:1px solid #000', row = (s) => `<tr><td style="${s}"><p>&nbsp;</p></td><td style="${s}"><p>&nbsp;</p></td></tr>`;
    document.querySelector(H + '.body-ed').innerHTML = `<p>Đầu.</p><table id="g1" style="width:100%;border-collapse:collapse"><tbody>${row(N)}${row(N)}${row(B)}${row(N)}</tbody></table>` + '<p>Đoạn.</p>'.repeat(120);
    document.querySelector(H + '.body-ed').dispatchEvent(new Event('input', { bubbles: true }));
  }, H);
  await W.settle(page, 500);
  /** cột điểm ảnh tối quanh cạnh dọc giữa hai ô của hàng r, và hàng điểm ảnh tối quanh cạnh dưới của ô đầu hàng r */
  const show = async () => { await page.evaluate((H) => document.querySelector(H + '#g1').scrollIntoView({ block: 'center' }), H); await W.settle(page, 250); };
  const scan = async (r) => {
    await show();
    const q = await page.evaluate(([H, r]) => { const c = document.querySelector(H + '#g1').rows[r].cells, a = c[0].getBoundingClientRect(); return { x: a.right, y: a.top, b: a.bottom, l: a.left }; }, [H, r]);
    const read = async (clip) => { const b64 = (await page.screenshot({ clip })).toString('base64'); return page.evaluate(async (b) => { const im = await createImageBitmap(await (await fetch('data:image/png;base64,' + b)).blob()), c = new OffscreenCanvas(im.width, im.height), g = c.getContext('2d'); g.drawImage(im, 0, 0); const d = g.getImageData(0, 0, im.width, im.height).data; return Array.from({ length: im.height }, (_, y) => Array.from({ length: im.width }, (_, x) => (d[(y * im.width + x) * 4] < 128 ? 1 : 0))); }, b64); };
    const v = await read({ x: Math.round(q.x) - 5, y: Math.round(q.y) + 4, width: 11, height: 10 }), h = await read({ x: Math.round(q.l) + 30, y: Math.round(q.b) - 5, width: 10, height: 11 });
    return { v: v[0].map((_, x) => v.reduce((n, l) => n + l[x], 0)).filter(Boolean), h: h.map((l) => l.reduce((n, x) => n + x, 0)).filter(Boolean) };
  };
  const zoom = async (z) => { await page.evaluate((d) => window.dispatchEvent(new CustomEvent('po-zoom', { detail: d })), z); await W.settle(page, 350); };
  for (const [what, act] of [['100 %', null], ['120 %', async () => { await zoom(10); await zoom(10); }], ['90 %', async () => { await zoom('reset'); await zoom(-10); }], ['gõ thêm hai dòng phía trên', async () => { await zoom('reset'); await page.click(H + '.body-ed > p'); await page.keyboard.press('End'); await page.keyboard.press('Enter'); await page.keyboard.type('x'); await W.settle(page, 250); }]]) {
    step(`${what}: giữa hai ô và giữa hai hàng chỉ một nét chấm một điểm ảnh; cạnh có viền không thêm nét chấm`);
    if (act) await act();
    const a = await scan(0), b = await scan(2);
    expect.deepEqual(a.v, [5], 'nét dọc'); expect.deepEqual(a.h, [5], 'nét ngang');
    expect.ok(b.h.length >= 1 && b.h.every((n) => n === 10), `viền thật liền nét, không kèm nét chấm: ${b.h}`);
  }
  step('cuộn xuống rồi lên lại; Xem trước khi in và bản in không có đường lưới');
  await page.evaluate((H) => { document.querySelector(H + '.writer-scroll').scrollTop += 2500; }, H); await W.settle(page, 300);
  expect.deepEqual((await scan(0)).v, [5]);
  await page.emulateMedia({ media: 'print' }); expect.equal(await page.$eval(H + '.grid-lines', (e) => getComputedStyle(e).display), 'none'); await page.emulateMedia({ media: null });

  step('Lỡ tắt Xem đường lưới bảng: chọn Không viền thì đường lưới hiện lại; mở lại phần mềm cũng hiện');
  const menu = async (name) => { await page.click(H + 'nav.tabs button.tab:text-is("Trang đầu")'); await page.locator(`${H}.ribbon .rb-btn[title^="Viền"], ${H}.ribbon .rb-caret[title^="Viền"]`).first().click(); await page.locator(`.pop-menu button:has-text("${name}")`).first().click(); await W.settle(page, 300); };
  await show(); await page.click(`${H}#g1 td >> nth=0`); await menu('Xem đường lưới bảng');
  const on = () => page.$eval(H + '.doc', (e) => e.classList.contains('tbl-lines')); expect.equal(await on(), false, 'đã tắt');
  await menu('Không viền'); expect.equal(await on(), true, 'Không viền thì hiện lại'); expect.deepEqual((await scan(0)).v, [5]);
  await menu('Xem đường lưới bảng'); await page.reload(); await page.waitForSelector(H + '.body-ed'); expect.equal(await on(), true, 'mở lại vẫn hiện');
};
