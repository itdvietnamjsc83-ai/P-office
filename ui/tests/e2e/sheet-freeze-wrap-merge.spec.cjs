/* Sheet – góp ý 17/12/2026 (S28–S30), vận hành như Excel cho Windows:
   S28 cố định ngăn: viền bảng và đường lưới của vùng cố định không mất nét khi cuộn ra/vào;
   S29 Xuống dòng: chữ dài (kể cả một từ dài liền) ngắt dòng trong ô, hàng tự giãn khi bật Xuống dòng và khi gõ vào ô đã bật,
       bấm đúp đường kẻ dưới tiêu đề hàng tự vừa, kéo hàng cao lên hiện đủ chữ, kéo hàng thấp xuống không làm ẩn hàng;
   S30 nút Gộp & căn giữa sáng khi ô hiện hành đang gộp, bấm lại thì bỏ gộp ngay (không phải vào menu). */
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1100, height: 700 });
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  await page.keyboard.press('Shift+F11');
  await page.waitForTimeout(200);
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const td = (a) => page.locator(`.doc-host:not([hidden]) .sheet-scroll:not(.pane) td[data-a="${a}"]`).first();
  const tab = (n) => page.locator(`.tabs button:text-is("${n}"):visible`).first().click();
  const rbBtn = (label) => page.locator(`.ribbon button:has(.rb-label:text-is("${label}")):visible`).first();
  const typeAt = async (a, v) => { await go(a); await page.keyboard.type(v); await page.keyboard.press('Enter'); };
  const H = async (a) => Math.round((await td(a).boundingBox()).height);
  const scroller = '.doc-host:not([hidden]) .sheet-scroll:not(.pane)';
  // màu điểm ảnh trên ảnh chụp màn hình (giải mã PNG bằng canvas của chính trang)
  const pixels = async (pts) => {
    const buf = await page.screenshot();
    return page.evaluate(async ({ b64, pts }) => {
      const img = new Image(); img.src = 'data:image/png;base64,' + b64; await img.decode();
      const c = document.createElement('canvas'); c.width = img.width; c.height = img.height;
      const g = c.getContext('2d'); g.drawImage(img, 0, 0);
      const k = img.width / window.innerWidth;
      return pts.map(([x, y]) => Array.from(g.getImageData(Math.floor(x * k), Math.floor(y * k), 1, 1).data.slice(0, 3)));
    }, { b64: buf.toString('base64'), pts });
  };
  const dark = (rgb) => rgb.every((v) => v < 110);

  step('S28 – bảng có viền đủ A1:J60, ô tiêu đề tô nền; cố định ngăn tại C4 (Xem › Cố định ngăn)');
  for (let r = 1; r <= 6; r++) await typeAt('A' + r, 'Mục ' + r);
  await typeAt('B1', 'Tiêu đề');
  await go('A1:J60');
  await page.click('.ribbon button.rb-caret[title="Viền ô – tùy chọn"]');
  await page.click('.pop-menu .pm-item:has-text("Tất cả viền")');
  await page.waitForTimeout(100);
  await go('C4');
  await tab('Xem');
  await rbBtn('Cố định ngăn').click();
  await page.locator('.pop-menu button:has-text("Cố định ngăn")').first().click();
  await page.waitForSelector(`${scroller} td.frz`);
  expect.ok(await page.$eval(`${scroller} td[data-a="A2"]`, (e) => e.classList.contains('frz')), 'A2 thuộc vùng cố định');
  expect.ok(await page.$eval(`${scroller} td[data-a="B5"]`, (e) => e.classList.contains('frz')), 'B5 thuộc cột cố định');
  expect.ok(await page.$eval(`${scroller} td[data-a="A2"]`, (e) => !!e.querySelector(':scope > i.fz')), 'ô cố định có lớp vẽ viền riêng');

  const edges = async () => {
    const r = await page.evaluate((sc) => {
      const q = (a) => { const e = document.querySelector(`${sc} td[data-a="${a}"]`); if (!e) return null; const b = e.getBoundingClientRect(); return { l: b.left, t: b.top, r: b.right, b: b.bottom }; };
      return { A2: q('A2'), B2: q('B2'), A3: q('A3'), B5: q('B5') };
    }, scroller);
    // cạnh trái + cạnh trên của A2, B2, A3 (hàng/cột cố định), cạnh trái của B5 (cột cố định cuộn dọc)
    // mỗi cạnh lấy hai điểm ảnh sát đường biên (trong và ngoài ô): một trong hai phải là nét kẻ
    const pts = [];
    for (const k of ['A2', 'B2', 'A3', 'B5']) {
      const b = r[k]; if (!b || (k === 'B5' && (b.t < r.A3.b + 2 || b.b > 690))) continue; // B5 cuộn khuất dưới hàng cố định thì bỏ qua
      const my = (b.t + b.b) / 2, mx = (b.l + b.r) / 2;
      pts.push([b.l - 0.5, my], [b.l + 0.5, my], [mx, b.t - 0.5], [mx, b.t + 0.5]);
    }
    const raw = await pixels(pts), px = [];
    for (let i = 0; i < raw.length; i += 2) px.push(dark(raw[i]) ? raw[i] : raw[i + 1]);
    return { r, px };
  };
  const e0 = await edges();
  await page.screenshot({ path: `${out}/sheet-freeze-0.png` });
  expect.ok(e0.px.every(dark), 'trước khi cuộn: mọi cạnh viền của ô cố định đều có nét – ' + JSON.stringify(e0.px));
  await page.screenshot({ path: `${out}/sheet-freeze-0.png` });

  step('S28 – cuộn xuống và sang phải rồi cuộn lại: ô cố định đứng yên, viền vẫn đủ nét');
  for (const [x, y] of [[0, 300], [240, 300], [240, 0], [0, 0], [400, 900]]) {
    await page.evaluate(({ sc, x, y }) => { const s = document.querySelector(sc); s.scrollLeft = x; s.scrollTop = y; }, { sc: scroller, x, y });
    await page.waitForTimeout(150);
    const e = await edges();
    expect.equal(Math.round(e.r.A2.l), Math.round(e0.r.A2.l), `A2 đứng yên khi cuộn (${x},${y})`);
    expect.equal(Math.round(e.r.A2.t), Math.round(e0.r.A2.t), `A2 đứng yên khi cuộn (${x},${y})`);
    expect.ok(e.px.every(dark), `cuộn (${x},${y}): viền ô cố định đủ nét (${e.px.length} cạnh) – ` + JSON.stringify(e.px));
  }
  await page.screenshot({ path: `${out}/sheet-freeze-1.png` });
  // tiêu đề hàng/cột (A, B…, 1, 2…) cũng giữ đường kẻ
  const thLine = await page.evaluate((sc) => { const th = document.querySelector(`${sc} thead th:nth-child(2)`); return getComputedStyle(th, '::after').borderRightStyle; }, scroller);
  expect.equal(thLine, 'solid', 'tiêu đề cột có đường kẻ riêng');
  await page.evaluate((sc) => { const s = document.querySelector(sc); s.scrollLeft = 0; s.scrollTop = 0; }, scroller);
  await rbBtn('Cố định ngăn').click();
  await page.locator('.pop-menu button:has-text("Bỏ cố định ngăn")').first().click();
  await page.waitForFunction((sc) => !document.querySelector(`${sc} td.frz`), scroller);
  expect.ok(!(await page.$(`${scroller} i.fz`)), 'Bỏ cố định ngăn: không còn lớp vẽ viền riêng');

  step('S29 – gõ một từ dài liền vào B8 rồi bật Xuống dòng: chữ ngắt thành nhiều dòng, hàng tự giãn, không còn dấu …');
  await tab('Trang đầu');
  const LONG = 'a'.repeat(60);
  await typeAt('B8', LONG);
  const h0 = await H('B8');
  await go('B8');
  await rbBtn('Xuống dòng').click();
  await page.waitForTimeout(250);
  const h1 = await H('B8');
  expect.ok(h1 >= h0 * 3, `hàng 8 giãn theo số dòng (trước ${h0}, sau ${h1})`);
  const fits = (a) => page.$eval(`${scroller} td[data-a="${a}"]`, (e) => e.scrollHeight <= e.clientHeight + 1 && e.scrollWidth <= e.clientWidth + 1);
  expect.ok(await fits('B8'), 'nội dung B8 nằm trọn trong ô');
  expect.equal(await page.$eval(`${scroller} tr:has(td[data-a="B8"])`, (e) => e.getAttribute('style') ?? ''), `height: ${h1}px;`, 'chiều cao hàng được lưu đúng bằng chiều cao đang thấy');

  step('S29 – ô đã bật Xuống dòng: gõ nội dung dài mới thì hàng tự giãn theo nội dung mới (không theo chữ cũ)');
  await go('C10'); await rbBtn('Xuống dòng').click();
  await typeAt('C10', 'ngắn');
  const hs = await H('C10');
  await typeAt('C10', 'Nội dung rất dài trong ô đã bật xuống dòng cần hiển thị đầy đủ ' + 'b'.repeat(40));
  const hl = await H('C10');
  expect.ok(hl > hs * 3, `hàng 10 giãn theo nội dung mới (${hs} → ${hl})`);
  expect.ok(await fits('C10'), 'nội dung C10 nằm trọn trong ô');

  step('S29 – kéo hàng 10 thấp xuống: hàng không bị ẩn; bấm đúp đường kẻ dưới tiêu đề hàng: tự vừa lại hiện đủ chữ');
  const rsz = async (n) => (await page.locator(`${scroller} tbody th`).filter({ has: page.locator('.row-rsz') }).filter({ hasText: new RegExp(`^${n}$`) }).first().locator('.row-rsz').boundingBox());
  let p = await rsz(10);
  await page.mouse.move(p.x + 10, p.y + 2); await page.mouse.down();
  await page.mouse.move(p.x + 10, p.y + 2 - (hl - 40), { steps: 6 }); await page.mouse.up();
  await page.waitForTimeout(200);
  expect.ok((await td('C10').count()) === 1, 'hàng 10 vẫn hiện sau khi kéo thấp');
  const hDrag = await H('C10');
  expect.ok(hDrag < hl && hDrag >= 30, `hàng 10 thấp xuống còn ${hDrag} (từ ${hl})`);
  p = await rsz(10);
  await page.mouse.dblclick(p.x + 10, p.y + 2);
  await page.waitForTimeout(250);
  expect.ok(await fits('C10'), 'bấm đúp: nội dung C10 hiện đủ');

  step('S29 – kéo hàng 8 cao hơn nội dung: chữ hiện đủ, không cắt dòng cuối');
  p = await rsz(8);
  await page.mouse.move(p.x + 10, p.y + 2); await page.mouse.down();
  await page.mouse.move(p.x + 10, p.y + 62, { steps: 6 }); await page.mouse.up();
  await page.waitForTimeout(200);
  expect.ok(await fits('B8'), 'kéo cao: nội dung B8 hiện đủ');
  await page.screenshot({ path: `${out}/sheet-wrap.png` });

  step('S29 – Hoàn tác về trước khi bật Xuống dòng: hàng 8 trở về một dòng');
  for (let i = 0; i < 12 && (await page.$eval(`${scroller} td[data-a="B8"]`, (e) => getComputedStyle(e).whiteSpace)) === 'pre-wrap'; i++) await page.keyboard.press('ControlOrMeta+z');
  await page.waitForTimeout(150);
  expect.ok((await H('B8')) <= h0 + 2, 'hàng 8 về chiều cao ban đầu');

  step('S30 – gộp B12:D13 bằng nút Gộp & căn giữa: nút sáng khi chọn ô gộp, tắt khi chọn ô thường');
  await typeAt('B12', 'Gộp');
  await go('B12:D13');
  await rbBtn('Gộp & căn giữa').click();
  await page.waitForTimeout(150);
  expect.equal(await page.$eval(`${scroller} td[data-a="B12"]`, (e) => [e.colSpan, e.rowSpan].join('x')), '3x2', 'đã gộp B12:D13');
  const mergeOn = () => page.$eval('.ribbon .rb-split:has(.rb-label:text-is("Gộp & căn giữa"))', (e) => e.classList.contains('active'));
  await go('B12');
  expect.ok(await mergeOn(), 'chọn ô đang gộp → nút Gộp & căn giữa sáng');
  await go('F12');
  expect.ok(!(await mergeOn()), 'chọn ô thường → nút không sáng');

  step('S30 – bấm vào ô đã gộp rồi bấm nút Gộp & căn giữa lần nữa: bỏ gộp ngay; Hoàn tác gộp lại');
  await td('B12').click();
  expect.ok(await mergeOn(), 'bấm chuột vào ô gộp → nút sáng');
  await rbBtn('Gộp & căn giữa').click();
  await page.waitForTimeout(150);
  expect.equal(await page.$eval(`${scroller} td[data-a="B12"]`, (e) => e.colSpan), 1, 'đã bỏ gộp');
  expect.ok(!(await mergeOn()), 'bỏ gộp xong nút tắt');
  expect.equal((await td('C12').count()), 1, 'ô C12 hiện lại');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForTimeout(150);
  expect.equal(await page.$eval(`${scroller} td[data-a="B12"]`, (e) => e.colSpan), 3, 'Hoàn tác: gộp lại');
  await page.keyboard.press('ControlOrMeta+y');
  await page.waitForTimeout(150);
  expect.equal(await page.$eval(`${scroller} td[data-a="B12"]`, (e) => e.colSpan), 1, 'Làm lại: bỏ gộp');
};
