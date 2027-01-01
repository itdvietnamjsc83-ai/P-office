/* Slide: đường nối dính vào hình – vẽ bằng kéo chuột, nối nhanh hai hình đang chọn, dời/đổi cỡ hình, đổi kiểu, gỡ, hoàn tác, lưu – đóng – mở lại nhiều lượt */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1440, height: 860 });
  await page.goto(baseURL + '#slide');
  await page.waitForSelector('.slide-stage .slide');
  const st = '.slide-stage .slide';
  await page.click('.slide-stage', { position: { x: 5, y: 5 } }); await page.keyboard.press('Control+m'); await page.waitForTimeout(150);
  const lib = async (name) => { await page.click('.ribbon button:has-text("Hình khối")'); await page.click(`.pm-item[title="${name}"]`); await page.keyboard.press('Enter'); await page.waitForTimeout(120); };
  const tab = (t) => page.click(`.tabs button:text-is("${t}")`);
  /** khung trên màn hình của hình thứ i (không kể đường) */
  const shapes = `${st} > .sl-shape:not(.line)`;
  const rect = (i) => page.$$eval(shapes, (e, i) => { const r = e[i].getBoundingClientRect(); return { x: r.x, y: r.y, w: r.width, h: r.height }; }, i);
  /** hai đầu của đường thứ i: điểm đầu và cuối của chính đường vẽ ra */
  const ends = (i) => page.$$eval(`${st} > .sl-shape.line`, (e, i) => { const p = e[i].querySelector('svg > path:not(.ln-hit)'); const m = p.getScreenCTM(), n = p.getTotalLength(); const q = (l) => { const k = p.getPointAtLength(l).matrixTransform(m); return [k.x, k.y]; }; return [q(0), q(n)]; }, i);
  const mid = { t: (r) => [r.x + r.w / 2, r.y], b: (r) => [r.x + r.w / 2, r.y + r.h], l: (r) => [r.x, r.y + r.h / 2], r: (r) => [r.x + r.w, r.y + r.h / 2] };
  const near = (a, b, msg, d = 1.6) => expect.ok(Math.hypot(a[0] - b[0], a[1] - b[1]) <= d, `${msg}: ${a.map((v) => v.toFixed(1))} ≠ ${b.map((v) => v.toFixed(1))}`);
  /** đầu đường nằm ở giữa một cạnh của hình */
  const onSide = (p, r, msg) => { const d = Object.values(mid).map((f) => { const q = f(r); return Math.hypot(p[0] - q[0], p[1] - q[1]); }); expect.ok(Math.min(...d) <= 1.8, `${msg}: cách điểm nối ${Math.min(...d).toFixed(1)} px`); };
  const drag = async (a, b, o = {}) => { await page.mouse.move(...a); await page.mouse.down(); for (let i = 1; i <= 6; i++) await page.mouse.move(a[0] + ((b[0] - a[0]) * i) / 6, a[1] + ((b[1] - a[1]) * i) / 6); if (o.shot) await page.screenshot({ path: join(out, o.shot) }); await page.mouse.up(); await page.waitForTimeout(120); };
  const ctr = (r) => [r.x + r.w / 2, r.y + r.h / 2];

  step('chèn hai hình, kéo ra hai nơi');
  await tab('Chèn');
  await lib('Hình chữ nhật'); let r = await rect(0); await drag(ctr(r), [ctr(r)[0] - 200, ctr(r)[1] + 20]);
  await lib('Hình thoi'); r = await rect(1); await drag(ctr(r), [ctr(r)[0] + 240, ctr(r)[1] + 90]);
  await page.click('.slide-stage', { position: { x: 5, y: 5 } });

  step('chọn Đường nối gấp khúc có mũi tên, kéo từ hình này sang hình kia: hai đầu bám đúng điểm nối');
  await lib('Đường nối gấp khúc có mũi tên');
  const A = await rect(0), B = await rect(1);
  await drag([A.x + A.w - 6, A.y + A.h / 2 + 4], [B.x + 14, B.y + B.h / 2 - 3], { shot: 'slide-noi-keo.png' });
  expect.equal(await page.locator(`${st} > .sl-shape.line`).count(), 1);
  let e = await ends(0); near(e[0], mid.r(A), 'đầu đường'); near(e[1], mid.l(B), 'cuối đường');
  expect.equal(await page.locator('.ln-h.on').count(), 2);

  step('dời hình thoi bằng chuột: đường chạy theo ngay trong lúc kéo; phím mũi tên cũng vậy');
  await page.mouse.move(...ctr(B)); await page.mouse.down(); await page.mouse.move(ctr(B)[0] - 60, ctr(B)[1] - 120, { steps: 5 }); await page.waitForTimeout(60);
  near((await ends(0))[1], mid.l(await rect(1)), 'đang kéo'); await page.mouse.up(); await page.waitForTimeout(80);
  for (let i = 0; i < 4; i++) await page.keyboard.press('ArrowDown'); await page.waitForTimeout(80);
  near((await ends(0))[1], mid.l(await rect(1)), 'phím mũi tên'); near((await ends(0))[0], mid.r(await rect(0)), 'đầu kia đứng yên');

  step('đổi cỡ hình chữ nhật: đầu đường theo cạnh mới; Hoàn tác, Làm lại giữ đường dính');
  await page.mouse.click(...ctr(await rect(0))); const hE = await page.locator(`${st} .handle.h-e`).boundingBox(); await drag([hE.x + 7, hE.y + 7], [hE.x + 67, hE.y + 7]);
  const w1 = await rect(0); expect.ok(w1.w > A.w + 40, 'đã rộng ra'); near((await ends(0))[0], mid.r(w1), 'sau đổi cỡ');
  await page.keyboard.press('Control+z'); await page.waitForTimeout(120); near((await ends(0))[0], mid.r(await rect(0)), 'hoàn tác'); expect.ok((await rect(0)).w < w1.w - 30);
  await page.keyboard.press('Control+y'); await page.waitForTimeout(120); near((await ends(0))[0], mid.r(await rect(0)), 'làm lại');

  step('chọn hai hình rồi bấm Đường nối cong: nối ngay bằng điểm gần nhau nhất');
  await lib('Hình elip'); r = await rect(2); await drag(ctr(r), [ctr(r)[0] + 30, ctr(r)[1] + 110]);
  await page.mouse.click(...ctr(await rect(0))); await page.keyboard.down('Shift'); await page.mouse.click(...ctr(await rect(2))); await page.keyboard.up('Shift');
  await lib('Đường nối cong'); expect.equal(await page.locator(`${st} > .sl-shape.line`).count(), 2);
  e = await ends(1); onSide(e[0], await rect(0), 'đầu đường cong'); 
  expect.ok(/C/.test(await page.$$eval(`${st} > .sl-shape.line`, (x) => x[1].querySelector('svg > path:not(.ln-hit)').getAttribute('d'))), 'đường cong');
  await page.screenshot({ path: join(out, 'slide-noi.png') });

  step('kéo đầu đường ra chỗ trống: rời hình; thả lại vào hình: dính lại');
  const h = await page.locator('.ln-h.end').boundingBox(); await drag([h.x + h.width / 2, h.y + h.height / 2], [h.x + 190, h.y + 30]);
  expect.equal(await page.locator('.ln-h.on').count(), 1);
  const h2 = await page.locator('.ln-h.end').boundingBox(); await drag([h2.x + h2.width / 2, h2.y + h2.height / 2], ctr(await rect(1)));
  expect.equal(await page.locator('.ln-h.on').count(), 2); onSide((await ends(1))[1], await rect(1), 'dính lại');

  step('menu chuột phải: đổi kiểu đường, gỡ khỏi hình (hình dời thì đường đứng yên), hoàn tác');
  const menu = async (...names) => { const p = await ends(1); const m = await page.$$eval(`${st} > .sl-shape.line`, (x) => { const q = x[1].querySelector('svg > path:not(.ln-hit)'); const k = q.getPointAtLength(q.getTotalLength() * 0.3).matrixTransform(q.getScreenCTM()); return [k.x, k.y]; }); void p; await page.mouse.click(m[0], m[1], { button: 'right' }); await page.waitForTimeout(120); for (const n of names) { const it = page.locator('.pm-item').filter({ hasText: n }).last(); await it.hover(); await page.waitForTimeout(150); if (n === names[names.length - 1]) await it.click(); } await page.waitForTimeout(120); };
  await menu('Kiểu đường nối', 'Đường thẳng'); expect.ok(/^M0,0 L/.test(await page.$$eval(`${st} > .sl-shape.line`, (x) => x[1].querySelector('svg > path:not(.ln-hit)').getAttribute('d'))), 'đường thẳng');
  onSide((await ends(1))[1], await rect(1), 'đổi kiểu vẫn dính');
  await menu('Gỡ đường nối khỏi hình'); expect.equal(await page.locator('.ln-h.on').count(), 0);
  await page.keyboard.press('Control+z'); await page.waitForTimeout(120); 

  step('lưu – mở lại 5 lượt: vị trí đường, hình không đổi; dời hình sau khi mở lại đường vẫn theo');
  const snap = () => page.$$eval(`${st} > .sl-shape`, (e) => e.map((x) => [x.className.replace(' sel', ''), x.style.left, x.style.top, x.style.width, x.style.height, x.style.transform, x.querySelector('svg > path:not(.ln-hit)')?.getAttribute('d')]));
  let base = null;
  for (let i = 0; i < 5; i++) {
    const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]);
    const f = join(out, `slide-noi-${i}.pptx`); await dl.saveAs(f);
    await page.goto('about:blank'); await page.goto(baseURL);
    const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(f);
    await page.waitForFunction(() => document.querySelectorAll('.thumbs .thumb').length >= 2, null, { timeout: 10000 });
    await page.click('.thumbs .thumb >> nth=1'); await page.waitForTimeout(250);
    const now = await snap(); if (!base) base = now; else expect.deepEqual(now, base);
  }
  const b0 = await rect(1); await page.mouse.click(...ctr(b0)); await page.waitForTimeout(80); await drag(ctr(b0), [ctr(b0)[0] - 90, ctr(b0)[1] + 70]);
  const b1 = await rect(1); expect.ok(Math.abs(b1.x - b0.x) > 60, 'đã dời'); near((await ends(0))[1], mid.l(b1), 'sau khi mở lại', 2); onSide((await ends(1))[1], b1, 'đường thứ hai sau khi mở lại');

  step('xóa hình: đường ở lại, đầu đó thành tự do');
  const keep = (await ends(0))[1]; await page.keyboard.press('Delete'); await page.waitForTimeout(120);
  expect.equal(await page.locator(`${st} > .sl-shape.line`).count(), 2); near((await ends(0))[1], keep, 'đường đứng yên');
};
