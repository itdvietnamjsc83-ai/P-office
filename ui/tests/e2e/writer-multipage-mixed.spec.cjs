/* Góp ý 11:28 18/12/2026: tài liệu có trang ngang xen trang dọc, thu nhỏ thì Word xếp các trang sát nhau, gọn; P.Office để
   khoảng trống rất rộng giữa các trang dọc (mỗi cột rộng bằng trang ngang). Như Word: mỗi trang chiếm đúng bề ngang của nó,
   khe giữa hai trang như nhau, cả hàng nằm giữa. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.setViewportSize({ width: 1800, height: 1000 });
  const f = join(out, 'orient-mp.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_orient_sections.py'), f], { timeout: 300000 });
  await W.openDocx(page, baseURL, f, /KẾT LUẬN VÀ KIẾN NGHỊ/);
  await W.settle(page, 1000);
  step('Thu nhỏ (Ctrl+con lăn) tới khi xếp nhiều trang mỗi hàng');
  const sc = await page.$('.doc-host:not([hidden]) .writer-scroll');
  const b = await sc.boundingBox();
  await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2);
  await page.keyboard.down('Control');
  for (let i = 0; i < 12; i++) { await page.mouse.wheel(0, 120); await page.waitForTimeout(60); }
  await page.keyboard.up('Control');
  await W.settle(page, 1200);
  const cells = () => page.$$eval('.doc-host:not([hidden]) .mp-mirror .mp-cell, .doc-host:not([hidden]) .mp-wrap.on > .body-sec > .sheet, .doc-host:not([hidden]) .mp-wrap.on > .page.cover',
    (cs) => cs.map((c) => { const r = c.getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height }; }));
  const cs = await cells();
  expect.ok(cs.length >= 4, 'lưới nhiều trang: ' + cs.length);
  step('Khe ngang giữa hai trang liền nhau trong một hàng đều và nhỏ (không bị giãn theo trang ngang)');
  const rows = new Map();
  for (const c of cs) { const k = [...rows.keys()].find((y) => Math.abs(y - c.y) < 40) ?? c.y; rows.set(k, [...(rows.get(k) ?? []), c]); }
  const gaps = [];
  for (const r of rows.values()) { r.sort((a, b) => a.x - b.x); for (let i = 1; i < r.length; i++) gaps.push(r[i].x - (r[i - 1].x + r[i - 1].w)); }
  expect.ok(gaps.length >= 2, 'có ít nhất một hàng nhiều trang');
  expect.ok(Math.max(...gaps) < 20 && Math.min(...gaps) > 0, 'khe giữa các trang (px): ' + gaps.map((g) => g.toFixed(1)).join(' '));
  step('Trang dọc hẹp hơn trang ngang (mỗi ô rộng đúng trang của nó)');
  const ws = [...new Set(cs.map((c) => Math.round(c.w)))];
  expect.ok(ws.length >= 2, 'bề ngang các ô: ' + ws.join(' '));
  step('Hàng nằm giữa khung nhìn');
  const first = [...rows.values()][0]; const L = first[0].x, R = first[first.length - 1].x + first[first.length - 1].w;
  const sb = await sc.boundingBox();
  expect.ok(Math.abs((L - sb.x) - (sb.x + sb.width - R)) < 40, `lề trái ${(L - sb.x).toFixed(0)}, phải ${(sb.x + sb.width - R).toFixed(0)}`);
  await page.screenshot({ path: join(out, 'multipage-mixed.png') });
  step('Bấm vào một trang → soạn thảo tại trang đó');
  await page.mouse.click(first[1].x + first[1].w / 2, first[1].y + first[1].h / 3);
  await W.settle(page, 800);
  expect.ok(await page.evaluate(() => document.activeElement?.closest?.('.ed') != null), 'con trỏ vào tài liệu');

  step('Phóng to từ 100% trở lên → các trang nối tiếp một cột (không xếp song song)');
  await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2);
  await page.keyboard.down('Control');
  for (let i = 0; i < 20; i++) { await page.mouse.wheel(0, -120); await page.waitForTimeout(60); }
  await page.keyboard.up('Control');
  await W.settle(page, 1000);
  const pct = await page.$eval('.doc-host:not([hidden]) .doc', (d) => d.getBoundingClientRect().width / d.offsetWidth);
  expect.ok(pct >= 1, 'mức phóng ' + pct);
  expect.equal(await page.locator('.doc-host:not([hidden]) .mp-mirror, .doc-host:not([hidden]) .mp-wrap.on').count(), 0, 'một cột');
};
