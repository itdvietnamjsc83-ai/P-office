/* 27/12/2026: trên Safari 27 (máy Mac) Ctrl+con lăn tới khi xếp nhiều trang có lúc đứng hàng chục giây → mỗi nấc thu phóng phải vẽ xong nhanh.
   In số đo từng nấc (mã chạy / vẽ) để so giữa các máy. */
const { join } = require('node:path');
const { execFileSync, execSync } = require('node:child_process');
// máy Mac: số mảnh ảnh hệ thống đang giữ để vẽ (bình thường khoảng 100)
const surfaces = () => { if (process.platform !== 'darwin') return 0; try { return +(/IOSurface = (\d+)/.exec(execSync('ioclasscount IOSurface').toString())?.[1] ?? 0); } catch { return 0; } };
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.setViewportSize({ width: 1800, height: 1000 });
  const f = join(out, 'mp-speed.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_orient_sections.py'), f], { timeout: 300000 });
  await W.openDocx(page, baseURL, f, /KẾT LUẬN VÀ KIẾN NGHỊ/);
  await W.settle(page, 1000);
  // hai khung hình liên tiếp: thời gian một khung = tính kiểu + dàn + vẽ
  const frames = (n = 4) => page.evaluate((n) => new Promise((ok) => { const t = []; let p = performance.now(); const go = () => requestAnimationFrame(() => { const q = performance.now(); t.push(Math.round(q - p)); p = q; if (t.length < n) go(); else ok(t); }); go(); }), n);
  const b = await (await page.$('.doc-host:not([hidden]) .writer-scroll')).boundingBox();
  await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2);
  step('Đứng yên ở 100%: ' + (await frames()).join('/') + ' ms');
  const slow = [];
  step('Mỗi nấc Ctrl+con lăn từ 100% tới lưới nhiều trang');
  await page.keyboard.down('Control');
  for (let i = 0; i < 12; i++) {
    const t0 = Date.now(); await page.mouse.wheel(0, 120); const t1 = Date.now(); const fr = await frames(); const ms = Date.now() - t0; slow.push(ms);
    console.log(`      nấc ${i + 1}: ${ms} ms (gửi ${t1 - t0}), khung ${fr.join('/')}, lưới ${await page.$$eval('.doc-host:not([hidden]) .mp-mirror .mp-cell', (c) => c.length)}`);
  }
  await page.keyboard.up('Control'); await W.settle(page, 800);
  const n = await page.$$eval('.doc-host:not([hidden]) .mp-mirror .mp-cell', (c) => c.length);
  console.log(`      lưới ${n} trang, đứng yên ${(await frames()).join('/')} ms`);
  const sf = surfaces(); if (sf) console.log(`      mảnh ảnh đang giữ: ${sf}`);
  expect.ok(sf < 1500, 'tài liệu bị tách thành lớp vẽ cỡ lớn: ' + sf + ' mảnh ảnh');
  expect.ok(Math.max(...slow) < 6000, 'có nấc thu phóng đứng lâu: ' + slow.join());
  step('Cuộn trong lưới nhiều trang');
  const t = Date.now(); for (let i = 0; i < 5; i++) { await page.mouse.wheel(0, 300); await frames(2); }
  const ms = Date.now() - t; console.log(`      5 lần cuộn: ${ms} ms`);
  expect.ok(ms < 8000, 'cuộn lưới nhiều trang đứng lâu: ' + ms);
};
