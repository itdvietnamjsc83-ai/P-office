/* 31/12/2026 15:42 (S89): Xem ngắt trang – khung xanh của vùng in phải nằm đúng mép ô, kể cả sau khi kéo cỡ cột, hàng mà cỡ không được nhận
   (trang khóa, chạm mức vừa đủ chữ), khi cố định ngăn, cuộn ngang, phóng to, thu nhỏ. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const H = '.doc-host:not([hidden]) '; await page.setViewportSize({ width: 1366, height: 768 });
  const open = async (name, ...a) => { const f = join(out, name); execFileSync('python3', ['-I', join(fixtures, 'make_print_frame.py'), f, ...a]); await page.goto('about:blank'); await page.goto(baseURL); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(f); await page.waitForSelector(H + '.pb-area'); await page.waitForTimeout(400); };
  const same = async (w) => {
    const v = await page.evaluate((H) => { const q = (s) => document.querySelector(H + s)?.getBoundingClientRect(), a = q('.pb-area'), z = q('td[data-a="Z6"]'), y = q('td[data-a="C30"]'); return [a.right - z.right, y ? a.bottom - y.bottom : 0]; }, H);
    expect.ok(Math.abs(v[0]) < 1.2 && Math.abs(v[1]) < 1.2, `${w}: khung lệch mép ô ${v.map((x) => x.toFixed(1))}`);
  };
  const drag = async (n, dx) => { const b = await page.locator(H + 'thead th').filter({ hasText: new RegExp('^' + n + '$') }).first().locator('.col-rsz').boundingBox(); await page.mouse.move(b.x + 2, b.y + 6); await page.mouse.down(); await page.mouse.move(b.x + 2 + dx, b.y + 6, { steps: 4 }); await page.mouse.up(); await page.waitForTimeout(120); };
  const right = async () => { await page.evaluate((H) => { const s = document.querySelector(H + '.sheet-scroll'); s.scrollLeft = 600; }, H); await page.waitForTimeout(200); };
  step('Tệp Excel có vùng in, cột ẩn, cố định ngăn');
  await open('khung-in.xlsx'); await same('mới mở'); await right(); await same('cuộn sang phải');
  step('Kéo cột rộng, hẹp, quá mức vừa đủ chữ');
  for (const d of [17, -9, -15, -15]) { await drag('T', d); await same('kéo ' + d); }
  step('Phóng to, thu nhỏ');
  for (const t of ['Phóng to', 'Phóng to', 'Thu nhỏ', 'Thu nhỏ', 'Thu nhỏ', 'Thu nhỏ']) { await page.locator(`button[title*="${t}"]:visible`).first().click(); await page.waitForTimeout(100); await same(t); }
  step('Trang khóa: kéo cột không được thì lưới trả lại cỡ cũ');
  await open('khung-in-khoa.xlsx', 'khoa'); await right(); await drag('T', 30); await same('trang khóa');
};
