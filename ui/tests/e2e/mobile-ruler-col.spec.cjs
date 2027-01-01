/* 01/01/2027 (L42-01 trên màn cảm ứng): mở Thước, kéo vạch cột của bảng bằng ngón tay, lệch 5 điểm hai phía vẫn bắt được dù con trỏ thụt lề của ô nằm đè sát vạch:
   chỉ cột bên trái vạch giãn, cả bảng rộng theo, cột khác giữ nguyên; trang không lướt theo ngón tay; Hoàn tác trả lại. Cả khi đã cuộn giữa bảng dài. */
const { execFileSync } = require('node:child_process'); const { join } = require('node:path'); const { kit } = require('./lib/focus.cjs');
const PY = `import sys,docx
from docx.shared import Cm
d=docx.Document();d.add_paragraph('Mở đầu');t=d.add_table(int(sys.argv[2]),3);t.style='Table Grid';t.autofit=False
for i,r in enumerate(t.rows):
  for c in range(3): x=r.cells[c];x.text=f'h{i} c{c}';x.width=Cm(3.4)
d.add_paragraph('cuối');d.save(sys.argv[1])`;
module.exports = async ({ page, baseURL, expect, step, out }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const mk = (n, rows) => { const f = join(out, n); execFileSync('python3', ['-I', '-c', PY, f, String(rows)]); return f; };
  const short = mk('thuoc-ngan.docx', 5), long = mk('thuoc-dai.docx', 120);
  const { cx, p, errs, H, drag, shot, open } = await kit({ page, baseURL });
  const geo = () => p.evaluate((H) => { const t = document.querySelector(H + '.body-ed table'), f = t.closest('.body-flow'), z = f.getBoundingClientRect().width / f.offsetWidth, s = document.querySelector(H + '.writer-scroll'); return { z, cols: [...t.rows[0].cells].map((c) => c.getBoundingClientRect().width / z), w: t.getBoundingClientRect().width / z, top: s.scrollTop }; }, H);
  const near = (a, b, m) => expect.ok(Math.abs(a - b) <= 2.5, `${m}: ${a} ≈ ${b}`);
  for (const [who, w, h] of [['màn ngoài', 384, 832], ['màn trong', 712, 829]]) for (const [n, f, cell] of [['bảng ngắn', short, 4], ['giữa bảng dài', long, 300]]) await step(`${who}, ${n}: kéo vạch cột trên thước bằng ngón tay`, async () => {
    await p.goto('about:blank'); await open(w, h, '', f); await p.waitForSelector(H + '.body-ed table');
    if (!(await p.locator(H + '.ruler').count())) { await p.locator(w < 600 ? '.m-tabs button:visible' : '.t-tabs button:visible', { hasText: /^Xem$/ }).tap(); await p.waitForTimeout(300); const b = p.locator('.m-sheet button:visible, .t-bar button:visible, .t-dock button:visible', { hasText: /^Thước$/ }).first(); await b.scrollIntoViewIfNeeded(); await b.tap(); await p.waitForTimeout(400); await p.keyboard.press('Escape'); await p.waitForTimeout(300); }
    const c = p.locator(H + '.body-ed td').nth(cell); await c.scrollIntoViewIfNeeded(); await p.waitForTimeout(300); const cb = await c.boundingBox(); await p.touchscreen.tap(cb.x + 12, cb.y + cb.height / 2);
    await p.waitForFunction((H) => document.querySelectorAll(H + '.ruler .rm-tcol').length === 4, H); await p.waitForTimeout(500); await shot(`thuoc-${w}-${cell}`);
    for (const off of [0, -5, 5]) {
      const a = await geo(), m = await p.locator(H + '.ruler .rm-tcol').nth(1).boundingBox(), x = m.x + m.width / 2 + off, y = m.y + m.height / 2;
      await drag(x, y, x + 30, y); await p.waitForTimeout(700); const b = await geo(), d = 30 / a.z; await shot(`thuoc-${w}-${cell}-keo${off}`);
      near(b.cols[0], a.cols[0] + d, `lệch ${off}: cột 1 giãn`); near(b.cols[1], a.cols[1], `lệch ${off}: cột 2 giữ nguyên`); near(b.cols[2], a.cols[2], `lệch ${off}: cột 3 giữ nguyên`); near(b.w, a.w + d, `lệch ${off}: cả bảng rộng theo`); near(b.top, a.top, `lệch ${off}: trang đứng yên`);
      await p.keyboard.press('Control+z'); await p.waitForTimeout(700); near((await geo()).w, a.w, `lệch ${off}: Hoàn tác`);
    }
  });
  expect.deepEqual(errs, []); await cx.close();
};
