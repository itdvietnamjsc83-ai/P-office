/* L9, C22: Xem › Cửa sổ › Xem song song hai tệp Writer trong cùng cửa sổ. Một Ribbon, một thanh trạng thái theo tài liệu vừa bấm (số trang, section, số từ);
   mỗi tệp giữ kiểu chữ riêng (cùng tên kiểu, khác định dạng), số trang không đổi; trái và phải, trên và dưới; cuộn đồng bộ, kéo đường chia, đóng thì tự tắt. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const A = '.doc-host.act', V = '.doc-host.vis', D = '.dlg[aria-label="Chia màn hình"]';
  const files = ['a', 'b'].map((n) => join(out, `sbs-ban-${n}.docx`));
  execFileSync('python3', ['-I', '-c', `
import sys, docx
from docx.shared import Pt, RGBColor
for f, name, size, color, n, sp in ((sys.argv[1], 'A', 18, 0xC00000, 120, 2), (sys.argv[2], 'B', 26, 0x0070C0, 260, 14)):
    d = docx.Document(); h = d.styles['Heading 1']; h.font.size = Pt(size); h.font.color.rgb = RGBColor(color >> 16, color >> 8 & 255, color & 255); h.paragraph_format.space_before = Pt(sp)
    d.styles['Normal'].font.size = Pt(11 if name == 'A' else 14)
    d.add_heading(f'Đề mục bản {name}', 1)
    for i in range(1, n + 1): d.add_paragraph(f'Bản {name} – dòng {i}: nội dung để cuộn so sánh.', style='List Number' if i < 4 else None)
    d.save(f)`, ...files]);
  const tab = (name) => page.click(`${A} nav.tabs button.tab:text-is("${name}")`);
  const btn = (label) => `${A} .ribbon button:has(.rb-label:text-is("${label}"))`;
  const disabled = (label) => page.$eval(btn(label), (b) => b.disabled);
  const rect = (s) => page.$eval(s, (e) => { const r = e.getBoundingClientRect(); return { x: Math.round(r.left), y: Math.round(r.top), w: Math.round(r.width), h: Math.round(r.height) }; });

  step('Chỉ có một tài liệu: bảng báo chưa có tài liệu khác; Cuộn đồng bộ, Đặt lại vị trí cửa sổ mờ');
  await page.goto(baseURL); { const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(files[0]); }
  await page.waitForFunction(() => document.querySelector('.doc-host.act .body-ed')?.textContent.includes('Bản A – dòng 120'), null, { timeout: 15000 });
  await tab('Xem'); expect.ok(await disabled('Cuộn đồng bộ') && await disabled('Đặt lại vị trí cửa sổ'));
  await page.click(btn('Xem song song')); await page.waitForSelector(`${D}:has-text("Chưa có tài liệu nào khác")`);
  const look = (n) => page.evaluate((n) => { const ed = [...document.querySelectorAll('.doc-host .body-ed')].find((e) => e.textContent.includes('Bản ' + n + ' –')), g = (e) => { const c = getComputedStyle(e), b = getComputedStyle(e, '::before'); return [c.fontSize, c.color, c.marginTop, c.fontFamily, c.paddingLeft, b.content, e.offsetHeight]; }; return [g(ed.querySelector('h1')), g(ed.querySelector('li, p')), [...ed.querySelectorAll('li, p')].slice(0, 9).map(g), ed.scrollHeight]; }, n);
  const pages = () => page.$eval(`${A} .statusbar .st-left`, (e) => e.textContent);
  await page.waitForTimeout(800); const lookA = await look('A'), pgA = await pages();

  step('Mở tài liệu khác… → tab mới, hai tài liệu cạnh nhau, tệp cũ bên trái');
  { const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click(`${D} button:has-text("Mở tài liệu khác…")`)]); await ch.setFiles(files[1]); }
  await page.waitForSelector('.doc-host.vis.sbs-r .body-ed'); await page.waitForFunction(() => document.querySelector('.doc-host.vis .body-ed')?.textContent.includes('Bản B – dòng 260'), null, { timeout: 15000 });
  await page.waitForTimeout(1200);
  expect.equal(await page.locator('.doc-host:not([hidden]) .ribbon:visible').count(), 1); expect.equal(await page.locator('.doc-host:not([hidden]) .statusbar:visible').count(), 1, 'chỉ một thanh trạng thái');
  const wa = await rect(`${A} .workspace`), wv = await rect(`${V} .workspace`); expect.ok(Math.abs(wa.w - wv.w) < 3 && wa.y === wv.y && wa.h === wv.h, 'hai bên bằng nhau');

  step('Mỗi tệp giữ kiểu chữ riêng dù cùng tên kiểu; bấm qua lại không đổi');
  expect.deepEqual(await look('A'), lookA, 'bản A như khi xem một mình');
  const lookB = await look('B'); expect.ok(lookB[0][0] !== lookA[0][0] && lookB[0][1] !== lookA[0][1], 'đề mục hai bản khác nhau');
  const pickB = () => page.click('.sbs-frame .sbs-bar.r b'), pickA = () => page.click('.sbs-frame .sbs-bar.l b');
  await pickB(); await page.waitForSelector('.doc-host.act.sbs-r'); await page.waitForTimeout(500);
  expect.deepEqual(await look('B'), lookB); expect.deepEqual(await look('A'), lookA);

  step('Thanh trạng thái theo tài liệu vừa bấm: số trang, số từ');
  const pgB = await pages(); await pickA(); await page.waitForTimeout(300); expect.equal(await pages(), pgA); expect.ok(pgA !== pgB, `${pgA} | ${pgB}`);
  await page.screenshot({ path: join(out, 'writer-sbs.png') });

  step('Cuộn đồng bộ hai chiều, tắt thì cuộn riêng');
  const L = '.doc-host.sbs-l .writer-scroll', R = '.doc-host.sbs-r .writer-scroll', top = (s) => page.$eval(s, (e) => Math.round(e.scrollTop)), by = async (s, d) => { await page.$eval(s, (e, d) => { e.scrollTop += d; }, d); await page.waitForTimeout(350); };
  let r0 = await top(R); await by(L, 600); expect.equal((await top(R)) - r0, 600); let l0 = await top(L); await by(R, 900); expect.equal((await top(L)) - l0, 900);
  await tab('Xem'); await page.click(btn('Cuộn đồng bộ')); r0 = await top(R); await by(L, 500); expect.equal(await top(R), r0); await page.click(btn('Cuộn đồng bộ'));

  step('Kéo đường chia; đổi sang Trên và dưới; Đặt lại vị trí cửa sổ');
  const drag = async (dx, dy) => { const s = await rect('.sbs-split'); const x = s.x + s.w / 2, y = s.y + s.h / 2; await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + dx, y + dy, { steps: 5 }); await page.mouse.up(); await page.waitForTimeout(200); };
  await drag(-200, 0); expect.ok(Math.abs((await rect(`${A} .workspace`)).w - (wa.w - 200)) < 4, 'trái hẹp lại'); expect.deepEqual(await look('A'), lookA, 'đổi bề rộng không đổi dàn trang'); await page.click(btn('Đặt lại vị trí cửa sổ')); expect.ok(Math.abs((await rect(`${A} .workspace`)).w - wa.w) < 3);
  await page.click(`${A} .ribbon .rb-caret[title^="Xem song song"]`); await page.click('.pop-menu button:has-text("Chia ngang")');
  await page.waitForTimeout(300); const ta = await rect(`${A} .workspace`), tv = await rect(`${V} .workspace`);
  expect.ok(ta.w === tv.w && ta.w > wa.w * 1.9 && Math.abs(ta.h - tv.h) < 3 && Math.abs(ta.y + ta.h - tv.y) < 3, 'trên và dưới bằng nhau ' + JSON.stringify([ta, tv]));
  await page.screenshot({ path: join(out, 'writer-sbs-tb.png') });
  await drag(0, 80); expect.ok(Math.abs((await rect(`${A} .workspace`)).h - ta.h - 80) < 4, 'trên cao thêm'); await page.click('.sbs-frame .sbs-bar.r b'); await page.waitForSelector('.doc-host.act.sbs-r'); expect.ok(Math.abs((await rect(`${A} .workspace`)).h - ta.h + 80) < 4 && Math.abs((await rect(`${V} .workspace`)).h - ta.h - 80) < 4, 'bấm sang bên dưới: đường chia đứng yên');

  step('Lệnh Ribbon và chữ gõ vào đúng tài liệu vừa bấm');
  await page.click(`${A} .body-ed p`); await page.keyboard.press('Home'); await page.keyboard.type('SỬA B '); await page.waitForTimeout(300);
  expect.ok((await page.$eval('.doc-host.sbs-r .body-ed', (e) => e.textContent)).includes('SỬA B') && !(await page.$eval('.doc-host.sbs-l .body-ed', (e) => e.textContent)).includes('SỬA B'));
  expect.deepEqual(await page.$$eval('.doc-tab:not(.home) .dt-name', (e) => e.map((x) => x.textContent.includes('•'))), [false, true]);

  step('Đóng tài liệu kia → tự tắt và báo; lần sau nhớ kiểu xếp trên và dưới');
  await page.locator('.doc-tab:not(.home)').nth(1).locator('.dt-x').click(); await page.click('.dlg button:has-text("Không lưu")');
  await page.waitForFunction(() => [...document.querySelectorAll('.toast')].some((t) => t.textContent.includes('Đã tắt Xem song song')));
  expect.equal(await page.locator(V).count(), 0); await page.waitForTimeout(300); expect.deepEqual(await look('A'), lookA);
  await tab('Xem'); await page.click(btn('Xem song song')); await page.waitForSelector(D); expect.equal(await page.evaluate(() => localStorage.getItem('poffice.splitDir')), 'stack');
};
